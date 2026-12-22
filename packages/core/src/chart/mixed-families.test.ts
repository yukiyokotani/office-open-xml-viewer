// Area, column and line groups in one plot area. The order, the stacking and
// the legend order are those of PowerPoint control exports.
import { describe, expect, it } from 'vitest';
import type { ChartModel, ChartSeries } from '../types/chart';
import { renderChart } from './renderer.js';

type Point = [number, number];
interface Mark { op: 'fill' | 'stroke'; color: string; points: Point[] }

function render(chart: ChartModel): { marks: Mark[]; texts: { text: string; x: number; y: number }[] } {
  const marks: Mark[] = [];
  const texts: { text: string; x: number; y: number }[] = [];
  let points: Point[] = [];
  const state: Record<string, unknown> = {
    font: '10px sans-serif', fillStyle: '#000', strokeStyle: '#000', lineWidth: 1, globalAlpha: 1,
  };
  const paint = (op: Mark['op'], style: string) => () =>
    marks.push({ op, color: String(state[style]).toUpperCase().replace('#', ''), points: [...points] });
  const calls: Record<string, (...args: never[]) => unknown> = {
    measureText: (text: string) => ({ width: text.length * 6 }),
    beginPath: () => { points = []; },
    moveTo: (x: number, y: number) => { points.push([x, y]); },
    lineTo: (x: number, y: number) => { points.push([x, y]); },
    rect: (x: number, y: number, w: number, h: number) => { points.push([x, y], [x + w, y + h]); },
    fillRect: (x: number, y: number, w: number, h: number) => {
      points = [[x, y], [x + w, y + h]];
      paint('fill', 'fillStyle')();
    },
    fill: paint('fill', 'fillStyle'),
    stroke: paint('stroke', 'strokeStyle'),
    fillText: (text: string, x: number, y: number) => { texts.push({ text, x, y }); },
    getLineDash: () => [],
  };
  const ctx = new Proxy(state, {
    get: (target, key: string) => key in target ? target[key] : calls[key] ?? (() => undefined),
    set: (target, key: string, value) => { target[key] = value; return true; },
  });
  renderChart(ctx as unknown as CanvasRenderingContext2D, chart, { x: 0, y: 0, w: 400, h: 300 }, 1);
  return { marks, texts };
}

type Kind = 'area' | 'bar' | 'line';
interface Group {
  kind: Kind;
  axis?: 'secondary';
  grouping?: string;
  series: (Partial<ChartSeries> & { values: (number | null)[] })[];
}
const COLORS = ['AA0001', 'AA0002', 'AA0003', 'AA0004'];

function model(groups: Group[], extra: Partial<ChartModel> = {}): ChartModel {
  const kindCount: Record<Kind, number> = { area: 0, bar: 0, line: 0 };
  const series: ChartSeries[] = [];
  const plotGroups = groups.map(({ kind, axis = 'primary', grouping, series: members }) => {
    const seriesStart = series.length;
    const index = kindCount[kind]++;
    for (const member of members) {
      series.push({
        name: `S${series.length + 1}`, seriesType: kind, color: COLORS[series.length],
        useSecondaryAxis: axis === 'secondary', showMarker: false, [`${kind}GroupIndex`]: index, ...member,
      } as unknown as ChartSeries);
    }
    return {
      kind, seriesStart, seriesCount: members.length, categoryAxis: axis, valueAxis: axis,
      seriesAxis: 'none', grouping: grouping ?? (kind === 'bar' ? 'clustered' : 'standard'),
      ...(kind === 'bar' ? { barDirection: 'col' } : {}),
    };
  });
  const secondary = groups.some(group => group.axis === 'secondary');
  return {
    chartType: groups.some(group => group.kind === 'bar') ? 'clusteredBar' : 'area',
    title: null, categories: ['a', 'b', 'c'], series, plotGroups, showDataLabels: false,
    valMin: 0, valMax: 100, subtotalIndices: [], catAxisCrossBetween: 'between',
    secondaryCatAxis: secondary ? { hidden: true, crosses: 'autoZero' } : null,
    secondaryValAxis: secondary ? { hidden: false, min: 0, max: 100, crosses: 'max' } : null,
    ...extra,
  } as unknown as ChartModel;
}

const marksOf = (marks: Mark[], index: number): Mark[] =>
  marks.filter(mark => mark.color === COLORS[index]);
/** First-paint order of the series, by their colors. */
const paintOrder = (marks: Mark[]): number[] => {
  const seen = new Set<number>();
  for (const mark of marks) {
    const index = COLORS.indexOf(mark.color);
    if (index >= 0) seen.add(index + 1);
  }
  return [...seen];
};
const ys = (mark: Mark): number[] => mark.points.map(([, y]) => y);
const xs = (mark: Mark): number[] => mark.points.map(([x]) => x);

describe('area, column and line groups', () => {
  const area = (axis?: 'secondary'): Group => ({ kind: 'area', axis, series: [{ values: [70, 60, 80] }] });
  const bar = (axis?: 'secondary'): Group => ({ kind: 'bar', axis, series: [{ values: [40, 90, 30] }] });
  const line = (axis?: 'secondary'): Group => ({ kind: 'line', axis, series: [{ values: [60, 40, 60] }] });

  it('paints areas, then columns, then lines, whatever the file order', () => {
    expect(paintOrder(render(model([area(), bar(), line()])).marks)).toEqual([1, 2, 3]);
    expect(paintOrder(render(model([line(), bar(), area()])).marks)).toEqual([3, 2, 1]);
    expect(paintOrder(render(model([bar(), area('secondary'), line()])).marks)).toEqual([2, 1, 3]);
    expect(paintOrder(render(model([line(), area()])).marks)).toEqual([2, 1]);
  });

  it('paints the secondary group of a family over its primary group', () => {
    expect(paintOrder(render(model([
      bar(), bar('secondary'), line(), line('secondary'),
    ])).marks)).toEqual([1, 2, 3, 4]);
    expect(paintOrder(render(model([
      line('secondary'), line(), bar(),
    ])).marks)).toEqual([3, 2, 1]);
  });

  it('gives primary and secondary columns the same full width', () => {
    const { marks } = render(model([bar(), bar('secondary'), line(), line('secondary')]));
    const primary = marksOf(marks, 0).map(xs);
    expect(primary).toHaveLength(3);
    expect(marksOf(marks, 1).map(xs)).toEqual(primary);
  });

  it('puts area and line points at the column centers', () => {
    const { marks } = render(model([area(), bar(), line()]));
    const centers = marksOf(marks, 1).map(mark => (Math.min(...xs(mark)) + Math.max(...xs(mark))) / 2);
    const lineX = xs(marksOf(marks, 2)[0]);
    centers.forEach((center, index) => expect(lineX[index]).toBeCloseTo(center, 6));
    expect(Math.min(...xs(marksOf(marks, 0)[0]))).toBeCloseTo(centers[0], 6);
  });

  it.each([
    ['over areas', [{ kind: 'area', grouping: 'stacked', series: [{ values: [20, 30, 20] }, { values: [20, 20, 20] }] }]],
    ['over columns and an area', [{ kind: 'area', series: [{ values: [90, 90, 90] }] }, { kind: 'bar', series: [{ values: [9, 9, 9] }] }]],
  ] as [string, Group[]][])('stacks a line group by itself %s', (_, below) => {
    const { marks } = render(model([
      ...below, { kind: 'line', grouping: 'stacked', series: [{ values: [10, 20, 10] }, { values: [30, 30, 30] }] },
    ]));
    const [first, second] = [2, 3].map(index => ys(marksOf(marks, index)[0]));
    // 10, 20, 10 and 40, 50, 40 on one linear scale.
    const unit = (first[0] - first[1]) / 10;
    expect(unit).toBeGreaterThan(0);
    expect((first[0] - second[0]) / unit).toBeCloseTo(30, 6);
    expect((first[1] - second[1]) / unit).toBeCloseTo(30, 6);
  });

  it('plans the automatic scale over the stacked lines', () => {
    const { texts } = render(model([
      { kind: 'line', grouping: 'stacked', series: [{ values: [60, 60, 60] }, { values: [90, 90, 90] }] },
      { kind: 'area', series: [{ values: [10, 10, 10] }] },
    ], { valMin: null, valMax: null }));
    expect(Math.max(...texts.map(({ text }) => Number(text)).filter(Number.isFinite))).toBeGreaterThanOrEqual(150);
  });

  it.each([
    ['columns', [bar()]],
    ['no columns', []],
  ] as [string, Group[]][])('draws labels, error bars and drop lines with %s', (_, extraGroups) => {
    const labels = (color: string) => ({ showVal: true, showCatName: false, showSerName: false, showPercent: false, fontColor: color });
    const chart = model([
      { kind: 'line', series: [{
        values: [61, 41, 62], seriesDataLabels: labels('111111'),
        errBars: [{ dir: 'y', barType: 'both', plus: [5, 5, 5], minus: [5, 5, 5], color: 'BB0001' }],
      }] },
      { kind: 'area', series: [{ values: [71, 63, 81], seriesDataLabels: labels('111111') }] },
      ...extraGroups,
    ] as unknown as Group[], {
      areaGroupDecorations: [{ groupIndex: 0, dropLines: { color: 'BB0002' } }],
      lineGroupDecorations: [{ groupIndex: 0, dropLines: { color: 'BB0003' } }],
    } as unknown as Partial<ChartModel>);
    const { marks, texts } = render(chart);
    expect(texts.map(({ text }) => text)).toEqual(expect.arrayContaining(['61', '41', '62', '71', '63', '81']));
    for (const color of ['BB0001', 'BB0002', 'BB0003']) {
      expect(marks.some(mark => mark.op === 'stroke' && mark.color === color), color).toBe(true);
    }
  });

  it('draws a line on a visible secondary category axis over an area', () => {
    const { marks, texts } = render(model([area(), line('secondary')], {
      secondaryCatAxis: { hidden: false, crosses: 'max' },
    } as unknown as Partial<ChartModel>));
    expect(paintOrder(marks)).toEqual([1, 2]);
    const rows = texts.filter(({ text }) => text === 'a').map(({ y }) => y);
    expect(rows).toHaveLength(2);
    expect(Math.min(...rows)).toBeLessThan(Math.min(...ys(marksOf(marks, 1)[0])));
  });

  it('keeps the categories of the area when a line on visible secondary axes comes first', () => {
    const own = area();
    own.series[0].categories = ['x', 'y', 'z'];
    const { texts } = render(model([line('secondary'), own], {
      secondaryCatAxis: { hidden: false, crosses: 'max' },
    } as unknown as Partial<ChartModel>));
    const rowOf = (label: string) => texts.find(({ text }) => text === label)!.y;
    expect(rowOf('x')).toBeGreaterThan(rowOf('a'));
  });

  const legendOrder = (groups: Group[]): string[] =>
    render(model(groups, { showLegend: true, legendPos: 'b' })).texts
      .filter(({ text }) => /^S\d$/.test(text)).sort((a, b) => a.x - b.x).map(({ text }) => text);

  it('lists the families in paint order only when all three meet a secondary axis', () => {
    expect(legendOrder([bar(), area(), line('secondary')])).toEqual(['S2', 'S1', 'S3']);
    expect(legendOrder([line(), bar(), area()])).toEqual(['S1', 'S2', 'S3']);
    expect(legendOrder([line(), area()])).toEqual(['S1', 'S2']);
    expect(legendOrder([bar(), line(), line('secondary')])).toEqual(['S1', 'S2', 'S3']);
  });

  it('gives a series without a color the palette color of its legend key', () => {
    const plain = (group: Group): Group => ({
      ...group, series: group.series.map(member => ({ ...member, color: undefined })),
    });
    const { marks } = render(model(
      [plain(line()), plain(bar()), plain(area())], { showLegend: true, legendPos: 'b' },
    ));
    // Three series, each color painted in the plot and again as a key.
    const painted = marks.filter(mark => mark.points.length > 0 && !/^(000000|FFFFFF|E0E0E0)$/.test(mark.color));
    const keys = painted.slice(-3).map(mark => mark.color);
    expect(new Set(keys).size).toBe(3);
    for (const key of keys) expect(painted.slice(0, -3).some(mark => mark.color === key), key).toBe(true);
  });
});
