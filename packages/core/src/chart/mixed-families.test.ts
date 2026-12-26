// Area, column and line groups in one plot area. The order, the stacking and
// the legend order are those of PowerPoint control exports.
import { describe, expect, it } from 'vitest';
import type { ChartModel, ChartSeries } from '../types/chart';
import { renderChartExChart } from './chart-ex-renderer.js';
import { renderChart } from './renderer.js';
import { renderSimpleThreeDChart } from './three-d-renderer.js';

type Point = [number, number];
interface Mark { op: 'fill' | 'stroke'; color: string; points: Point[] }

type Painter = (
  ctx: CanvasRenderingContext2D, chart: ChartModel, rect: { x: number; y: number; w: number; h: number }, ptToPx: number,
) => unknown;

function render(chart: ChartModel, painter: Painter = renderChart): {
  marks: Mark[]; texts: { text: string; x: number; y: number; after: number }[]; clips: number;
} {
  let clips = 0;
  const marks: Mark[] = [];
  const texts: { text: string; x: number; y: number; after: number }[] = [];
  let points: Point[] = [];
  const state: Record<string, unknown> = {
    font: '10px sans-serif', fillStyle: '#000', strokeStyle: '#000', lineWidth: 1, globalAlpha: 1,
  };
  const paint = (op: Mark['op'], style: string) => () =>
    marks.push({ op, color: String(state[style]).toUpperCase().replace('#', ''), points: [...points] });
  const calls: Record<string, (...args: never[]) => unknown> = {
    measureText: (text: string) => ({ width: text.length * 6 }),
    beginPath: () => { points = []; },
    arc: (x: number, y: number) => { points.push([x, y]); },
    moveTo: (x: number, y: number) => { points.push([x, y]); },
    lineTo: (x: number, y: number) => { points.push([x, y]); },
    rect: (x: number, y: number, w: number, h: number) => { points.push([x, y], [x + w, y + h]); },
    fillRect: (x: number, y: number, w: number, h: number) => {
      points = [[x, y], [x + w, y + h]];
      paint('fill', 'fillStyle')();
    },
    fill: paint('fill', 'fillStyle'),
    stroke: paint('stroke', 'strokeStyle'),
    fillText: (text: string, x: number, y: number) => { texts.push({ text, x, y, after: marks.length }); },
    clip: () => { clips++; },
    getLineDash: () => [],
  };
  const ctx = new Proxy(state, {
    get: (target, key: string) => key in target ? target[key] : calls[key] ?? (() => undefined),
    set: (target, key: string, value) => { target[key] = value; return true; },
  });
  painter(ctx as unknown as CanvasRenderingContext2D, chart, { x: 0, y: 0, w: 400, h: 300 }, 1);
  return { marks, texts, clips };
}

type Kind = 'area' | 'bar' | 'line';
interface Group {
  kind: Kind;
  axis?: 'secondary';
  grouping?: string;
  series: (Partial<ChartSeries> & { values: (number | null)[] })[];
}
const STACK = [60.5, 70.7, 17.2, 45.1];
const COLORS = ['AA0001', 'AA0002', 'AA0003', 'AA0004', 'AA0005', 'AA0006'];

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

  it('paints the groups of a family in file order on both axes', () => {
    expect(paintOrder(render(model([
      bar(), bar('secondary'), line(), line('secondary'),
    ])).marks)).toEqual([1, 2, 3, 4]);
    expect(paintOrder(render(model([
      line('secondary'), line(), bar(),
    ])).marks)).toEqual([3, 1, 2]);
    expect(paintOrder(render(model([
      bar('secondary'), bar(), area(),
    ])).marks)).toEqual([3, 1, 2]);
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

  const legendOrder = (groups: Group[], edit = (chart: ChartModel) => chart): string[] =>
    render(edit(model(groups, { showLegend: true, legendPos: 'b' }))).texts
      .filter(({ text }) => /^S\d$/.test(text)).sort((a, b) => a.x - b.x).map(({ text }) => text);

  it('lists area, column, line as soon as one group is on a secondary axis', () => {
    expect(legendOrder([bar(), area(), line('secondary')])).toEqual(['S2', 'S1', 'S3']);
    expect(legendOrder([line(), bar(), area()])).toEqual(['S1', 'S2', 'S3']);
    expect(legendOrder([line(), area()])).toEqual(['S1', 'S2']);
    expect(legendOrder([line('secondary'), line(), bar()])).toEqual(['S3', 'S1', 'S2']);
    expect(legendOrder([bar('secondary'), bar(), area()])).toEqual(['S3', 'S1', 'S2']);
    // The two-family routes that drew before follow the same rule.
    expect(legendOrder([bar(), area('secondary')])).toEqual(['S2', 'S1']);
    expect(legendOrder([line(), bar('secondary')])).toEqual(['S2', 'S1']);
    expect(legendOrder([line(), area('secondary')])).toEqual(['S2', 'S1']);
    expect(legendOrder([bar(), area()])).toEqual(['S1', 'S2']);
  });

  /** Every group on the first category axis, with or without the ids of the file. */
  const oneCategoryAxis = (withIds: boolean) => (chart: ChartModel): ChartModel => ({
    ...chart, secondaryCatAxis: null,
    plotGroups: chart.plotGroups!.map(group => ({
      ...group, categoryAxis: 'primary',
      axisIds: withIds ? ['10', group.valueAxis === 'primary' ? '20' : '21'] : null,
    })),
  });

  it('keeps the file order for a second value axis on the first category axis', () => {
    // Word, PowerPoint and Excel control exports.
    const columns: Group = { ...bar(), series: [...bar().series, ...bar().series] };
    expect(legendOrder([line(), bar('secondary')], oneCategoryAxis(true))).toEqual(['S1', 'S2']);
    expect(legendOrder([bar(), line(), area('secondary')], oneCategoryAxis(true))).toEqual(['S1', 'S2', 'S3']);
    expect(legendOrder([line('secondary'), bar(), area()], oneCategoryAxis(true))).toEqual(['S1', 'S2', 'S3']);
    expect(legendOrder([columns, area('secondary')], oneCategoryAxis(true))).toEqual(['S1', 'S2', 'S3']);
    // The area is still painted behind the columns.
    expect(paintOrder(render(oneCategoryAxis(true)(model([columns, area('secondary')]))).marks)).toEqual([3, 1, 2]);
    // LibreOffice export of an OpenDocument chart, which has no axis ids.
    expect(legendOrder([columns, area('secondary')], oneCategoryAxis(false))).toEqual(['S3', 'S1', 'S2']);
  });

  it.each([
    ['palette', {}],
    ['chart style', {
      classicChartStyleRoles: {
        dataPoint: { fillColors: ['CC0001', 'CC0002', 'CC0003'] },
        dataPointLine: { lineColors: ['CC0001', 'CC0002', 'CC0003'] },
      },
    }],
  ])('gives a series without a color the %s color of its legend key', (_, style) => {
    const plain = (group: Group): Group => ({
      ...group, series: group.series.map(member => ({ ...member, color: undefined })),
    });
    const { marks } = render(model(
      [plain(line()), plain(bar()), plain(area())],
      { showLegend: true, legendPos: 'b', ...style } as unknown as Partial<ChartModel>,
    ));
    // The plot paints area, column, line; the legend lists the file order.
    const painted = marks.filter(mark => mark.points.length > 0 && !/^(000000|FFFFFF|E0E0E0|AAA)$/.test(mark.color));
    const keys = painted.slice(-3).map(mark => mark.color);
    expect(new Set(keys).size).toBe(3);
    const plot = [...new Set(painted.slice(0, -3).map(mark => mark.color))];
    expect(plot.filter(color => keys.includes(color))).toEqual(keys.reverse());
  });

  it('draws the error bars of a column without a color in its series color', () => {
    const { marks } = render(model([
      { kind: 'line', series: [{ values: [50, 50, 50] }] }, area(),
      { kind: 'bar', series: [{ values: [40, 40, 40], ...errors(10), color: undefined }] },
    ].map(group => ({
      ...group,
      series: group.series.map(member => ({
        ...member,
        errBars: (member as Partial<ChartSeries>).errBars?.map(bar => ({ ...bar, color: undefined })),
      })),
    })) as Group[]));
    const column = marks.find(mark => mark.op === 'fill' && !COLORS.includes(mark.color)
      && mark.points.length === 2 && ys(mark)[0] !== ys(mark)[1] && !/^(000000|FFFFFF)$/.test(mark.color))!;
    expect(strokes(marks, column.color)).toHaveLength(3);
  });

  // [name, column groups]: the area painter and the column painter.
  const painters: [string, Group[]][] = [
    ['area painter', []],
    ['column painter', [{ kind: 'bar', series: [{ values: [1, 1, 1], color: 'CC0000' }] }]],
  ];
  const showVal = { seriesDataLabels: { showVal: true } } as unknown as Partial<ChartSeries>;
  const errors = (amount: number, color = 'BB0001'): Partial<ChartSeries> => ({
    errBars: [{
      dir: 'y', barType: 'plus', plus: [amount, amount, amount], minus: [], color, noEndCap: true,
    }],
  } as unknown as Partial<ChartSeries>);
  const auto = { valMin: null, valMax: null } as Partial<ChartModel>;
  const strokes = (marks: Mark[], color: string): Mark[] =>
    marks.filter(mark => mark.op === 'stroke' && mark.color === color);
  const length = (mark: Mark): number => Math.max(...ys(mark)) - Math.min(...ys(mark));
  const lineOf = (marks: Mark[], index: number): Mark => strokes(marks, COLORS[index])[0];
  const inPlot = (marks: Mark[]): void => {
    for (const mark of marks) {
      expect(Math.min(...ys(mark))).toBeGreaterThanOrEqual(0);
      expect(Math.max(...ys(mark))).toBeLessThanOrEqual(300);
    }
  };

  describe.each(painters)('%s', (_, columns) => {
    it('keeps the file order within areas and within lines', () => {
      const { marks } = render(model([
        line('secondary'), area('secondary'), line(), area(), ...columns,
      ]));
      expect(paintOrder(marks)).toEqual([2, 4, 1, 3]);
    });

    it('labels percent groups whose raw values exceed the axis', () => {
      const values = [[250, 50, 250], [150, 50, 150]];
      for (const kind of ['area', 'line'] as const) {
        const { texts } = render(model([
          { kind, axis: 'secondary', grouping: 'percentStacked', series: values.map(v => ({ values: v, ...showVal })) },
          { kind: kind === 'area' ? 'line' : 'area', series: [{ values: [1, 2, 3] }] }, ...columns,
        ], { secondaryValAxis: { hidden: true, crosses: 'max' } } as unknown as Partial<ChartModel>));
        expect(texts.filter(({ text }) => text === '250' || text === '150'), kind).toHaveLength(4);
      }
    });

    it('writes the share of a percent line as its percentage', () => {
      const showPercent = { seriesDataLabels: { showPercent: true } } as unknown as Partial<ChartSeries>;
      const { texts } = render(model([
        { kind: 'line', grouping: 'percentStacked', series: [
          { values: [1, 1, 1], ...showPercent }, { values: [3, 3, 3], ...showPercent },
        ] },
        { kind: 'area', axis: 'secondary', series: [{ values: [1, 2, 3] }] },
      ].concat(columns as never) as Group[], auto));
      expect(texts.filter(({ text }) => text === '25%')).toHaveLength(3);
      expect(texts.filter(({ text }) => text === '75%')).toHaveLength(3);
    });

    it.each([undefined, 'secondary'] as const)('draws error amounts as shares on a percent axis (%s)', axis => {
      const other = axis ? undefined : 'secondary' as const;
      const { marks } = render(model([
        { kind: 'line', axis, grouping: 'percentStacked', series: [
          { values: [1, 1, 1], ...errors(1) }, { values: [3, 3, 3], ...errors(1, 'BB0002') },
        ] },
        { kind: 'area', axis: other, series: [{ values: [1, 2, 3] }] },
        ...columns.map(group => ({ ...group, axis: other })),
      ], { ...auto, secondaryValAxis: { hidden: false, crosses: 'max' } } as unknown as Partial<ChartModel>));
      // The lines are 75 points apart, an amount of 1 in a total of 4 is 25 points; the
      // endpoint at 125 stays in the plot.
      const gap = ys(lineOf(marks, 0))[0] - ys(lineOf(marks, 1))[0];
      expect(gap).toBeGreaterThan(50);
      const bars = strokes(marks, 'BB0001');
      expect(length(bars[0])).toBeCloseTo(gap / 3, 6);
      inPlot(strokes(marks, 'BB0002'));
    });

    it.each(['area', 'line'] as const)('draws the minus amounts of a percent %s as shares', kind => {
      const minus = {
        errBars: [{
          dir: 'y', barType: 'minus', plus: [], minus: [1, 1, 1], color: 'BB0001', noEndCap: true,
        }],
      } as unknown as Partial<ChartSeries>;
      const { marks } = render(model([
        { kind: kind === 'area' ? 'line' : 'area', axis: 'secondary', series: [{ values: [0, 0, 0] }] },
        { kind, grouping: 'percentStacked', series: [{ values: [2, 2, 2], ...minus }, { values: [2, 2, 2] }] },
        ...columns.map(group => ({ ...group, axis: 'secondary' as const })),
      ], auto));
      // From 50 % down to 25 %: half of the way to the axis.
      const bars = strokes(marks, 'BB0001');
      expect(bars).toHaveLength(3);
      const zero = Math.max(...ys(marksOf(marks, kind === 'line' ? 0 : 1)[0]));
      expect(length(bars[0])).toBeCloseTo((zero - Math.min(...ys(bars[0]))) / 2, 6);
    });

    it('scales the axis to the error bars of a stacked line', () => {
      const { marks } = render(model([
        { kind: 'line', grouping: 'stacked', series: [{ values: [50, 50, 50] }, { values: [50, 50, 50], ...errors(90) }] },
        { kind: 'area', series: [{ values: [9, 9, 9] }] }, ...columns,
      ], auto));
      const bars = strokes(marks, 'BB0001');
      expect(bars).toHaveLength(3);
      inPlot(bars);
    });

    it('counts a blank cell of a stacked line as 0', () => {
      const { marks } = render(model([
        { kind: 'line', grouping: 'stacked', series: [{ values: [20, 20, 20] }, { values: [30, null, 30] }] },
        area(), ...columns,
      ], { dispBlanksAs: 'gap' }));
      const [first, second] = [0, 1].map(index => ys(lineOf(marks, index)));
      expect(second).toHaveLength(3);
      expect(second[1]).toBeCloseTo(first[1], 6);
    });

    it('puts markers of a stacked line on the line', () => {
      const { marks } = render(model([
        { kind: 'line', grouping: 'stacked', series: [
          { values: [20, 20, 20] }, { values: [30, 30, 30], showMarker: true, markerSymbol: 'circle' },
        ] },
        area(), ...columns,
      ]));
      const own = marksOf(marks, 1);
      const markers = own.filter(mark => mark.op === 'fill');
      expect(markers).toHaveLength(3);
      expect(markers[0].points[0][1]).toBeCloseTo(ys(lineOf(marks, 1))[0], 6);
    });

    it('ends secondary drop lines at the secondary axis crossing', () => {
      // The primary axis crosses at the middle, the secondary at the bottom.
      const { marks } = render(model([
        area('secondary'), line('secondary'), { kind: 'line', series: [{ values: [0, 0, 0] }] }, ...columns,
      ], {
        valMin: -100,
        areaGroupDecorations: [{ groupIndex: 0, dropLines: { color: 'BB0002' } }],
        lineGroupDecorations: [{ groupIndex: 0, dropLines: { color: 'BB0003' } }],
      } as unknown as Partial<ChartModel>));
      const middle = ys(lineOf(marks, 2))[0];
      for (const color of ['BB0002', 'BB0003']) {
        const drops = strokes(marks, color);
        expect(drops, color).toHaveLength(3);
        for (const drop of drops) expect(Math.max(...ys(drop))).toBeGreaterThan(middle + 50);
      }
    });

    it('draws up/down bars and the trendline of an area', () => {
      const { marks } = render(model([
        { kind: 'line', series: [{ values: [10, 20, 30] }, { values: [40, 50, 60] }] },
        { kind: 'area', series: [{ values: [70, 60, 80], trendLines: [{ trendlineType: 'linear', lineColor: 'BB0004' }] }] },
        ...columns,
      ] as unknown as Group[], {
        lineGroupDecorations: [{ groupIndex: 0, upDownBars: { gapWidthPercent: 100, up: { fillColor: 'BB0005' }, down: {} } }],
      } as unknown as Partial<ChartModel>));
      expect(strokes(marks, 'BB0004').length).toBeGreaterThan(0);
      expect(marks.filter(mark => mark.op === 'fill' && mark.color === 'BB0005')).toHaveLength(3);
    });
  });

  // Excel control export with hidden, visible and mixed lines in one group.
  it.each([
    ['alone', []],
    ['with columns', [{ kind: 'bar', series: [{ values: [5, 5, 5] }] }]],
    ['with an area', [{ kind: 'area', series: [{ values: [5, 5, 5] }] }]],
  ] as [string, Group[]][])('paints markers above up/down bars where the series has no line, %s', (_, others) => {
    const marker = { showMarker: true, markerSymbol: 'circle' };
    const { marks } = render(model([
      {
        kind: 'line',
        series: [
          { values: [10, 20, 30], ...marker, markerFill: 'BB0001', lineHidden: true },
          { values: [40, 50, 60], ...marker, markerFill: 'BB0002' },
        ],
      },
      ...others,
    ] as unknown as Group[], {
      ...(others.length === 0 ? { chartType: 'line' } : {}),
      lineGroupDecorations: [{ groupIndex: 0, upDownBars: { gapWidthPercent: 100, up: { fillColor: 'BB0005' }, down: {} } }],
    } as unknown as Partial<ChartModel>));
    const at = (color: string): number[] => marks
      .flatMap((mark, index) => mark.op === 'fill' && mark.color === color ? [index] : []);
    const [hidden, visible, bars] = ['BB0001', 'BB0002', 'BB0005'].map(at);
    expect([hidden.length, visible.length, bars.length]).toEqual([3, 3, 3]);
    expect(Math.min(...hidden)).toBeGreaterThan(Math.max(...bars));
    expect(Math.max(...visible)).toBeLessThan(Math.min(...bars));
  });

  it('keeps centred labels readable on markers above up/down bars', () => {
    const marker = { showMarker: true, markerSymbol: 'circle' };
    const { marks, texts } = render(model([
      { kind: 'area', series: [{ values: [5, 5, 5] }] },
      {
        kind: 'line',
        series: [
          {
            values: [11, 13, 16], ...marker, markerFill: 'BB0001', lineHidden: true,
            seriesDataLabels: { showVal: true, showCatName: false, showSerName: false, showPercent: false, position: 'ctr' },
          },
          { values: [40, 50, 60] },
        ],
      },
    ] as unknown as Group[], {
      lineGroupDecorations: [{ groupIndex: 0, upDownBars: { gapWidthPercent: 100, up: { fillColor: 'BB0005' }, down: {} } }],
    } as unknown as Partial<ChartModel>));
    const last = Math.max(...marks.flatMap((mark, index) => mark.color === 'BB0001' || mark.color === 'BB0005' ? [index] : []));
    const labels = texts.filter(({ text }) => ['11', '13', '16'].includes(text));
    expect(labels.map(({ text }) => text)).toEqual(['11', '13', '16']);
    for (const { after } of labels) expect(after).toBeGreaterThan(last);
  });

  it.each([
    ['over horizontal bars', 0, [{ kind: 'bar', series: [{ values: [5, 5, 5] }] }]],
    ['for a group of one series', 1, [{ kind: 'area', series: [{ values: [5, 5, 5] }] }]],
  ] as [string, number, Group[]][])('keeps markers in their series where no up/down bars are painted, %s', (_, second, others) => {
    const horizontal = others[0].kind === 'bar';
    const chart = model([
      ...others,
      {
        kind: 'line',
        series: [
          { values: [10, 20, 30], showMarker: true, markerSymbol: 'circle', markerFill: 'BB0001', lineHidden: true },
          { values: [40, 50, 60], lineColor: 'BB0002', lineGroupIndex: second },
        ],
      },
    ] as unknown as Group[], {
      ...(horizontal ? { chartType: 'clusteredBarH' } : {}),
      lineGroupDecorations: [{ groupIndex: 0, upDownBars: { gapWidthPercent: 100, up: { fillColor: 'BB0005' }, down: { fillColor: 'BB0005' } } }],
    } as unknown as Partial<ChartModel>);
    if (horizontal) chart.plotGroups![0].barDirection = 'bar';
    const { marks } = render(chart);
    const at = (color: string): number[] => marks.flatMap((mark, index) => mark.color === color ? [index] : []);
    expect(at('BB0005')).toEqual([]);
    expect(at('BB0001').length).toBeGreaterThan(0);
    expect(at('BB0002').length).toBeGreaterThan(0);
    expect(Math.max(...at('BB0001'))).toBeLessThan(Math.min(...at('BB0002')));
  });

  it('places a stacked secondary area by its own axis', () => {
    const lineGroup: Group = { kind: 'line', series: [{ values: [1000, 900, 1000] }] };
    const stack: Group = { kind: 'area', axis: 'secondary', grouping: 'stacked', series: [{ values: [10, 10, 10] }, { values: [10, 10, 10] }] };
    for (const groups of [[stack, lineGroup], [lineGroup, stack]]) {
      const { marks } = render(model(groups, {
        ...auto, secondaryValAxis: { hidden: false, min: 0, max: 20, crosses: 'max' },
      } as unknown as Partial<ChartModel>));
      const first = groups[0] === stack ? 0 : 1;
      const fills = [first, first + 1].map(index => marksOf(marks, index).find(mark => mark.op === 'fill')!);
      inPlot(fills);
      expect(length(fills[0])).toBeGreaterThan(80);
      expect(length(fills[1])).toBeCloseTo(length(fills[0]), 6);
    }
  });

  it('puts an area on the tick marks below a line on visible secondary axes', () => {
    const visible = { secondaryCatAxis: { hidden: false, crosses: 'max' } } as unknown as Partial<ChartModel>;
    const spread = (extra: Partial<ChartModel>): number => {
      const fill = marksOf(render(model([area(), line('secondary')], { ...visible, ...extra })).marks, 0)[0];
      return Math.max(...xs(fill)) - Math.min(...xs(fill));
    };
    expect(spread({ catAxisCrossBetween: 'midCat' })).toBeCloseTo(spread({}) * 3 / 2, 6);
  });

  it('keeps a trendline entry behind all series in the reordered legend', () => {
    const trend = { trendLines: [{ trendlineType: 'linear', name: 'S9' }] } as unknown as Partial<ChartSeries>;
    expect(legendOrder([
      bar(), { kind: 'area', series: [{ values: [70, 60, 80], ...trend }] }, line('secondary'),
    ])).toEqual(['S2', 'S1', 'S3', 'S9']);
  });

  it('filters hidden rows from the area but not from the line\'s own categories', () => {
    const own = line('secondary');
    own.series[0].categories = ['x', 'y', 'z'];
    const { texts } = render(model([area(), own], {
      plotVisibleOnly: true, categorySourceHidden: [false, true, false],
      secondaryCatAxis: { hidden: false, crosses: 'max' },
    } as unknown as Partial<ChartModel>));
    const names = texts.map(({ text }) => text).filter(text => /^[abcxyz]$/.test(text)).sort();
    expect(names).toEqual(['a', 'c', 'x', 'y', 'z']);
  });

  it('labels the top of a percent stack whose shares do not sum to exactly 100', () => {
    const groups: Group[] = [
      { kind: 'line', axis: 'secondary', grouping: 'percentStacked', series: STACK.map(value => ({ values: [value, value, value], ...showVal })) },
      bar(), area(),
    ];
    const total = STACK.reduce((sum, value) => sum + value, 0);
    expect(STACK.reduce((sum, value) => sum + value / total * 100, 0)).toBeGreaterThan(100);
    const { texts } = render(model(groups, {
      secondaryValAxis: { hidden: true, crosses: 'max' },
    } as unknown as Partial<ChartModel>));
    expect(texts.filter(({ text }) => text === String(STACK.at(-1)))).toHaveLength(3);
  });

  it('draws no area of a secondary axis over horizontal bars', () => {
    const chart = model([
      { kind: 'bar', series: [{ values: [40, 90, 30] }] },
      { kind: 'area', axis: 'secondary', grouping: 'percentStacked', series: [{ values: [1, 2, 3] }] },
    ], { ...auto, chartType: 'clusteredBarH' });
    chart.plotGroups![0].barDirection = 'bar';
    chart.plotGroups![1].categoryAxis = 'primary';
    expect(render(chart).texts.map(({ text }) => text)).toEqual(['Unsupported chart']);
  });

  it.each([
    ['area and line', [area(), bar(), line()]],
    ['area', [bar(), area()]],
    ['line', [bar(), line()]],
  ] as [string, Group[]][])('puts columns beside %s on the tick marks for midCat', (_, groups) => {
    const ticks = { catAxisCrossBetween: 'midCat', catAxisLabelAlignment: 'ctr', barGapWidth: 60 } as Partial<ChartModel>;
    const { marks, texts } = render(model(groups, ticks));
    const at = groups.findIndex(group => group.kind === 'bar');
    const columns = marksOf(marks, at).map(xs);
    const labels = ['a', 'b', 'c'].map(name => texts.find(({ text }) => text === name)!.x);
    const step = labels[1] - labels[0];
    columns.forEach((column, index) => {
      expect((column[0] + column[1]) / 2).toBeCloseTo(labels[index], 6);
      // A gap of 60 % leaves the column 1 / 1.6 of the step between points.
      expect(column[1] - column[0]).toBeCloseTo(step / 1.6, 6);
    });
    groups.forEach((group, index) => {
      if (group.kind !== 'bar') {
        expect(Math.max(...xs(marksOf(marks, index)[0]))).toBeCloseTo(labels[2], 6);
      }
    });
  });

  it('starts the extended trendline of a column on the tick marks for midCat', () => {
    const trend = { trendLines: [{ trendlineType: 'linear', forward: 0.5, lineColor: 'BB0001' }] };
    const { marks, texts } = render(model([
      area(), { kind: 'bar', series: [{ values: [10, 20, 30], ...trend }] },
    ] as unknown as Group[], { catAxisCrossBetween: 'midCat' }));
    const [a, , c] = ['a', 'b', 'c'].map(name => texts.find(({ text }) => text === name)!.x);
    const line = xs(strokes(marks, 'BB0001')[0]);
    expect(Math.min(...line)).toBeCloseTo(a, 6);
    expect(Math.max(...line)).toBeCloseTo(c + (c - a) / 4, 6);
  });

  it('cuts the outer columns at the plot edges for midCat', () => {
    const clips = (extra: Partial<ChartModel>): number =>
      render(model([area(), bar(), line()], extra)).clips;
    expect(clips({ catAxisCrossBetween: 'midCat' })).toBe(clips({}) + 3);
  });

  it.each([
    ['alone', [bar()], {}],
    ['on both axes', [bar(), bar('secondary')], {}],
    ['below a line with its own visible categories', [bar(), line('secondary')], { secondaryCatAxis: { hidden: false, crosses: 'max' } }],
  ] as [string, Group[], object][])('centers columns %s on the tick marks for midCat', (_, groups, extra) => {
    const { marks, texts, clips } = render(model(groups, { ...extra, catAxisCrossBetween: 'midCat' }));
    const labels = ['a', 'b', 'c'].map(name => texts.find(({ text }) => text === name)!.x);
    marksOf(marks, 0).forEach((column, index) =>
      expect((Math.min(...xs(column)) + Math.max(...xs(column))) / 2).toBeCloseTo(labels[index], 6));
    expect(clips).toBeGreaterThanOrEqual(3);
  });

  it('keeps the columns in their bands for midCat with a single category', () => {
    const groups: Group[] = [{ kind: 'bar', series: [{ values: [40] }] }, { kind: 'line', series: [{ values: [60] }] }];
    const columns = (crossing: string) => marksOf(render(model(groups, {
      categories: ['a'], catAxisCrossBetween: crossing,
    } as Partial<ChartModel>)).marks, 0);
    expect(columns('between').length).toBeGreaterThan(0);
    expect(columns('midCat')).toEqual(columns('between'));
  });

  it('cuts the outer columns on a date axis for midCat', () => {
    const clips = (crossing: string) => {
      const { marks, clips: count } = render(model([bar(), area()], {
        catAxisIsDate: true, categories: ['1', '2', '5'], catAxisCrossBetween: crossing,
      } as Partial<ChartModel>));
      expect(marksOf(marks, 0)).toHaveLength(3);
      return count;
    };
    expect(clips('midCat')).toBe(clips('between') + 3);
  });

  it('takes an area over horizontal bars to the edges of the plot for midCat, like a line', () => {
    const chart = model([bar(), area()], { chartType: 'clusteredBarH', catAxisCrossBetween: 'midCat' } as Partial<ChartModel>);
    chart.plotGroups![0].barDirection = 'bar';
    const { marks, texts } = render(chart);
    const fill = marksOf(marks, 1)[0];
    const [left, right] = ['0', '100'].map(value => texts.find(({ text }) => text === value)!.x);
    expect(Math.min(...xs(fill))).toBeCloseTo(left, 6);
    expect(Math.max(...xs(fill))).toBeCloseTo(right, 6);
  });

  it('fills an area from the visible secondary category axis at the top', () => {
    const { marks, texts } = render(model([bar(), area('secondary')], {
      secondaryCatAxis: { hidden: false, crosses: 'max' },
    } as unknown as Partial<ChartModel>));
    const fill = marksOf(marks, 1)[0];
    const top = Math.min(...ys(fill));
    // 70, 60, 80 hang from 100; the columns stand on the primary axis.
    const columnBase = Math.max(...ys(marksOf(marks, 0)[0]));
    const unit = (columnBase - top) / 100;
    expect(Math.max(...ys(fill))).toBeCloseTo(top + 40 * unit, 6);
    const rows = texts.filter(({ text }) => text === 'a').map(({ y }) => y);
    expect(rows).toHaveLength(2);
    expect(Math.min(...rows)).toBeLessThan(top);
  });

  it('counts a blank cell of a stacked area beside columns as 0', () => {
    const { marks } = render(model([
      { kind: 'area', grouping: 'stacked', series: [{ values: [40, null, 35] }, { values: [20, 20, 20] }] }, bar(),
    ], { dispBlanksAs: 'gap' }));
    const fills = marksOf(marks, 0).filter(mark => mark.op === 'fill');
    expect(fills).toHaveLength(1);
    expect(new Set(xs(fills[0])).size).toBe(3);
  });

  it('draws the error amounts of a percent line on visible secondary axes over columns as shares', () => {
    const { marks } = render(model([
      bar(),
      { kind: 'line', axis: 'secondary', grouping: 'percentStacked', series: [
        { values: [1, 1, 1], ...errors(1) }, { values: [3, 3, 3] },
      ] },
    ], {
      secondaryCatAxis: { hidden: false, crosses: 'max' },
      secondaryValAxis: { hidden: false, crosses: 'max' },
    } as unknown as Partial<ChartModel>));
    const gap = ys(lineOf(marks, 1))[0] - ys(lineOf(marks, 2))[0];
    expect(length(strokes(marks, 'BB0001')[0])).toBeCloseTo(gap / 3, 6);
  });

  it('gives each overlay the points of its own category axis when both are shown', () => {
    const two = { values: [60, 40], categories: ['x', 'y'] };
    const drops = {
      lineGroupDecorations: [
        { groupIndex: 0, dropLines: { color: 'BB0002' } }, { groupIndex: 1, dropLines: { color: 'BB0003' } },
      ],
      areaGroupDecorations: [{ groupIndex: 0, dropLines: { color: 'BB0004' } }],
    };
    const { marks, texts } = render(model([
      bar(), line(), { kind: 'line', axis: 'secondary', series: [two] },
      { kind: 'area', axis: 'secondary', series: [two] },
    ], { secondaryCatAxis: { hidden: false, crosses: 'max' }, ...drops } as unknown as Partial<ChartModel>));
    const at = (labels: string[]) => labels.map(label => texts.find(({ text }) => text === label)!.x);
    const close = (actual: number[], expected: number[]) => {
      expect(actual).toHaveLength(expected.length);
      actual.forEach((value, index) => expect(value).toBeCloseTo(expected[index], 6));
    };
    const dropX = (color: string) => strokes(marks, color).map(mark => mark.points[0][0]);
    close(xs(lineOf(marks, 1)), at(['a', 'b', 'c']));
    close(xs(lineOf(marks, 2)), at(['x', 'y']));
    close(dropX('BB0002'), at(['a', 'b', 'c']));
    close(dropX('BB0003'), at(['x', 'y']));
    close(dropX('BB0004'), at(['x', 'y']));
    const top = Math.min(...marks.filter(mark => mark.color === 'BB0003').flatMap(ys));
    for (const color of ['BB0003', 'BB0004']) {
      for (const mark of strokes(marks, color)) expect(Math.min(...ys(mark))).toBeCloseTo(top, 6);
    }
  });
});

describe('a line over columns', () => {
  const bar = (): Group => ({ kind: 'bar', series: [{ values: [40, 90, 30] }] });
  const labelled = (values: (number | null)[], labels: object = {}, more: object = {}) =>
    ({ values, seriesDataLabels: { showVal: true, ...labels }, ...more }) as unknown as Group['series'][number];

  it.each([undefined, 'secondary'] as const)('labels its points to the right of the marker (%s)', axis => {
    const { marks, texts } = render(model([
      { kind: 'bar', series: [{ values: [40, 90, 30] }] },
      { kind: 'line', axis, series: [labelled([61, 41, 62], {}, { showMarker: true, markerSymbol: 'circle' })] },
    ]));
    const markers = marksOf(marks, 1).filter(mark => mark.op === 'fill').map(mark => mark.points[0]);
    ['61', '41', '62'].forEach((value, index) => {
      const label = texts.find(({ text }) => text === value)!;
      expect(label.x).toBeGreaterThan(markers[index][0] + 3);
      expect(label.y).toBeCloseTo(markers[index][1], 0);
    });
  });

  it('labels the shares of a percent line and the values of a stacked line', () => {
    const lines = (grouping: string, labels: object) => render(model([
      bar(), { kind: 'line', grouping, series: [labelled([11, 11, 11], labels), labelled([33, 33, 33], labels)] },
    ])).texts.map(({ text }) => text);
    const percent = lines('percentStacked', { showVal: false, showPercent: true });
    expect(percent.filter(text => text === '25%')).toHaveLength(3);
    expect(percent.filter(text => text === '75%')).toHaveLength(3);
    expect(lines('stacked', {}).filter(text => text === '11' || text === '33')).toHaveLength(6);
  });

  it('leaves out hidden and blank points', () => {
    const { texts } = render(model([
      bar(), { kind: 'line', series: [labelled([61, 63, null], {}, { sourceHidden: [false, true, false] })] },
    ]));
    expect(texts.filter(({ text }) => /^6[13]$/.test(text)).map(({ text }) => text)).toEqual(['61']);
  });

  describe('of a deleted second date axis', () => {
    /** Centres of the columns and of the points of the line. */
    const centres = (extra: object = {}, own?: string[]) => {
      const { marks } = render(model([bar(), { kind: 'line', axis: 'secondary', series: [{ values: [60, 40, 50], categories: own }] }], {
        catAxisIsDate: true, categories: ['45292', '45293', '45298'],
        secondaryCatAxis: { hidden: true, dateAxis: true, crosses: 'autoZero' }, ...extra,
      } as unknown as Partial<ChartModel>));
      return {
        marks, columns: marksOf(marks, 0).filter(({ op }) => op === 'fill').map(mark => (xs(mark)[0] + xs(mark)[1]) / 2),
        points: marksOf(marks, 1).find(({ op }) => op === 'stroke')!.points.map(([x]) => x),
      };
    };

    it('stands on the dates of the columns', () => {
      const { columns, points } = centres();
      expect(points).toHaveLength(3);
      points.forEach((x, index) => expect(x).toBeCloseTo(columns[index], 6));
      expect((points[2] - points[1]) / (points[1] - points[0])).toBeCloseTo(5, 6);
      // Its own dates count for nothing (PowerPoint control export date-order-review-r1).
      expect(centres({}, ['45300', '45310', '45312']).points).toEqual(points);
    });

    it('joins its points in the order of those dates', () => {
      const { columns, points } = centres({ categories: ['45298', '45292', '45293'] });
      expect(points).toEqual([...points].sort((a, b) => a - b));
      [...columns].sort((a, b) => a - b).forEach((x, index) => expect(points[index]).toBeCloseTo(x, 6));
    });

    it('takes the base unit of the first axis', () => {
      // January, March and April: two slots, then one.
      const { points } = centres({ categories: ['45292', '45366', '45390'], catAxisBaseTimeUnit: 'months' });
      expect((points[1] - points[0]) / (points[2] - points[1])).toBeCloseTo(2, 6);
    });

    it('has its up/down bars there too', () => {
      const { marks } = render(model([bar(), { kind: 'line', axis: 'secondary', series: [{ values: [60, 40, 60] }, { values: [40, 60, 80] }] }], {
        catAxisIsDate: true, categories: ['45292', '45293', '45298'],
        secondaryCatAxis: { hidden: true, dateAxis: true, crosses: 'autoZero' },
        lineGroupDecorations: [{ groupIndex: 0, upDownBars: { gapWidthPercent: 100, up: { fillColor: 'BB0001' }, down: { fillColor: 'BB0001' } } }],
      } as unknown as Partial<ChartModel>));
      const bars = marks.filter(mark => mark.color === 'BB0001' && mark.op === 'fill').map(mark => (Math.min(...xs(mark)) + Math.max(...xs(mark))) / 2);
      expect(bars).toHaveLength(3);
      bars.forEach((x, index) => expect(x).toBeCloseTo(centres().points[index], 6));
    });
  });

  it('leaves out points before the minimum of a date axis', () => {
    const { texts } = render(model([
      bar(), { kind: 'line', series: [labelled([61, 62, 63])] },
    ], {
      categories: ['45000', '45005', '45010'], catAxisIsDate: true, catAxisMin: 45004,
    } as unknown as Partial<ChartModel>));
    expect(texts.filter(({ text }) => /^6[123]$/.test(text)).map(({ text }) => text)).toEqual(['62', '63']);
  });

  it('does not take the label position of the column group', () => {
    const at = (extra: Partial<ChartModel>) => render(model([
      bar(), { kind: 'line', series: [labelled([61, 41, 62])] },
    ], extra)).texts.find(({ text }) => text === '61');
    expect(at({ dataLabelPosition: 'ctr' } as Partial<ChartModel>)).toEqual(at({}));
  });

  it('leaves the cumulative line of a ChartEx Pareto chart unlabelled', () => {
    const { texts } = render(model([{ kind: 'bar', series: [{ values: [43, 87, 33] }] }], {
      chartType: 'pareto', plotGroups: undefined, showDataLabels: true, valMax: null,
    } as unknown as Partial<ChartModel>), renderChartExChart);
    expect(texts.filter(({ text }) => /^(43|87|33)$/.test(text))).toHaveLength(3);
    // The line runs over the cumulative shares 87/163, 130/163 and 1.
    expect(texts.filter(({ text }) => /^0?\.\d/.test(text) || text === '1')).toEqual([]);
  });

  it('keeps the column labels as they are when only the columns have labels', () => {
    const off = { showVal: false };
    const { texts } = render(model([
      { kind: 'bar', series: [labelled([43, 87, 33])] }, { kind: 'line', series: [labelled([61, 41, 62], off)] },
    ], { showDataLabels: true }));
    const alone = render(model([
      { kind: 'bar', series: [labelled([43, 87, 33])] }, { kind: 'line', series: [{ values: [61, 41, 62] }] },
    ])).texts;
    expect(texts).toEqual(alone);
  });
});

describe('a line over horizontal bars', () => {
  const scene = (extra: object = {}, axis?: 'secondary'): ChartModel => {
    const chart = model([
      { kind: 'bar', series: [{ values: [40, 90, 30] }] }, { kind: 'line', axis, series: [{ values: [60, 40, 60] }] },
    ], { chartType: 'clusteredBarH', ...extra });
    return {
      ...chart, plotGroups: chart.plotGroups!.map(group =>
        group.kind === 'bar' ? { ...group, barDirection: 'bar' as const } : group),
    };
  };
  const drawn = (chart: ChartModel): boolean => marksOf(render(chart).marks, 1).some(({ op }) => op === 'stroke');

  it('runs across the plot width at heights of the shared value scale', () => {
    const { marks, texts } = render(scene());
    const line = marksOf(marks, 1).find(({ op }) => op === 'stroke')!;
    const [left, right] = ['0', '100'].map(value => texts.find(({ text }) => text === value)!.x);
    // Three bands across the width of the bars' own axis from 0 to 100.
    [1 / 6, 1 / 2, 5 / 6].forEach((fraction, index) =>
      expect(xs(line)[index]).toBeCloseTo(left + (right - left) * fraction, 6));
    // Each bar band is a third of the plot height; 20 units are a fifth of it.
    const bars = marksOf(marks, 0).map(mark => (ys(mark)[0] + ys(mark)[1]) / 2);
    const height = Math.abs(bars[0] - bars[2]) * 3 / 2;
    expect(ys(line)[1] - ys(line)[0]).toBeCloseTo(height / 5, 6);
    // 50 is the middle of the plot, the center of the second band.
    expect((ys(line)[0] + ys(line)[1]) / 2).toBeCloseTo(bars[1], 6);
  });

  it('shares the automatic scale with the bars', () => {
    const { texts } = render(scene({
      valMin: null, valMax: null,
      series: scene().series.map((series, index) => index ? { ...series, values: [60, 180, 60] } : series),
    }));
    expect(texts.map(({ text }) => text)).toContain('200');
  });

  it('runs from right to left with reversed categories', () => {
    const line = (extra: object) => {
      const chart = scene(extra);
      chart.series[1] = { ...chart.series[1], values: [20, 40, 80] };
      return marksOf(render(chart).marks, 1).find(({ op }) => op === 'stroke')!;
    };
    const [forward, reversed] = [line({}), line({ catAxisOrientation: 'maxMin' })];
    // Its values keep growing upward.
    for (const mark of [forward, reversed]) {
      expect(ys(mark)).toEqual([...ys(mark)].sort((a, b) => b - a));
    }
    expect(xs(forward)).toEqual([...xs(forward)].sort((a, b) => a - b));
    expect(xs(reversed)).toEqual([...xs(reversed)].sort((a, b) => b - a));
  });

  it('on secondary axes follows a value axis at the right', () => {
    const { marks, texts } = render(scene({
      valMax: 100, secondaryValAxis: { hidden: false, min: 0, max: 600, crosses: 'max' },
    }, 'secondary'));
    const line = marksOf(marks, 1).find(({ op }) => op === 'stroke')!;
    const [low, high] = ['0', '600'].map(value => texts.filter(({ text }) => text === value).at(-1)!);
    const right = texts.find(({ text }) => text === '100')!.x;
    // The axis is upright, beside the end of the bars' own axis.
    expect(low.x).toBeCloseTo(high.x, 6);
    expect(high.x).toBeGreaterThan(right);
    expect(high.x).toBeLessThan(400);
    expect(ys(line)[0]).toBeCloseTo(low.y + (high.y - low.y) * 60 / 600, 0);
    expect(xs(line).at(-1)).toBeLessThan(right);
  });

  it('keeps its value axis inside an authored outer plot rectangle', () => {
    const { texts } = render(scene({
      valMax: 100, secondaryValAxis: { hidden: false, min: 0, max: 600, crosses: 'max' },
      plotAreaManualLayout: { layoutTarget: 'outer', xMode: 'edge', yMode: 'edge', x: 0, y: 0, w: 1, h: 0.9 },
    }, 'secondary'));
    // The label starts at x and is 18 px wide; the rectangle ends at 400.
    expect(texts.find(({ text }) => text === '600')!.x + 18).toBeLessThanOrEqual(400);
  });

  const line = (extra: object) => {
    const { marks } = render(scene(extra));
    const mark = marksOf(marks, 1).find(({ op }) => op === 'stroke')!;
    return { xs: xs(mark), ys: ys(mark) };
  };

  it('follows a reversed value axis downward', () => {
    const [up, down] = [line({}), line({ valAxisOrientation: 'maxMin' })];
    expect(up.ys[0]).toBeLessThan(up.ys[1]);
    up.ys.forEach((value, index) =>
      expect(down.ys[index] - down.ys[0]).toBeCloseTo(up.ys[0] - value, 6));
    expect(down.xs).toEqual([...down.xs].sort((a, b) => a - b));
  });

  it('starts and ends at the edges of the plot for midCat, with half of the outer bars', () => {
    const { marks, texts } = render(scene({ catAxisCrossBetween: 'midCat' }));
    const mark = marksOf(marks, 1).find(({ op }) => op === 'stroke')!;
    const [left, right] = ['0', '100'].map(value => texts.find(({ text }) => text === value)!.x);
    [left, (left + right) / 2, right].forEach((x, index) => expect(xs(mark)[index]).toBeCloseTo(x, 6));
    // The centers of the outer bars are the ends of the axis: 20 units are a fifth of it.
    const centers = marksOf(marks, 0).map(bar => (ys(bar)[0] + ys(bar)[1]) / 2);
    const height = (ys(mark)[1] - ys(mark)[0]) * 5;
    [0, 1 / 2, 1].forEach((share, index) => expect(centers[0] - centers[index]).toBeCloseTo(share * height, 6));
  });

  it('places its points by their dates', () => {
    const dates = (extra: object = {}) => line({
      categories: ['45000', '45001', '45004'], catAxisIsDate: true, ...extra,
    }).xs;
    const [first, second, last] = dates();
    expect((last - second) / (second - first)).toBeCloseTo(3, 6);
    const reversed = dates({ catAxisOrientation: 'maxMin' });
    expect(reversed[0]).toBeGreaterThan(reversed[2]);
  });

  it('is left out where no control shows it', () => {
    expect(drawn(scene())).toBe(true);
    // Columns over horizontal bars: two bar groups, the first one horizontal.
    const both = scene();
    both.series = [...both.series, { ...both.series[0], color: COLORS[2] }]
      .map((series, index) => ({ ...series, barGroupIndex: index, barGroupDirection: index === 2 ? 'col' : 'bar' }));
    expect(drawn({ ...both, plotGroups: [...both.plotGroups!, {
      ...both.plotGroups![0], seriesStart: 2, barDirection: 'col',
    }] })).toBe(false);
    // Charts without plot groups (OpenDocument), and a third family.
    expect(drawn({ ...scene(), plotGroups: undefined })).toBe(false);
    const three = model((['bar', 'line', 'area'] as Kind[]).map(kind =>
      ({ kind, series: [{ values: [40, 90, 30] }] })), { chartType: 'clusteredBarH' });
    three.plotGroups![0].barDirection = 'bar';
    expect(drawn(three)).toBe(false);
  });

  it('labels its points to the right, but paints no drop lines', () => {
    const chart = scene({ lineGroupDecorations: [{ groupIndex: 0, dropLines: { color: 'BB0002' } }] });
    chart.series[1] = {
      ...chart.series[1], values: [61, 41, 62], seriesDataLabels: { showVal: true },
    } as unknown as ChartSeries;
    const { marks, texts } = render(chart);
    const line = marksOf(marks, 1).find(({ op }) => op === 'stroke')!;
    ['61', '41', '62'].forEach((value, index) => {
      const label = texts.find(({ text }) => text === value)!;
      expect(label.x).toBeGreaterThan(xs(line)[index]);
      expect(label.y).toBeCloseTo(ys(line)[index], 6);
    });
    expect(marks.some(({ color }) => color === 'BB0002')).toBe(false);
  });
});

describe('percent stacks', () => {
  // As rounded shares, 1 + 1 + 9 of 11 and 1 + 4 + 25 of 30 add up to more than 100.
  const members = [[1, 1, 1], [1, 4, 1], [9, 25, 1]].map(values => ({ values }));
  const percent = (kind: Kind, axis?: 'secondary', sign = 1): Group => ({
    kind, axis, grouping: 'percentStacked',
    series: members.map(({ values }) => ({ values: values.map(value => value * sign) })),
  });
  const smooth = (group: Group): Group => ({
    ...group, series: group.series.map(member => ({ ...member, smooth: true })),
  });
  const ticks = (groups: Group[], extra: object = {}): string[] => render(model(groups, {
    valMin: null, valMax: null, secondaryValAxis: { hidden: false, crosses: 'max' }, ...extra,
  } as unknown as Partial<ChartModel>)).texts.map(({ text }) => text).filter(text => text.endsWith('%'));
  const TENS = Array.from({ length: 11 }, (_, index) => `${index * 10}%`);

  it.each([
    ['columns', [percent('bar')], { chartType: 'stackedBarPct' }],
    ['lines', [percent('line')], { chartType: 'stackedLinePct' }],
    ['areas', [percent('area')], { chartType: 'stackedAreaPct' }],
    ['columns and an area', [percent('area'), percent('bar')], { chartType: 'stackedBarPct' }],
    ['columns and a line', [percent('bar'), percent('line')], { chartType: 'stackedBarPct' }],
    ['a line and an area', [percent('line'), percent('area')], {}],
    ['smoothed lines', [smooth(percent('line'))], { chartType: 'stackedLinePct' }],
    ['columns and a smoothed line', [percent('bar'), smooth(percent('line'))], { chartType: 'stackedBarPct' }],
    ['an area and a smoothed line', [smooth(percent('line')), percent('area')], {}],
  ] as [string, Group[], object][])('of %s end the axis at 100 %% in steps of 10', (_, groups, extra) => {
    // The parser writes the grouping on the column series too.
    const grouped = groups.map(group => group.kind === 'bar' ? {
      ...group, series: group.series.map(member => ({ ...member, barGroupIndex: 0, barGroupGrouping: 'percentStacked' })),
    } : group) as Group[];
    expect(ticks(grouped, extra)).toEqual(TENS);
  });

  it('of columns keep the axis when a zero error bar ends at the top', () => {
    const errBars = [{ dir: 'y', barType: 'plus', plus: [0, 0, 0], minus: [] }];
    const group = percent('bar');
    group.series = group.series.map(member => ({ ...member, errBars, barGroupIndex: 0, barGroupGrouping: 'percentStacked' })) as unknown as Group['series'];
    expect(ticks([group], { chartType: 'stackedBarPct' })).toEqual(TENS);
  });

  it('of an area with error bars beside a line end the axis at 100 %', () => {
    // Zero-length bars reach the top of the stack, so they must not pass it.
    const areas = percent('area');
    Object.assign(areas.series[2], { errBars: [{ dir: 'y', barType: 'plus', plus: [0, 0, 0], minus: [] }] });
    expect(ticks([areas, percent('line')], { chartType: 'area' })).toEqual(TENS);
  });

  it('of negative columns end the axis at -100 %', () => {
    const chart = [percent('bar', undefined, -1)];
    chart[0].series = chart[0].series.map(member => ({ ...member, barGroupIndex: 0, barGroupGrouping: 'percentStacked' }));
    expect(ticks(chart, { chartType: 'stackedBarPct' })).toEqual(TENS.map(text => text === '0%' ? text : `-${text}`).reverse());
  });
});

// Excel control export of final-charts-r1: an area rests on the sum of all
// members before it, negative ones too, alone and beside other groups.
describe('stacked areas with negative values', () => {
  const categories = ['a', 'b', 'c', 'd', 'e'];
  const members = [[40, -20, 30, -10, 20], [20, 30, -20, -30, 20], [-10, 10, 20, 30, -50]];
  const flat = { values: [25, 25, 25, 25, 25] };
  const others: [string, Group[]][] = [
    ['alone', []], ['beside a line', [{ kind: 'line', series: [flat] }]], ['beside columns', [{ kind: 'bar', series: [flat] }]],
    ['beside a line and columns', [{ kind: 'line', series: [flat] }, { kind: 'bar', series: [flat] }]],
  ];
  const stack = (grouping: string, values = members): Group => ({ kind: 'area', grouping, series: values.map(list => ({ values: list })) });
  /** The heights at the upper edge of the band, then those back along the lower one. */
  const heights = (chart: ChartModel, index: number): number[] =>
    ys(marksOf(render(chart).marks, index).find(({ op }) => op === 'fill')!).slice(-10);
  const ends = (chart: ChartModel): number[] => {
    const numbers = render(chart).texts.map(({ text }) => parseFloat(text)).filter(Number.isFinite);
    return [Math.min(...numbers), Math.max(...numbers)];
  };

  it.each(others)('rest on one sum %s', (_, more) => {
    const chart = model([stack('stacked'), ...more], { categories, valMin: -60, valMax: 80 });
    const sums = [members[0], [60, 10, 10, -40, 40], [50, 20, 30, -10, -10]];
    for (const index of [1, 2]) {
      const drawn = heights(chart, index);
      const values = [...sums[index], ...[...sums[index - 1]].reverse()];
      const [first, fourth] = [drawn[0], drawn[3]];
      const pxPerUnit = (first - fourth) / (values[0] - values[3]);
      expect(pxPerUnit).toBeLessThan(0);
      values.forEach((value, at) => expect(drawn[at]).toBeCloseTo(first + (value - values[0]) * pxPerUnit, 6));
    }
  });

  it.each(others)('plan the automatic axis over that sum %s', (_, more) => {
    const automatic = { categories, valMin: null, valMax: null };
    expect(ends(model([stack('stacked', [[10, 10, 10, 10, 10], [-8, -8, -8, -8, -8]])], automatic))).toEqual([0, 12]);
    expect(ends(model([stack('stacked'), ...more], automatic))).toEqual([-60, 80]);
  });

  it('keep a percent axis from -100 % to 100 %', () => {
    const automatic = { categories, valMin: null, valMax: null, chartType: 'stackedAreaPct' };
    expect(ends(model([stack('percentStacked', members.slice(0, 2))], automatic))).toEqual([-100, 100]);
  });
});

describe('the number format of a percent axis', () => {
  const general = (sourceLinked?: boolean) => ({ authoredCode: 'General', sourceLinked });
  const ticks = (axis: 'primary' | 'secondary', format: object | undefined): string[] => {
    const stack: Group = {
      kind: 'line', grouping: 'percentStacked', axis: axis === 'secondary' ? axis : undefined,
      series: [{ values: [1, 1, 1] }, { values: [3, 3, 3] }],
    };
    return render(model(axis === 'secondary' ? [{ kind: 'bar', series: [{ values: [1, 1, 1] }] }, stack] : [stack], {
      ...(axis === 'primary' ? { chartType: 'stackedLinePct', valMax: null, valMin: null, valAxisNumberFormat: format } : {
        valAxisTickLabelPos: 'none', secondaryValAxis: { hidden: false, crosses: 'max', numberFormat: format },
      }),
      valAxisMajorUnit: 0.5,
    } as unknown as Partial<ChartModel>)).texts.map(({ text }) => text);
  };

  it.each(['primary', 'secondary'] as const)('shows ratios for an authored General on the %s axis', axis => {
    const shown = ticks(axis, general(false));
    expect(shown).toEqual(expect.arrayContaining(['0', '1']));
    expect(shown.some(text => text.endsWith('%'))).toBe(false);
  });

  it('shows ratios for an authored General in a 3-D chart', () => {
    const chart = model([{ kind: 'bar', grouping: 'percentStacked', series: [{ values: [1, 1, 1] }, { values: [3, 3, 3] }] }]);
    const texts = (format: object | undefined) => render({
      ...chart, chartType: 'stackedBarPct', valMin: null, valMax: null, valAxisNumberFormat: format,
      threeD: { rotationX: 15, rotationY: 20, perspective: 30 },
      plotGroups: chart.plotGroups!.map(group => ({ ...group, kind: 'bar3D' })),
    } as unknown as ChartModel, renderSimpleThreeDChart).texts.map(({ text }) => text);
    expect(texts(undefined)).toContain('100%');
    expect(texts(general(false))).toContain('1');
    expect(texts(general(false)).some(text => text.endsWith('%'))).toBe(false);
  });

  it.each(['primary', 'secondary'] as const)('stays 0%% on the %s axis when General is linked or absent', axis => {
    for (const format of [general(true), general(), undefined]) expect(ticks(axis, format)).toContain('100%');
  });
});

describe('an automatic logarithmic axis', () => {
  const KINDS: Kind[] = ['line', 'area', 'bar'];
  const chartTypes = { line: 'line', area: 'area', bar: 'clusteredBar' };
  const scene = (kind: Kind, values: (number | null)[], extra: object = {}, axis?: 'secondary') => {
    const log = { valMin: null, valMax: null, valAxisLogBase: 10, ...extra };
    const chart = model([
      ...(axis ? [{ kind: 'bar', series: [{ values: [1, 1, 1] }] } as Group] : []), { kind, axis, series: [{ values }] },
    ], (axis ? { secondaryValAxis: { hidden: false, crosses: 'max', logBase: 10 } } : {
      chartType: chartTypes[kind], ...log,
    }) as unknown as Partial<ChartModel>);
    const { marks, texts, clips } = render(chart);
    const label = (text: string) => texts.find(entry => entry.text === text);
    const decades = texts.map(({ text }) => text).filter(text => /^(0\.0*1|10*)$/.test(text));
    return { marks: marksOf(marks, axis ? 1 : 0), label, decades, clips };
  };

  it.each(KINDS)('of a %s chart starts at 1 below larger values', kind => {
    const { marks, decades, label } = scene(kind, [20, 300, 3000]);
    expect(new Set(decades)).toEqual(new Set(['1', '10', '100', '1000', '10000']));
    // The smallest value is drawn, within the axis.
    const step = label('1')!.y - label('10')!.y;
    const level = label('10000')!.y + step * Math.log10(10000 / 20);
    const drawn = marks.flatMap(ys);
    expect(drawn.some(y => Math.abs(y - level) < 5)).toBe(true);
    expect(Math.max(...drawn)).toBeLessThan(label('1')!.y + 5);
  });

  it.each(KINDS)('of a %s chart reaches down to the smallest positive value', kind => {
    // Zero and a blank have no place on the axis and do not hide small values.
    expect(scene(kind, [0, 0.002, 300]).decades).toEqual(expect.arrayContaining(['0.001', '1', '1000']));
    expect(scene(kind, [null, 0.002, 300]).decades).toContain('0.001');
    expect(scene(kind, [0, 0.002, 300], {}, 'secondary').decades).toContain('0.001');
  });

  it('cuts an area beyond an authored bound at the plot edge', () => {
    expect(scene('area', [5, 300, 3000], { valMin: 10 }).clips).toBe(1);
    expect(scene('area', [20, 300, 3000], { valMin: 10 }).clips).toBe(0);
    expect(scene('area', [20, 300, 3000], { valMax: 1000 }).clips).toBe(1);
    const behind = (valMax: number): number => render(model([
      { kind: 'bar', series: [{ values: [1, 1, 1] }] }, { kind: 'area', series: [{ values: [5, 30, 50] }] },
    ], { valMin: 0, valMax })).clips;
    expect([behind(50), behind(40)]).toEqual([0, 1]);
  });
});

describe('error bars of lone percent stacks', () => {
  // The first category adds up to 40, the second to 400: 40 is 100 % and 10 %.
  const chart = (kind: 'area' | 'line', amount: number, extra: object = {}): ChartModel => model([{
    kind, grouping: 'percentStacked', series: [
      { values: [30, 100], errBars: [{ dir: 'y', barType: 'both', plus: [amount, amount], minus: [amount, amount] }] },
      { values: [10, 300] },
    ] as unknown as Group['series'],
  }], {
    chartType: kind === 'line' ? 'stackedLinePct' : 'stackedAreaPct', categories: ['a', 'b'],
    valMin: null, valMax: null, ...extra,
  });
  const drawn = (scene: ChartModel, height = 300) => {
    const { marks, texts } = render(scene, (ctx, model, rect, pt) => renderChart(ctx, model, { ...rect, h: height }, pt));
    const ticks = texts.filter(({ text }) => text.endsWith('%'));
    const at = (text: string) => ticks.find(tick => tick.text === text)!.y;
    const unit = (at('0%') - at('100%')) / 100;
    const bars = marksOf(marks, 0).filter(mark => mark.op === 'stroke' && mark.points.length === 2
      && xs(mark)[0] === xs(mark)[1]).map(mark => Math.abs(ys(mark)[0] - ys(mark)[1]) / unit);
    return { ticks: ticks.map(({ text }) => text), bars };
  };

  it.each(['line', 'area'] as const)('are shares of the category total in a %s chart', kind => {
    for (const scene of [chart(kind, 4), { ...chart(kind, 4), plotGroups: undefined }]) {
      const { bars, ticks } = drawn(scene);
      expect(bars.map(length => Math.round(length))).toEqual([10, 10, 1, 1]);
      expect(ticks).toHaveLength(11);
    }
  });

  it.each(['line', 'area'] as const)('widen the axis of a %s chart by whole steps', kind => {
    // 75 % +- 100 % runs from -25 % to 175 %.
    expect(new Set(drawn(chart(kind, 40), 120).ticks))
      .toEqual(new Set(['-50%', '0%', '50%', '100%', '150%', '200%']));
    expect(drawn(chart(kind, 40, { valMin: 0 }), 120).ticks).not.toContain('-50%');
  });

  it.each(['line', 'area'] as const)('that end at the top keep the axis of a %s chart', kind => {
    // As rounded shares, 10 + 2 of 12 passes 100 %.
    const scene = chart(kind, 2);
    scene.series = [[10, 10], [2, 2]].map((values, index) => ({ ...scene.series[index], values }));
    expect(drawn(scene).ticks.at(-1)).toBe('100%');
    expect(drawn(scene).ticks).toHaveLength(11);
  });

  it('widen the axis of a column chart by whole steps', () => {
    const scene = chart('line', 40);
    const columns = {
      ...scene, chartType: 'stackedBarPct', plotGroups: scene.plotGroups!.map(group => ({ ...group, kind: 'bar', barDirection: 'col' })),
      series: scene.series.map(series => ({ ...series, seriesType: 'bar', barGroupIndex: 0, barGroupGrouping: 'percentStacked' })),
    } as unknown as ChartModel;
    expect(new Set(drawn(columns, 120).ticks)).toEqual(new Set(['-50%', '0%', '50%', '100%', '150%', '200%']));
  });
});

describe('labels at the edge of their shape', () => {
  const labelled = { seriesDataLabels: { showVal: true } } as unknown as Partial<ChartSeries>;
  const area = (grouping?: string): Group => ({ kind: 'area', grouping, series: [{ values: [71, 61, 83], ...labelled }] });
  const line: Group = { kind: 'line', series: [{ values: [60, 40, 60] }] };
  const bar: Group = { kind: 'bar', series: [{ values: [10, 20, 10] }] };
  const place = (groups: Group[], extra: object = {}) => {
    const { texts } = render(model(groups, extra));
    const at = (text: string) => texts.find(entry => entry.text === text)!.y;
    return { at, level: (value: number) => at('0') + (at('100') - at('0')) * value / 100 };
  };

  it.each([
    ['an area and a line', [area(), line]], ['a line and an area', [line, area()]],
    ['an area, columns and a line', [area(), bar, line]], ['a lone area', [area()]],
    ['an area and columns', [area(), bar]], ['a lone area group that stacks', [area('stacked')]],
  ] as [string, Group[]][])('put the value of an area at half its height in %s', (_, groups) => {
    const { at, level } = place(groups);
    for (const value of [71, 61, 83]) expect(at(String(value))).toBeCloseTo(level(value / 2), 0);
  });

  it.each([['alone', []], ['beside a line', [line]], ['beside columns and a line', [bar, line]]] as [string, Group[]][])('put the value of a stacked area in the middle of its band %s', (_, others) => {
    const stack: Group = { kind: 'area', grouping: 'stacked', series: [
      { values: [44, 33, 44], ...labelled }, { values: [31, 41, 21], ...labelled },
    ] };
    const { at, level } = place([stack, ...others]);
    expect(at('33')).toBeCloseTo(level(16.5), 0);
    for (const [text, middle] of [['31', 59.5], ['41', 53.5], ['21', 54.5]] as [string, number][]) {
      expect(at(text)).toBeCloseTo(level(middle), 0);
    }
  });

  /** The clip rectangle of the label `wanted`. */
  const clipOf = (chart: ChartModel, wanted: string): Point[][] => {
    const cuts: Point[][] = [];
    render(chart, (ctx, ...rest) => {
      let rect: Point[] = [];
      renderChart(new Proxy(ctx, {
        get: (target, key) => key === 'rect' ? (x: number, y: number, w: number, h: number) => { rect = [[x, y], [x + w, y + h]]; }
          : key === 'fillText' ? (text: string) => { if (text === wanted) cuts.push(rect); }
            : Reflect.get(target, key),
        set: (target, key, value) => Reflect.set(target, key, value),
      }), ...rest);
    });
    return cuts;
  };
  const whole: Point[][] = [[[0, 0], [400, 300]]];

  it('are not cut above the plot over a tall column', () => {
    expect(clipOf(model([{ kind: 'bar', series: [{ values: [40, 99, 30], ...labelled }] }]), '99')).toEqual(whole);
  });

  it.each(['col', 'bar'])('stand beyond the axis for a %s that ends below an authored minimum', barDirection => {
    const chart = (value: number) => {
      const made = model([{ kind: 'bar', series: [{ values: [40, value, 30], ...labelled }] }], { valMin: 0 });
      for (const group of made.plotGroups!) (group as { barDirection?: string }).barDirection = barDirection;
      return { ...made, chartType: barDirection === 'col' ? 'clusteredBar' : 'clusteredBarH' } as ChartModel;
    };
    const at = (value: number, text = String(value), scene = chart(value)) =>
      render(scene).texts.find(entry => entry.text === text)![barDirection === 'col' ? 'y' : 'x'];
    const outward = barDirection === 'col' ? 1 : -1;
    expect(clipOf(chart(-3), '-3')).toEqual(whole);
    expect(at(-3) * outward).toBeGreaterThan(at(-3, '0') * outward - 1);
    if (barDirection === 'col') expect(at(-3) - at(-1)).toBeCloseTo((at(-3, '0') - at(-3, '100')) * 2 / 100, 1);
    // The frame of the chart holds a value far below.
    expect(at(-90)).toBeGreaterThanOrEqual(0);
    expect(at(-90)).toBeLessThanOrEqual(300);
    expect(at(-90)).toBe(at(-95));
    // A manual layout moves it from there.
    const moved = chart(-90);
    moved.series[0].dataLabelOverrides = [{ idx: 1, text: '', showVal: true, manualLayout: { x: 0.2, y: -0.3 } }] as unknown as ChartSeries['dataLabelOverrides'];
    expect(render(moved).texts.some(({ text }) => text === '-90')).toBe(true);
  });
});
