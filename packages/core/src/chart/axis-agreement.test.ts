// What a chart draws stands where the ticks and categories of its axes say. The
// expected places are those of the PowerPoint control export chart-review.
import { describe, expect, it } from 'vitest';
import type { ChartModel, ChartSeries } from '../types/chart';
import { renderChart } from './renderer.js';

type Point = [number, number];
interface Mark { op: 'fill' | 'stroke'; color: string; points: Point[]; subpaths: number }
const COLORS = ['AA0001', 'AA0002', 'AA0003'], RED = 'CC0001';

function draw(chart: ChartModel) {
  const marks: Mark[] = [];
  const texts: { text: string; x: number; y: number }[] = [];
  let points: Point[] = [], subpaths = 0;
  const state: Record<string, unknown> = {
    font: '10px sans-serif', fillStyle: '#000', strokeStyle: '#000', lineWidth: 1, globalAlpha: 1,
  };
  const paint = (op: Mark['op'], style: string) => () =>
    marks.push({ op, color: String(state[style]).toUpperCase().replace('#', ''), points: [...points], subpaths });
  const calls: Record<string, (...args: never[]) => unknown> = {
    measureText: (text: string) => ({ width: text.length * 6 }),
    beginPath: () => { points = []; subpaths = 0; },
    arc: (x: number, y: number) => { points.push([x, y]); },
    moveTo: (x: number, y: number) => { points.push([x, y]); subpaths++; },
    lineTo: (x: number, y: number) => { points.push([x, y]); },
    bezierCurveTo: (a: number, b: number, c: number, d: number, x: number, y: number) => { points.push([a, b], [c, d], [x, y]); },
    fill: paint('fill', 'fillStyle'),
    stroke: paint('stroke', 'strokeStyle'),
    fillText: (text: string, x: number, y: number) => { texts.push({ text, x, y }); },
    getLineDash: () => [],
  };
  renderChart(new Proxy(state, {
    get: (target, key: string) => key in target ? target[key] : calls[key] ?? (() => undefined),
    set: (target, key: string, value) => { target[key] = value; return true; },
  }) as unknown as CanvasRenderingContext2D, chart, { x: 0, y: 0, w: 400, h: 300 }, 1);
  return {
    texts,
    at: (text: string) => texts.find(entry => entry.text === text)!,
    of: (op: Mark['op'], color: string) => marks.filter(mark => mark.op === op && mark.color === color),
  };
}

type Kind = 'area' | 'bar' | 'line' | 'scatter';
interface Group { kind: Kind; axis?: 'secondary'; grouping?: string; direction?: string; series: (Partial<ChartSeries> & { values: (number | null)[] })[] }

function model(groups: Group[], extra: object = {}): ChartModel {
  const series: object[] = [];
  const plotGroups = groups.map(({ kind, axis = 'primary', grouping, direction = 'col', series: members }, index) => {
    const seriesStart = series.length;
    for (const member of members) series.push({
      name: `S${series.length}`, seriesType: kind, color: COLORS[series.length], useSecondaryAxis: axis === 'secondary',
      showMarker: false, [`${kind}GroupIndex`]: index, ...member,
    });
    return {
      kind, seriesStart, seriesCount: members.length, categoryAxis: axis, valueAxis: axis, seriesAxis: 'none',
      grouping: grouping ?? (kind === 'bar' ? 'clustered' : 'standard'), ...(kind === 'bar' ? { barDirection: direction } : {}),
    };
  });
  const bars = groups.find(({ kind }) => kind === 'bar');
  return {
    chartType: bars ? bars.direction === 'bar' ? 'clusteredBarH' : 'clusteredBar' : groups[0].kind, title: null,
    categories: ['a', 'b', 'c'], series, plotGroups, showDataLabels: false, subtotalIndices: [], catAxisCrossBetween: 'between',
    ...(groups.some(({ axis }) => axis) ? {
      secondaryCatAxis: { hidden: true, crosses: 'autoZero' }, secondaryValAxis: { hidden: false, crosses: 'max' },
    } : {}),
    ...extra,
  } as unknown as ChartModel;
}
const ys = (mark: Mark): number[] => mark.points.map(([, y]) => y);

describe('the second category axis', () => {
  const beside: Group[] = [
    { kind: 'bar', series: [{ values: [1, 2, 3] }] }, { kind: 'line', series: [{ values: [1, 2, 3] }] },
  ];

  it.each(beside)('is where areas beside $kind start, on a percent and a logarithmic axis', first => {
    const percent = draw(model([first, {
      kind: 'area', axis: 'secondary', grouping: 'percentStacked', series: [{ values: [30, 60, 30] }, { values: [70, 40, 70] }],
    }], { secondaryCatAxis: { hidden: true, crossesAt: 0.5 } }));
    const half = (percent.at('40%').y + percent.at('60%').y) / 2;
    const [area] = percent.of('fill', COLORS[1]);
    expect(area.points.filter(([, y]) => Math.abs(y - half) < 0.1).length).toBeGreaterThanOrEqual(3);
    expect(Math.max(...ys(area))).toBeLessThan(percent.at('20%').y);

    const log = draw(model([first, { kind: 'area', axis: 'secondary', series: [{ values: [0.1, 100, 1] }] }], {
      secondaryValAxis: { hidden: false, crosses: 'max', logBase: 10 },
    }));
    const one = (log.at('0.1').y + log.at('10').y) / 2;
    // The left edge runs from 1 down to 0.1, the right one has no height.
    const edge = ys(log.of('fill', COLORS[1])[0]);
    expect(edge[0]).toBeCloseTo(one, 1);
    expect(edge.filter(y => Math.abs(y - one) < 0.1).length).toBeGreaterThanOrEqual(3);
  });
});

describe('category levels', () => {
  it.each([undefined, 2])('stand under their categories in both directions (trendline forward %s)', forward => {
    for (const catAxisOrientation of ['minMax', 'maxMin']) {
      const { at } = draw(model([{ kind: 'bar', series: [{
        values: [1, 2, 3, 4], trendLines: [{ trendlineType: 'linear', forward }],
      }] }], {
        categories: ['a', 'b', 'c', 'd'], categoryLevels: [['a', 'b', 'c', 'd'], ['East', '', '', 'West']], catAxisOrientation,
      }));
      expect(at('East').x).toBeCloseTo(at('b').x, 6);
      expect(at('West').x).toBeCloseTo(at('d').x, 6);
    }
  });
});

describe('the trendline of a line over horizontal bars', () => {
  it.each(['minMax', 'maxMin'])('covers a straight line, on dates too (%s)', catAxisOrientation => {
    for (const dates of [{}, { categories: ['45000', '45001', '45002'], catAxisIsDate: true }]) {
      const { of } = draw(model([
        { kind: 'bar', direction: 'bar', series: [{ values: [10, 20, 30] }] },
        { kind: 'line', series: [{ values: [20, 40, 60], trendLines: [{ trendlineType: 'linear', lineColor: RED }] }] },
      ], { ...dates, catAxisOrientation }));
      const line = of('stroke', COLORS[1])[0].points, [trend] = of('stroke', RED);
      [line[0], line[2]].forEach((point, end) => point.forEach((value, axis) =>
        expect(trend.points[end][axis]).toBeCloseTo(value, 6)));
    }
  });
});

describe('a scatter group on axes of its own beside columns', () => {
  const beside = (scatter: Group['series'][number], extra: object = {}) => draw(model([
    { kind: 'bar', series: [{ values: [10, 20, 30] }] },
    { kind: 'scatter', axis: 'secondary', series: [{ categories: ['1', '2', '3'], showMarker: true, ...scatter }] },
  ], extra));
  const dots = (chart: ReturnType<typeof draw>): number[] => chart.of('fill', COLORS[1]).map(mark => mark.points[0][1]);

  it('has its points at the ticks, from 98 to 112 as alone', () => {
    const chart = beside({ values: [100, 105, 110] });
    const [low, , high] = dots(chart);
    expect(low).toBeCloseTo(chart.at('100').y, 6);
    expect(high).toBeCloseTo(chart.at('110').y, 6);
    expect(chart.at('98')).toBeDefined();
    expect(chart.at('96')).toBeUndefined();
    const alone = draw(model([{ kind: 'scatter', series: [{ categories: ['1', '2', '3'], values: [100, 105, 110] }] }]));
    const ticks = ({ texts }: ReturnType<typeof draw>) => texts.map(({ text }) => text).filter(text => Number(text) > 90);
    expect(ticks(chart)).toEqual(ticks(alone));
    // Other categories beside it keep their lower start.
    expect(draw(model([
      { kind: 'bar', series: [{ values: [10, 20, 30] }] }, { kind: 'line', axis: 'secondary', series: [{ values: [100, 105, 110] }] },
    ])).at('94')).toBeDefined();
  });

  it('keeps error bars and smoothed curves within its axes', () => {
    const chart = beside({ values: [60, 80, 95], errBars: [
      { dir: 'y', barType: 'plus', plus: [10, 10, 10], minus: [], color: RED },
    ] as unknown as ChartSeries['errBars'] });
    expect(dots(chart)[1]).toBeCloseTo(chart.at('80').y, 6);
    const unit = (chart.at('80').y - chart.at('100').y) / 20;
    expect(Math.min(...chart.of('stroke', RED).flatMap(ys))).toBeCloseTo(chart.at('100').y - 5 * unit, 6);

    // The curve dips below its lowest points.
    const smooth = beside({ values: [100, 0, 0], smooth: true }, { scatterStyle: 'smooth' });
    const [, zero] = smooth.texts.filter(({ text }) => text === '0');
    expect(dots(smooth)[1]).toBeCloseTo(zero.y, 6);
    expect(smooth.at('-20')).toBeDefined();
  });

  it('spreads over horizontal bars', () => {
    const chart = draw(model([
      { kind: 'bar', direction: 'bar', series: [{ values: [10, 20, 30] }] },
      { kind: 'scatter', axis: 'secondary', series: [{ categories: ['1', '2', '3'], values: [100, 105, 110], showMarker: true }] },
    ]));
    const [low, middle, high] = dots(chart);
    expect(low - middle).toBeCloseTo(middle - high, 6);
    expect(low).toBeGreaterThan(middle);
  });
});

describe('a radar chart', () => {
  const radar = (values: number[], extra: object = {}) => draw({
    ...model([{ kind: 'line', series: [{ values, showMarker: true }] }], {
      chartType: 'radar', categories: ['N', 'E', 'S', 'W'], showDataLabels: true, valAxisHidden: true, ...extra,
    }), plotGroups: undefined,
  } as unknown as ChartModel);

  it('puts a value below the minimum, and its label, on the opposite spoke', () => {
    const { of, at } = radar([-6, 5, 4, 5], { valMin: 0, valMax: 10 });
    const [north, east, south, west] = of('fill', COLORS[0]).map(({ points }) => points[0]);
    const center = (east[0] + west[0]) / 2, unit = (east[0] - west[0]) / 10;
    expect(north[0]).toBeCloseTo(center, 6);
    expect(north[1] - east[1]).toBeCloseTo(6 * unit, 6);
    // Labels stand two units further out along the spoke of their own category.
    expect(at('-6').y - east[1]).toBeCloseTo(4 * unit, 6);
    expect(at('4').y - south[1]).toBeCloseTo(2 * unit, 6);
  });
});
