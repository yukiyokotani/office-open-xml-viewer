// Dates in no order, as in the Word, PowerPoint and Excel control exports of
// date-order-r1: lines, areas and moving averages join them from the first to
// the last.
import { describe, expect, it } from 'vitest';
import type { ChartModel, ChartSeries } from '../types/chart';
import { dateOrder } from './date-axis.js';
import { renderChart } from './renderer.js';

const DATES = ['45314', '45304', '45309', '45300', '45320'];
const VALUES = [5, 9, 2, 6, 8];
const IN_ORDER = [3, 1, 2, 0, 4];

const series = (values: (number | null)[], extra: object = {}): ChartSeries =>
  ({ name: 'S', values, color: '0000AA', showMarker: false, ...extra }) as unknown as ChartSeries;
const chart = (list: ChartSeries[], extra: object = {}): ChartModel => ({
  chartType: 'line', title: null, categories: DATES, showDataLabels: false, showLegend: false,
  subtotalIndices: [], series: list, catAxisIsDate: true, catAxisFormatCode: 'yyyy-mm-dd',
  valMin: 0, valMax: 20, ...extra,
} as unknown as ChartModel);

/** The paths stroked or filled in the colour, as lists of points. */
const paths = (model: ChartModel, color = '#0000AA', by: 'stroke' | 'fill' = 'stroke'): Array<[number, number][]> => {
  const found: Array<[number, number][]> = [];
  let path: Array<[number, number][]> = [];
  const state: Record<string, unknown> = { font: '10px sans-serif' };
  const paint = (style: string) => () => {
    if (String(state[style]).toUpperCase() === color) found.push(...path);
  };
  const calls: Record<string, unknown> = {
    measureText: (text: string) => ({ width: text.length * 5 }), getLineDash: () => [],
    beginPath: () => { path = []; },
    moveTo: (x: number, y: number) => { path.push([[x, y]]); },
    lineTo: (x: number, y: number) => { path[path.length - 1]?.push([x, y]); },
    stroke: paint('strokeStyle'), fill: paint('fillStyle'),
  };
  renderChart(new Proxy(state, {
    get: (target, key: string) => calls[key] ?? target[key] ?? (() => undefined),
    set: (target, key: string, value) => { target[key] = value; return true; },
  }) as unknown as CanvasRenderingContext2D, model, { x: 0, y: 0, w: 480, h: 320 }, 1);
  return found.filter(points => points.length > 1);
};
/** The same chart with its points sorted by date. */
const sorted = (values: (number | null)[], extra: object = {}, more: ChartSeries[] = []): ChartModel =>
  chart([series(IN_ORDER.map(at => values[at])), ...more], { categories: IN_ORDER.map(at => DATES[at]), ...extra });

describe('dates in no order', () => {
  it('sorts by serial and keeps the order of the file within one', () => {
    expect(dateOrder(DATES)).toEqual(IN_ORDER);
    expect(dateOrder(['14', '4', '14', '0', '4', '14'])).toEqual([3, 1, 4, 0, 2, 5]);
    expect(dateOrder(['1', '2', '2', '5'])).toBeUndefined();
    expect(dateOrder(['14', 'n/a', '4'])).toBeUndefined();
  });

  it('joins a line from the first date to the last', () => {
    const line = paths(chart([series(VALUES)]));
    expect(line).toHaveLength(1);
    expect(line).toEqual(paths(sorted(VALUES)));
  });

  it('keeps the order of the file on a category axis', () => {
    const [line] = paths(chart([series(VALUES)], { catAxisIsDate: false }));
    expect(line.map(([x]) => x)).toEqual(line.map(([x]) => x).sort((a, b) => a - b));
    expect(line[0][1]).toBeGreaterThan(line[1][1]);
  });

  it('keeps the order of the file with a text among the dates', () => {
    const [line] = paths(chart([series(VALUES)], { categories: ['45314', '45304', 'n/a', '45300', '45320'] }));
    expect(line).toHaveLength(5);
    expect(line.map(([x]) => x)).toEqual(line.map(([x]) => x).sort((a, b) => a - b));
  });

  it('breaks a line at the date of an empty cell', () => {
    const values = [5, 9, null, 6, 8];
    expect(paths(chart([series(values)], { dispBlanksAs: 'gap' })).map(run => run.length)).toEqual([2, 2]);
    expect(paths(chart([series(values)], { dispBlanksAs: 'span' }))).toEqual(
      paths(sorted(values, { dispBlanksAs: 'span' })),
    );
  });

  it.each(['area', 'stackedArea'])('outlines an area from the first date to the last: %s', chartType => {
    const area = paths(chart([series(VALUES)], { chartType }), '#0000AA', 'fill');
    expect(area.length).toBeGreaterThan(0);
    expect(area).toEqual(paths(sorted(VALUES, { chartType }), '#0000AA', 'fill'));
  });

  it('joins a line over columns from the first date to the last', () => {
    const bars = (values: number[]) => series(values, { seriesType: 'bar', color: '00AA00' });
    const line = { seriesType: 'line' };
    const combo = { chartType: 'clusteredBar' };
    const drawn = paths(chart([bars(VALUES), series(VALUES, line)], combo));
    expect(drawn).toHaveLength(1);
    expect(drawn).toEqual(paths(chart(
      [bars(IN_ORDER.map(at => VALUES[at])), series(IN_ORDER.map(at => VALUES[at]), line)],
      { ...combo, categories: IN_ORDER.map(at => DATES[at]) },
    )));
  });

  it('averages the values in the order of the dates', () => {
    const trendLines = [{ trendlineType: 'movingAvg', period: 2, lineColor: 'CC0000' }];
    const average = paths(chart([series(VALUES, { trendLines })]), '#CC0000');
    expect(average).toHaveLength(1);
    expect(average).toEqual(paths(chart(
      [series(IN_ORDER.map(at => VALUES[at]), { trendLines })],
      { categories: IN_ORDER.map(at => DATES[at]) },
    ), '#CC0000'));
  });

  // Excel control export of final-charts-r1: the average at the second day is
  // 20 with the times 18:00 and 06:00 in the file, 25 without times.
  it.each([
    [['45300.75', '45300.25', '45301', '45302'], [1, 0, 2, 3]],
    [['45300', '45300', '45301', '45302'], [0, 1, 2, 3]],
    [['45300.25', '45300.75', '45301', '45302'], [0, 1, 2, 3]],
  ])('takes the points of one day in the order of their times: %s', (categories, order) => {
    const trendLines = [{ trendlineType: 'movingAvg', period: 2, lineColor: 'CC0000' }];
    const values = [10, 20, 30, 10];
    const average = (list: string[], points: number[]) =>
      paths(chart([series(points, { trendLines })], { categories: list }), '#CC0000');
    const drawn = average(categories, values);
    expect(drawn).toHaveLength(1);
    expect(drawn).toEqual(average(['45300', '45300', '45301', '45302'], order.map(at => values[at])));
  });

  it.each(['linear', 'movingAvg'])('fits a series with fewer values than dates: %s', trendlineType => {
    const trendLines = [{ trendlineType, period: 2, lineColor: 'CC0000' }];
    const drawn = (categories: string[], values: (number | null)[]) =>
      paths(chart([series(values, { trendLines })], { categories }), '#CC0000');
    // The first date and one in the middle have no value.
    const trend = drawn(['45320', '45304', '45314', '45300', '45309'], [5, 9, 2]);
    expect(trend).toHaveLength(1);
    expect(trend).toEqual(drawn(['45300', '45304', '45309', '45314', '45320'], [null, 9, null, 2, 5]));
  });
});
