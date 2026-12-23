// Category labels with an authored angle, as in the PowerPoint control export
// chart-2332-turned.
import { describe, expect, it } from 'vitest';
import type { ChartModel, ChartSeries } from '../types/chart';
import { renderChart } from './renderer.js';
import { renderSimpleThreeDChart } from './three-d-renderer.js';

const W = 480, H = 320, FONT = 10;
type Point = [number, number];
interface Label { text: string; start: Point; end: Point }

/** Every text with its start and end on the canvas, and the plot area. */
function draw(over: Partial<ChartModel>): { labels: Label[]; plot: { left: number; right: number; top: number; bottom: number } } {
  const labels: Label[] = [];
  let plot = [0, 0, 0, 0], at = { x: 0, y: 0, turn: 0 };
  const saved: (typeof at)[] = [];
  const state: Record<string, unknown> = { font: `${FONT}px sans-serif`, textAlign: 'start' };
  const size = (): number => parseFloat(/([\d.]+)px/.exec(String(state.font))![1]);
  const width = (text: string): number => text.length * size() / 2;
  const place = (x: number, y: number): Point => [
    at.x + x * Math.cos(at.turn) - y * Math.sin(at.turn), at.y + x * Math.sin(at.turn) + y * Math.cos(at.turn),
  ];
  const calls: Record<string, unknown> = {
    measureText: (text: string) => ({ width: width(text), fontBoundingBoxAscent: size() * 0.9, fontBoundingBoxDescent: size() * 0.3 }),
    getLineDash: () => [], save: () => { saved.push(at); }, restore: () => { at = saved.pop()!; },
    translate: (x: number, y: number) => { const [px, py] = place(x, y); at = { ...at, x: px, y: py }; },
    rotate: (angle: number) => { at = { ...at, turn: at.turn + angle }; },
    fillRect: (...rect: number[]) => { if (state.fillStyle === '#ABCDEF') plot = rect; },
    fillText: (text: string, x: number, y: number) => {
      const left = x - width(text) * (state.textAlign === 'center' ? 0.5 : state.textAlign === 'right' ? 1 : 0);
      labels.push({ text, start: place(left, y), end: place(left + width(text), y) });
    },
  };
  renderChart(new Proxy(state, {
    get: (target, key: string) => target[key] ?? calls[key] ?? (() => undefined),
    set: (target, key: string, value) => { target[key] = value; return true; },
  }) as unknown as CanvasRenderingContext2D, {
    chartType: 'line', title: null, categories: ['Alpha', 'Bravo two', 'Charlie three', 'Delta', 'Echo five'],
    showDataLabels: false, showLegend: false, valMin: 0, valMax: 80, subtotalIndices: [], plotAreaBg: 'ABCDEF',
    catAxisFontSizeHpt: FONT * 100, valAxisFontSizeHpt: FONT * 100, catAxisCrossBetween: 'between',
    series: [30, 10, 20].map((value, index): ChartSeries => ({ name: `S${index}`, color: '0000AA', values: [value, 45, 60, 25, 70] })),
    ...over,
  } as unknown as ChartModel, { x: 0, y: 0, w: W, h: H }, 1, 0, { render: renderSimpleThreeDChart });
  const [left, top, w, h] = plot;
  return { labels, plot: { left, top, right: left + w, bottom: top + h } };
}
const angle = (degrees: number): Partial<ChartModel> => ({ catAxisLabelRotation: degrees * 60_000 });
const ABOVE: [string, Partial<ChartModel>][] = [
  ['an axis at the top', { catAxisCrosses: 'max' }], ['labels high', { catAxisTickLabelPos: 'high' }],
  ['a reversed value axis', { valAxisOrientation: 'maxMin' }],
];
const slot = ({ plot }: ReturnType<typeof draw>, index: number): number => plot.left + (plot.right - plot.left) * (index + 0.5) / 5;

describe('category labels with an angle', () => {
  describe.each(['line', 'area', 'clusteredBar', 'stock'])('%s', (chartType) => {
    it.each([20, 45, 70, 90, -20, -45, -90])('hang below the axis at %i degrees', (degrees) => {
      const drawn = draw({ chartType, ...angle(degrees) });
      ['Alpha', 'Delta', 'Echo five'].forEach((text, index) => {
        const { start, end } = drawn.labels.find(entry => entry.text === text)!;
        const [near, far] = degrees > 0 ? [start, end] : [end, start];
        expect(near[0]).toBeCloseTo(slot(drawn, [0, 3, 4][index]), 6);
        expect(near[1]).toBeGreaterThan(drawn.plot.bottom);
        expect(near[1]).toBeLessThan(drawn.plot.bottom + 1.3 * FONT);
        expect(far[1]).toBeGreaterThan(near[1]);
        expect(far[1]).toBeLessThan(H);
      });
    });
  });

  it.each(['line', 'area', 'clusteredBar'].flatMap(chartType => ABOVE.map(([name, over]) => [chartType, name, over] as const)))(
    '%s: stand above the plot with %s', (chartType, _name, over) => {
      for (const degrees of [45, 90, -45]) {
        const drawn = draw({ chartType, ...over, ...angle(degrees) });
        const { start, end } = drawn.labels.find(entry => entry.text === 'Delta')!;
        const [near, far] = degrees > 0 ? [end, start] : [start, end];
        expect(near[0]).toBeCloseTo(slot(drawn, 3), 6);
        expect(near[1]).toBeLessThan(drawn.plot.top);
        expect(near[1]).toBeGreaterThan(drawn.plot.top - 1.3 * FONT);
        expect(far[1]).toBeLessThan(near[1]);
        expect(far[1]).toBeGreaterThan(0);
      }
    });

  it.each(['line', 'area', 'clusteredBar', 'stock'])('%s: long names end inside the chart', (chartType) => {
    for (const degrees of [20, 45, 90, -45]) {
      for (const over of [{}, { catAxisCrossBetween: 'midCat' }]) {
        const { labels, plot } = draw({
          chartType, ...over, ...angle(degrees), categories: [1, 2, 3, 4, 5].map(n => `Category number ${n} with a very long name indeed`),
        });
        const names = labels.filter(entry => entry.text.startsWith('Cat'));
        expect(names).toHaveLength(5);
        for (const point of names.flatMap(entry => [entry.start, entry.end])) {
          expect(point[0]).toBeGreaterThan(0);
          expect(point[0]).toBeLessThan(W);
          expect(point[1]).toBeLessThan(H);
        }
        expect(plot.right - plot.left).toBeGreaterThan(W / 3);
      }
    }
  });

  it.each(['line', 'clusteredBar'])('%s: dates end inside the chart', (chartType) => {
    const { labels, plot } = draw({
      chartType, categories: Array.from({ length: 30 }, (_, day) => String(45_000 + day)), catAxisMajorUnit: 1, catAxisMajorTimeUnit: 'days',
      series: [{ name: 'S', color: '0000AA', values: Array(30).fill(40) }], catAxisIsDate: true, catAxisFormatCode: 'yyyy-mm-dd', ...angle(45),
    });
    const dates = labels.filter(entry => entry.text.startsWith('2023'));
    expect(dates.at(-1)!.end[0]).toBeLessThan(W);
    expect(dates.at(-1)!.end[0]).toBeGreaterThan(plot.right);
  });

  it('take room beside the plot on the side they hang to only', () => {
    const [flat, right, left] = [0, 20, -20].map(degrees => draw({ ...angle(degrees), categories: ['Echo five and six A', 'B', 'C', 'D', 'Echo five and six E'] }).plot);
    expect(right.left).toBeCloseTo(flat.left, 6);
    expect(right.right).toBeLessThan(flat.right - 10);
    expect(left.right).toBeCloseTo(flat.right, 6);
  });

  it('take no more room for a name than its shortened text', () => {
    const [long, longer] = [60, 120].map(length => draw({ ...angle(45), categories: Array(5).fill('n'.repeat(length)) }).plot);
    expect(longer.right).toBeCloseTo(long.right, 6);
    const end = draw({ ...angle(45), categories: Array(5).fill('n'.repeat(120)) }).labels.filter(entry => entry.text.startsWith('n')).at(-1)!.end[0];
    expect(end).toBeGreaterThan(W - 6.1 - 2 * FONT);
    expect(longer.bottom).toBeCloseTo(long.bottom, 6);
  });

  it.each(['line', 'clusteredBar', 'area'])('%s: take room beside the plot from the last date tick', (chartType) => {
    const dates = { chartType, categories: ['45000', '45001', '45030'], catAxisIsDate: true, categoriesNumeric: true,
      catAxisFormatCode: 'yyyy-mm-dd yyyy-mm-dd yyyy', catAxisMajorUnit: 16, catAxisMajorTimeUnit: 'days',
      series: [{ name: 'S', color: '0000AA', values: [1, 2, 3] }] as unknown as ChartSeries[] };
    const [flat, turned] = [0, 45].map(degrees => draw({ ...dates, ...angle(degrees) }).plot);
    expect(turned.right).toBeCloseTo(flat.right, 6);
  });

  it.each(['line', 'clusteredBar', 'area'])('%s: upright lines of a name need no height for its breaks', (chartType) => {
    const [one, two] = ['Delta', 'Del\nta'].map(name => draw({ chartType, ...angle(90), categories: ['A long name', 'B', 'C', name, 'E'] }).plot);
    expect(two.bottom).toBeCloseTo(one.bottom, 6);
  });

  it('use the margin beside the plot before the plot shrinks', () => {
    const [flat, turned] = [0, 45].map(degrees => draw({ ...angle(degrees), categories: ['A', 'B', 'C', 'D', 'Echo five'] }).plot);
    expect(turned.right).toBeCloseTo(flat.right, 6);
    // Then the label ends 6.1 pt before the edge, half a line across it included.
    const { labels } = draw({ ...angle(20), categories: ['A', 'B', 'C', 'D', 'Echo five and six and seven'] });
    const end = labels.find(entry => entry.text.startsWith('Echo'))!.end[0];
    expect(end + Math.sin(20 * Math.PI / 180) * FONT * 1.2 / 2).toBeCloseTo(W - 6.1, 6);
  });

  it('stand with their nearest corner as far from the axis as a flat label', () => {
    // The gap and the edge margin of a flat label hold here too.
    for (const chartType of ['line', 'clusteredBar', 'area', 'stock']) {
      const near = [20, 45, 90].map((degrees) => {
        const { labels, plot } = draw({ chartType, ...angle(degrees) });
        return labels.find(entry => entry.text === 'Charlie three')!.start[1] - Math.cos(degrees * Math.PI / 180) * FONT * 1.2 / 2 - plot.bottom;
      });
      expect(near[1]).toBeCloseTo(near[0], 6);
      expect(near[2]).toBeCloseTo(near[0], 6);
    }
  });

  it.each(['line', 'clusteredBar', 'area', 'stock'])('%s: keep the value steps of flat labels', (chartType) => {
    const steps = (degrees: number, over = {}): string[] => draw({
      ...over, chartType, ...angle(degrees), valMin: undefined, valMax: undefined, categories: Array(5).fill('n'.repeat(80)), valAxisFontSizeHpt: 1600,
    } as unknown as Partial<ChartModel>).labels.map(entry => entry.text).filter(text => /^\d+$/.test(text));
    expect(steps(90)).toEqual(steps(0));
    const secondary = { plotGroups: undefined, secondaryValAxis: { min: null, max: null, title: null, hidden: false, majorTickMark: 'out', fontSizeHpt: 1600 },
      series: [30, 10, 20].map((value, index) => ({ name: 'S', color: '0000AA', values: [value, 45, 60, 25, 70], useSecondaryAxis: index === 2 })) };
    expect(steps(90, secondary)).toEqual(steps(0, secondary));
    // An authored plot keeps its height.
    for (const h of [0.15, 0.2, 0.3, 0.4]) {
      const inner = { plotAreaManualLayout: { xMode: 'edge', yMode: 'edge', x: 0.1, y: 0.1, w: 0.8, h, layoutTarget: 'inner' } };
      expect(steps(90, inner)).toEqual(steps(0, inner));
    }
  });

  it('are shortened to the same depth at any angle', () => {
    for (const degrees of [45, 70, 90, -45]) {
      const names = draw({ ...angle(degrees), categories: Array(5).fill('n'.repeat(80)) }).labels.filter(entry => entry.text.startsWith('n'));
      const depth = Math.abs(names[0].end[1] - names[0].start[1]) + Math.cos(degrees * Math.PI / 180) * FONT * 1.2 / 2;
      expect(depth).toBeLessThanOrEqual(H * 0.4 + 1e-6);
      expect(depth).toBeGreaterThan(H * 0.4 - 2 * FONT);
    }
  });

  const inside = (over: Partial<ChartModel>): void => {
    const { labels } = draw(over);
    const turned = labels.filter(entry => Math.abs(entry.end[1] - entry.start[1]) > 1);
    expect(turned.length).toBeGreaterThan(1);
    for (const [x, y] of turned.flatMap(entry => [entry.start, entry.end])) {
      expect(x).toBeGreaterThan(0);
      expect(x).toBeLessThan(W);
      expect(y).toBeGreaterThan(0);
      expect(y).toBeLessThan(H);
    }
  };
  describe.each(['line', 'area', 'clusteredBar', 'stock'])('%s: end inside the chart', (chartType) => {
    it.each([45, -45, 90])('at %i degrees', (degrees) => {
      const base = { chartType, ...angle(degrees) };
      const names = { categories: [1, 2, 3, 4, 5].map(n => `Category number ${n}`) };
      inside({ ...base, categories: Array.from({ length: 20 }, (_, day) => String(45_000 + day)), categoriesNumeric: true, catAxisIsDate: true,
        catAxisFormatCode: 'yyyy-mm-dd yyyy', series: [1, 2, 3].map(value => ({ name: 'S', color: '0000AA', values: Array(20).fill(value) })) as unknown as ChartSeries[] });
      const layout = { xMode: 'edge', yMode: 'edge', x: 0.02, y: 0.05, w: 0.96, h: 0.92 };
      for (const layoutTarget of ['outer', undefined]) {
        inside({ ...base, ...names, plotAreaManualLayout: { ...layout, layoutTarget } } as unknown as Partial<ChartModel>);
      }
      inside({ ...base, categories: ['Category number 1 with a name', 'B', 'C', 'D', 'E with a longer name too'], plotAreaManualLayout: layout } as unknown as Partial<ChartModel>);
      inside({ ...base, categories: ['45047', '45200'], categoriesNumeric: true, catAxisIsDate: true, catAxisMajorUnit: 1, catAxisMajorTimeUnit: 'months',
        catAxisFormatCode: 'mmmm yyyy', catAxisFontSizeHpt: 1400, series: [1, 2, 3].map(value => ({ name: 'S', color: '0000AA', values: [value, value] })) as unknown as ChartSeries[] });
      for (const catAxisLabelAlignment of ['l', 'r']) inside({ ...base, ...names, catAxisLabelAlignment } as Partial<ChartModel>);
      const oneLong = { ...base, categories: ['A', 'B', 'C', 'D', 'Category number 5'] };
      inside({ ...oneLong, catAxisOrientation: 'maxMin' });
      inside({ ...oneLong, catAxisCrossBetween: 'midCat' });
      inside({ ...oneLong, catAxisTickLabelSkip: 4 });
      if (chartType !== 'stock') inside({ ...names, ...base, catAxisCrosses: 'max' });
    });
  });

  it.each(['line', 'clusteredBar'])('%s: use the room up to a legend or an axis title', (chartType) => {
    const last = { chartType, ...angle(45) };
    const toLegend = [['A', 'B', 'C', 'D'], ['A', 'B']].map((others) => {
      const { labels } = draw({ ...last, categories: [...others, 'Category number 1234567'], showLegend: true, legendPos: 'r' } as Partial<ChartModel>);
      return labels.find(entry => entry.text === 'S0')!.start[0] - labels.find(entry => entry.text.startsWith('Category'))!.end[0];
    });
    expect(toLegend[0]).toBeGreaterThan(0);
    expect(toLegend[1]).toBeCloseTo(toLegend[0], 6);
    // Room to the left of the plot counts from the edge of the chart, title included.
    const left = (over: Partial<ChartModel>): number => draw({
      ...last, ...angle(-45), categories: ['Category number 1 with a name', 'B', 'C', 'D', 'E'], ...over,
    }).plot.left;
    expect(left({ valAxisTitle: 'Title' })).toBeCloseTo(left({}), 6);
  });

  it('leave the plot more than a third of the width', () => {
    const { plot } = draw({ ...angle(90), catAxisCrossBetween: 'midCat', categories: Array(2).fill('n\n'.repeat(60)) });
    expect(plot.right - plot.left).toBeGreaterThan(W * 0.35);
  });

  it('take room beside the plot from their slots when a trendline adds some', () => {
    const over = (forward: number): Partial<ChartModel> => ({ ...angle(45), series: [{
      name: 'S0', color: '0000AA', values: [30, 45, 60, 25, 70], trendLines: [{ trendlineType: 'linear', forward }],
    }] as unknown as ChartSeries[] });
    const long = { categories: ['A', 'B', 'C', 'D', 'Category number 5'] };
    const backward = (angled: number, name: string): number => draw({ ...over(0), ...angle(angled), categories: [name, 'B', 'C', 'D', 'E'], series: [{
      name: 'S0', color: '0000AA', values: [30, 45, 60, 25, 70], trendLines: [{ trendlineType: 'linear', backward: 3 }],
    }] as unknown as ChartSeries[] }).plot.left;
    expect(backward(-45, 'Category number 5')).toBeCloseTo(backward(0, 'A'), 6);
    expect(draw({ ...over(0), ...long }).plot.right).toBeLessThan(draw(over(0)).plot.right - 5);
    expect(draw({ ...over(3), ...long }).plot.right).toBeCloseTo(draw({ ...over(3), ...angle(0) }).plot.right, 6);
  });

  it('leave an outer layout of a stock chart with flat labels as the plot', () => {
    const layout = { xMode: 'edge', yMode: 'edge', x: 0.1, y: 0.1, w: 0.8, h: 0.8, layoutTarget: 'outer' };
    const { plot } = draw({ chartType: 'stock', plotAreaManualLayout: layout } as unknown as Partial<ChartModel>);
    expect(plot.bottom).toBeCloseTo(H * 0.9, 6);
    expect(plot.left).toBeCloseTo(W * 0.1, 6);
  });

  it('end inside the chart with the date interval of a plot that takes nearly all of it', () => {
    inside({ ...angle(20), categories: Array.from({ length: 25 }, (_, day) => String(45_000 + day)), categoriesNumeric: true, catAxisIsDate: true,
      catAxisFormatCode: 'yyyy-mm-dd', series: [{ name: 'S', color: '0000AA', values: Array(25).fill(40) }] as unknown as ChartSeries[] });
  });

  it('take no room for names that are not drawn, nor on the other side above the plot', () => {
    const last = { categories: ['A', 'B', 'C', 'Category number 4', 'E'] };
    const right = (over: Partial<ChartModel>): number => draw({ ...last, ...over }).plot.right;
    expect(right({ ...angle(45), catAxisTickLabelSkip: 4 })).toBeCloseTo(right(angle(0)), 6);
    expect(right({ ...angle(45), catAxisCrosses: 'max' })).toBeCloseTo(right({ ...angle(0), catAxisCrosses: 'max' }), 6);
  });

  it('take room beside the plot for all lines of a name', () => {
    const over = { ...angle(90), catAxisCrossBetween: 'midCat' };
    const [one, three] = ['E', 'E\nF\nG'].map(name => draw({ ...over, categories: ['A', 'B', 'C', 'D', name] }).plot);
    expect(three.right).toBeCloseTo(W - 6.1 - 3 * FONT * 1.2 / 2, 6);
    expect(one.right).toBeGreaterThan(three.right);
  });

  it('hang below the floor of a 3-D chart the same way', () => {
    for (const degrees of [45, -45]) {
      const { labels } = draw({
        chartType: 'clusteredBar', threeD: { rotationX: 15, rotationY: 0, perspective: 0 },
        plotGroups: [{
          kind: 'bar3D', seriesStart: 0, seriesCount: 3, categoryAxis: 'primary', valueAxis: 'primary', seriesAxis: 'none',
          varyColors: false, barDirection: 'col', grouping: 'clustered',
        }], ...angle(degrees),
      } as unknown as Partial<ChartModel>);
      const { start, end } = labels.find(entry => entry.text === 'Delta')!;
      expect(Math.sign(end[1] - start[1])).toBe(Math.sign(degrees));
      expect(end[0]).toBeGreaterThan(start[0]);
      const others = labels.filter(entry => ['Alpha', 'Echo five'].includes(entry.text)).map(entry => (degrees > 0 ? entry.start : entry.end)[1]);
      expect(Math.max(...others) - Math.min(...others)).toBeLessThan(2);
    }
  });
});
