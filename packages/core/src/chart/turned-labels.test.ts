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
  const width = (text: string): number => text.length * parseFloat(/([\d.]+)px/.exec(String(state.font))![1]) / 2;
  const place = (x: number, y: number): Point => [
    at.x + x * Math.cos(at.turn) - y * Math.sin(at.turn), at.y + x * Math.sin(at.turn) + y * Math.cos(at.turn),
  ];
  const calls: Record<string, unknown> = {
    measureText: (text: string) => ({ width: width(text), fontBoundingBoxAscent: 9, fontBoundingBoxDescent: 2 }),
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
        expect(near[1]).toBeLessThan(drawn.plot.bottom + FONT);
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
        expect(near[1]).toBeGreaterThan(drawn.plot.top - FONT);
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
    const [flat, right, left] = [0, 20, -20].map(degrees => draw({ ...angle(degrees), categories: ['Echo five A', 'B', 'C', 'D', 'Echo five E'] }).plot);
    expect(right.left).toBeCloseTo(flat.left, 6);
    expect(right.right).toBeLessThan(flat.right - 10);
    expect(left.right).toBeCloseTo(flat.right, 6);
  });

  it('take no more room for a name than its shortened text', () => {
    const [long, longer] = [60, 120].map(length => draw({ ...angle(45), categories: Array(5).fill('n'.repeat(length)) }).plot);
    expect(longer.right).toBeCloseTo(long.right, 6);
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
