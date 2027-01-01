// Bounds of a date axis that leave points out, as in the Excel control export
// date-axis-bounds-r1.
import { describe, expect, it } from 'vitest';
import type { ChartModel } from '../types/chart';
import { renderChart } from './renderer.js';

const INK = '#0000aa', PLOT = '#abcdef';
type Box = [number, number, number, number];
const VALUES = [90, 85, 20, 35, 25, 45, 30, 40, 50, 30, 10, 95];

/** The box of what is painted in the color of the series, after clipping, and the plot. */
function painted(over: object, series: object = {}): { ink: Box; plot: Box; texts: string[] } {
  const all: Box = [-Infinity, -Infinity, Infinity, Infinity];
  const none = (): Box => [Infinity, Infinity, -Infinity, -Infinity];
  const cut = (a: Box, b: Box): Box => [Math.max(a[0], b[0]), Math.max(a[1], b[1]), Math.min(a[2], b[2]), Math.min(a[3], b[3])];
  const join = (a: Box, b: Box): Box => [Math.min(a[0], b[0]), Math.min(a[1], b[1]), Math.max(a[2], b[2]), Math.max(a[3], b[3])];
  let clip = all, path = none(), ink = none(), plot = none();
  const stack: Box[] = [], texts: string[] = [];
  const state: Record<string, unknown> = { font: '10px x' };
  const add = (x: number, y: number, w = 0, h = 0): void => {
    path = join(path, [Math.min(x, x + w), Math.min(y, y + h), Math.max(x, x + w), Math.max(y, y + h)]);
  };
  const paint = (color: unknown, box: Box): void => {
    if (String(color).toLowerCase() === PLOT) plot = box;
    const seen = cut(box, clip);
    if (String(color).toLowerCase() === INK && seen[0] <= seen[2] && seen[1] <= seen[3]) ink = join(ink, seen);
  };
  const calls: Record<string, unknown> = {
    measureText: (text: string) => ({ width: text.length * 5, fontBoundingBoxAscent: 9, fontBoundingBoxDescent: 3 }),
    getLineDash: () => [], save: () => { stack.push(clip); }, restore: () => { clip = stack.pop() ?? all; },
    beginPath: () => { path = none(); }, moveTo: add, lineTo: add, rect: add,
    bezierCurveTo: (_a: number, _b: number, _c: number, _d: number, x: number, y: number) => add(x, y),
    arc: (x: number, y: number, radius: number) => add(x - radius, y - radius, 2 * radius, 2 * radius),
    clip: () => { clip = cut(clip, path); },
    stroke: () => paint(state.strokeStyle, path), fill: () => paint(state.fillStyle, path),
    fillRect: (x: number, y: number, w: number, h: number) => paint(state.fillStyle, [x, y, x + w, y + h]),
    fillText: (text: string) => { texts.push(text); },
  };
  renderChart(new Proxy(state, {
    get: (target, key: string) => target[key] ?? calls[key] ?? (() => undefined),
    set: (target, key: string, value) => { target[key] = value; return true; },
  }) as unknown as CanvasRenderingContext2D, {
    title: null, categories: VALUES.map((_, index) => String(43831 + 2 * index)), showDataLabels: false, showLegend: false,
    subtotalIndices: [], plotAreaBg: PLOT.slice(1), catAxisIsDate: true, catAxisBaseTimeUnit: 'days', catAxisCrossBetween: 'midCat',
    catAxisMin: 43836, catAxisMax: 43846,
    series: [{ name: 'S', color: INK.slice(1), lineColor: INK.slice(1), values: VALUES, showMarker: false, ...series }], ...over,
  } as unknown as ChartModel, { x: 0, y: 0, w: 360, h: 216 }, 1);
  return { ink, plot, texts };
}
const marker = { showMarker: true, markerSymbol: 'circle', markerSize: 7, markerFill: INK.slice(1) };
const errBars = [{ dir: 'y', barType: 'both', noEndCap: false, plus: VALUES.map(() => 8), minus: VALUES.map(() => 8), color: INK.slice(1) }];

describe('points outside the bounds of a date axis', () => {
  it.each<[string, object, object]>([
    ['a line', { chartType: 'line' }, {}],
    ['a smoothed line', { chartType: 'line' }, { smooth: true }],
    ['a line with markers', { chartType: 'line' }, marker],
    ['a reversed line', { chartType: 'line', catAxisOrientation: 'maxMin' }, marker],
    ['error bars', { chartType: 'line' }, { errBars }],
    ['an area', { chartType: 'area' }, {}],
    ['columns', { chartType: 'clusteredBar', catAxisCrossBetween: 'between' }, {}],
    ['horizontal bars', { chartType: 'clusteredBarH', catAxisCrossBetween: 'between' }, {}],
    ['a stock line', { chartType: 'stock' }, marker],
  ])('leaves %s inside the plot', (_name, over, series) => {
    const { ink, plot } = painted(over, series);
    expect(ink[0]).toBeLessThan(ink[2]);
    expect(ink[0]).toBeGreaterThanOrEqual(plot[0] - 0.01);
    expect(ink[1]).toBeGreaterThanOrEqual(plot[1] - 0.01);
    expect(ink[2]).toBeLessThanOrEqual(plot[2] + 0.01);
    expect(ink[3]).toBeLessThanOrEqual(plot[3] + 0.01);
  });

  it('draws a line up to the edge, and a whole marker on a bound', () => {
    const cut = painted({ chartType: 'line' });
    expect([cut.ink[0], cut.ink[2]]).toEqual([cut.plot[0], cut.plot[2]]);
    const { ink, plot } = painted({ chartType: 'line', catAxisMin: 43835, catAxisMax: 43845 }, marker);
    expect(plot[0] - ink[0]).toBeCloseTo(3.5, 6);
    expect(ink[2] - plot[2]).toBeCloseTo(3.5, 6);
  });

  it('still counts for the value axis and for the labels, as in Excel', () => {
    const { texts } = painted({ chartType: 'line', showDataLabels: true });
    expect(texts).toContain('100');
    expect(texts).toContain('95');
  });
});
