import { describe, expect, it } from 'vitest';
import type { ChartModel } from '../types/chart';
import { renderChart } from './renderer.js';

type Point = [number, number];

function draw(categories: string[], values: number[][]) {
  const texts: { text: string; x: number; y: number }[] = [];
  const paths = new Map<string, Point[]>();
  let path: Point[] = [];
  const state: Record<string, unknown> = { font: '10px sans-serif', globalAlpha: 1 };
  const ctx = new Proxy(state, {
    get(_target, prop: string) {
      if (prop in state) return state[prop];
      if (prop === 'measureText') return (text: string) => ({ width: text.length * 5 });
      if (prop === 'fillText') return (text: string, x: number, y: number) => { texts.push({ text, x, y }); };
      if (prop === 'beginPath') return () => { path = []; };
      if (prop === 'moveTo' || prop === 'lineTo') return (x: number, y: number) => { path.push([x, y]); };
      if (prop === 'stroke') {
        // The legend key follows the series.
        return () => {
          const color = String(state.strokeStyle).toUpperCase();
          if (!paths.has(color)) paths.set(color, path);
        };
      }
      return () => undefined;
    },
    set(_target, prop: string, value) { state[prop] = value; return true; },
  }) as unknown as CanvasRenderingContext2D;
  renderChart(ctx, {
    chartType: 'radar', title: 'Title', categories, showLegend: true, legendPos: 'r',
    series: values.map((series, index) => ({ name: `S${index}`, values: series, color: `FF00F${index}` })),
    valMin: 0, valMax: 4,
  } as unknown as ChartModel, { x: 0, y: 0, w: 400, h: 300 }, 1);
  return { texts, paths, at: (text: string) => texts.find(entry => entry.text === text)! };
}

describe('radar chart with fewer than three categories', () => {
  it('puts two categories on one line through the centre', () => {
    const { at, paths } = draw(['A', 'B'], [[4, 4], [2, 1]]);
    const [top, bottom] = paths.get('#FF00F0')!;
    const centre = (top[1] + bottom[1]) / 2;
    const [up, down] = paths.get('#FF00F1')!;
    for (const [x] of [bottom, up, down]) expect(x).toBeCloseTo(top[0], 6);
    expect(centre - up[1]).toBeCloseTo((centre - top[1]) / 2, 6);
    expect(down[1] - centre).toBeCloseTo((bottom[1] - centre) / 4, 6);
    expect(at('A').y).toBeLessThan(top[1]);
    expect(at('B').y).toBeGreaterThan(bottom[1]);
    for (const text of ['Title', 'S0', 'S1', '0', '4']) expect(at(text)).toBeDefined();
  });

  it('keeps one category above the centre', () => {
    const { at, paths } = draw(['A'], [[4]]);
    expect(paths.get('#FF00F0')).toHaveLength(1);
    expect(at('A').y).toBeLessThan(paths.get('#FF00F0')![0][1]);
    expect(at('S0')).toBeDefined();
  });

  it('keeps the placeholder of a chart without data', () => {
    expect(draw([], []).texts.map(entry => entry.text)).toEqual(['(no data)']);
  });
});
