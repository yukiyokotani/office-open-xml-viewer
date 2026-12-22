import { describe, expect, it } from 'vitest';
import type { ChartModel } from '../types/chart.js';
import { renderChart } from './renderer.js';

/** Paint operations in order, naming only the plot-area fill and the outline. */
function paintOrder(over: Partial<ChartModel>): string[] {
  const order: string[] = [];
  const state: Record<string, unknown> = {
    fillStyle: '#000000', strokeStyle: '#000000', lineWidth: 1, font: '10px sans-serif',
  };
  const stack: Array<Record<string, unknown>> = [];
  const note = (style: 'fillStyle' | 'strokeStyle') => (): void => {
    if (state[style] === '#ABCDEF') order.push('plot area');
    if (state[style] === '#0055AA') order.push('outline');
  };
  const methods: Record<string, (...args: never[]) => unknown> = {
    save: () => stack.push({ ...state }),
    restore: () => Object.assign(state, stack.pop()),
    fillRect: note('fillStyle'), fill: note('fillStyle'),
    strokeRect: note('strokeStyle'), stroke: note('strokeStyle'),
    measureText: () => ({ width: 10 }),
    getLineDash: () => [],
    getTransform: () => ({ a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 }),
  };
  const ctx = new Proxy(state, {
    get: (target, key: string) => key in target ? target[key] : methods[key] ?? (() => undefined),
    set: (target, key: string, value) => { target[key] = value; return true; },
  }) as unknown as CanvasRenderingContext2D;
  renderChart(ctx, {
    categories: ['A', 'B', 'C'],
    series: [{ name: 'S', color: null, values: [3, 2, 1] }],
    showLegend: false,
    plotAreaBg: 'ABCDEF',
    chartBorderColor: '0055AA',
    chartBorderWidthEmu: 25_400,
    ...over,
  } as unknown as ChartModel, { x: 0, y: 0, w: 480, h: 300 }, 1);
  return order;
}

describe('chart-area outline', () => {
  it.each(['pie', 'doughnut', 'ofPie', 'radar', 'line'])(
    'is stroked once, after the plot area of a %s chart', chartType => {
      expect(paintOrder({ chartType })).toEqual(['plot area', 'outline']);
      expect(paintOrder({ chartType, roundedCorners: true })).toEqual(['plot area', 'outline']);
    },
  );

  it('is stroked for a chart without a plot', () => {
    expect(paintOrder({ chartType: 'pie', series: [] })).toEqual(['outline']);
  });

  it('stays part of the silhouette that casts a chart-area effect', () => {
    expect(paintOrder({
      chartType: 'pie',
      chartAreaStyle: {
        effectAuthored: true,
        shadows: [{ color: '000000', alpha: 0.5, blur: 0, dist: 0, dir: 0 }],
      },
    } as Partial<ChartModel>)).toEqual(['outline', 'plot area']);
  });
});
