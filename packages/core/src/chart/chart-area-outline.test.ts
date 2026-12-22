import { describe, expect, it } from 'vitest';
import type { ChartModel } from '../types/chart.js';
import { renderChart } from './renderer.js';

/** Paint operations in order, naming only the plot-area fill and the outline. */
function paintOrder(
  over: Partial<ChartModel>,
  outlineRects: Array<{ x: number; y: number; w: number; h: number; lineWidth: number }> = [],
  ptToPx = 1,
): string[] {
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
    strokeRect: ((x: number, y: number, w: number, h: number) => {
      note('strokeStyle')();
      if (state.strokeStyle === '#0055AA') {
        outlineRects.push({ x, y, w, h, lineWidth: state.lineWidth as number });
      }
    }) as (...args: never[]) => unknown,
    stroke: note('strokeStyle'),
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
  } as unknown as ChartModel, { x: 0, y: 0, w: 480, h: 300 }, ptToPx);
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

  /** The band the rails of the outline cover, along the left and right edges. */
  const band = (over: Partial<ChartModel>, ptToPx = 1): { left: number[]; right: number[] } => {
    const rects: Array<{ x: number; y: number; w: number; h: number; lineWidth: number }> = [];
    paintOrder({ chartType: 'line', ...over }, rects, ptToPx);
    const outer = rects[0];
    const inner = rects[rects.length - 1];
    return {
      left: [outer.x - outer.lineWidth / 2, inner.x + inner.lineWidth / 2],
      right: [inner.x + inner.w - inner.lineWidth / 2, outer.x + outer.w + outer.lineWidth / 2],
    };
  };

  it.each(['sng', 'dbl', 'thickThin', 'thinThick', 'tri'])(
    'centers a wide %s outline on the chart frame, but for the default width', compound => {
      const { left, right } = band({
        chartBorderWidthEmu: 127_000, chartBorderCompound: compound,
      });
      // 10 pt: Office covers 5 pt on each side. The default 0.75 pt stays inside.
      expect(left[0]).toBeCloseTo(-4.625);
      expect(left[1]).toBeCloseTo(5.375);
      expect(right[0]).toBeCloseTo(480 - 5.375);
      expect(right[1]).toBeCloseTo(480 + 4.625);
    },
  );

  it.each([
    ['0.25 pt', 3_175], ['0.75 pt', 9_525], ['no authored width', null],
  ])('keeps an ordinary outline (%s) inside the chart frame', (_name, chartBorderWidthEmu) => {
    for (const ptToPx of [1, 4 / 3]) {
      const { left, right } = band({ chartBorderWidthEmu }, ptToPx);
      expect(left[0]).toBeCloseTo(0);
      expect(right[1]).toBeCloseTo(480);
    }
  });
});
