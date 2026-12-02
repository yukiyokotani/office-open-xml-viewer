import { describe, expect, it } from 'vitest';
import * as core from '../index.js';
import * as runtime from './classic-chart-runtime.js';
import * as renderer from './renderer.js';
import * as imageFill from './image-fill.js';
import type { ChartModel } from '../types/chart.js';

// Vitest gives every test file its own module registry, so the renderer is
// not loaded until this file loads it: the tests run in order.
describe('classic chart runtime', () => {
  it('answers chart-free calls without the renderer chunk', () => {
    expect(runtime.collectChartImageFillUsagesForCharts([])).toEqual([]);
    expect(runtime.collectChartImageFillUsagesForCharts([], () => true)).toEqual([]);
    expect(runtime.collectChartMarkerImageFillsForCharts([])).toEqual([]);
    expect(() => runtime.assertChartFillRenderedSizeCount(0)).not.toThrow();
    // The lookup factory defers to its first call, which only a chart paint makes.
    expect(typeof runtime.chartImageFillStoreLookup(new Map())).toBe('function');
  });

  it('refuses a chart call before the renderer is loaded instead of painting nothing', () => {
    expect(() => runtime.collectChartImageFillUsages({} as ChartModel))
      .toThrow(/classic chart renderer used before ensureClassicChartRenderer\(\) resolved/);
    expect(() => runtime.assertChartFillRenderedSizeCount(1)).toThrow(/before ensureClassicChartRenderer/);
    const lookup = runtime.chartImageFillStoreLookup(new Map());
    expect(() => lookup({ imagePath: 'a.png', mimeType: 'image/png' } as never)).toThrow(/before ensureClassicChartRenderer/);
  });

  it('loads once, then stays synchronous and delegates to the renderer', async () => {
    const pending = runtime.ensureClassicChartRenderer();
    expect(pending).toBeInstanceOf(Promise);
    await pending;
    expect(runtime.ensureClassicChartRenderer()).toBeUndefined();
    // preload after load is a no-op.
    runtime.preloadClassicChartRenderer();
    const fill = { imagePath: 'xl/media/a.png', mimeType: 'image/png' } as never;
    expect(runtime.chartImageFillKey(fill)).toBe(imageFill.chartImageFillKey(fill));
    expect(runtime.chartImageFillNeedsRenderedSize(fill)).toBe(imageFill.chartImageFillNeedsRenderedSize(fill));
    expect(() => runtime.assertChartFillRenderedSizeCount(Number.MAX_SAFE_INTEGER))
      .toThrow(expect.objectContaining({ name: expect.any(String) }));
    expect(() => renderer.assertChartFillRenderedSizeCount(Number.MAX_SAFE_INTEGER)).toThrow();
    const store = new Map([[imageFill.chartFillRenderedSizeKey(fill), null]]);
    expect(runtime.chartImageFillStoreLookup(store)(fill)).toBe(imageFill.chartImageFillStoreLookup(store)(fill));
  });

  it('is what the core barrel exports', () => {
    expect(core.renderChart).toBe(runtime.renderChart);
    expect(core.collectChartImageFillUsagesForCharts).toBe(runtime.collectChartImageFillUsagesForCharts);
    expect(core.ensureClassicChartRenderer).toBe(runtime.ensureClassicChartRenderer);
  });
});
