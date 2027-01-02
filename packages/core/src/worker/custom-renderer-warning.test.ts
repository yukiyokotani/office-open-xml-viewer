import { afterEach, describe, expect, it, vi } from 'vitest';
import { warnCustomWorkerRenderers } from './custom-renderer-warning';
import type { WorkerRendererDescriptors } from './renderer-module-contract';

describe('warnCustomWorkerRenderers', () => {
  afterEach(() => { vi.restoreAllMocks(); });

  it('names every renderer the worker cannot receive', () => {
    const warn = vi.spyOn(console, 'warn').mockImplementation(() => undefined);
    const custom = { math: {}, threeD: {}, regionMap: {}, chartEx: {}, tiff: {} };
    warnCustomWorkerRenderers(custom, undefined);
    expect(warn.mock.calls.map(([text]) => text)).toEqual([
      "[ooxml] a custom math renderer cannot cross the worker boundary; equations will be skipped in mode: 'worker'. Use the math renderer from @silurus/ooxml/math.",
      "[ooxml] a custom 3-D chart renderer cannot cross the worker boundary; charts use their 2-D family fallback in mode: 'worker'. Use the renderer from @silurus/ooxml/three-d.",
      "[ooxml] a custom Region Map renderer cannot cross the worker boundary; geospatial charts use the unsupported-chart placeholder in mode: 'worker'. Use the renderer from @silurus/ooxml/region-map.",
      "[ooxml] a custom ChartEx renderer cannot cross the worker boundary; ChartEx charts use the unsupported-chart placeholder in mode: 'worker'. Use the renderer from @silurus/ooxml/chart-ex.",
      "[ooxml] a custom TIFF codec cannot cross the worker boundary; recognized TIFF images will use an unavailable-image placeholder in mode: 'worker'. Use the codec from @silurus/ooxml/tiff to display them.",
    ]);
  });

  it('stays quiet for absent renderers and for those with a descriptor', () => {
    const warn = vi.spyOn(console, 'warn').mockImplementation(() => undefined);
    warnCustomWorkerRenderers({}, null);
    warnCustomWorkerRenderers({ tiff: {} }, { tiff: {} } as unknown as WorkerRendererDescriptors);
    expect(warn).not.toHaveBeenCalled();
  });
});
