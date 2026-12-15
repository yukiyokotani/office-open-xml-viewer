import { describe, expect, it, vi } from 'vitest';
import type { Slide } from './types.js';

const coreMocks = vi.hoisted(() => ({
  raster: vi.fn(),
  svg: vi.fn(),
}));

vi.mock('@silurus/ooxml-core', async (importOriginal) => {
  const actual = await importOriginal<typeof import('@silurus/ooxml-core')>();
  const bitmap = { width: 8, height: 8, close() {} } as unknown as ImageBitmap;
  coreMocks.raster.mockResolvedValue(bitmap);
  coreMocks.svg.mockResolvedValue(bitmap);
  return {
    ...actual,
    getCachedDuotoneBitmapByPath: coreMocks.raster,
    getCachedSvgImageByPath: coreMocks.svg,
  };
});

import { renderSlide } from './renderer.js';

function canvas(): HTMLCanvasElement {
  const state: Record<string, unknown> = {
    fillStyle: '', strokeStyle: '', globalAlpha: 1, lineWidth: 1,
    getTransform: () => ({ a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 }),
  };
  const context = new Proxy(state, {
    get: (target, property: string) => property in target ? target[property] : () => undefined,
    set: (target, property: string, value) => { target[property] = value; return true; },
  }) as unknown as CanvasRenderingContext2D;
  return { width: 0, height: 0, style: {}, offsetWidth: 960, getContext: () => context } as unknown as HTMLCanvasElement;
}

describe('PPTX shape picture fill with an SVG original', () => {
  it('keeps the vector original for an uncropped use beside a cropped use of the same pair', async () => {
    // A source crop sends its use to the raster copy (preferVectorBlip); that
    // must not move the uncropped use of the same SVG/PNG pair off the SVG.
    const shape = (srcRect: { l: number } | undefined, x: number) => ({
      type: 'shape', x, y: 0, width: 914_400, height: 914_400, rotation: 0, flipH: false, flipV: false,
      geometry: 'rect', stroke: null, textBody: null, defaultTextColor: null, custGeom: null,
      adj: null, adj2: null, adj3: null, adj4: null, adj5: null, adj6: null, adj7: null, adj8: null, shadow: null,
      fill: { fillType: 'image', imagePath: 'ppt/media/image1.png', mimeType: 'image/png',
        svgImagePath: 'ppt/media/image2.svg', stretch: true, ...(srcRect ? { srcRect } : {}) },
    });
    const slide = { index: 0, slideNumber: 1, background: null, elements: [
      shape({ l: 0.25 }, 0),
      shape(undefined, 1_828_800),
    ] } as unknown as Slide;
    await renderSlide(canvas(), slide, 9_144_000, 6_858_000, {
      width: 960, dpr: 1, fetchImage: vi.fn(async () => new Blob(['x'], { type: 'image/png' })),
    });
    expect(coreMocks.svg.mock.calls.map(([path]) => path)).toContain('ppt/media/image2.svg');
    expect(coreMocks.raster.mock.calls.map(([path]) => path)).toContain('ppt/media/image1.png');
  });

  it('rasterizes a cropped stretched metafile at its full source frame, as a cropped picture does', async () => {
    coreMocks.raster.mockClear();
    const slide = { index: 0, slideNumber: 1, background: null, elements: [{
      type: 'shape', x: 0, y: 0, width: 914_400, height: 914_400, rotation: 0, flipH: false, flipV: false,
      geometry: 'rect', stroke: null, textBody: null, defaultTextColor: null, custGeom: null,
      adj: null, adj2: null, adj3: null, adj4: null, adj5: null, adj6: null, adj7: null, adj8: null, shadow: null,
      fill: { fillType: 'image', imagePath: 'ppt/media/image3.wmf', mimeType: 'image/wmf',
        stretch: true, srcRect: { l: 0.5, t: 0, r: 0, b: 0 } },
    }] } as unknown as Slide;
    await renderSlide(canvas(), slide, 9_144_000, 6_858_000, {
      width: 960, dpr: 1, fetchImage: vi.fn(async () => new Blob(['x'], { type: 'image/wmf' })),
    });
    const call = coreMocks.raster.mock.calls.find(([path]) => path === 'ppt/media/image3.wmf');
    // The 72 pt destination shows half the source, so the source spans 144 pt.
    expect(call?.[4]).toMatchObject({ widthPt: 144, heightPt: 72 });
  });
});
