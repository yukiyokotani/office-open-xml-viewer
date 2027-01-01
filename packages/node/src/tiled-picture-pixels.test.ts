import { afterAll, beforeAll, describe, expect, it, vi } from 'vitest';
import { paintTiledBackground } from '../../pptx/src/render/image-fill';
import { loadSkiaForTests } from './test-imports';

const skia = await loadSkiaForTests();

/** Paints an opaque `source`-px picture, red with a blue first column, as
 * tiles of `size` px over a 120 px box and returns the pixels. */
function paint(source: number, size: number, flip: 'none' | 'xy' = 'none'): Uint8ClampedArray {
  const { Canvas } = skia as NonNullable<typeof skia>;
  const picture = new Canvas(source, source);
  const pctx = picture.getContext('2d');
  pctx.fillStyle = '#ff0000';
  pctx.fillRect(0, 0, source, source);
  if (source > 1) {
    pctx.fillStyle = '#0000ff';
    pctx.fillRect(0, 0, source / 4, source);
  }
  const canvas = new Canvas(120, 120);
  const ctx = canvas.getContext('2d');
  const scale = size / source / 9525;
  expect(paintTiledBackground(ctx as unknown as CanvasRenderingContext2D, picture as never,
    { algn: 'tl', tx: 0, ty: 0, sx: 1, sy: 1, flip }, 120, 120, scale)).toBe(true);
  return ctx.getImageData(0, 0, 120, 120).data as Uint8ClampedArray;
}

describe.skipIf(!skia).each(['pattern transform', 'context transform'])('tiled picture pixels (%s)', (route) => {
  beforeAll(() => {
    const { Canvas, DOMMatrix } = skia as NonNullable<typeof skia>;
    vi.stubGlobal('OffscreenCanvas', class {
      constructor(width: number, height: number) { return new Canvas(width, height); }
    });
    vi.stubGlobal('DOMMatrix', route === 'pattern transform' ? DOMMatrix : undefined);
  });
  afterAll(() => vi.unstubAllGlobals());

  it.each([
    [64, 46.6667], [48, 35], [16, 7.3], [4, 1.5], [4, 0.7], [1, 1], [1, 0.5], [1, 0.1], [1, 0.00001],
  ])('covers every pixel with an opaque %d px picture at %d px', (source, size) => {
    for (const flip of ['none', 'xy'] as const) {
      const data = paint(source, size, flip);
      let lowest = 255;
      for (let i = 3; i < data.length; i += 4) lowest = Math.min(lowest, data[i]);
      expect(lowest).toBe(255);
    }
  });

  it('repeats at the exact tile size', () => {
    const data = paint(16, 10.4);
    const starts: number[] = [];
    const blue = (x: number) => data[(60 * 120 + x) * 4 + 2] > 127;
    for (let x = 1; x < 120; x++) if (blue(x) && !blue(x - 1)) starts.push(x);
    // Eleven repeats of a cell rounded up to 11 px would reach 121.
    expect(starts).toHaveLength(11);
    expect(Math.abs(starts[10] - 114.4)).toBeLessThanOrEqual(1);
  });

  it('leaves a whole-pixel tile unresampled', () => {
    const data = paint(16, 16);
    const pixel = (x: number) => [...data.slice((5 * 120 + x) * 4, (5 * 120 + x) * 4 + 4)];
    expect([15, 16, 19, 20].map(pixel)).toEqual([[255, 0, 0, 255], [0, 0, 255, 255], [0, 0, 255, 255], [255, 0, 0, 255]]);
  });
});
