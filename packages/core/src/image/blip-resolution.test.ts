import { afterEach, expect, it, vi } from 'vitest';
import { chartImageTileMetrics } from '../chart/image-fill.js';
import type { ImageFill } from '../types/common.js';
import { getCachedPaintSurface, getCachedBitmapByPath, withBitmapCacheLease } from './bitmap-image-by-path.js';
import { effectFillPixels } from './blip-fill.js';
import { getCachedDuotoneBitmapByPath } from './duotone-bitmap-by-path.js';
import type { OffscreenFactory } from './duotone.js';
import { imageEffectFrame } from './image-effect-frame.js';

afterEach(() => vi.unstubAllGlobals());

/** A 20 x 20 px PNG that declares 192 x 96 DPI. */
const fetchPng = () => async () => {
  const png = new Uint8Array(60);
  png.set([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 13, 0x49, 0x48, 0x44, 0x52, 0, 0, 0, 20, 0, 0, 0, 20]);
  png.set([0, 0, 0, 9, 0x70, 0x48, 0x59, 0x73, 0, 0, 0x1d, 0x87, 0, 0, 0x0e, 0xc4, 1], 33);
  return new Blob([png as BlobPart], { type: 'image/png' });
};
const surface = ((width: number, height: number) => ({
  width, height, getContext: () => ({
    drawImage() {}, putImageData() {}, createImageData: (w: number, h: number) => ({ data: new Uint8ClampedArray(w * h * 4), width: w, height: h }),
    getImageData: (_x: number, _y: number, w: number, h: number) => ({ data: new Uint8ClampedArray(w * h * 4).fill(255), width: w, height: h }),
  }),
})) as unknown as OffscreenFactory;
const stubDecode = () => vi.stubGlobal('createImageBitmap', async (source: Blob | { width: number; height: number }) => (
  source instanceof Blob ? { width: 20, height: 20, close() {} } : { width: source.width, height: source.height, close() {} }));

// ECMA-376 §20.1.8.14: an absent or zero blipFill@dpi uses the DPI in the blip.
it('sizes the tiles of chart and effect fills by the DPI in the blip', async () => {
  stubDecode();
  const image = (await getCachedBitmapByPath('tile.png', 'image/png', fetchPng()))!;
  const tile = { algn: 'tl', tx: 0, ty: 0, sx: 1, sy: 1, flip: 'none' };
  const fill = (dpi?: number): ImageFill => ({ fillType: 'image', imagePath: 'tile.png', mimeType: 'image/png', dpi, tile });
  for (const dpi of [undefined, 0]) {
    const metrics = chartImageTileMetrics(fill(dpi), image)!;
    expect([metrics.tileW, metrics.tileH]).toEqual([expect.closeTo(10, 2), expect.closeTo(20, 2)]);
  }
  expect(chartImageTileMetrics(fill(48), image)).toMatchObject({ tileW: 40, tileH: 40 });

  const drawImage = vi.fn();
  const ctx = { translate() {}, scale() {}, save() {}, restore() {}, beginPath() {}, rect() {}, clip() {}, drawImage,
    getImageData: () => ({ data: new Uint8ClampedArray(4), width: 1, height: 1 }) };
  const nested = fill();
  effectFillPixels(nested as never, { data: new Uint8ClampedArray(4), width: 1, height: 1 }, 12700, 12700,
    { offscreenFactory: (() => ({ width: 1, height: 1, getContext: () => ctx })) as never, images: new Map([[nested, image]]) });
  expect(drawImage.mock.calls[0].slice(3)).toEqual([expect.closeTo(7.5, 2), expect.closeTo(15, 2)]);
});

it('samples the effects of a tile, and carries its DPI on, at the DPI in the blip', async () => {
  stubDecode();
  // Just under one pixel at 96 DPI.
  const effects = { effects: [{ type: 'blur' as const, radius: 9000, grow: true }], duotone: null };
  const frameOf = async (emuPerPixel?: number) => {
    const image = await getCachedDuotoneBitmapByPath('tile.png', 'image/png',
      { ...effects, emuPerPixelX: emuPerPixel, emuPerPixelY: emuPerPixel }, fetchPng(), { offscreenFactory: surface });
    const { tileW } = chartImageTileMetrics({ fillType: 'image', imagePath: 'tile.png', mimeType: 'image/png',
      tile: { algn: 'tl', tx: 0, ty: 0, sx: 1, sy: 1 } }, image!)!;
    return { ...imageEffectFrame(image!), tileW };
  };
  const authored = await frameOf(9525);
  const own = await frameOf();
  expect(own.x).toBeGreaterThan(authored.x!);
  expect(own.y).toBe(authored.y);
  expect(own.tileW).toBeCloseTo(10, 2);
});

it('keeps paint surfaces in the room the pictures leave, never in their place', async () => {
  stubDecode();
  const owner = fetchPng();
  await withBitmapCacheLease(owner, { decodedByteBudget: 4000 }, async () => {
    const picture = await getCachedBitmapByPath('tile.png', 'image/png', owner); // 1600 bytes
    const create = vi.fn(() => ({ width: 20, height: 20 }));
    const get = (key: string, make = create) => getCachedPaintSurface('test', key, owner, make);
    const a = get('a');
    expect(get('a')).toBe(a);
    expect(create).toHaveBeenCalledTimes(1);
    get('b'); // evicts a, the older surface
    get('b');
    expect(create).toHaveBeenCalledTimes(2);
    const large = vi.fn(() => ({ width: 30, height: 30 })); // 3600 bytes do not fit beside the picture
    get('c', large);
    get('c', large);
    expect(large).toHaveBeenCalledTimes(2);
    expect(await getCachedBitmapByPath('tile.png', 'image/png', owner)).toBe(picture);
  });
});
