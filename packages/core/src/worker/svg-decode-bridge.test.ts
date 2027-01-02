import { describe, expect, it, vi } from 'vitest';
import {
  WorkerSvgDecodeClient,
  boundedSvgRasterSize,
  decodeSvgBlobOnMainThread,
  type WorkerSvgDecodeRequest,
} from './svg-decode-bridge';
import { svgScalesWithTarget } from '../image/svg-raster';

describe('WorkerSvgDecodeClient', () => {
  it('correlates a transferred SVG decode without losing the display target', async () => {
    const sent: WorkerSvgDecodeRequest[] = [];
    const client = new WorkerSvgDecodeClient((message) => sent.push(message as WorkerSvgDecodeRequest));
    const pending = client.decode(new Blob(['<svg/>']), {
      targetWidthPx: 512,
      targetHeightPx: 256,
    });
    await vi.waitFor(() => expect(sent).toHaveLength(1));
    expect(sent[0]).toMatchObject({
      kind: 'ooxmlDecodeSvg',
      decodeId: 1,
      targetWidthPx: 512,
      targetHeightPx: 256,
    });
    const bitmap = { width: 512, height: 256, close: vi.fn() } as unknown as ImageBitmap;
    expect(client.accept({ kind: 'ooxmlSvgDecoded', decodeId: 1, bitmap })).toBe(true);
    await expect(pending).resolves.toBe(bitmap);
  });

  it('bounds extreme vector targets by axis and aggregate pixel budgets', () => {
    const size = boundedSvgRasterSize(500_000, 500_000);
    expect(size.width).toBe(size.height);
    expect(size.width * size.height).toBeLessThanOrEqual(1 << 25);
    expect(size.width).toBeLessThanOrEqual(32_767);
  });

  it('keeps bounded dimensions finite when a finite target product overflows', () => {
    const size = boundedSvgRasterSize(Number.MAX_VALUE, Number.MAX_VALUE);
    expect(Number.isSafeInteger(size.width)).toBe(true);
    expect(Number.isSafeInteger(size.height)).toBe(true);
    expect(size.width * size.height).toBeLessThanOrEqual(1 << 25);
  });
});

describe('svgScalesWithTarget', () => {
  it.each([
    ['<svg viewBox="0 0 10 6"/>', true],
    ["<?xml version='1.0'?><!-- <svg> --><s:svg xmlns:s='x' width='10' height = '6mm'/>", true],
    ['<svg width="10" height="100%" viewBox="0 0 10 6"/>', true],
    ['<svg/>', false],
    ['<svg width="100%" height="100%"/>', false],
    ['<svg width="10"/>', false],
    ['<!-- viewBox="0 0 1 1" --><svg stroke-width="1" height="1"><svg viewBox="0 0 1 1"/></svg>', false],
    ['<svg/><!-- <!-- <svg viewBox="0 0 1 1"/>', false],
    ['<!-- <svg viewBox="0 0 1 1"/>', false],
    ['<svg <svg viewBox="0 0 1 1"/>', true],
  ])('%s: %s', async (source, expected) => {
    expect(await svgScalesWithTarget(new Blob([source]))).toBe(expected);
  });

  it('reads a blob once', async () => {
    const blob = new Blob(['<svg viewBox="0 0 1 1"/>']);
    const slice = vi.spyOn(blob, 'slice');
    expect(await svgScalesWithTarget(blob)).toBe(true);
    expect(await svgScalesWithTarget(blob)).toBe(true);
    expect(slice).toHaveBeenCalledTimes(1);
  });
});

describe('decodeSvgBlobOnMainThread', () => {
  it('rasterizes a viewBox-only SVG into the requested bounded surface before transfer', async () => {
    const drawImage = vi.fn();
    const bitmap = { width: 400, height: 240, close: vi.fn() } as unknown as ImageBitmap;
    const revokeObjectURL = vi.spyOn(URL, 'revokeObjectURL').mockImplementation(() => undefined);
    vi.spyOn(URL, 'createObjectURL').mockReturnValue('blob:test-svg');
    vi.stubGlobal('Image', class {
      width = 0;
      height = 0;
      // Chromium assigns a viewBox-only SVG a 150px-tall natural box whose
      // width preserves the viewBox ratio (10:6 => 250:150).
      naturalWidth = 250;
      naturalHeight = 150;
      onload: (() => void) | null = null;
      onerror: (() => void) | null = null;
      decode = vi.fn(async () => undefined);
      set src(_value: string) { queueMicrotask(() => this.onload?.()); }
    });
    vi.stubGlobal('OffscreenCanvas', class {
      constructor(readonly width: number, readonly height: number) {}
      getContext() { return { drawImage }; }
      transferToImageBitmap() { return bitmap; }
    });

    try {
      await expect(decodeSvgBlobOnMainThread(
        new Blob(['<svg viewBox="0 0 10 6"/>'], { type: 'image/svg+xml' }),
        { targetWidthPx: 400, targetHeightPx: 240 },
      )).resolves.toBe(bitmap);
      expect(drawImage).toHaveBeenCalledWith(expect.anything(), 0, 0, 400, 240);
      expect(revokeObjectURL).toHaveBeenCalledWith('blob:test-svg');
    } finally {
      vi.restoreAllMocks();
      vi.unstubAllGlobals();
    }
  });

  it('keeps every pixel of a size at the pixel limit', () => {
    expect(boundedSvgRasterSize(1280, 720, 1280 * 720)).toEqual({ width: 1280, height: 720 });
  });

  it.each([
    // [natural size, target, limit, decoded grid, the drawing's own surface before it is stretched]
    ['a square drawing on a 4:3 box', [150, 150], [1920, 1440], 1920 * 1440, [1920, 1440], [1920, 1920]],
    ['a 16:9 viewBox, which the browser rounds to 267 x 150', [267, 150], [3840, 2160], 3840 * 2160, [3840, 2160]],
    ['a flat strip in a stretched box', [300, 3], [1000, 3000], 3_000_000, [1000, 3000], [32767, 327]],
    ['no room for a second surface', [150, 150], [7000, 4000], 28_000_000, [5291, 5291]],
    ['room for the whole drawing', [150, 150], [1920, 1440], 1920 * 1920, [1920, 1920]],
    ['a limit below the box', [150, 150], [1920, 1440], 1_000_000, [1000, 1000]],
    ['a limit that the drawing fills', [640, 360], [2560, 1440], 1280 * 720, [1280, 720]],
  ] as const)('keeps every axis of the box within a pixel limit: %s', async (_name, natural, target, maxPixels, grid, own?: readonly [number, number]) => {
    const drawn: unknown[] = [];
    vi.spyOn(URL, 'revokeObjectURL').mockImplementation(() => undefined);
    vi.spyOn(URL, 'createObjectURL').mockReturnValue('blob:limited-svg');
    vi.stubGlobal('Image', class {
      naturalWidth = natural[0];
      naturalHeight = natural[1];
      onload: (() => void) | null = null;
      set src(_value: string) { queueMicrotask(() => this.onload?.()); }
    });
    vi.stubGlobal('OffscreenCanvas', class {
      constructor(readonly width: number, readonly height: number) {}
      getContext() {
        return { drawImage: (source: object, ...at: number[]) => drawn.push(['naturalWidth' in source, ...at]) };
      }
      transferToImageBitmap() { return { width: this.width, height: this.height, close() {} }; }
    });
    try {
      const bitmap = await decodeSvgBlobOnMainThread(new Blob(['<svg/>']), {
        targetWidthPx: target[0], targetHeightPx: target[1], maxPixels,
      });
      expect([bitmap.width, bitmap.height]).toEqual(grid);
      // Only a canvas is stretched: Firefox keeps the shape of an SVG.
      expect(drawn).toEqual([[true, 0, 0, ...(own ?? grid)], ...(own ? [[false, 0, 0, ...grid]] : [])]);
    } finally {
      vi.restoreAllMocks();
      vi.unstubAllGlobals();
    }
  });

  it('covers a one-axis target while preserving the SVG intrinsic aspect ratio', async () => {
    const drawImage = vi.fn();
    const bitmap = { width: 80, height: 40, close: vi.fn() } as unknown as ImageBitmap;
    vi.spyOn(URL, 'revokeObjectURL').mockImplementation(() => undefined);
    vi.spyOn(URL, 'createObjectURL').mockReturnValue('blob:one-axis-svg');
    vi.stubGlobal('Image', class {
      width = 0;
      height = 0;
      naturalWidth = 300;
      naturalHeight = 150;
      onload: (() => void) | null = null;
      onerror: (() => void) | null = null;
      decode = vi.fn(async () => undefined);
      set src(_value: string) { queueMicrotask(() => this.onload?.()); }
    });
    vi.stubGlobal('OffscreenCanvas', class {
      constructor(readonly width: number, readonly height: number) {}
      getContext() { return { drawImage }; }
      transferToImageBitmap() { return bitmap; }
    });

    try {
      await expect(decodeSvgBlobOnMainThread(
        new Blob(['<svg viewBox="0 0 16 8"/>'], { type: 'image/svg+xml' }),
        { targetHeightPx: 40 },
      )).resolves.toBe(bitmap);
      expect(drawImage).toHaveBeenCalledWith(expect.anything(), 0, 0, 80, 40);
    } finally {
      vi.restoreAllMocks();
      vi.unstubAllGlobals();
    }
  });

  it('covers mismatched target axes without distorting the SVG source grid', async () => {
    const drawImage = vi.fn();
    const bitmap = { width: 480, height: 240, close: vi.fn() } as unknown as ImageBitmap;
    vi.spyOn(URL, 'revokeObjectURL').mockImplementation(() => undefined);
    vi.spyOn(URL, 'createObjectURL').mockReturnValue('blob:coverage-svg');
    vi.stubGlobal('Image', class {
      width = 0;
      height = 0;
      naturalWidth = 300;
      naturalHeight = 150;
      onload: (() => void) | null = null;
      onerror: (() => void) | null = null;
      decode = vi.fn(async () => undefined);
      set src(_value: string) { queueMicrotask(() => this.onload?.()); }
    });
    vi.stubGlobal('OffscreenCanvas', class {
      constructor(readonly width: number, readonly height: number) {}
      getContext() { return { drawImage }; }
      transferToImageBitmap() { return bitmap; }
    });

    try {
      await expect(decodeSvgBlobOnMainThread(
        new Blob(['<svg viewBox="0 0 16 8"/>'], { type: 'image/svg+xml' }),
        { targetWidthPx: 400, targetHeightPx: 240 },
      )).resolves.toBe(bitmap);
      expect(drawImage).toHaveBeenCalledWith(expect.anything(), 0, 0, 480, 240);

      await decodeSvgBlobOnMainThread(
        new Blob(['<svg viewBox="0 0 16 8"/>'], { type: 'image/svg+xml' }),
        { targetWidthPx: 400, targetHeightPx: 240, maxPixels: 20_500 },
      );
      expect(drawImage).toHaveBeenLastCalledWith(expect.anything(), 0, 0, 202, 101);
    } finally {
      vi.restoreAllMocks();
      vi.unstubAllGlobals();
    }
  });
});
