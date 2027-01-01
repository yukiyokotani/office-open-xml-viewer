import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { OoxmlDecodedImageLimitError, isOoxmlDecodedImageLimitError, metafile } from '../../../src/metafile';
import { installImageBitmapShim, installOffscreenCanvasShim, type NodeCanvasFactory } from './render.ts';
import { loadSkiaForTests } from './test-imports';

// The stand-alone metafile entry in Node: the documented setup is a canvas
// package behind the two shims, whose bitmap is that package's canvas.
const skia = await loadSkiaForTests();
const { Canvas, loadImage } = (skia ?? {}) as typeof import('skia-canvas');

const le = (size: 2 | 4, ...values: number[]) => values.flatMap(v =>
  size === 2 ? [v & 255, (v >> 8) & 255] : [v & 255, (v >> 8) & 255, (v >> 16) & 255, (v >>> 24) & 255]);

// WMF: a red brush and a 100×100 window.
const wmfRecord = (fn: number, ...params: number[]) => [...le(4, 3 + params.length), ...le(2, fn, ...params)];
const wmfRectangle = (right: number, bottom: number) => wmfRecord(0x041b, bottom, right, 0, 0);
const wmf = (...records: number[][]) => new Uint8Array([
  ...le(2, 1, 9, 0x300), ...le(4, 0), ...le(2, 1), ...le(4, 0), ...le(2, 0),
  ...wmfRecord(0x020c, 100, 100), // SETWINDOWEXT y, x
  ...wmfRecord(0x02fc, 0, 0xff, 0, 0), // CREATEBRUSHINDIRECT solid red
  ...wmfRecord(0x012d, 0), // SELECTOBJECT
  ...records.flat(),
  ...wmfRecord(0),
]);

// EMF: a 10 mm square frame on a 10 px/mm reference device, so device units
// 0..100 fill the frame.
const emfRecord = (type: number, ...data: number[]) => [...le(4, type, 8 + data.length * 4), ...le(4, ...data)];
const emf = (...records: number[][]) => new Uint8Array([
  ...emfRecord(1, 0, 0, 100, 100, 0, 0, 1000, 1000, 0x464d4520, 0x10000, 0, 0, 0, 0, 0, 0, 1000, 1000, 100, 100),
  ...records.flat(),
  ...emfRecord(14, 0, 0, 20), // EOF
]);
/** A blue rectangle without outline from the frame's corner. */
const emfRectangle = (right: number, bottom: number) => [
  ...emfRecord(39, 1, 0, 0xff0000, 0), // CREATEBRUSHINDIRECT ih=1 solid blue
  ...emfRecord(37, 1), // SELECTOBJECT
  ...emfRecord(37, 0x80000008), // SELECTOBJECT NULL_PEN
  ...emfRecord(43, 0, 0, right, bottom), // RECTANGLE
];

// EMF+ ([MS-EMFPLUS]) records in one EMR_COMMENT.
const f32 = (...values: number[]) => [...new Uint8Array(new Float32Array(values).buffer)];
const plusRecord = (type: number, flags: number, data: number[] = []) =>
  [...le(2, type, flags), ...le(4, 12 + data.length, data.length), ...data];
const plusComment = (...records: number[][]) => {
  const payload = records.flat();
  return [...le(4, 70, 16 + payload.length, 4 + payload.length, 0x2b464d45), ...payload];
};
/** Clear to transparent, then a 1×1 opaque green bitmap over the left half. */
const emfPlus = () => emf(plusComment(
  plusRecord(0x4001, 0, le(4, 0xdbc01002, 1, 96, 96)),
  plusRecord(0x4009, 0, le(4, 0x00ffffff)),
  plusRecord(0x4008, 0x0800, le(4, 0xdbc01002, 0, 0, 0xffffffff, 0, 0)),
  plusRecord(0x4008, 0x0501, le(4, 0xdbc01002, 1, 1, 1, 4, 0x0026200a, 0, 0xff00ff00)),
  plusRecord(0x401a, 0x0001, [...le(4, 0, 2), ...f32(0, 0, 1, 1), ...f32(0, 0, 50, 100)]),
));

type SkiaCanvas = InstanceType<typeof Canvas>;
/** The shims return the factory's own canvas as the bitmap. */
const asCanvas = (bitmap: ImageBitmap | null) => bitmap as unknown as SkiaCanvas;
const pixel = (canvas: SkiaCanvas, x: number, y: number) => Array.from(canvas.getContext('2d').getImageData(x, y, 1, 1).data);

describe.skipIf(!skia)('@silurus/ooxml/metafile in Node', () => {
  let created: SkiaCanvas[] = [];
  let restore: (() => void)[] = [];
  beforeEach(() => {
    created = [];
    const factory = {
      createCanvas: (width: number, height: number) => {
        const canvas = new Canvas(width, height);
        created.push(canvas);
        return canvas;
      },
      loadImage: (data: ArrayBuffer | Uint8Array) => loadImage(Buffer.from(data as Uint8Array)),
    } as unknown as NodeCanvasFactory;
    restore = [installOffscreenCanvasShim(factory), installImageBitmapShim(factory)];
  });
  afterEach(() => restore.forEach((undo) => undo()));

  // Each picture draws far outside its frame, to the right and below.
  it.each([
    ['WMF', wmf(wmfRectangle(300, 300)), [255, 0, 0, 255]],
    ['EMF', emf(emfRectangle(300, 300)), [0, 0, 255, 255]],
  ] as const)('renders a %s at the requested size and no larger', async (_, bytes, color) => {
    const result = asCanvas(await metafile.render(bytes, { targetWidthPx: 40, targetHeightPx: 20 }));
    expect([result.width, result.height]).toEqual([40, 20]);
    expect(pixel(result, 0, 0)).toEqual(color);
    expect(pixel(result, 39, 19)).toEqual(color);
  });

  it('renders the EMF+ part of a picture on a transparent background', async () => {
    const result = asCanvas(await metafile.render(emfPlus(), { targetWidthPx: 40 }));
    expect([result.width, result.height]).toEqual([40, 40]);
    expect(pixel(result, 10, 20)).toEqual([0, 255, 0, 255]);
    expect(pixel(result, 30, 20)).toEqual([0, 0, 0, 0]);
  });

  it('uses the size the file states without options', async () => {
    // 10 mm is 37.8 px at 96 px per inch.
    const result = asCanvas(await metafile.render(emf(emfRectangle(100, 100))));
    expect([result.width, result.height]).toEqual([38, 38]);
  });

  it('gives every picture a canvas of its own, also after one that throws', async () => {
    const first = asCanvas(await metafile.render(wmf(wmfRectangle(100, 100)), { targetWidthPx: 20 }));
    // A LINETO whose stroke fails in the canvas implementation.
    const line = wmf(wmfRecord(0x02fa, 0, 1, 0, 0, 0), wmfRecord(0x012d, 1), wmfRecord(0x0214, 0, 0), wmfRecord(0x0213, 50, 50));
    const createCanvas = globalThis.OffscreenCanvas;
    globalThis.OffscreenCanvas = class {
      constructor(width: number, height: number) {
        const canvas = new createCanvas(width, height);
        (canvas.getContext('2d') as OffscreenCanvasRenderingContext2D).stroke = () => { throw new Error('host failure'); };
        return canvas;
      }
    } as unknown as typeof OffscreenCanvas;
    try {
      await expect(metafile.render(line, { targetWidthPx: 20 })).rejects.toThrow('host failure');
    } finally {
      globalThis.OffscreenCanvas = createCanvas;
    }
    const cleared = asCanvas(await metafile.render(emfPlus(), { targetWidthPx: 20 }));
    expect(new Set([first, cleared]).size).toBe(2);
    expect(created).toContain(first);
    // Neither the failure nor the EMF+ clear reached the first picture.
    expect(pixel(first, 15, 10)).toEqual([255, 0, 0, 255]);
    expect(pixel(cleared, 15, 10)).toEqual([0, 0, 0, 0]);
  });

  it('gives the canvas a close() that frees nothing', async () => {
    const bitmap = await metafile.render(wmf(wmfRectangle(100, 100)), { targetWidthPx: 20 });
    bitmap!.close();
    expect([bitmap!.width, bitmap!.height]).toEqual([20, 20]);
    expect(pixel(asCanvas(bitmap), 10, 10)).toEqual([255, 0, 0, 255]);
  });

  it('keeps the close() of a real bitmap', async () => {
    const close = vi.fn();
    vi.stubGlobal('createImageBitmap', async () => ({ width: 1, height: 1, close }));
    try {
      (await metafile.render(wmf(wmfRectangle(100, 100))))!.close();
    } finally {
      vi.unstubAllGlobals();
    }
    expect(close).toHaveBeenCalledOnce();
  });

  it('returns null for other bytes and for a picture that draws nothing', async () => {
    expect(await metafile.render(new Uint8Array([0x89, 0x50, 0x4e, 0x47]))).toBeNull();
    expect(await metafile.render(wmf())).toBeNull();
    expect(await metafile.render(emf())).toBeNull();
  });

  it('rejects a picture beyond a processing limit with the error of the entry', async () => {
    const points = 0x100001;
    const blank = emf();
    const eof = blank.length - 20;
    const file = new Uint8Array(blank.length + 28 + points * 4);
    file.set(blank.subarray(0, eof));
    file.set(le(4, 86, 28 + points * 4, 0, 0, 100, 100, points), eof); // POLYGON16
    file.set(blank.subarray(eof), file.length - 20);
    const error = await metafile.render(file, { targetWidthPx: 20 }).catch((reason: unknown) => reason);
    expect(error).toBeInstanceOf(OoxmlDecodedImageLimitError);
    expect(isOoxmlDecodedImageLimitError(error)).toBe(true);
    expect(error).toMatchObject({ metric: 'metafile-record-points', observed: points });
  });
});
