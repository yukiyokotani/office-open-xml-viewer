import { describe, expect, it } from 'vitest';
import { metafileSize, playMetafile } from '../../../src/metafile';
import { loadSkiaForTests } from './test-imports';

// The stand-alone metafile entry draws onto a Node canvas package's own 2D
// context, with no OffscreenCanvas or ImageBitmap shim installed.
const skia = await loadSkiaForTests();
const { Canvas } = (skia ?? {}) as typeof import('skia-canvas');

const le = (size: 2 | 4, ...values: number[]) => values.flatMap(v =>
  size === 2 ? [v & 255, (v >> 8) & 255] : [v & 255, (v >> 8) & 255, (v >> 16) & 255, (v >>> 24) & 255]);

// WMF: a red brush filling a 100×100 logical rectangle inside a 100×100 window.
const wmfRecord = (fn: number, ...params: number[]) => [...le(4, 3 + params.length), ...le(2, fn, ...params)];
const wmf = (...records: number[][]) => new Uint8Array([
  ...le(2, 1, 9, 0x300), ...le(4, 0), ...le(2, 1), ...le(4, 0), ...le(2, 0),
  ...wmfRecord(0x020c, 100, 100), // SETWINDOWEXT y, x
  ...wmfRecord(0x02fc, 0, 0xff, 0, 0), // CREATEBRUSHINDIRECT solid red
  ...wmfRecord(0x012d, 0), // SELECTOBJECT
  ...records.flat(),
  ...wmfRecord(0x041b, 100, 100, 0, 0), // RECTANGLE bottom, right, top, left
  ...wmfRecord(0),
]);

// EMF: a 10 mm square frame on a 10 px/mm reference device, so device units
// 0..100 fill the frame; a blue brush fills it.
const emfRecord = (type: number, ...data: number[]) => [...le(4, type, 8 + data.length * 4), ...le(4, ...data)];
const emf = (...records: number[][]) => new Uint8Array([
  ...emfRecord(1, 0, 0, 100, 100, 0, 0, 1000, 1000, 0x464d4520, 0x10000, 0, 0, 0, 0, 0, 0, 1000, 1000, 100, 100),
  ...emfRecord(39, 1, 0, 0xff0000, 0), // CREATEBRUSHINDIRECT ih=1 solid blue
  ...emfRecord(37, 1), // SELECTOBJECT
  ...emfRecord(37, 0x80000008), // SELECTOBJECT NULL_PEN
  ...records.flat(),
  ...emfRecord(43, 0, 0, 100, 100), // RECTANGLE
  ...emfRecord(14, 0, 0, 20), // EOF
]);

function canvas() {
  const ctx = new Canvas(60, 30).getContext('2d') as unknown as CanvasRenderingContext2D;
  return { ctx, pixel: (x: number, y: number) => Array.from(ctx.getImageData(x, y, 1, 1).data) };
}

describe.skipIf(!skia)('@silurus/ooxml/metafile on a Node canvas', () => {
  it.each([
    ['WMF', wmf(), [255, 0, 0, 255]],
    ['EMF', emf(), [0, 0, 255, 255]],
  ] as const)('plays a %s onto the requested rectangle at the origin', (_, bytes, color) => {
    const { ctx, pixel } = canvas();
    expect(playMetafile(bytes, ctx, 40, 20)).toBe(true);
    expect(pixel(5, 5)).toEqual(color);
    expect(pixel(35, 15)).toEqual(color);
    expect(pixel(50, 10)).toEqual([0, 0, 0, 0]);
    expect(pixel(20, 25)).toEqual([0, 0, 0, 0]);
  });

  it('sizes the EMF frame for playback', () => {
    // 10 mm = 720/25.4 pt.
    expect(metafileSize(emf())).toEqual({ widthPt: 7200 / 254, heightPt: 7200 / 254 });
  });

  it('reports the content each format left out and restores the context', () => {
    const { ctx } = canvas();
    ctx.fillStyle = '#00ff00';
    ctx.lineJoin = 'miter';
    const reports: (readonly string[])[] = [];
    const onUnsupported = (records: readonly string[]) => reports.push(records);
    // WMF SETMAPMODE 9 is out of range; EMF SETPIXELV is not drawn.
    expect(playMetafile(wmf(wmfRecord(0x0103, 9)), ctx, 40, 20, { onUnsupported })).toBe(true);
    expect(playMetafile(emf(emfRecord(15, 1, 1, 0)), ctx, 40, 20, { onUnsupported })).toBe(true);
    expect(reports).toEqual([['META_SETMAPMODE invalid mode'], ['EMR_SETPIXELV']]);
    expect([ctx.fillStyle, ctx.lineJoin, ctx.getTransform().isIdentity]).toEqual(['#00ff00', 'miter', true]);
  });

  it('draws nothing for other bytes or an empty target', () => {
    const { ctx, pixel } = canvas();
    expect(playMetafile(new Uint8Array([0x89, 0x50, 0x4e, 0x47]), ctx, 40, 20)).toBe(false);
    expect(playMetafile(wmf(), ctx, 0, 20)).toBe(false);
    expect(playMetafile(emf(), ctx, Number.NaN, 20)).toBe(false);
    expect(pixel(5, 5)).toEqual([0, 0, 0, 0]);
  });
});
