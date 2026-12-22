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

// EMF+ ([MS-EMFPLUS]) records in one EMR_COMMENT.
const f32 = (...values: number[]) => [...new Uint8Array(new Float32Array(values).buffer)];
const plusRecord = (type: number, flags: number, data: number[] = []) =>
  [...le(2, type, flags), ...le(4, 12 + data.length, data.length), ...data];
const plusComment = (...records: number[][]) => {
  const payload = records.flat();
  return [...le(4, 70, 16 + payload.length, 4 + payload.length, 0x2b464d45), ...payload];
};
const plusHeader = (dual: boolean) => plusRecord(0x4001, dual ? 1 : 0, le(4, 0xdbc01002, 1, 96, 96));
const plusClear = (argb: number) => plusRecord(0x4009, 0, le(4, argb));
const plusSourceCopy = plusRecord(0x4023, 1);
/** Image attributes, a 1×1 transparent ARGB bitmap and its DrawImage over the picture. */
const plusTransparentImage = [
  ...plusRecord(0x4008, 0x0800, le(4, 0xdbc01002, 0, 0, 0xffffffff, 0, 0)),
  ...plusRecord(0x4008, 0x0501, le(4, 0xdbc01002, 1, 1, 1, 4, 0x0026200a, 0, 0)),
  ...plusRecord(0x401a, 0x0001, [...le(4, 0, 2), ...f32(0, 0, 1, 1), ...f32(0, 0, 100, 100)]),
];
/** An EMF of the frame above whose records are given in full. */
const emfOf = (...records: number[][]) => new Uint8Array([
  ...emfRecord(1, 0, 0, 100, 100, 0, 0, 1000, 1000, 0x464d4520, 0x10000, 0, 0, 0, 0, 0, 0, 1000, 1000, 100, 100),
  ...records.flat(),
  ...emfRecord(14, 0, 0, 20),
]);

// The skia-canvas context is passed as it is typed: MetafileContext2D must
// accept a Node canvas package's own declarations.
function canvas(background?: string) {
  const ctx = new Canvas(60, 30).getContext('2d');
  if (background) {
    ctx.fillStyle = background;
    ctx.fillRect(0, 0, 60, 30);
  }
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

  it.each([
    ['WMF', wmf(wmfRecord(0x041b, 300, 300, 0, 0)), [255, 0, 0, 255]],
    ['EMF', emf(emfRecord(43, 0, 0, 300, 300)), [0, 0, 255, 255]],
    ['EMF+', emfOf(plusComment(plusHeader(false), plusClear(0xff0000ff), plusTransparentImage)), [0, 0, 255, 255]],
  ] as const)('keeps %s content that leaves the picture inside the rectangle', (_, bytes, color) => {
    const { ctx, pixel } = canvas();
    ctx.translate(5, 0);
    playMetafile(bytes, ctx, 40, 20);
    expect(pixel(44, 19)).toEqual(color);
    for (const [x, y] of [[4, 5], [45, 5], [50, 25], [20, 20]]) expect(pixel(x, y)).toEqual([0, 0, 0, 0]);
  });

  it('leaves the canvas as it is when an EMF+ picture clears to transparent and draws nothing', () => {
    // Without a canvas shim the bitmap cannot be copied, so nothing paints.
    const { ctx, pixel } = canvas('#ff0000');
    const reports: (readonly string[])[] = [];
    const picture = emfOf(plusComment(plusHeader(false), plusClear(0x00ffffff), plusSourceCopy, plusTransparentImage));
    expect(playMetafile(picture, ctx, 40, 20, { onUnsupported: (r) => reports.push(r) })).toBe(false);
    expect(reports).toEqual([['EMF+ DrawImage (the bitmap could not be drawn)']]);
    expect(pixel(5, 5)).toEqual([255, 0, 0, 255]);
  });

  it('paints an EMF+ clear colour over the canvas and reports it as drawn', () => {
    const { ctx, pixel } = canvas('#ff0000');
    expect(playMetafile(emfOf(plusComment(plusHeader(false), plusClear(0xff00ff00), plusTransparentImage)), ctx, 40, 20)).toBe(true);
    expect(pixel(5, 5)).toEqual([0, 255, 0, 255]);
    expect(pixel(50, 5)).toEqual([255, 0, 0, 255]);
  });

  it('erases nothing when a dual EMF falls back to its GDI drawing', () => {
    const dual = (clear: number, ...gdi: number[][]) =>
      emfOf(plusComment(plusHeader(true), plusClear(clear), plusTransparentImage), ...gdi);
    // Blue GDI rectangle over the left half.
    const gdi = [emfRecord(39, 1, 0, 0xff0000, 0), emfRecord(37, 1), emfRecord(37, 0x80000008), emfRecord(43, 0, 0, 50, 100)];
    const first = canvas('#ff0000');
    expect(playMetafile(dual(0, ...gdi), first.ctx, 40, 20)).toBe(true);
    expect(first.pixel(5, 5)).toEqual([0, 0, 255, 255]);
    expect(first.pixel(30, 5)).toEqual([255, 0, 0, 255]);
    // The GDI part draws nothing: what the EMF+ part painted decides.
    const second = canvas('#ff0000');
    expect(playMetafile(dual(0), second.ctx, 40, 20)).toBe(false);
    expect(second.pixel(5, 5)).toEqual([255, 0, 0, 255]);
    expect(playMetafile(dual(0xff00ff00), second.ctx, 40, 20)).toBe(true);
    expect(second.pixel(5, 5)).toEqual([0, 255, 0, 255]);
  });

  it('restores the context when the canvas throws during playback', () => {
    // WMF LINETO strokes inside a save of its own.
    const line = wmf(wmfRecord(0x02fa, 0, 1, 0, 0, 0), wmfRecord(0x012d, 1), wmfRecord(0x0214, 0, 0), wmfRecord(0x0213, 50, 50));
    const { ctx } = canvas();
    ctx.lineJoin = 'miter';
    ctx.lineCap = 'butt';
    ctx.stroke = () => { throw new Error('host failure'); };
    expect(() => playMetafile(line, ctx, 40, 20)).toThrow('host failure');
    expect([ctx.lineJoin, ctx.lineCap]).toEqual(['miter', 'butt']);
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
