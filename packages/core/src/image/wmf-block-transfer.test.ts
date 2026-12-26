import { afterEach, describe, expect, it, vi } from 'vitest';
import { playWmf } from './wmf.js';

const u16 = (value: number) => [value & 0xff, (value >>> 8) & 0xff];
const u32 = (value: number) => [...u16(value & 0xffff), ...u16(value >>> 16)];
const words = (...values: number[]) => values.flatMap(u16);

function record(fn: number, params: number[]): number[] {
  return [...u32(3 + params.length / 2), ...u16(fn), ...params];
}

const picture = (...records: number[][]) => new Uint8Array([
  ...u16(1), ...u16(9), ...u16(0x300), ...u32(0), ...u16(8), ...u32(0), ...u16(0),
  ...record(0x020b, words(0, 0)), ...record(0x020c, words(100, 200)), ...records.flat(), ...record(0, []),
]);

const greenBrush = [record(0x02fc, [...u16(0), ...u32(0x0000ff00), ...u16(0)]), record(0x012d, u16(0))];
const PATCOPY = 0x00f00021;
const SRCCOPY = 0x00cc0020;

const dib = (width: number, height: number, bitCount: number, bits: number[]) => [
  ...u32(40), ...u32(width), ...u32(height), ...u16(1), ...u16(bitCount), ...u32(0), ...u32(bits.length),
  ...u32(0), ...u32(0), ...u32(0), ...u32(0), ...bits,
];
/** A 1x1 24-bit packed DIB. */
const pixel = dib(1, 1, 24, [1, 2, 3, 0]);

let decoded: number[][] = [];
/** Canvases that keep the pixels put on them. */
function stubCanvas(): void {
  decoded = [];
  vi.stubGlobal('OffscreenCanvas', class {
    getContext() {
      return {
        createImageData: (w: number, h: number) => ({ data: new Uint8ClampedArray(w * h * 4) }),
        putImageData: (image: { data: Uint8ClampedArray }) => { decoded.push([...image.data]); },
      };
    }
  });
}

function play(bytes: Uint8Array, pattern?: object) {
  const calls: unknown[][] = [];
  const target: Record<string, unknown> = {};
  for (const op of ['fillRect', 'fillText', 'clip', 'rect', 'save', 'restore', 'drawImage', 'fill']) {
    target[op] = (...args: unknown[]) => { calls.push(op === 'fillRect' || op === 'fill' ? [op, target.fillStyle, ...args]
      : op === 'drawImage' ? [op, target.imageSmoothingEnabled, ...args.slice(1)] : [op, ...args]); };
  }
  target.createPattern = () => pattern;
  target.measureText = (text: string) => ({ width: text.length * 5, fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2 });
  const ctx = new Proxy(target, { get: (t, p) => Reflect.get(t, p) ?? (() => undefined) }) as unknown as CanvasRenderingContext2D;
  let unsupported: readonly string[] = [];
  const drew = playWmf(bytes, ctx, 400, 200, (records) => { unsupported = records; });
  return { calls, drew, unsupported, fills: calls.filter((call) => call[0] === 'fillRect') };
}

afterEach(() => vi.unstubAllGlobals());

describe('WMF block transfers', () => {
  it('fills the rectangle of META_PATBLT with the selected brush', () => {
    // Height, Width, YLeft, XLeft
    const { drew, fills } = play(picture(...greenBrush, record(0x061d, [...u32(PATCOPY), ...words(10, 60, 5, 20)])));
    expect(drew).toBe(true);
    expect(fills).toEqual([['fillRect', '#00ff00', 40, 10, 120, 20]]);
  });

  it('reads a META_DIBBITBLT without a bitmap past its reserved word', () => {
    // YSrc, XSrc, Reserved, Height, Width, YDest, XDest
    const { fills } = play(picture(...greenBrush, record(0x0940, [...u32(PATCOPY), ...words(0, 0, 0, 29, 152, 15, 1)])));
    expect(fills).toEqual([['fillRect', '#00ff00', 2, 30, 304, 58]]);
  });

  it('draws the bitmap of META_DIBBITBLT and META_DIBSTRETCHBLT into the destination, enlarged without smoothing', () => {
    stubCanvas();
    const { calls, drew } = play(picture(
      record(0x0940, [...u32(SRCCOPY), ...words(0, 0, 10, 20, 30, 40), ...pixel]),
      record(0x0b41, [...u32(SRCCOPY), ...words(1, 1, 0, 0, 98, 191, 0, 2), ...pixel]),
    ));
    expect(drew).toBe(true);
    expect(calls.filter((call) => call[0] === 'drawImage').map((call) => call.slice(1)))
      .toEqual([[false, 0, 0, 20, 10, 80, 60, 40, 20], [false, 0, 0, 1, 1, 4, 0, 382, 196]]);
  });

  it('smooths a bitmap enlarged by less than two', () => {
    stubCanvas();
    // Two canvas pixels for a unit. Source height and width, then destination.
    const bitmap = dib(20, 20, 1, new Array(4 * 20 + 8).fill(0));
    const smoothed = (...sizes: number[][]) => play(picture(...sizes.map(([sh, sw, height, width]) => (
      record(0x0b41, [...u32(SRCCOPY), ...words(sh!, sw!, 0, 0, height!, width!, 0, 0), ...bitmap])))))
      .calls.filter((call) => call[0] === 'drawImage').map((call) => call[1]);
    expect(smoothed([10, 10, 9, 9], [10, 10, 10, 10], [20, 10, 19, 20], [10, 20, 4, 20])).toEqual([true, false, true, true]);
    // Bands of one picture, whose heights are rounded, are drawn alike.
    expect(smoothed([7, 20, 7, 20], [7, 20, 6, 20], [6, 20, 7, 20])).toEqual([false, false, false]);
    expect(smoothed([7, 20, 7, 19], [7, 20, 6, 19], [6, 20, 7, 19])).toEqual([true, true, true]);
  });

  it('copies only the source rectangle of the bitmap', () => {
    stubCanvas();
    const bitmap = dib(100, 100, 1, new Array(16 * 100 + 8).fill(0));
    const { calls } = play(picture(
      record(0x0940, [...u32(SRCCOPY), ...words(50, 40, 10, 20, 0, 0), ...bitmap]),
      record(0x0b41, [...u32(SRCCOPY), ...words(12, 11, 50, 40, 100, 100, 0, 0), ...bitmap]),
    ));
    expect(calls.filter((call) => call[0] === 'drawImage').map((call) => call.slice(2, 6)))
      .toEqual([[40, 50, 20, 10], [40, 50, 11, 12]]);
  });

  it('reads a bitmap of 16 bits per pixel, and reports one it cannot read', () => {
    stubCanvas();
    const { drew } = play(picture(record(0x0b41, [...u32(SRCCOPY), ...words(1, 2, 0, 0, 10, 10, 0, 0), ...dib(2, 1, 16, words(0x7c1f, 0x03e0))])));
    expect(drew).toBe(true);
    expect(decoded).toEqual([[255, 0, 255, 255, 0, 255, 0, 255]]);
    expect(play(picture(record(0x0b41, [...u32(SRCCOPY), ...words(1, 2, 0, 0, 10, 10, 0, 0), ...dib(2, 1, 7, words(0, 0))]))))
      .toMatchObject({ drew: false, unsupported: ['WMF bitmap (unsupported format or size)'] });
  });

  it('leaves out only the record of a bitmap past the size limits', () => {
    const { fills, unsupported } = play(picture(
      record(0x0940, [...u32(SRCCOPY), ...words(0, 0, 10, 10, 0, 0), ...dib(40000, 1, 1, new Array(5000 + 8).fill(0))]),
      ...greenBrush, record(0x061d, [...u32(PATCOPY), ...words(10, 10, 0, 0)]),
    ));
    expect(unsupported).toEqual(['WMF bitmap (unsupported format or size)']);
    expect(fills).toHaveLength(1);
  });

  it('paints nothing for D, and reports an operation it cannot combine', () => {
    expect(play(picture(...greenBrush, record(0x0940, [...u32(0x00aa0029), ...words(0, 0, 0, 10, 10, 0, 0)]))))
      .toMatchObject({ drew: false, unsupported: [], fills: [] });
    expect(play(picture(record(0x0b41, [...u32(0x00ee0086), ...words(1, 1, 0, 0, 10, 10, 0, 0), ...pixel]))))
      .toMatchObject({ drew: false, unsupported: ['WMF block transfer (unsupported raster operation)'] });
  });
});

describe('WMF pattern brushes', () => {
  const setTransform = vi.fn();
  const PATTERN = { setTransform };
  const fillAll = [record(0x061d, [...u32(PATCOPY), ...words(10, 10, 0, 0)]), record(0x041b, words(20, 20, 0, 0))];

  it('fills with the bitmap of META_DIBCREATEPATTERNBRUSH, not with the brush before it', () => {
    stubCanvas();
    const { fills, calls, unsupported } = play(picture(
      ...greenBrush, record(0x0142, [...words(5, 0), ...pixel]), record(0x012d, u16(1)), ...fillAll,
    ), PATTERN);
    expect(unsupported).toEqual([]);
    expect(fills.map((call) => call[1])).toEqual([PATTERN]);
    expect(calls.filter((call) => call[0] === 'fill').map((call) => call[1])).toEqual([PATTERN]);
    expect(decoded).toEqual([[3, 2, 1, 255]]);
    // One pixel of the pattern is one logical unit, here 2 x 2 px.
    expect(setTransform).toHaveBeenLastCalledWith({ a: 2, b: 0, c: 0, d: 2, e: 0, f: 0 });
  });

  it.each([
    ['META_CREATEPATTERNBRUSH', record(0x01f9, new Array(34).fill(0))],
    ['a META_DIBCREATEPATTERNBRUSH without a readable bitmap', record(0x0142, words(5, 0))],
  ])('fills nothing for %s, and reports it', (_name, brush) => {
    const { fills, calls, unsupported } = play(picture(...greenBrush, brush, record(0x012d, u16(1)), ...fillAll));
    expect(fills).toEqual([]);
    expect(calls.filter((call) => call[0] === 'fill')).toEqual([]);
    expect(unsupported).toContain('WMF pattern brush (unreadable bitmap)');
  });
});

describe('WMF converted from an EMF', () => {
  it('ignores the embedded EMF and plays the records of the WMF', () => {
    const comment = [...u32(0x43464d57), ...u32(1), ...u32(0x00010000)];
    const { calls, unsupported } = play(picture(
      record(0x0626, [...u16(15), ...u16(comment.length), ...comment]),
      record(0x02fb, [...words(-12, 0, 0, 0, 400), 0, 0, 0, 0, 0, 0, 0, 0, 65, 114, 105, 97, 108, 0]),
      record(0x012d, u16(0)),
      record(0x0a32, [...words(20, 10, 2, 0), 72, 105]),
    ));
    expect(unsupported).toEqual([]);
    expect(calls.some((call) => call[0] === 'fillText')).toBe(true);
  });

  it('removes the clip when META_SELECTCLIPREGION names no region (index 0)', () => {
    const { calls, unsupported, fills } = play(picture(
      ...greenBrush,
      record(0x0416, words(10, 10, 0, 0)),
      record(0x012c, u16(0)),
      record(0x061d, [...u32(PATCOPY), ...words(50, 50, 50, 50)]),
    ));
    expect(unsupported).toEqual([]);
    expect(fills).toHaveLength(1);
    expect(calls.filter((call) => call[0] === 'rect')).toEqual([['rect', 0, 0, 400, 200]]);
  });
});
