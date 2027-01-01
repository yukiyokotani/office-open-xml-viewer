import { afterEach, describe, expect, it, vi } from 'vitest';
import { SENTINEL_FAMILIES } from '../fonts/route-sentinels.js';
import { metafileSize, metafileTarget, renderMetafileToBitmap } from './metafile.js';
import { MAX_RASTER_DIMENSION, MAX_RASTER_PIXELS } from './pixel-budget.js';

const bytes = (...values: [kind: 'u16' | 'i16' | 'u32' | 'i32', value: number][]) => {
  const out = new DataView(new ArrayBuffer(values.reduce((n, [k]) => n + (k.endsWith('16') ? 2 : 4), 0)));
  let at = 0;
  for (const [kind, value] of values) {
    if (kind.endsWith('16')) { out.setUint16(at, value & 0xffff, true); at += 2; }
    else { out.setUint32(at, value >>> 0, true); at += 4; }
  }
  return new Uint8Array(out.buffer);
};
const concat = (...parts: Uint8Array[]) => {
  const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
  let at = 0;
  for (const p of parts) { out.set(p, at); at += p.length; }
  return out;
};

/** ENHMETAHEADER ([MS-EMF] 2.2.9) with rclFrame in .01 mm. */
function emf(frame: [number, number, number, number]): Uint8Array {
  return bytes(
    ['u32', 1], ['u32', 88],
    ['i32', 0], ['i32', 0], ['i32', 100], ['i32', 100], // rclBounds
    ['i32', frame[0]], ['i32', frame[1]], ['i32', frame[2]], ['i32', frame[3]], // rclFrame
    ['u32', 0x464d4520], ['u32', 0x10000], ['u32', 88], ['u32', 1],
    ['u16', 0], ['u16', 0], ['u32', 0], ['u32', 0], ['u32', 0],
    ['i32', 1920], ['i32', 1080], ['i32', 508], ['i32', 286],
  );
}

const standardWmfHeader = bytes(['u16', 1], ['u16', 9], ['u16', 0x300], ['u32', 0], ['u16', 1], ['u32', 0], ['u16', 0]);
const wmfRecord = (fn: number, ...params: number[]) =>
  bytes(['u32', 3 + params.length], ['u16', fn], ...params.map((p): ['i16', number] => ['i16', p]));
const setMapMode = (mode: number) => wmfRecord(0x0103, mode);
const setWindowExt = (x: number, y: number) => wmfRecord(0x020c, y, x);
const eof = wmfRecord(0);

/** META_PLACEABLE ([MS-WMF] 2.3.2.3) followed by the standard header. */
function placeable(box: [number, number, number, number], inch: number, ...records: Uint8Array[]): Uint8Array {
  return concat(
    bytes(['u32', 0x9ac6cdd7], ['u16', 0],
      ['i16', box[0]], ['i16', box[1]], ['i16', box[2]], ['i16', box[3]],
      ['u16', inch], ['u32', 0], ['u16', 0]),
    standardWmfHeader, ...records, eof,
  );
}

describe('metafileSize', () => {
  it('reads an EMF picture frame in .01 mm', () => {
    // 25.4 mm × 12.7 mm = 1 in × 0.5 in.
    expect(metafileSize(emf([100, 200, 2640, 1470]))).toEqual({ widthPt: 72, heightPt: 36 });
    expect(metafileSize(emf([0, 0, 0, 1000]))).toBeNull();
  });

  it('reads a placeable WMF bounding box at its logical units per inch', () => {
    // MathType-style: 1440 units per inch, box authored right-to-left.
    expect(metafileSize(placeable([2880, 0, 0, 720], 1440))).toEqual({ widthPt: 144, heightPt: 36 });
  });

  it('falls back to the window extent when a placeable header states no size', () => {
    expect(metafileSize(placeable([0, 0, 100, 100], 0, setWindowExt(192, 96)))).toEqual({ widthPt: 144, heightPt: 72 });
  });

  it('reads a standard WMF window extent at 96 logical units per inch', () => {
    const wmf = concat(standardWmfHeader, setMapMode(8), setWindowExt(-192, 96), setWindowExt(10, 10), eof);
    expect(metafileSize(wmf)).toEqual({ widthPt: 144, heightPt: 72 });
  });

  it('ignores a window extent set under a fixed-unit map mode', () => {
    // MM_TWIPS ignores SETWINDOWEXT ([MS-WMF] 2.1.1.16); the extent read is
    // the one applied after switching back to MM_ANISOTROPIC.
    const wmf = concat(standardWmfHeader, setMapMode(6), setWindowExt(1440, 1440),
      setMapMode(8), setWindowExt(96, 48), eof);
    expect(metafileSize(wmf)).toEqual({ widthPt: 72, heightPt: 36 });
    expect(metafileSize(concat(standardWmfHeader, setMapMode(6), setWindowExt(1440, 1440), eof))).toBeNull();
  });

  it('restores the map mode with the saved device context', () => {
    // The fixed-unit mode set inside SAVEDC/RESTOREDC no longer applies.
    const save = wmfRecord(0x001e);
    const restore = (level: number) => wmfRecord(0x0127, level);
    expect(metafileSize(concat(standardWmfHeader, save, setMapMode(6), restore(-1), setWindowExt(192, 96), eof)))
      .toEqual({ widthPt: 144, heightPt: 72 });
    // Level 1 is the first save; the second one is dropped with it.
    expect(metafileSize(concat(standardWmfHeader, save, setMapMode(6), save, restore(1), setWindowExt(192, 96), eof)))
      .toEqual({ widthPt: 144, heightPt: 72 });
    // An invalid level changes nothing.
    expect(metafileSize(concat(standardWmfHeader, setMapMode(6), restore(-1), setWindowExt(192, 96), eof))).toBeNull();
  });

  it('returns null for an EMF whose header record is short or truncated', () => {
    const whole = emf([0, 0, 2540, 1270]);
    expect(metafileSize(whole)).toEqual({ widthPt: 72, heightPt: 36 });
    expect(metafileSize(whole.slice(0, 44))).toBeNull();
    const short = whole.slice();
    short[4] = 44; // a declared size that ends before the reference device
    expect(metafileSize(short)).toBeNull();
  });

  it('returns null when a WMF states no extent or the bytes are no metafile', () => {
    expect(metafileSize(concat(standardWmfHeader, eof))).toBeNull();
    // A record whose size runs past the end stops the scan.
    expect(metafileSize(concat(standardWmfHeader, bytes(['u32', 1000], ['u16', 0x020c])))).toBeNull();
    expect(metafileSize(new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]))).toBeNull();
  });
});

describe('metafileTarget', () => {
  const wide = emf([0, 0, 2540, 1270]); // 1 in × 0.5 in

  it('takes both requested sides and derives a missing one from the stated proportions', () => {
    expect(metafileTarget(wide, { targetWidthPx: 300, targetHeightPx: 300 })).toEqual({ width: 300, height: 300 });
    expect(metafileTarget(wide, { targetWidthPx: 300 })).toEqual({ width: 300, height: 150 });
    expect(metafileTarget(wide, { targetHeightPx: 300 })).toEqual({ width: 600, height: 300 });
  });

  it('uses the stated size at 96 pixels per inch without a request', () => {
    expect(metafileTarget(wide)).toEqual({ width: 96, height: 48 });
    expect(metafileTarget(wide, { targetWidthPx: undefined, targetHeightPx: undefined })).toEqual({ width: 96, height: 48 });
  });

  it('rejects a target size that is not a positive finite number', async () => {
    for (const value of [0, -5, Number.NaN, Number.POSITIVE_INFINITY]) {
      for (const [name, options] of [
        ['targetWidthPx', { targetWidthPx: value, targetHeightPx: 24 }],
        ['targetHeightPx', { targetHeightPx: value }],
      ] as const) {
        const error = new RangeError(`Invalid metafile ${name}: expected a positive finite number`);
        expect(() => metafileTarget(wide, options)).toThrow(error);
        await expect(renderMetafileToBitmap(wide, options)).rejects.toThrow(error);
        // Other bytes stay null, as with the TIFF codec.
        await expect(renderMetafileToBitmap(new Uint8Array(64), options)).resolves.toBeNull();
      }
    }
  });

  it('draws a picture that states no size as the square documents use', () => {
    const unsized = concat(standardWmfHeader, eof);
    expect(metafileTarget(unsized)).toEqual({ width: 400, height: 400 });
    expect(metafileTarget(unsized, { targetWidthPx: 50 })).toEqual({ width: 50, height: 50 });
  });

  it('bounds a stated size and a requested size in proportion', () => {
    expect(metafileTarget(emf([0, 0, 2_000_000_000, 1_000_000_000]))).toEqual({ width: 2000, height: 1000 });
    expect(metafileTarget(emf([0, 0, 2_000_000_000, 1]))).toEqual({ width: 2000, height: 1 });
    expect(metafileTarget(wide, { targetWidthPx: 3000 })).toEqual({ width: 3000, height: 1500 });
    const large = metafileTarget(wide, { targetWidthPx: 1e6 });
    expect(large.width * large.height).toBeLessThanOrEqual(MAX_RASTER_PIXELS);
    expect(large.width / large.height).toBeCloseTo(2, 2);
    const flat = metafileTarget(wide, { targetWidthPx: 1e6, targetHeightPx: 10 });
    expect(flat.width).toBeLessThanOrEqual(MAX_RASTER_DIMENSION);
    expect(flat.width).toBeGreaterThan(MAX_RASTER_DIMENSION - 2);
    expect(flat.height).toBe(1);
  });

  it('does not round a size that just fits over the pixel limit', () => {
    // 4000 x 8388.57 pixels fit, 4000 x 8389 do not.
    const { width, height } = metafileTarget(emf([0, 0, 17500, 36700]), { targetWidthPx: 4000 });
    expect({ width, height }).toEqual({ width: 4000, height: 8388 });
    expect(width * height).toBeLessThanOrEqual(MAX_RASTER_PIXELS);
  });
});

describe('renderMetafileToBitmap without a drawing environment', () => {
  afterEach(() => vi.unstubAllGlobals());

  it('tells a missing canvas from bytes that are not a metafile', async () => {
    vi.stubGlobal('OffscreenCanvas', undefined);
    vi.stubGlobal('document', undefined);
    vi.stubGlobal('createImageBitmap', async () => ({}));
    await expect(renderMetafileToBitmap(emf([0, 0, 2540, 1270]))).rejects.toThrow('needs a canvas');
    await expect(renderMetafileToBitmap(new Uint8Array(64))).resolves.toBeNull();
    // A canvas alone is not enough: the result is an ImageBitmap.
    vi.stubGlobal('OffscreenCanvas', class {});
    vi.stubGlobal('createImageBitmap', undefined);
    await expect(renderMetafileToBitmap(emf([0, 0, 2540, 1270]))).rejects.toThrow('needs a canvas');
  });
});

describe('renderMetafileToBitmap with a font set', () => {
  afterEach(() => vi.unstubAllGlobals());

  // An installed `Symbol` without private-use entries passes the metric
  // comparison the players fall back to, so `=` became a missing-glyph box.
  it('gives the players the faces their symbol-font question needs, then removes them', async () => {
    const fonts = new Set<{ family: string }>();
    const whileDrawing: string[][] = [];
    vi.stubGlobal('document', { fonts });
    vi.stubGlobal('FontFace', class {
      constructor(readonly family: string) {}
      async load() { return this; }
    });
    vi.stubGlobal('createImageBitmap', async () => ({}));
    vi.stubGlobal('OffscreenCanvas', class {
      constructor() { whileDrawing.push([...fonts].map((face) => face.family)); }
      getContext() { return null; }
    });
    await renderMetafileToBitmap(placeable([0, 0, 1440, 720], 1440));
    await renderMetafileToBitmap(emf([0, 0, 2540, 1270]));
    expect(whileDrawing).toEqual([SENTINEL_FAMILIES, SENTINEL_FAMILIES]);
    expect(fonts.size).toBe(0);
  });

  it('draws the bytes as they were at the call when the caller reuses its buffer', async () => {
    let canvases = 0;
    vi.stubGlobal('document', { fonts: new Set() });
    vi.stubGlobal('FontFace', class { async load() { return this; } });
    vi.stubGlobal('createImageBitmap', async () => ({}));
    vi.stubGlobal('OffscreenCanvas', class {
      constructor() { canvases += 1; }
      getContext() { return null; }
    });
    const files = [placeable([0, 0, 1440, 720], 1440), emf([0, 0, 2540, 1270])];
    for (const file of [...files, ...files.map((bytes) => Buffer.from(bytes))]) {
      canvases = 0;
      const drawn = renderMetafileToBitmap(file);
      file.fill(0);
      await drawn;
      expect(canvases).toBeGreaterThan(0);
    }
  });
});
