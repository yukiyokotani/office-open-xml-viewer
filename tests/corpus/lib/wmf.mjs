// Windows Metafile writer ([MS-WMF]) for the specimens. Records are written
// one by one, little-endian, so a specimen states exactly what a renderer
// must play back. A picture is a placeable metafile (MS-WMF 2.3.2.3
// META_PLACEABLE) whose logical units are UNITS_PER_MM per millimetre; the
// window covers the whole picture frame.

export const UNITS_PER_MM = 10;
const UNITS_PER_INCH = 254; // 25.4 mm at UNITS_PER_MM

// MS-WMF 2.1.1.5 CharacterSet.
export const ANSI_CHARSET = 0;
export const DEFAULT_CHARSET = 1;
export const SYMBOL_CHARSET = 2;
// MS-WMF 2.1.1.4 BackgroundMode, 2.1.2.3 TextAlignmentMode, 2.1.1.16 MapMode.
const TRANSPARENT = 1;
export const TA_BASELINE = 0x0018;
// MS-WMF 2.1.2.2 ExtTextOutOptions: Dx holds pairs of Dx and Dy.
export const ETO_PDY = 0x2000;
const MM_ANISOTROPIC = 8;

/** One record: RecordSize in 16-bit words, RecordFunction, parameters. */
const rec = (fn, params = []) => {
  const body = Buffer.from(params);
  const b = Buffer.alloc(6 + body.length + (body.length & 1));
  b.writeUInt32LE(b.length / 2, 0);
  b.writeUInt16LE(fn, 4);
  body.copy(b, 6);
  return b;
};
const i16 = (...values) => values.flatMap((v) => [v & 0xff, (v >> 8) & 0xff]);
const u32 = (value) => [value & 0xff, (value >>> 8) & 0xff, (value >>> 16) & 0xff, value >>> 24];
const colorRef = (hex) => [0, 2, 4].map((o) => parseInt(hex.slice(o, o + 2), 16)).concat(0);
const bytesOf = (text) => [...Buffer.from(text, 'latin1')];

// MS-WMF 2.1.1.31 TernaryRasterOperation.
export const PATCOPY = 0x00f00021;
export const SRCCOPY = 0x00cc0020;
export const BLACKNESS = 0x00000042;
export const WHITENESS = 0x00ff0062;

/** Packed DIB, bottom-up; at(x, y) is true where the pixel (from the top left)
 * takes the second colour. 1 bit per pixel with a colour table, or 16 bits
 * (BI_RGB: 5 bits each of red, green and blue). */
export function packedDib(width, height, colors, at, bitCount = 1) {
  const stride = Math.ceil((width * bitCount) / 32) * 4;
  const bits = new Array(stride * height).fill(0);
  const rgb = colors.map((hex) => [0, 2, 4].map((o) => parseInt(hex.slice(o, o + 2), 16)));
  const words = rgb.map(([r, g, b]) => ((r >> 3) << 10) | ((g >> 3) << 5) | (b >> 3));
  for (let y = 0; y < height; y++) {
    const row = (height - 1 - y) * stride;
    for (let x = 0; x < width; x++) {
      if (bitCount === 16) bits.splice(row + 2 * x, 2, ...i16(words[at(x, y) ? 1 : 0]));
      else if (at(x, y)) bits[row + (x >> 3)] |= 0x80 >> (x & 7);
    }
  }
  return [
    ...u32(40), ...u32(width), ...u32(height), ...i16(1, bitCount), ...u32(0), ...u32(bits.length),
    ...u32(0), ...u32(0), ...u32(0), ...u32(0),
    ...(bitCount === 1 ? rgb.flatMap(([r, g, b]) => [b, g, r, 0]) : []), ...bits,
  ];
}

/** Record builders; each returns a Buffer. */
export const R = {
  setMapMode: (mode = MM_ANISOTROPIC) => rec(0x0103, i16(mode)),
  setWindowOrg: (x, y) => rec(0x020b, i16(y, x)),
  setWindowExt: (cx, cy) => rec(0x020c, i16(cy, cx)),
  setBkMode: (mode = TRANSPARENT) => rec(0x0102, i16(mode)),
  setTextAlign: (align) => rec(0x012e, i16(align)),
  /** META_CREATEFONTINDIRECT (MS-WMF 2.2.1.2 Font): Height (negative: em
   *  height), Width 0, no escapement, Weight, CharSet, PitchAndFamily, and a
   *  NUL-terminated FaceName in its full 32-byte field. */
  createFont: ({ height, weight = 400, charset, pitchAndFamily = 0, face }) => {
    const name = bytesOf(face);
    if (name.length > 31) throw new Error(`FaceName too long: ${face}`);
    return rec(0x02fb, [
      ...i16(height, 0, 0, 0, weight),
      0, 0, 0, charset, 0, 0, 0, pitchAndFamily,
      ...name, ...new Array(32 - name.length).fill(0),
    ]);
  },
  select: (index) => rec(0x012d, i16(index)),
  remove: (index) => rec(0x01f0, i16(index)),
  /** META_CREATEPENINDIRECT (MS-WMF 2.2.1.4 Pen): PS_SOLID, colour RRGGBB. */
  createPen: (width, hex) => rec(0x02fa, [...i16(0, width, 0), ...colorRef(hex)]),
  /** META_CREATEBRUSHINDIRECT (MS-WMF 2.2.1.1 LogBrush): BS_SOLID, colour RRGGBB. */
  createBrush: (hex) => rec(0x02fc, [...i16(0), ...colorRef(hex), ...i16(0)]),
  /** META_INTERSECTCLIPRECT: Bottom, Right, Top, Left. */
  intersectClipRect: ([left, top, right, bottom]) => rec(0x0416, i16(bottom, right, top, left)),
  /** META_SELECTCLIPREGION; index 0 where no region was selected (NULL). */
  selectClipRegion: (index) => rec(0x012c, i16(index)),
  /** META_DIBCREATEPATTERNBRUSH (MS-WMF 2.3.4.8): BS_DIBPATTERNPT,
   *  DIB_RGB_COLORS and the packed DIB of the pattern. */
  createDibPatternBrush: (dib) => rec(0x0142, [...i16(6, 0), ...dib]),
  /** META_PATBLT (MS-WMF 2.3.3.12): ROP, Height, Width, YLeft, XLeft. */
  patBlt: (rop, x, y, cx, cy) => rec(0x061d, [...u32(rop), ...i16(cy, cx, y, x)]),
  /** META_DIBBITBLT (MS-WMF 2.3.1.2): ROP, YSrc, XSrc, Height, Width, YDest,
   *  XDest and the packed DIB; without a DIB a reserved word precedes Height. */
  dibBitBlt: (rop, x, y, cx, cy, dib, [srcX, srcY] = [0, 0]) => rec(0x0940, [...u32(rop), ...i16(srcY, srcX, ...(dib ? [] : [0]), cy, cx, y, x), ...(dib ?? [])]),
  /** META_DIBSTRETCHBLT (MS-WMF 2.3.1.3) of the source rectangle
   *  [srcX, srcY, srcCx, srcCy] of a packed DIB. */
  dibStretchBlt: (rop, x, y, cx, cy, [srcX, srcY, srcCx, srcCy], dib) => rec(0x0b41, [...u32(rop), ...i16(srcCy, srcCx, srcY, srcX, cy, cx, y, x), ...dib]),
  /** META_RECTANGLE: Bottom, Right, Top, Left. */
  rectangle: ([left, top, right, bottom]) => rec(0x041b, i16(bottom, right, top, left)),
  moveTo: (x, y) => rec(0x0214, i16(y, x)),
  lineTo: (x, y) => rec(0x0213, i16(y, x)),
  /** META_EXTTEXTOUT without rectangle (MS-WMF 2.3.3.5); dx: the optional Dx
   *  array, one value per character, or two with the option ETO_PDY. */
  extTextOut: (x, y, text, { options = 0, dx = [] } = {}) => {
    const s = bytesOf(text);
    return rec(0x0a32, [...i16(y, x, s.length, options), ...s, ...(s.length & 1 ? [0] : []), ...i16(...dx)]);
  },
  /** META_TEXTOUT (MS-WMF 2.3.3.20): StringLength, String (padded), Y, X. */
  textOut: (x, y, text) => {
    const s = bytesOf(text);
    return rec(0x0521, [...i16(s.length), ...s, ...(s.length & 1 ? [0] : []), ...i16(y, x)]);
  },
};

const COMMENT_DATA = 8192;
const CHECKSUM_AT = 6 + 4 + 12; // record head, escape head, identifier, type, version

/** META_ESCAPE_ENHANCED_METAFILE records (MS-WMF 2.3.6.25) that hold an EMF,
 * as the conversion of an EMF to a WMF writes them. The checksum, filled in by
 * wmf(), makes the 16-bit words of the metafile add up to 0. */
export function embeddedEmf(emf) {
  const chunks = Math.ceil(emf.length / COMMENT_DATA);
  return Array.from({ length: chunks }, (_, i) => {
    const data = emf.subarray(i * COMMENT_DATA, (i + 1) * COMMENT_DATA);
    const record = rec(0x0626, [
      ...i16(15, 34 + data.length), ...u32(0x43464d57), ...u32(1), ...u32(0x00010000), ...i16(0), ...u32(0),
      ...u32(chunks), ...u32(data.length), ...u32(emf.length - i * COMMENT_DATA - data.length), ...u32(emf.length), ...data,
    ]);
    record.isEmfComment = true;
    return record;
  });
}

/**
 * A complete placeable WMF: META_PLACEABLE, META_HEADER, the records, then
 * META_EOF. width × height logical units; the bounding box and window both
 * cover exactly that area. `objects` is the object-table size.
 */
export function wmf({ width, height, objects, records }) {
  const body = [R.setMapMode(), R.setWindowOrg(0, 0), R.setWindowExt(width, height), ...records, rec(0x0000)];
  const words = 9 + body.reduce((n, r) => n + r.length / 2, 0);
  const maxRecord = Math.max(...body.map((r) => r.length / 2));
  const placeable = Buffer.alloc(22);
  placeable.writeUInt32LE(0x9ac6cdd7, 0); // Key
  placeable.writeInt16LE(0, 4); // HWmf
  placeable.writeInt16LE(0, 6); placeable.writeInt16LE(0, 8); // BoundingBox left, top
  placeable.writeInt16LE(width, 10); placeable.writeInt16LE(height, 12); // right, bottom
  placeable.writeUInt16LE(UNITS_PER_INCH, 14); // Inch
  placeable.writeUInt32LE(0, 16); // Reserved
  let checksum = 0;
  for (let o = 0; o < 20; o += 2) checksum ^= placeable.readUInt16LE(o);
  placeable.writeUInt16LE(checksum, 20);
  const header = Buffer.alloc(18);
  header.writeUInt16LE(1, 0); // Type: MEMORYMETAFILE
  header.writeUInt16LE(9, 2); // HeaderSize in words
  header.writeUInt16LE(0x0300, 4); // Version
  header.writeUInt32LE(words, 6); // Size in words
  header.writeUInt16LE(objects, 10); // NumberOfObjects
  header.writeUInt32LE(maxRecord, 12); // MaxRecord
  header.writeUInt16LE(0, 16); // NumberOfMembers
  const comments = body.filter((r) => r.isEmfComment);
  if (comments.length > 0) {
    const all = Buffer.concat([header, ...body]);
    let sum = 0;
    for (let o = 0; o < all.length; o += 2) sum += all.readUInt16LE(o);
    // Every chunk carries the same checksum, so it counts once per chunk.
    let checksumWord = 0;
    while (((sum + comments.length * checksumWord) & 0xffff) !== 0 && checksumWord < 0xffff) checksumWord++;
    for (const r of comments) r.writeUInt16LE(checksumWord, CHECKSUM_AT);
  }
  return Buffer.concat([placeable, header, ...body]);
}
