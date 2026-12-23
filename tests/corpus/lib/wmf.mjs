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
const bytesOf = (text) => [...Buffer.from(text, 'latin1')];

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
  createPen: (width, hex) => rec(0x02fa, [...i16(0, width, 0), ...[0, 2, 4].map((o) => parseInt(hex.slice(o, o + 2), 16)), 0]),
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
  return Buffer.concat([placeable, header, ...body]);
}
