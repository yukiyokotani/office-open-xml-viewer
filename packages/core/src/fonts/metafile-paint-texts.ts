/**
 * The texts a metafile picture paints, for `unicode-range` font demand
 * (library loading policy, not OOXML rendering behaviour).
 *
 * The WMF and EMF players draw text records with the document's served faces
 * (`wmf-text.ts`, `emf.ts` `drawText`), so the scalars those records paint
 * must be demanded before the picture plays. This module walks the record
 * stream the way the players do, without drawing: it tracks only what decides
 * the painted text (the object table, the selected font and the saved DC
 * levels that restore it) and decodes each text record exactly as its player
 * does. Everything a player may paint or measure with document
 * fonts is returned, a superset of what one playback paints:
 *
 * - WMF META_TEXTOUT / META_EXTTEXTOUT (MS-WMF 2.3.3.20 / 2.3.3.5): the
 *   String decoded under the selected font's CharacterSet (the player's own
 *   decoder), every unit alone and the whole string (the player draws runs of
 *   units, separately positioned cells and lone mirrored characters), ZWJ
 *   (cursive context of separately drawn cells) and the GDI metric probes
 *   (`Hg`, the weighted average-width letters). A SYMBOL_CHARSET string
 *   paints differently depending on whether the host face draws its codes
 *   (its repertoire's Unicode otherwise); both outcomes and the font-coded
 *   probe are returned. Records the player never draws (no font, malformed font,
 *   zero height, `@` vertical face, ETO_GLYPH_INDEX) paint nothing;
 * - EMF EMR_EXTTEXTOUTW (MS-EMF 2.3.5.8): the UTF-16 string, and for a string
 *   with Windows symbol cmap codes (U+F000–F0FF) the selected symbol
 *   face's fallback only if the entire record converts. The other EMF text
 *   records (EXTTEXTOUTA, POLYTEXTOUT*, SMALLTEXTOUT) and EMF+ string records
 *   are not drawn by the players and paint nothing.
 *
 * Every text is painted literally (the players apply no further symbol-font
 * conversion), so private-use codes in it are demanded as themselves.
 * Compressed (`.wmz` / `.emz`) or unrecognised bytes play nothing.
 */
import { isEmf, isWmf } from '../image/wmf.js';
import { decodeWmfTextBytes, parseWmfFont, type WmfFont } from '../image/wmf-text.js';
import { EMR, MAX_EMF_TEXT_UNITS, isEmfSymbolText, readEmfFont, type Font } from '../image/emf.js';
import { gdiAllowedAfterComment, scanEmfPlus } from '../image/emf-plus.js';
import { isOoxmlDecodedImageLimitError } from '../image/pixel-budget.js';
import { convertEmfSymbolPieces } from './metafile-symbol-encoding.js';

/** The players' fixed probe and joiner texts: GDI text-metric probes
 * (`faceMetrics` measures `Hg`; the average width weighs `a`–`z` and space)
 * and the ZWJ that gives a separately drawn cell its cursive context. */
const WMF_PROBE_TEXTS = ['Hg', 'abcdefghijklmnopqrstuvwxyz ', '\u200d'] as const;

// MS-WMF 2.1.1.1 RecordType.
const META_EOF = 0x0000;
const META_SAVEDC = 0x001e;
const META_RESTOREDC = 0x0127;
const META_SELECTOBJECT = 0x012d;
const META_DELETEOBJECT = 0x01f0;
const META_TEXTOUT = 0x0521;
const META_EXTTEXTOUT = 0x0a32;
const META_CREATEFONTINDIRECT = 0x02fb;
/** Every other object record: each takes the lowest free object slot
 * (MS-WMF 3.1.4.1), as the player's `insertObject` does. */
const META_CREATE_OTHER: ReadonlySet<number> = new Set([
  0x00f7, // CREATEPALETTE
  0x01f9, // CREATEPATTERNBRUSH
  0x0142, // DIBCREATEPATTERNBRUSH
  0x02fa, // CREATEPENINDIRECT
  0x02fc, // CREATEBRUSHINDIRECT
  0x06ff, // CREATEREGION
]);
// MS-WMF 2.1.2.2 ExtTextOutOptions.
const ETO_OPAQUE = 0x0002;
const ETO_CLIPPED = 0x0004;
const ETO_GLYPH_INDEX = 0x0010;

const SYMBOL_CHARSET = 2;
const PLACEABLE_MAGIC = 0x9ac6cdd7;

// Minimum complete record sizes read by the player's pen and brush readers.
// Reusing a handle replaces the object but leaves an existing selection intact.
const EMF_OTHER_OBJECT_SIZE = new Map<number, number>([
  [EMR.CREATEPEN, 28], [EMR.EXTCREATEPEN, 44], [EMR.CREATEBRUSHINDIRECT, 24],
  [EMR.CREATEMONOBRUSH, 32], [EMR.CREATEDIBPATTERNBRUSHPT, 32],
]);

/** Visit, record by record, every text the metafile `bytes` may paint or
 * measure (see the module notes), each to be demanded literally; nothing for
 * bytes no player plays. The walk stops once `visit` answers false. Nothing
 * a record decodes is retained past its visit. */
export function visitMetafilePaintTexts(bytes: Uint8Array, visit: (text: string) => boolean): void {
  if (isWmf(bytes)) visitWmfPaintTexts(bytes, visit);
  else if (isEmf(bytes)) visitEmfPaintTexts(bytes, visit);
}

/** {@link visitMetafilePaintTexts} collected into a list. */
export function metafilePaintTexts(bytes: Uint8Array): string[] {
  const texts: string[] = [];
  visitMetafilePaintTexts(bytes, (text) => { texts.push(text); return true; });
  return texts;
}

type WmfObject = WmfFont | { kind: 'other' };

function visitWmfPaintTexts(bytes: Uint8Array, visit: (text: string) => boolean): void {
  const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  // The placeable header (22 bytes) precedes the 18-byte standard header.
  let pos = (bytes.length >= 4 && dv.getUint32(0, true) === PLACEABLE_MAGIC ? 22 : 0) + 18;
  const objects: (WmfObject | null)[] = [];
  let font: WmfFont | null = null;
  const saved: (WmfFont | null)[] = [];
  let probed = false;
  const u16 = (at: number) => (at + 2 <= bytes.length ? dv.getUint16(at, true) : 0);
  const i16 = (at: number) => (at + 2 <= bytes.length ? dv.getInt16(at, true) : 0);
  const insert = (object: WmfObject) => {
    const free = objects.indexOf(null);
    if (free < 0) objects.push(object);
    else objects[free] = object;
  };
  /** Visit one text record's texts; false once `visit` stops the walk. */
  const text = (string: Uint8Array, options: number): boolean => {
    if (!font || !font.valid || font.height === 0 || font.face.startsWith('@') || (options & ETO_GLYPH_INDEX)) return true;
    if (string.length === 0) return true;
    if (!probed) {
      probed = true;
      for (const probe of WMF_PROBE_TEXTS) if (!visit(probe)) return false;
    }
    // WMF symbolCodeCoverage decides at paint time whether the face draws
    // every code. Otherwise the whole record can convert if every code maps.
    // Include both decodings. Sentinel validation uses only generated faces.
    const symbol = font.charset === SYMBOL_CHARSET;
    if (symbol && !visit(Array.from(string, (byte) => String.fromCharCode(0xf000 + byte)).join(''))) return false;
    for (const covers of symbol ? [false, true] : [false]) {
      const decoded = decodeWmfTextBytes(string, font.charset, font.face, () => covers);
      if ('problem' in decoded) continue;
      for (const unit of decoded.units) if (!visit(unit.text)) return false;
      if (!visit(decoded.units.map((unit) => unit.text).join(''))) return false;
    }
    return true;
  };
  while (pos + 6 <= bytes.length) {
    const sizeWords = dv.getUint32(pos, true);
    const fn = dv.getUint16(pos + 4, true);
    if (sizeWords < 3) break;
    const end = pos + sizeWords * 2;
    if (end > bytes.length || fn === META_EOF) break;
    const at = pos + 6;
    const remaining = end - at;
    switch (fn) {
      case META_SAVEDC:
        if (remaining === 0) saved.push(font);
        break;
      case META_RESTOREDC: {
        if (remaining !== 2) break;
        const level = i16(at);
        const index = level < 0 ? saved.length + level : level - 1;
        if (level === 0 || index < 0 || index >= saved.length) break;
        font = saved[index]!;
        saved.length = index;
        break;
      }
      case META_CREATEFONTINDIRECT:
        insert(parseWmfFont(bytes.subarray(at, end)));
        break;
      case META_SELECTOBJECT: {
        if (remaining !== 2) break;
        const object = objects[u16(at)];
        if (object?.kind === 'font') font = object;
        break;
      }
      case META_DELETEOBJECT: {
        if (remaining !== 2) break;
        const index = u16(at);
        const object = objects[index];
        if (object) {
          if (object === font) font = null;
          objects[index] = null;
        }
        break;
      }
      case META_TEXTOUT: {
        // u16 StringLength, String (WORD-padded), i16 YStart, i16 XStart.
        if (remaining < 2) break;
        const length = u16(at);
        if (remaining - 2 < length + (length & 1) + 4) break;
        if (!text(bytes.subarray(at + 2, at + 2 + length), 0)) return;
        break;
      }
      case META_EXTTEXTOUT: {
        // i16 Y, i16 X, i16 StringLength, u16 fwOpts, [Rect], String, [Dx].
        if (remaining < 8) break;
        const length = i16(at + 4);
        const options = u16(at + 6);
        const rect = (options & (ETO_OPAQUE | ETO_CLIPPED)) !== 0 ? 8 : 0;
        if (length < 0 || remaining - 8 < rect + length) break;
        const start = at + 8 + rect;
        if (!text(bytes.subarray(start, start + length), options)) return;
        break;
      }
      default:
        if (META_CREATE_OTHER.has(fn)) insert({ kind: 'other' });
        break;
    }
    pos = end;
  }
}

function visitEmfPaintTexts(bytes: Uint8Array, visit: (text: string) => boolean): void {
  // Playback chooses its rendering for the entire file, including GDI
  // records before the first comment. The dry run draws no pixels.
  let scan;
  try {
    scan = scanEmfPlus(bytes);
  } catch (error) {
    if (isOoxmlDecodedImageLimitError(error)) return; // playback never starts
    throw error;
  }
  if (!visitEmfRendering(bytes, visit, scan.play)) return;
  // A dual file can restart as GDI after a runtime drawing failure.
  // That alternative has its own object table and saved selections.
  if (scan.play && scan.dual) visitEmfRendering(bytes, visit, false);
}

function visitEmfRendering(bytes: Uint8Array, visit: (text: string) => boolean, plus: boolean): boolean {
  let gdiAllowed = !plus;
  const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const fonts = new Map<number, Font>();
  const saved: (Font | null)[] = [];
  let font: Font | null = null;
  let pos = 0;
  while (pos + 8 <= bytes.length) {
    const type = dv.getUint32(pos, true);
    const size = dv.getUint32(pos + 4, true);
    if (size < 8 || (size & 3) !== 0 || pos + size > bytes.length) break;
    const end = pos + size;
    if (type === EMR.EOF) break;
    if (plus && type === EMR.GDICOMMENT) gdiAllowed = gdiAllowedAfterComment(dv, pos, end, gdiAllowed);
    if (!gdiAllowed) {
      pos = end;
      continue;
    }
    if (type === EMR.SAVEDC) saved.push(font);
    else if (type === EMR.RESTOREDC && size >= 12 && saved.length) {
      // Playback pops at least one level, clamped to the available stack.
      const count = Math.abs(dv.getInt32(pos + 8, true)) || 1;
      const index = Math.max(0, saved.length - count);
      font = saved[index] ?? null;
      saved.length = index;
    } else if (type === EMR.EXTCREATEFONTINDIRECTW) {
      const entry = readEmfFont(dv, pos, size);
      if (entry) fonts.set(...entry);
    } else if (type === EMR.SELECTOBJECT && size >= 12) {
      const handle = dv.getUint32(pos + 8, true);
      // Stock objects and non-font selections leave the current font alone.
      if (!(handle & 0x80000000)) font = fonts.get(handle) ?? font;
    } else if (type === EMR.DELETEOBJECT && size >= 12) {
      const handle = dv.getUint32(pos + 8, true);
      if (fonts.get(handle) === font) font = null;
      fonts.delete(handle);
    } else if (size >= (EMF_OTHER_OBJECT_SIZE.get(type) ?? Infinity)) {
      fonts.delete(dv.getUint32(pos + 8, true));
    }
    // EMR_EXTTEXTOUTW: rclBounds, iGraphicsMode, exScale, eyScale, then
    // EMRTEXT at record offset 36: Reference, Chars, offString, Options.
    if (type === EMR.EXTTEXTOUTW && font && size >= 56) {
      const chars = dv.getUint32(pos + 44, true);
      const offString = dv.getUint32(pos + 48, true);
      const options = dv.getUint32(pos + 52, true);
      const header = options & 0x100 ? 60 : 76;
      if (pos + header <= end && chars > 0 && chars <= MAX_EMF_TEXT_UNITS
        && offString >= header && pos + offString + chars * 2 <= end) {
        let string = '';
        for (let index = 0; index < chars; index++) string += String.fromCharCode(dv.getUint16(pos + offString + index * 2, true));
        // Coverage probes precede playback's height check.
        const symbol = options === 0 && isEmfSymbolText(font, string);
        if ((font.height || symbol) && !visit(string)) return false;
        // Host coverage is unknown until playback. Demand the authored
        // codes above, and only a fallback that can paint this whole record.
        if (font.height && symbol) {
          const converted = convertEmfSymbolPieces(Array.from(string), font.face);
          if (converted && !visit(converted.join(''))) return false;
        }
      }
    }
    pos = end;
  }
  return true;
}
