// GDI SYMBOL_CHARSET bytes are font codes, unlike the ordinary Unicode text
// consumed by symbol-font.ts. Windows symbol cmap entries use the private
// range beginning at F020 (OpenType cmap, platform 3 encoding 0):
// https://learn.microsoft.com/en-us/typography/opentype/spec/cmap
// A code is converted to Unicode only from the selected family's published
// repertoire, or from that of the symbol face the font mapper puts in its place
// (metafileSymbolRepertoireFace). Codes are never guessed or decoded as ANSI.
//
// Keep installed symbol glyphs when the face draws the record. Otherwise
// use the shared text-presentation tables or a published metafile encoding.

import { SYMBOL_FONT_KEY_LIST, symbolFontKey, symbolFontTextTable } from './symbol-font.js';

// Space and ellipses from the published encoding of reduced MT Extra.
// https://www-archive.mozilla.org/projects/mathml/fonts/encoding/mtextra
const PLAYBACK_ENCODINGS = new Map<string, Readonly<Record<number, string>>>([
  ['mt extra', { 0x20: ' ', 0x4b: '…', 0x4c: '⋯', 0x4d: '⋮', 0x4e: '⋰', 0x4f: '⋱' }],
]);

function symbolTable(face: string): Readonly<Record<number, string>> | null {
  const key = symbolFontKey(face);
  return key === undefined ? null : symbolFontTextTable(key);
}

/** Code 0x20 is a blank in every symbol face, also where the shared table, which
 *  lists glyphs, leaves it out. Without it one space would keep a whole record
 *  from converting. */
function convertCode(table: Readonly<Record<number, string>>, code: number): string | undefined {
  return table[code] ?? (code === 0x20 ? ' ' : undefined);
}

/** The Unicode character for one symbol-font code (0x00..0xFF) of `face`, or
 *  undefined when the family has no published repertoire or the code has no
 *  standard Unicode target. Callers keep such codes font-coded (U+F000+code)
 *  in the authored face, as Windows does for a symbol cmap. */
export function metafileSymbolCodeToUnicode(code: number, face: string): string | undefined {
  const table = symbolTable(face) ?? PLAYBACK_ENCODINGS.get(face.trim().toLowerCase());
  return table && convertCode(table, code);
}

/** Whether `face` has a published symbol encoding here (a shared symbol
 *  table or a playback encoding): the same repertoire
 *  {@link metafileSymbolCodeToUnicode} reads, so a face is symbol-encoded
 *  exactly when SYMBOL_CHARSET playback would convert its codes. */
export function hasMetafileSymbolEncoding(face: string): boolean {
  return symbolTable(face) !== null || PLAYBACK_ENCODINGS.has(face.trim().toLowerCase());
}

/** The face whose repertoire converts the SYMBOL_CHARSET codes of `face` when
 *  the host cannot draw them: `face` itself when its encoding is published, and
 *  otherwise the symbol face the GDI font mapper realizes for a name the system
 *  lacks. The mapper weighs the character set above the name, so it stays among
 *  the symbol faces Windows has, and PitchAndFamily (LOGFONT) chooses: Symbol
 *  for FF_ROMAN and for FIXED_PITCH without a family, Wingdings for the rest.
 *  The name plays no part. Measured with a missing face under nine
 *  PitchAndFamily values, alike in WMF and EMF. */
export function metafileSymbolRepertoireFace(face: string, pitchAndFamily: number): string {
  if (hasMetafileSymbolEncoding(face)) return face;
  const family = pitchAndFamily >> 4;
  return family === 1 || (family === 0 && (pitchAndFamily & 3) === 1) ? 'Symbol' : 'Wingdings';
}

/** Only shared symbol tables contribute to font demand. MT Extra
 *  conversions paint with a generic family during playback. */
export const METAFILE_SYMBOL_FACES: readonly string[] = SYMBOL_FONT_KEY_LIST;

/** `text` with every code `face`'s repertoire maps converted, the others
 *  kept, or null when the face has no repertoire: the most a player converts
 *  (when the host face draws none of the codes), for font demand. EMF UTF-16
 *  only remaps private F000..F0FF entries (`privateUseOnly`); WMF remaps its
 *  byte codes. */
export function decodeMetafileSymbolText(
  text: string,
  face: string,
  privateUseOnly = false,
): string | null {
  const table = symbolTable(face);
  if (!table) return null;
  let result = '';
  for (const char of text) {
    const code = char.codePointAt(0)!;
    const target = privateUseOnly && (code < 0xf000 || code > 0xf0ff)
      ? undefined
      : convertCode(table, privateUseOnly ? code - 0xf000 : code);
    result += target ?? char;
  }
  return result;
}
