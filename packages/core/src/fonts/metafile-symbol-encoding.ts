// GDI SYMBOL_CHARSET bytes are font codes, unlike the ordinary Unicode text
// consumed by symbol-font.ts. Windows symbol cmap entries use the private
// range beginning at F020 (OpenType cmap, platform 3 encoding 0):
// https://learn.microsoft.com/en-us/typography/opentype/spec/cmap
// A code is converted to Unicode only from the selected family's published
// repertoire. Unknown glyphs/fonts are never guessed or decoded as ANSI.
//
// Keep installed symbol glyphs when the face draws the record. Otherwise
// use the shared text-presentation tables or a published metafile encoding.

import { SYMBOL_FONT_KEY_LIST, symbolFontKey, symbolFontTextTable } from './symbol-font.js';

// Design Science's reduced and enhanced MT Extra versions agree on these
// ellipses but differ elsewhere. Only decode their common equation codes.
// https://www-archive.mozilla.org/projects/mathml/fonts/encoding/mtextra
const METAFILE_ENCODINGS = new Map<string, Readonly<Record<number, string>>>([
  ['mt extra', { 0x20: ' ', 0x4b: '…', 0x4c: '⋯', 0x4d: '⋮', 0x4e: '⋰', 0x4f: '⋱' }],
]);

function symbolTable(face: string): Readonly<Record<number, string>> | null {
  const key = symbolFontKey(face);
  return key === undefined ? METAFILE_ENCODINGS.get(face.trim().toLowerCase()) ?? null : symbolFontTextTable(key);
}

/** The Unicode character for one symbol-font code (0x00..0xFF) of `face`, or
 *  undefined when the family has no published repertoire or the code has no
 *  standard Unicode target. Callers keep such codes font-coded (U+F000+code)
 *  in the authored face, as Windows does for a symbol cmap. */
export function metafileSymbolCodeToUnicode(code: number, face: string): string | undefined {
  return symbolTable(face)?.[code];
}

/** Every face with a repertoire here (its table key), for a caller that must
 *  enumerate each conversion a string may take (font demand). */
export const METAFILE_SYMBOL_FACES: readonly string[] = [...SYMBOL_FONT_KEY_LIST, ...METAFILE_ENCODINGS.keys()];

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
      : table[privateUseOnly ? code - 0xf000 : code];
    result += target ?? char;
  }
  return result;
}
