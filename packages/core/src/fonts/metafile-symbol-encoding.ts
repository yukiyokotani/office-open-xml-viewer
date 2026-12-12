// GDI SYMBOL_CHARSET bytes are font codes, unlike the ordinary Unicode text
// consumed by symbol-font.ts. Windows symbol cmap entries use the private
// range beginning at F020 (OpenType cmap, platform 3 encoding 0):
// https://learn.microsoft.com/en-us/typography/opentype/spec/cmap
// A code is converted to Unicode only from the selected family's published
// repertoire. Unknown glyphs/fonts are never guessed or decoded as ANSI.
//
// Keep installed symbol glyphs when the face draws the record. Otherwise
// use the shared text-presentation tables or a published metafile encoding.

import { symbolFontKey, symbolFontTextTable } from './symbol-font.js';

// Space and ellipses from the published encoding of reduced MT Extra.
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

// EMR_EXTTEXTOUTW paints a single record in one face. Keep ordinary
// Unicode and preserve one piece per authored character for Dx fitting.
// A single missing symbol rules out this fallback for the entire record.
export function convertEmfSymbolPieces(pieces: readonly string[], face: string): string[] | null {
  const table = symbolTable(face);
  if (!table) return null;
  const converted: string[] = [];
  for (const char of pieces) {
    const code = char.charCodeAt(0) - 0xf000;
    const mapped = code >= 0 && code <= 0xff ? table[code] : char;
    if (mapped === undefined) return null;
    converted.push(mapped);
  }
  return converted;
}
