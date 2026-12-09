/**
 * Font classification from the font data a document records, never from a
 * family name.
 *
 * Every authored face is handled by the same rule: its generic class (serif,
 * sans or monospace) and its East Asian language come from the attributes the
 * producing application read from the font itself — the font table / text
 * font charset, family, pitch and PANOSE values — so no family is singled out
 * and a face nobody has heard of classifies exactly like a well-known one.
 * Data a document does not carry leaves the class unknown; callers then use
 * their generic default (CSS `sans-serif`) and the text's own Unicode scripts.
 */
import type { CjkLang, FontGenericClass } from './scripts.js';

/** Font data one document records for a face. Every field is optional:
 * - `familyClass`: WordprocessingML ST_FontFamily (ECMA-376 §17.18.30),
 *   `roman` | `swiss` | `modern` | `script` | `decorative` | `auto`.
 * - `pitch`: WordprocessingML ST_Pitch (§17.18.66), `fixed` | `variable` | `default`.
 * - `pitchFamily`: DrawingML ST_PitchFamily (§20.1.10.41) or a GDI
 *   PitchAndFamily byte (MS-WMF 2.2.2.14): family in the high nibble, pitch in
 *   the low bits.
 * - `spreadsheetFamily`: SpreadsheetML ST_FontFamily (§18.18.94), 0–5.
 * - `panose`: PANOSE-1 (ST_Panose §22.9.2.8, ISO/IEC 14496-22 §4.2.7.17) as
 *   the 20-digit hex string OOXML stores, or its bytes. */
export interface FontClassData {
  readonly familyClass?: string | null;
  readonly pitch?: string | null;
  readonly pitchFamily?: number | null;
  readonly spreadsheetFamily?: number | null;
  readonly panose?: string | readonly number[] | null;
}

function panoseBytes(panose: FontClassData['panose']): readonly number[] | null {
  if (!panose) return null;
  if (typeof panose !== 'string') return panose.length >= 2 ? panose : null;
  const hex = panose.trim();
  if (!/^[0-9a-fA-F]{20}$/.test(hex)) return null;
  const bytes: number[] = [];
  for (let i = 0; i < 20; i += 2) bytes.push(parseInt(hex.slice(i, i + 2), 16));
  return bytes;
}

/** PANOSE-1 Latin Text (bFamilyType 2): bProportion 9 is Monospaced;
 * bSerifStyle 2–10 are the serif styles, 11–15 the sans ones (Normal,
 * Obtuse, Perpendicular, Flared, Rounded). Other family kinds and the Any /
 * No Fit values say nothing about serifs. */
export function genericClassFromPanose(panose: FontClassData['panose']): FontGenericClass | null {
  const bytes = panoseBytes(panose);
  if (!bytes || bytes[0] !== 2) return null;
  if (bytes.length >= 4 && bytes[3] === 9) return 'mono';
  const serif = bytes[1];
  if (serif >= 2 && serif <= 10) return 'serif';
  if (serif >= 11 && serif <= 15) return 'sans';
  return null;
}

/*
 * One policy for every font's family class, whichever part records it:
 * - roman → serif, swiss → sans;
 * - modern → monospace: §17.18.30 defines it as "a monospace font with or
 *   without serifs". An explicit variable pitch contradicts that and wins, and
 *   such a face then says nothing about serifs;
 * - fixed pitch → monospace in any family;
 * - script and decorative (and unknown) → no class: CSS `cursive` / `fantasy`
 *   resolve to arbitrary host faces, so these take the library default
 *   generic (`sans-serif`) like a face with no data.
 */

/** ST_PitchFamily (§20.1.10.41) / GDI PitchAndFamily (MS-WMF 2.2.2.14): the
 * family in the high nibble (1 roman, 2 swiss, 3 modern, 4 script,
 * 5 decorative), the pitch in the low nibble (0 default, 1 fixed,
 * 2 variable). 0x32 is a variable-pitch modern face, not a monospace one. */
export function genericClassFromPitchFamily(pitchFamily: number | null | undefined): FontGenericClass | null {
  if (pitchFamily == null || !Number.isInteger(pitchFamily)) return null;
  const byte = pitchFamily & 0xff;
  const pitch = byte & 0x0f;
  const family = byte >> 4;
  return familyPitchClass(family, pitch === 1 ? 'fixed' : pitch === 2 ? 'variable' : 'default');
}

function familyPitchClass(family: number, pitch: 'fixed' | 'variable' | 'default'): FontGenericClass | null {
  if (pitch === 'fixed') return 'mono';
  switch (family) {
    case 1: return 'serif';
    case 2: return 'sans';
    case 3: return pitch === 'variable' ? null : 'mono';
    default: return null;
  }
}

const WORD_FAMILY_CODES: Readonly<Record<string, number>> = Object.freeze({
  roman: 1, swiss: 2, modern: 3, script: 4, decorative: 5,
});

/** WordprocessingML ST_FontFamily (§17.18.30) with ST_Pitch (§17.18.66). An
 * omitted pitch is `default` (§17.8.3.14), so a `modern` face without a pitch
 * is monospace. */
export function genericClassFromFamilyClass(
  familyClass: string | null | undefined,
  pitch?: string | null,
): FontGenericClass | null {
  const code = familyClass && Object.hasOwn(WORD_FAMILY_CODES, familyClass) ? WORD_FAMILY_CODES[familyClass] : 0;
  return familyPitchClass(code, pitch === 'fixed' ? 'fixed' : pitch === 'variable' ? 'variable' : 'default');
}

/** SpreadsheetML ST_FontFamily (§18.18.94), which records no pitch: 0 not
 * applicable, 1 Roman → serif, 2 Swiss → sans, 3 Modern → monospace, 4 Script
 * and 5 Decorative → no class (the policy above). */
export function genericClassFromSpreadsheetFamily(family: number | null | undefined): FontGenericClass | null {
  if (family == null || !Number.isInteger(family)) return null;
  return familyPitchClass(family, 'default');
}

/** The generic class the document's font data proves, or null. The specific
 * records (pitch, family class) win over PANOSE, which is the classification
 * the font itself declares and fills the gap when they are absent or `auto`. */
export function genericClassFromFontData(data: FontClassData | null | undefined): FontGenericClass | null {
  if (!data) return null;
  return genericClassFromFamilyClass(data.familyClass, data.pitch)
    ?? genericClassFromPitchFamily(data.pitchFamily)
    ?? genericClassFromSpreadsheetFamily(data.spreadsheetFamily)
    ?? genericClassFromPanose(data.panose);
}

/** The CSS generic keyword for a class (unknown is `sans-serif`, the library's
 * default generic). */
export function cssGenericFamily(generic: FontGenericClass | null | undefined): 'serif' | 'sans-serif' | 'monospace' {
  return generic === 'serif' ? 'serif' : generic === 'mono' ? 'monospace' : 'sans-serif';
}

/** A charset as its unsigned byte. A string is the transitional WordprocessingML
 * hex form (`w:charset w:val="80"`); a number is the decimal attribute of
 * DrawingML (`xsd:byte`, signed: `-128` is 0x80) or SpreadsheetML (unsigned). */
function charsetByte(charset: number | string | null | undefined): number | null {
  if (typeof charset === 'string') {
    const trimmed = charset.trim();
    return /^[0-9a-fA-F]{1,2}$/.test(trimmed) ? parseInt(trimmed, 16) : null;
  }
  if (typeof charset !== 'number' || !Number.isInteger(charset) || charset < -128 || charset > 255) return null;
  return charset & 0xff;
}

/** Charset byte values (ECMA-376 §19.2.1.13 / §21.1.2.3.x text font charset,
 * the transitional `w:charset w:val` and SpreadsheetML `charset`):
 * 0x80 JIS, 0x81 Hangul, 0x82 Johab, 0x86 GB-2312, 0x88 Big5. */
export function cjkLangFromCharset(charset: number | string | null | undefined): CjkLang | null {
  const value = charsetByte(charset);
  switch (value) {
    case 0x80: return 'jp';
    case 0x81:
    case 0x82: return 'kr';
    case 0x86: return 'sc';
    case 0x88: return 'tc';
    default: return null;
  }
}

/** True for the Arabic charset (0xB2, IANA windows-1256). */
export function isArabicCharset(charset: number | string | null | undefined): boolean {
  const value = charsetByte(charset);
  return value === 0xb2;
}
