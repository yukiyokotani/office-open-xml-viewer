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

/** ST_PitchFamily (§20.1.10.41) / GDI PitchAndFamily: FIXED pitch (low bits
 * 1) is monospace; otherwise ROMAN (0x10) is serif, SWISS (0x20) sans and
 * MODERN (0x30) monospace. Script, decorative and unknown families say
 * nothing about serifs. */
export function genericClassFromPitchFamily(pitchFamily: number | null | undefined): FontGenericClass | null {
  if (pitchFamily == null || !Number.isFinite(pitchFamily)) return null;
  if ((pitchFamily & 0x3) === 1) return 'mono';
  switch (pitchFamily & 0xf0) {
    case 0x10: return 'serif';
    case 0x20: return 'sans';
    case 0x30: return 'mono';
    default: return null;
  }
}

/** WordprocessingML ST_FontFamily (§17.18.30) with ST_Pitch (§17.18.66):
 * `roman` is serif and `swiss` sans. `modern` classifies the design only;
 * the face is monospace when its pitch is `fixed`, which any family's
 * `fixed` pitch also proves. */
export function genericClassFromFamilyClass(
  familyClass: string | null | undefined,
  pitch?: string | null,
): FontGenericClass | null {
  if (pitch === 'fixed') return 'mono';
  if (familyClass === 'roman') return 'serif';
  if (familyClass === 'swiss') return 'sans';
  return null;
}

/** SpreadsheetML ST_FontFamily (§18.18.94): 1 Roman, 2 Swiss, 3 Modern. */
export function genericClassFromSpreadsheetFamily(family: number | null | undefined): FontGenericClass | null {
  switch (family) {
    case 1: return 'serif';
    case 2: return 'sans';
    case 3: return 'mono';
    default: return null;
  }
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
