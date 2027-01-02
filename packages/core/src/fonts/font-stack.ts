/**
 * Font-stack primitives shared by the DOCX, PPTX and XLSX canvas font
 * builders.
 *
 * Each format keeps its own stack ORDER (which fallback classes follow the
 * authored face, and where CJK, Arabic and other script faces go): those
 * orders differ per format and are format policy. What is shared here is the
 * data every order draws from — CSS quoting, the Arabic-run test and Arabic
 * fallback faces, and the Office-face aliases derived from the vendor-neutral
 * substitution policy (`substitutions.ts`).
 *
 * The three builders return different lists for the same face and text, so do
 * not merge them without deciding each of these points:
 * - Latin Noto face of a proportional non-CJK face: DOCX and PPTX put it before
 *   Arial/Times New Roman, XLSX after the generic unless the text is Greek or
 *   Cyrillic.
 * - CJK chain: DOCX always has it, PPTX and XLSX only for CJK text or a CJK
 *   face.
 * - Arabic faces of a proportional face: DOCX always has both, PPTX and XLSX
 *   only for Arabic text. An Arabic charset puts them first in DOCX for any
 *   text, drops the other script groups of a PPTX Arabic run, and is not read
 *   by XLSX.
 * - Fixed-pitch face: all three go straight to Courier New. PPTX keeps the
 *   Latin Noto face and the Hebrew, Thai and Devanagari groups after the generic.
 *   Arabic text adds its faces in PPTX and XLSX, not in DOCX. A fixed-pitch CJK
 *   face takes `monospace` in DOCX and PPTX and `sans-serif` in XLSX.
 * - Sans generic: DOCX adds `system-ui`.
 */
import { quoteCssFontFamily } from '../internal/css-font-family.js';
import { ownValue } from '../internal/own-key.js';
import { OFFICE_FONT_SUBSTITUTIONS } from './substitutions.js';
import type { ScriptFallbackGroup } from './scripts.js';

/** Quote each family for a CSS font-family list (no trailing comma). */
export function quoteCssFontFamilies(names: readonly string[]): string {
  return names.map(quoteCssFontFamily).join(', ');
}

/** Arabic, Arabic Supplement and Arabic Extended-A blocks. A run containing
 *  any of these takes the Arabic fallback faces. */
const ARABIC_TEXT_RE = /[؀-ۿݐ-ݿࢠ-ࣿ]/u;

/** True when `text` contains a code point that takes the Arabic fallbacks. */
export function containsArabicFallbackText(text: string): boolean {
  return ARABIC_TEXT_RE.test(text);
}

/** Arabic web fallbacks for a run's generic class: a serif face keeps the
 *  Naskh (traditional) style first; every other class uses the sans face. */
export function arabicFallbackFamilies(serif: boolean): readonly string[] {
  return serif ? ['Noto Naskh Arabic', 'Noto Sans Arabic'] : ['Noto Sans Arabic'];
}

/** {@link arabicFallbackFamilies} as an Arabic fallback group (scripts.ts
 *  fallbackFamilyList). */
export function arabicFallbackGroup(serif: boolean): ScriptFallbackGroup {
  return { script: 'arabic', families: arabicFallbackFamilies(serif) };
}

/**
 * Office faces whose openly licensed substitute is a DIFFERENT family (Calibri
 * → Carlito, Cambria → Caladea, the Arabic faces → Noto Arabic, …), keyed by
 * the lower-cased authored name: the vendor-neutral
 * {@link OFFICE_FONT_SUBSTITUTIONS} policy. A font stack that inserts a
 * substitute at paint time takes it from the substitutions a font source
 * actually loaded; this static alias serves only paint paths with no font
 * source session (metafile text) and script-class predicates.
 */
const OFFICE_FACE_WEB_ALIASES: Readonly<Record<string, string>> = Object.freeze(
  Object.fromEntries(OFFICE_FONT_SUBSTITUTIONS.map((entry) => [entry.for.toLowerCase(), entry.use])),
);

/** The different-family substitute for an authored Office face, if any.
 *  `family` is matched case-insensitively. */
export function officeFaceWebAlias(family: string): string | undefined {
  return ownValue(OFFICE_FACE_WEB_ALIASES, family.toLowerCase());
}
