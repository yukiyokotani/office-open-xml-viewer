/**
 * Font-stack primitives shared by the DOCX, PPTX and XLSX canvas font
 * builders.
 *
 * Each format keeps its own stack ORDER (which fallback classes follow the
 * authored face, and where CJK, Arabic and other script faces go): those
 * orders differ per format and are format policy. What is shared here is the
 * data every order draws from — CSS quoting, the Arabic-run test and Arabic
 * fallback faces. A substitute for an authored face enters a stack only when
 * a caller-supplied font source declared and loaded it (`substitutions.ts`);
 * there is no built-in alias table.
 */
import { quoteCssFontFamily } from '../internal/css-font-family.js';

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
