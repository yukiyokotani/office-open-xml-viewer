import { cjkLangFromLanguage, type CjkLang } from '@silurus/ooxml-core';

// A run whose East Asian slot has no face (issue #1627): no ea face anywhere
// in the chain, an explicit typeface="", or a token naming an empty theme
// slot. The parser resolves every authored ea face, theme tokens and the
// language's theme script font included; only an empty slot reaches here.
//
// The slot names no face, so no face is chosen for it: its East Asian text
// paints with the run's Latin stack, whose CJK fallback chain (core
// cjkFallbackChain) follows the same evidence as every other face — the
// run's own `lang`, Kana in its text, or the presentation's CJK fallback. A
// Latin face that itself covers the text draws it, as PowerPoint does; the
// rest falls back per glyph through the chain. PowerPoint's own tier faces
// (and their repertoires) are application data the library does not model.
//
// Complex scripts keep PowerPoint's application defaults: Hebrew and Arabic in
// Arial, Thai in Angsana New, Devanagari in Mangal, Tamil in Latha, whatever
// the Latin face; the same faces follow an authored cs face that lacks a
// character.

/** Complex-script application defaults, in per-glyph fallback order. */
export const COMPLEX_SCRIPT_DEFAULT_FACES: readonly string[] = Object.freeze([
  'Arial', 'Angsana New', 'Mangal', 'Latha',
]);

const THAI_RE = /\p{Script=Thai}/u;
const KANA_RE = /[\p{Script=Hiragana}\p{Script=Katakana}]/u;
const DEVANAGARI_RE = /\p{Script=Devanagari}/u;
const TAMIL_RE = /\p{Script=Tamil}/u;

/** The complex-script application default for one character. */
export function complexScriptDefaultFace(ch: string): string {
  if (THAI_RE.test(ch)) return 'Angsana New';
  if (DEVANAGARI_RE.test(ch)) return 'Mangal';
  if (TAMIL_RE.test(ch)) return 'Latha';
  return 'Arial';
}

/**
 * The CJK language for East Asian text in a run with an empty East Asian
 * slot: the run's `lang`, then Kana in its East Asian text, then the
 * presentation fallback. Paint and preload both call this.
 */
export function emptyEastAsianSlotCjkLang(
  text: string,
  lang: string | null | undefined,
  fallback: CjkLang | null | undefined,
): CjkLang | null {
  return cjkLangFromLanguage(lang) ?? (KANA_RE.test(text) ? 'jp' : null) ?? fallback ?? null;
}

// Non-CJK characters PowerPoint draws in a resolved East Asian face (issue
// #1653). Observed with the reference PDF engine on the #1627 sweep deck
// (explicit Segoe UI Symbol / Meiryo UI / Microsoft Sans Serif slots, nine
// languages) and the #1653 boundary deck:
// * § ¨ ° ± ´ in every measured language.
// * Enclosed Alphanumerics, Geometric Shapes, Miscellaneous Symbols,
//   Dingbats and CJK Compatibility Forms (en-US, ja-JP). Every scalar of
//   these blocks the East Asian face lacked fell back to the Latin face, and
//   every one it covers was drawn by it, so the block is the slot; the
//   browser's own per-glyph fallback stands in for Office's.
// * × ÷ ⁇ ⁈ except in ar, he, hi and th runs (Latin there).
// * Curly quotes U+2018-201E in ja, ko and zh runs only; U+201F stays Latin.
// Other languages follow the nearest measured class. Remaining measured slot
// moves (European digits to cs in Hebrew/Arabic runs, the yen glyph for a
// Japanese backslash) only swap one proportional glyph for another, so they
// are deliberately not modelled.
const EA_SLOT_SYMBOLS = new Set([0xa7, 0xa8, 0xb0, 0xb1, 0xb4]);
const EA_SLOT_OPERATORS = new Set([0xd7, 0xf7, 0x2047, 0x2048]);
const CJK_LANG_RE = /^(?:ja|ko|zh)(?:[-_]|$)/i;
const LATIN_OPERATOR_LANG_RE = /^(?:ar|he|hi|th)(?:[-_]|$)/i;

/**
 * True when `cp` (outside the CJK break ranges) takes the East Asian slot in a
 * run of language `lang` whose East Asian face is resolved. Runs with an empty
 * East Asian slot keep these characters in the Latin face.
 */
export function isEastAsianSlotSymbol(cp: number, lang: string | null | undefined): boolean {
  if (EA_SLOT_SYMBOLS.has(cp) || (cp >= 0x2460 && cp <= 0x24ff)
    || (cp >= 0x25a0 && cp <= 0x27bf) || (cp >= 0xfe30 && cp <= 0xfe4f)) return true;
  if (EA_SLOT_OPERATORS.has(cp)) return !LATIN_OPERATOR_LANG_RE.test(lang ?? '');
  return cp >= 0x2018 && cp <= 0x201e && CJK_LANG_RE.test(lang ?? '');
}
