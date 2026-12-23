import type { DocxTextRun, FieldRun } from '../types';
import type { NumberFormat } from '@silurus/ooxml-core';
import { isCjkBreakChar, isComplexScriptCodePoint, formatOrdinalNumber, parseFieldFormatSwitch, formatDateTimePicture, parseDateTimePictureSwitch, lineBreakClass } from '@silurus/ooxml-core';
import { bidiClass } from '@silurus/ooxml-core/internal/bidi-line';
import { scriptSlot, type ParagraphLayoutRun } from '../layout/text.js';
import { HEBREW_SCRIPT_SUBTAGS, RTL_PRIMARY_SUBTAGS, wordIsTraditionalChinese } from '../layout/line-compatibility.js';
import { wordNeutralAttachesToActiveScript } from '../layout/script-compatibility.js';
import type { LayoutTextSeg, LineLayoutEnvironment } from './model.js';

/**
 * Resolve the formatting axis that actually governs a run's glyphs.
 *
 * ECMA-376 §17.3.2.30 `w:rtl` marks a run as complex-script. For such a run the
 * complex-script properties take effect — §17.3.2.4 `bCs` (bold), §17.3.2.6
 * `iCs` (italic), §17.3.2.26 `rFonts@cs` (typeface), §17.3.2.39 `szCs` (size) —
 * instead of the non-CS `b`/`i`/`rFonts@ascii`/`sz`, which apply to
 * non-complex (Latin/CJK) text. `bCs`/`iCs` are INDEPENDENT toggles: an absent
 * `bCs`/`iCs` does not inherit `b`/`i`'s value, so a complex-script run that
 * carries only `w:b`/`w:i` renders non-bold/upright (`csBold = boldCs ?? false`,
 * `csItalic = italicCs ?? false`). Thus `w:b` without `w:bCs` remains regular
 * weight, and `w:i` without `w:iCs` remains upright, while the corresponding
 * non-complex text uses the Latin-axis toggle.
 */
/**
 * Split a `w:smallCaps` (§17.3.2.33) run into maximal pieces by character class
 * for sizing. The spec reduces "all SMALL LETTER characters ... two points
 * smaller", so ONLY lowercase letters are `reduced`; uppercase letters AND every
 * non-alphabetic character (digits, punctuation) stay at the FULL run size.
 * So "Introduction" → "I" full + "NTRODUCTION" reduced (matching the heading's
 * "1."), and "co2" → "CO" reduced + "2" full. `reduced` flags the small-cap
 * pieces; the caller still uppercases every piece for display.
 *
 * Whitespace carries no glyph, so it EXTENDS the current piece rather than
 * opening a full-size one — otherwise an inter-word space between two small-cap
 * words would fragment into its own segment and corrupt trailing-space collapse
 * / line breaking. A leading run with no lowercase letter defaults to full size.
 */
export function splitSmallCapsCase(text: string): { text: string; reduced: boolean }[] {
  const out: { text: string; reduced: boolean }[] = [];
  for (const ch of text) {
    // A lowercase letter: unchanged by toLowerCase AND changed by toUpperCase.
    const isLowerLetter = ch.toLowerCase() === ch && ch.toUpperCase() !== ch;
    const reduced = /\s/.test(ch)
      ? (out[out.length - 1]?.reduced ?? false) // whitespace: keep with current piece
      : isLowerLetter;
    const last = out[out.length - 1];
    if (last && last.reduced === reduced) last.text += ch;
    else out.push({ text: ch, reduced });
  }
  return out.length ? out : [{ text, reduced: false }];
}


export type { NoteNumbering } from './model.js';


/** The label of the `ordinal`-th (1-based) automatic note of one kind. */
export function formatNoteNumber(
  ordinal: number,
  numbering: Readonly<{ format: string; start: number }> | undefined,
): string {
  if (!numbering) return String(ordinal);
  const value = numbering.start + ordinal - 1;
  return numbering.format.startsWith('custom:')
    ? formatCustomNoteNumber(value, numbering.format.slice('custom:'.length))
    : formatOrdinalNumber(value, numbering.format as NumberFormat);
}

/** Numbering sequences a custom format token can start (XSLT 1.0 §7.7.1:
 * "any other format token indicates a numbering sequence that starts with
 * that token"): the ST_NumberFormat (§17.18.59) sequence whose first value is
 * the token, e.g. `ア` (U+30A2, the §17.11.17/.18 example) for Katakana. */
const CUSTOM_TOKEN_SEQUENCES: readonly NumberFormat[] = [
  'aiueoFullWidth', 'aiueo', 'decimalEnclosedCircle', 'ideographDigital', 'ganada', 'chosung',
  'arabicAlpha', 'arabicAbjad', 'russianLower', 'russianUpper', 'thaiLetters', 'thaiNumbers',
  'hindiVowels', 'hindiConsonants', 'hindiNumbers', 'hebrew2',
];
let customTokenSequences: ReadonlyMap<string, NumberFormat> | undefined;
function customTokenSequence(token: string): NumberFormat | undefined {
  if (!customTokenSequences) {
    const sequences = new Map<string, NumberFormat>();
    for (const format of CUSTOM_TOKEN_SEQUENCES) {
      const first = formatOrdinalNumber(1, format);
      if (!sequences.has(first)) sequences.set(first, format);
    }
    customTokenSequences = sequences;
  }
  return customTokenSequences.get(token);
}

/** XSLT 1.0 §7.7.1 alphabetic numbering: a, b, …, z, aa, ab, … (bijective
 * base 26 from the token letter's alphabet). */
function xsltAlphabetic(value: number, first: string): string {
  if (value < 1) return String(value);
  const base = first.codePointAt(0)!;
  let rest = value;
  let out = '';
  while (rest > 0) {
    rest -= 1;
    out = String.fromCodePoint(base + (rest % 26)) + out;
    rest = Math.floor(rest / 26);
  }
  return out;
}

/** One XSLT 1.0 §7.7.1 format token applied to a value. A token of decimal
 * digits of one Unicode digit family ending in one (`1`, `001`, `٠٠١`,
 * `０１`) pads to its length in that family; `a`/`A` number alphabetically
 * and `i`/`I` in Roman numerals; another token starts the sequence whose first
 * value it is (`ア` Katakana); a token that starts no known sequence numbers
 * as `1` does. */
/** Decimal value of a Unicode decimal digit (\p{Nd}): digits come in
 * contiguous runs of whole zero-to-nine families. */
function decimalDigitValue(codePoint: number): number | undefined {
  const isDigit = (cp: number) => /^\p{Nd}$/u.test(String.fromCodePoint(cp));
  if (!isDigit(codePoint)) return undefined;
  let start = codePoint;
  while (start > 0 && isDigit(start - 1)) start -= 1;
  return (codePoint - start) % 10;
}

function formatXsltToken(value: number, token: string): string {
  const codePoints = [...token].map((character) => character.codePointAt(0)!);
  const one = codePoints.at(-1)!;
  const zero = one - 1;
  // A digit-family token: zero digits, then that family's one (1, 001, ٠٠١).
  if (decimalDigitValue(one) === 1
    && codePoints.slice(0, -1).every((codePoint) => codePoint === zero)) {
    return [...String(value).padStart(codePoints.length, '0')]
      .map((digit) => String.fromCodePoint(zero + Number(digit))).join('');
  }
  switch (token) {
    case 'a': case 'A': return xsltAlphabetic(value, token);
    case 'i': return value < 1 ? String(value) : formatOrdinalNumber(value, 'lowerRoman');
    case 'I': return value < 1 ? String(value) : formatOrdinalNumber(value, 'upperRoman');
    default: {
      const sequence = customTokenSequence(token);
      return sequence ? formatOrdinalNumber(value, sequence) : String(value);
    }
  }
}

/** A custom numFmt/@format pattern (ECMA-376 §17.11.17/.18 `format`, "the
 * syntax defined by the XSLT format attribute"), XSLT 1.0 §7.7.1: the
 * pattern alternates alphanumeric format tokens (letters and Nd/Nl/No
 * numbers) with separators; a leading separator is the prefix and a trailing
 * one the suffix of the formatted value (`(01)` gives `(03)`, `(1-1)` gives
 * `(3)`). Library reading of a pattern of several tokens ending in an
 * ellipsis ("001, 002, 003, ..."): a list of sample values of one note, so
 * its first token numbers the note with that sample's own prefix and suffix
 * (`(1), (2), ...` gives `(3)`). */
export function formatCustomNoteNumber(value: number, pattern: string): string {
  const parts = pattern.split(/([\p{L}\p{Nd}\p{Nl}\p{No}]+)/u);
  // parts: separator, token, separator, token, …, separator.
  const tokens = parts.filter((_, index) => index % 2 === 1);
  if (tokens.length === 0 || !Number.isSafeInteger(value) || value < 0) return String(value);
  const prefix = parts[0]!;
  const trailing = parts.at(-1)!;
  const formatted = formatXsltToken(value, tokens[0]!);
  // XSLT: the trailing separator is the suffix ("(1-1)" gives "(3)").
  if (tokens.length === 1 || !/(\.\.\.|…)\s*$/u.test(trailing)) return prefix + formatted + trailing;
  // Library reading of a sample list ending in an ellipsis
  // ("001, 002, 003, ..."): the first sample's own suffix, which is the
  // separator after it less the next sample's prefix and the delimiter.
  let between = parts[2]!;
  if (prefix && between.endsWith(prefix)) between = between.slice(0, -prefix.length);
  const suffix = between.replace(/[\s,、，;；]+$/u, '');
  return prefix + formatted + suffix;
}

/** The text or field run whose properties stand for those of an item that
 * carries none (a manual break, an equation without a size): the last one
 * before `idx`, else the first one after it. */
function nearbyTextRun(
  runs: readonly ParagraphLayoutRun[],
  idx: number,
): DocxTextRun | FieldRun | undefined {
  for (let i = idx - 1; i >= 0; i--) if (isTextRun(runs[i])) return runs[i] as unknown as DocxTextRun | FieldRun;
  for (let i = idx + 1; i < runs.length; i++) if (isTextRun(runs[i])) return runs[i] as unknown as DocxTextRun | FieldRun;
  return undefined;
}

const isTextRun = (run: ParagraphLayoutRun): boolean => run.type === 'text' || run.type === 'field';

/** The {@link nearbyTextRun} answer for a run index. The first lookup
 *  scans directly, as one break needs no table; a second lookup fills a table
 *  in two linear passes, so a paragraph of many breaks stays linear. */
export function nearbyTextRunLookup(
  runs: readonly ParagraphLayoutRun[],
): (idx: number) => DocxTextRun | FieldRun | undefined {
  let lookups = 0;
  let nearby: Int32Array | undefined;
  return (idx) => {
    if (++lookups === 1) return nearbyTextRun(runs, idx);
    if (!nearby) {
      nearby = new Int32Array(runs.length).fill(-1);
      let last = -1;
      for (let i = 0; i < runs.length; i++) {
        nearby[i] = last;
        if (isTextRun(runs[i])) last = i;
      }
      let next = -1;
      for (let i = runs.length - 1; i >= 0; i--) {
        if (nearby[i] < 0) nearby[i] = next;
        if (isTextRun(runs[i])) next = i;
      }
    }
    return runs[nearby[idx]] as unknown as DocxTextRun | FieldRun | undefined;
  };
}

export function resolveFieldText(f: FieldRun, environment: LineLayoutEnvironment): string {
  if (f.fieldType === 'page') {
    // ECMA-376 §17.16.5.44 PAGE — "the number of the current page". Use the
    // per-section DISPLAY number (§17.6.12 `w:start` restart), falling back to the
    // raw physical index for a single-section document without `<w:pgNumType>`.
    const n = environment.displayPageNumber ?? environment.pageIndex + 1;
    // §17.16.4.3.1 — the field's own general-formatting switch (`\* roman`, …)
    // OVERRIDES the section format (§17.6.12 `w:fmt`); it is authored ON the field.
    // No switch ⇒ the section format (or decimal for a single-section document).
    const fmt = parseFieldFormatSwitch(f.instruction) ?? environment.pageNumberFormat ?? 'decimal';
    return formatOrdinalNumber(n, fmt);
  }
  // ECMA-376 §17.16.5.42 NUMPAGES — "the number of pages in the current document".
  // This is the DOCUMENT's physical page count and is NOT affected by §17.6.12
  // page-number restart (which only shifts the DISPLAYED number). It IS still
  // subject to the field's own `\*` format switch.
  if (f.fieldType === 'numPages') {
    const fmt = parseFieldFormatSwitch(f.instruction) ?? 'decimal';
    return formatOrdinalNumber(environment.totalPages, fmt);
  }
  // ECMA-376 §17.16.5.16 DATE / §17.16.5.72 TIME — display the CURRENT date/time
  // filtered through the field's `\@` date-time picture (§17.16.4.1). The
  // "current" instant is injected via `environment.currentDateMs` (default = real time,
  // set at the render entry point) so the output is deterministic under test.
  // A field with NO `\@` picture, or one whose picture uses an unimplemented
  // token, falls back to the authored cached result (§17.16.4.1: with no picture
  // the result is formatted "in an implementation-defined manner" — we keep
  // Word's cached rendering rather than invent one).
  if (f.fieldType === 'date' || f.fieldType === 'time') {
    const picture = parseDateTimePictureSwitch(f.instruction);
    if (picture) {
      const now = new Date(environment.currentDateMs ?? Date.now());
      const formatted = formatDateTimePicture(picture, now);
      if (formatted !== null) return formatted;
    }
    return f.fallbackText;
  }
  return f.fallbackText;
}



/** Whether the character of `segment` at `offset` divides like an ideograph
 * (WORD_AUTOFIT_LATIN_WORD_WITH_MARK): one of the East Asian ranges, an emoji
 * beyond U+FFFF, or with w:hint="eastAsia" one that takes the run's East Asian
 * font (§17.3.2.26), in Japanese or Chinese text or, but for a letter, where no
 * East Asian language is known. */
export function dividesLikeIdeograph(segment: LayoutTextSeg, offset: number): boolean {
  const codePoint = segment.text.codePointAt(offset) ?? 0;
  if (codePoint <= 0x7f || segment.wholeWord === true) return false;
  // The planes of ideographs (CJK Unified Ideographs Extension B onwards).
  if (isCjkBreakChar(codePoint) || codePoint >= 0x20000 && codePoint <= 0x3ffff) return true;
  const request = segment.textShapeRequest;
  if (request === undefined) return false;
  const language = (request.eastAsiaLanguage ?? '').toLowerCase();
  const known = /^(?:ja|zh)(?:[-_]|$)/u.test(language);
  if (!known && language !== '') return false;
  const character = String.fromCodePoint(codePoint);
  // The slot table (§17.3.2.26) gives the East Asian font to every character
  // beyond U+FFFF, letters of other scripts too.
  if (request.fontHint !== 'eastAsia') return codePoint > 0xffff && request.complexScript !== true && /\p{Emoji}/u.test(character);
  if (!known && /\p{L}/u.test(character)) return false;
  if (codePoint === 0xb7 && known && language.startsWith('zh') && !wordIsTraditionalChinese(language)) return false;
  return scriptSlot(codePoint, request.complexScript ?? false,
    request.fontHint, request.eastAsiaLanguage, request.eastAsiaFontCharset) === 'eastAsia';
}

/** Returns true when any code point of `text` permits a line break between
 *  adjacent characters (CJK / ideographic). The canonical ranges live in core's
 *  {@link isCjkBreakChar} (single source of truth across all renderers). */
export function hasCJKBreakOpportunity(text: string): boolean {
  for (let i = 0; i < text.length; ) {
    const cp = text.codePointAt(i)!;
    if (isCjkBreakChar(cp)) return true;
    i += cp > 0xffff ? 2 : 1;
  }
  return false;
}

/** Whether a line may end between the characters of `segment`:
 * {@link hasCJKBreakOpportunity}, except in a word of
 * WORD_KOREAN_WORD_BREAKS. */
export function breaksBetweenCharacters(segment: Pick<LayoutTextSeg, 'text' | 'wholeWord'>): boolean {
  return segment.wholeWord !== true && hasCJKBreakOpportunity(segment.text);
}

/** Hangul that isCjkBreakChar covers: syllables, compatibility and halfwidth
 * jamo, the enclosed forms and the tone marks. */
const HANGUL_RE = /[\u302e\u302f\u3131-\u318e\u3200-\u321e\u3260-\u327e\uac00-\ud7a3\uffa0-\uffdc]/;

export function holdsHangul(text: string): boolean {
  return HANGUL_RE.test(text);
}

/** Whether `language` (w:lang@w:eastAsia) is Korean. */
export function isKorean(language: string | null | undefined): boolean {
  return language != null && /^ko(?:[-_]|$)/iu.test(language);
}

/** WORD_KOREAN_WORD_BREAKS: `token` (no break at U+0020 inside) cut where text
 * that breaks as a Latin word does (`whole`: Hangul, and where `koreanAt` says
 * the run is Korean every character but U+3000) meets text that breaks between
 * its characters. Other characters stay with the text before them. */
export function koreanWordParts(
  token: string, koreanAt: (offset: number) => boolean,
): { readonly text: string; readonly whole: boolean }[] {
  const parts: { text: string; whole: boolean }[] = [];
  let start = 0;
  let whole: boolean | undefined;
  for (let at = 0; at < token.length; at += 1) {
    if (!isCjkBreakChar(token.charCodeAt(at))) continue;
    const word = token[at] !== '\u3000' && (HANGUL_RE.test(token[at]!) || koreanAt(at));
    if (whole !== undefined && word !== whole) {
      parts.push({ text: token.slice(start, at), whole });
      start = at;
    }
    whole = word;
  }
  parts.push({ text: token.slice(start), whole: whole === true });
  return parts;
}

// ECMA-376 §17.15.1.18 / §17.18.7 distinguishes punctuation-only compression
// from punctuation-plus-Japanese-kana compression. This is the reviewed
// supported subset: full-width dividing punctuation and closing forms verified
// by the registered Word fixture. U+3017, full-width !, and full-width ? remain
// full-cell in that same matrix and are deliberately excluded.
// JLReq classifies middle dot, colon, and semicolon together (cl-05); their
// whitespace belongs on both sides and must be resolved from the adjacent
// character classes, so they cannot use this trailing-side-only projection.
// Halfwidth U+FF61/U+FF64 are not full-width. Opening punctuation likewise
// needs line-start positioning rather than a pen-advance reduction. The
// implementation-note evidence for the full-width punctuation scope is
// registered in layout/line-compatibility.ts.
export const COMPRESSIBLE_TRAILING_FULL_WIDTH_PUNCTUATION = new Set([
  '、', '。', '，', '．', '」', '』', '】', '）', '］', '｝',
]);

/** Full-width marks outside COMPRESSIBLE_TRAILING_FULL_WIDTH_PUNCTUATION that
 * give way only on a line that needs it
 * (WORD_MODE15_JUSTIFIED_PUNCTUATION_ON_DEMAND): the share of the half cell
 * each may give that lies before the ink. JLReq cl-05 has a quarter of a cell
 * on both sides, an opening bracket (cl-01) its half before the ink, a closing
 * one (cl-02) after it. */
export const ON_DEMAND_LEADING_BLANK_SHARE: ReadonlyMap<string, number> = new Map([
  ['・', 0.5], ['：', 0.5], ['；', 0.5],
  ...[...'（「『【［｛〔〈《“‘'].map((mark) => [mark, 1] as const),
  ...[...'〕〉》”’'].map((mark) => [mark, 0] as const),
]);


/** Full-width Japanese kana characters for
 * `compressPunctuationAndJapaneseKana`. The ranges follow Unicode's Hiragana,
 * Katakana, Katakana Phonetic Extensions, and supplementary Kana blocks while
 * excluding halfwidth Katakana and punctuation such as U+30FB. U+30FC is the
 * shared full-width kana prolonged-sound mark. */
export function isFullWidthJapaneseKana(character: string): boolean {
  const cp = character.codePointAt(0);
  if (cp === undefined) return false;
  return (
    (cp >= 0x3041 && cp <= 0x3096)
    || (cp >= 0x309d && cp <= 0x309f)
    || (cp >= 0x30a1 && cp <= 0x30fa)
    || cp === 0x30fc
    || (cp >= 0x30fd && cp <= 0x30ff)
    || (cp >= 0x31f0 && cp <= 0x31ff)
    || (cp >= 0x1aff0 && cp <= 0x1afff)
    || (cp >= 0x1b000 && cp <= 0x1b16f)
  );
}


// `word-full-width-character-spacing-scope`. Where
// `word-mode15-character-spacing-keeps-punctuation-cells` applies
// (`keepsPunctuationCells`, wordCharacterSpacingKeepsPunctuationCells) the
// punctuation keeps its natural cell, so only kana of
// `compressPunctuationAndJapaneseKana` remain eligible.
export function characterSpacingControlCompresses(
  grapheme: string,
  setting: string | undefined,
  keepsPunctuationCells: boolean,
): boolean {
  const punctuation = !keepsPunctuationCells
    && COMPRESSIBLE_TRAILING_FULL_WIDTH_PUNCTUATION.has(grapheme);
  switch (setting) {
    case 'compressPunctuation':
      return punctuation;
    case 'compressPunctuationAndJapaneseKana':
      return punctuation || isFullWidthJapaneseKana(grapheme);
    case 'doNotCompress':
    default:
      return false;
  }
}


/** Shift a SEA break-offset list (issue #797) onto a suffix that drops the first
 *  `cut` UTF-16 units: keep offsets strictly greater than `cut` and rebase them.
 *  Used when a Thai/Lao/Khmer segment is split (line wrap) or resumed at a
 *  pagination boundary. A non-SEA segment (`offsets === undefined`) stays
 *  non-SEA; a SEA segment stays SEA-flagged (returns `[]` when no dictionary
 *  boundary remains, so an over-long FINAL word still takes the SEA path and is
 *  split grapheme-safely rather than by code point). */
export function rebaseSeaBreaks(offsets: readonly number[] | undefined, cut: number): readonly number[] | undefined {
  if (offsets === undefined) return undefined;
  const out: number[] = [];
  for (const o of offsets) if (o > cut) out.push(o - cut);
  return out;
}


/** Extend an accepted split point through IMMEDIATELY FOLLOWING IDEOGRAPHIC
 *  SPACES (U+3000): the fullwidth space belongs to the line it ends, hanging
 *  past the band (JLReq line-end ideographic-space handling — the same
 *  allowance fitCJKPrefix's fit predicate applies), so a split must never
 *  strand it at the head of the next line — including the FORCE-FIT paths
 *  where the band is narrower than a single glyph (a one-glyph-wide form
 *  label column). A zero split (whole-run move / kinsoku retraction) is left
 *  untouched, and so is every split where the spaces do not hang
 *  (WORD_IDEOGRAPHIC_SPACE_LINE_END). */
export function extendThroughTrailingIdeographicSpaces(chars: string[], split: number, hangs: boolean): number {
  let end = split;
  while (hangs && end > 0 && chars[end] === '\u3000') end += 1;
  return end;
}


/**
 * Split a text run into layout-segment strings.
 * Each segment is an atomic unit for word-level fitting; CJK overflow is handled in layoutLines.
 */
/**
 * Decide whether a `w:lang w:bidi` tag (§17.3.2.20) designates an RTL
 * complex-script language, so the run's European digits are classified AN
 * (Word's date ordering; a Hebrew-script language keeps them EN,
 * WORD_RTL_DIGITS). The tag's primary subtag (before the first '-') is
 * matched against {@link RTL_PRIMARY_SUBTAGS}. When the tag is absent OR a
 * malformed/unknown value (e.g. the "ae-AR" seen in real-world files), fall
 * back to whether the run is explicitly rtl-marked — `w:rtl` already asserts
 * the run is complex-script RTL content.
 */
export function isRtlBidiLang(langBidi: string | undefined, runIsRtl: boolean): boolean {
  if (langBidi) {
    const primary = langBidi.split('-')[0].toLowerCase();
    if (HEBREW_SCRIPT_SUBTAGS.has(primary)) return false;
    if (RTL_PRIMARY_SUBTAGS.has(primary)) return true;
  }
  return runIsRtl;
}


/**
 * Split `text` into maximal runs that are uniformly complex-script or not, per
 * §17.3.2.26 per-character classification. Returns `[{text, cs}]` in logical
 * order. Used only when a run has NO explicit `w:rtl`/`w:cs` (which would force
 * the whole run to cs); otherwise the caller treats the entire piece as cs.
 *
 * Under `word-neutral-script-attachment`, digits / spaces / punctuation attach
 * to the PRECEDING slice so a number embedded in Arabic ("نص 12 نص") does not
 * fragment into extra segments. A leading neutral run takes the first strong
 * slice's class.
 */
export function splitByComplexScript(text: string): { text: string; cs: boolean }[] {
  const out: { text: string; cs: boolean }[] = [];
  let curCs: boolean | null = null;
  let buf = '';
  for (const ch of text) {
    const cp = ch.codePointAt(0) as number;
    // Neutral (non-letter) characters do not switch the active class; they ride
    // with whatever script is currently open (or the next one if none yet).
    if (wordNeutralAttachesToActiveScript(ch)) {
      buf += ch;
      continue;
    }
    const cs = isComplexScriptCodePoint(cp);
    if (curCs === null) {
      curCs = cs;
      buf += ch;
    } else if (cs === curCs) {
      buf += ch;
    } else {
      out.push({ text: buf, cs: curCs });
      curCs = cs;
      buf = ch;
    }
  }
  if (buf.length > 0) out.push({ text: buf, cs: curCs ?? false });
  return out;
}


/**
 * Split a (non-complex-script) string into maximal runs that are uniformly
 * East-Asian (CJK) or not, per the §17.3.2.26 ascii/eastAsia axis split. Returns
 * `[{text, ea}]` in logical order. CJK classification uses the canonical
 * {@link isCjkBreakChar} from `@silurus/ooxml-core` — the SAME predicate the body
 * wrap/justify paths use. Text-box text now feeds this splitter too (its runs are
 * adapted to body runs and run through {@link buildSegments}), so the eastAsia
 * face is picked consistently across body and shape with no name heuristics. Each
 * returned slice stays single-font when emitted, preserving the
 * measure==draw / docGrid char-grid invariant.
 *
 * Boundary rule: classification is purely per code point (every CJK code point
 * opens/continues an `ea` run; every other code point a `latin` run). This is
 * intentionally simpler than {@link splitByComplexScript}'s neutral-attachment —
 * a digit between two ideographs is Latin/ascii either way (§17.3.2.26 assigns
 * ASCII digits to the ascii face), and a single fillText anchors to the cumulative
 * whole-string advance, so the visible spacing is unchanged.
 *
 * NOTE: this split decides the FONT slot only. `linesAndChars` applies its pitch
 * to both partitions. The pre-existing non-`linesAndChars` fallback uses the
 * grid's own `EAST_ASIAN_RE` purity test (see `gridSegDeltaPx`/`eaGlyphCount`),
 * not the `ea` font-slot flag here.
 */
export function splitByEastAsia(text: string): { text: string; ea: boolean }[] {
  const out: { text: string; ea: boolean }[] = [];
  let curEa: boolean | null = null;
  let buf = '';
  for (const ch of text) {
    const cp = ch.codePointAt(0) as number;
    const ea = isCjkBreakChar(cp);
    if (curEa === null || ea === curEa) {
      curEa = ea;
      buf += ch;
    } else {
      out.push({ text: buf, ea: curEa });
      curEa = ea;
      buf = ch;
    }
  }
  if (buf.length > 0) out.push({ text: buf, ea: curEa ?? false });
  return out;
}


/** How a w:bidi language reads the European digits of a w:rtl run
 * (WORD_RTL_DIGITS): as European numbers, or as Arabic numbers, which a slash
 * parts (`parted`) or joins. A malformed or unknown tag, and a language that
 * is not written from right to left, keep the slash. */
export type RtlNumbers = 'european' | 'arabic' | 'parted';

export function rtlNumbers(langBidi: string | undefined): RtlNumbers {
  if (!isRtlBidiLang(langBidi, true)) return 'european';
  return !langBidi || isRtlBidiLang(langBidi, false) ? 'parted' : 'arabic';
}

/** A stretch of a token of a w:rtl run. `number`: one number, which takes the
 * ascii slot. `arabic`: its digits are Arabic numbers (UAX#9 AN), or it is the
 * slash that parts two numbers. */
export interface DigitSlice { readonly text: string; readonly number: boolean; readonly arabic: boolean }

/** The class of the last strong letter of `text` (UAX#9). */
export function lastStrongLetter(text: string): 'L' | 'R' | 'AL' | undefined {
  let last: 'L' | 'R' | 'AL' | undefined;
  for (const character of text) {
    const type = bidiClass(character.codePointAt(0)!);
    if (type === 'L' || type === 'R' || type === 'AL') last = type;
  }
  return last;
}

const isEuropeanDigit = (code: number): boolean => code >= 0x30 && code <= 0x39;

/**
 * Split a token of a w:rtl run into its numbers and the text between them, so
 * that the per-line bidi pass (which works at segment granularity) can place
 * the numbers of "1/2/2020" one by one and each takes its font slot.
 *
 * `numbersAt` reads the w:bidi language at an offset. The last letter before
 * the digits decides with it (`state`, kept across the stretch of w:rtl runs):
 * digits after a Latin letter stay with it, and those after an Arabic letter
 * or none are Arabic numbers.
 *
 * UAX#9 W4: a SINGLE common separator (`.`, `,`, `:`, NBSP, and a slash that
 * does not part) between two digits joins them into ONE number.
 */
export function digitSlices(
  text: string,
  state: { lastLetter?: 'L' | 'R' | 'AL' },
  numbersAt: (offset: number) => RtlNumbers,
): DigitSlice[] {
  const slices: DigitSlice[] = [];
  let start = 0;
  const push = (end: number, number: boolean, arabic: boolean): void => {
    if (end > start) slices.push({ text: text.slice(start, end), number, arabic });
    start = end;
  };
  const digitAt = (offset: number): boolean => isEuropeanDigit(text.charCodeAt(offset)) && numbersAt(offset) !== 'european';
  // A date whose parts are formatted apart continues in the neighbouring run.
  const numberAt = (offset: number): boolean => offset < 0 || offset >= text.length
    || ['EN', 'AN'].includes(bidiClass(text.charCodeAt(offset)));
  const joins = (offset: number): boolean => {
    const character = text[offset];
    return character === '.' || character === ',' || character === ':' || character === '\u00a0'
      || (character === '/' && numbersAt(offset) === 'arabic');
  };
  for (let offset = 0; offset < text.length;) {
    const code = text.codePointAt(offset)!;
    if (!isEuropeanDigit(code)) {
      const type = bidiClass(code);
      if (type === 'L' || type === 'R' || type === 'AL') state.lastLetter = type;
      if (code === 0x2f && state.lastLetter !== 'L' && numbersAt(offset) === 'parted'
        && numberAt(offset - 1) && numberAt(offset + 1)) {
        push(offset, false, false);
        push(offset + 1, false, true);
      }
      offset += code > 0xffff ? 2 : 1;
    } else if (state.lastLetter === 'L' || !digitAt(offset)) {
      offset += 1;
    } else {
      push(offset, false, false);
      do offset += 1;
      while (digitAt(offset) || (joins(offset) && digitAt(offset + 1)));
      push(offset, true, state.lastLetter !== 'R');
    }
  }
  push(text.length, false, false);
  return slices.length > 0 ? slices : [{ text, number: false, arabic: false }];
}


/** A UAX #14 glue (GL) or word-joiner (WJ) character, which
 * WORD_GLUE_CHARACTER_NO_BREAK keeps attached on both sides. */
export function isWordGlueCodeUnit(code: number): boolean {
  if (Number.isNaN(code)) return false;
  const cls = lineBreakClass(code);
  return cls === 'GL' || cls === 'WJ';
}

/** Words of `text`, each with its trailing U+0020 sequence: the line's
 * ordinary break opportunities. A space sequence beside a glue character
 * (WORD_GLUE_CHARACTER_NO_BREAK) breaks nothing and stays inside its word. */
export function splitTextForLayout(text: string): string[] {
  const result: string[] = [];
  let i = 0;
  while (i < text.length) {
    let j = i;
    for (;;) {
      while (j < text.length && text[j] !== ' ') j++;
      const spaces = j;
      while (j < text.length && text[j] === ' ') j++;
      if (j < text.length && (isWordGlueCodeUnit(text.charCodeAt(j))
        || (spaces > 0 && isWordGlueCodeUnit(text.charCodeAt(spaces - 1))))) continue;
      break;
    }
    if (j > i) result.push(text.slice(i, j));
    i = j;
  }
  return result.length ? result : [text];
}
