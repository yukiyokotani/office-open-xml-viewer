import {
  excelDateTimeSectionNameTexts,
  excelSystemDateTimeTexts,
  formatExcelDateTime,
  generalSectionAffixes,
  formatLocalizedExcelBuiltinDate,
  groupDigits,
  numberFormatSymbols,
  resolveRegionalFormat,
  numberSymbolTexts,
  formatSectionLocales,
  type NumberSymbols,
  localizedExcelBuiltinDateTexts,
  isDateFormatSection,
  isExcelDisplayDateSerial,
  roundDecimalHalfUp,
  selectFormatSection,
  splitFormatSections,
  textSectionIndex,
} from '@silurus/ooxml-core';
import type { Cell, CellValue, NumFmt, Styles } from './types.js';

// Workbook paint and lookup supply their concrete regional format. Exported
// standalone helpers default to the calling realm’s regional format.
function cellValueText(value: CellValue): string {
  switch (value.type) {
    case 'empty': return '';
    case 'text': return value.text;
    case 'number': return String(value.number);
    case 'bool': return value.bool ? 'TRUE' : 'FALSE';
    case 'error': return value.error;
    // `shared` cells are resolved to `text` (see shared-strings.ts) before any
    // consumer runs, so this is unreachable at runtime — present only to keep
    // the switch exhaustive over CellValue.
    case 'shared': return '';
  }
}

/**
 * A formatted cell value together with any text colour the number-format code
 * asked for (§18.8.30 "Specify colors"). `color` is a `#RRGGBB` hex when the
 * matched section began with a `[Red]`/…/`[ColorN]` token, otherwise absent.
 */
export interface FormattedCell {
  text: string;
  color?: string;
  /** Paint '#' across the available cell width, rather than `text`: a date
   *  or time with no display (`text` is then "#"), or, set by paint, a number
   *  wider than its cell (`text` stays the value). */
  fill?: boolean;
  /** `text` without the one copy of its format's `*x` repeat character
   *  (§18.8.30), when it has one. The repeat only fills spare width: Excel
   *  shows `12` under `*x0` and `0*-` in a column too narrow for `x12` and
   *  `12-` (control workbooks, issue #2592), so this is the text a cell must
   *  hold. */
  required?: string;
  /** The characters of the `_x` pads (§18.8.30: a space the width of `x`) that
   *  open and close the format section. A number's `text` has a plain space for
   *  each (`inText`), a text's has nothing; paint makes up the rest. */
  pads?: { start?: string; end?: string; inText?: boolean };
  /** The text is a number in the General format, which shortens to the
   *  available width (§18.8.30). */
  general?: boolean;
  /** Decimal symbol for the width-dependent forms of an authored General. */
  generalDecimal?: string;
  /** Value of a composed General section after sign and scale handling. */
  generalValue?: number;
  /** The literals around the General keyword of the section, which every
   *  width-dependent form keeps. */
  generalAffixes?: GeneralSectionAffixes;
  /** The General number is shown through a text format (`@`, built-in 49) or
   *  between literals; see {@link generalForms} for what that changes. */
  generalComposed?: boolean;
  /** The format has a text section alone (`@`, built-in 49, `"ID "@`): the
   *  number is aligned as text under General alignment. */
  textFormat?: boolean;
}

type GeneralSectionAffixes = NonNullable<ReturnType<typeof generalSectionAffixes>>;

/** A conditional-format number format: a dxf's id and code, with the
 *  section divisors of an OpenDocument display factor. */
type CfNumFmt = { numFmtId: number; formatCode: string | null; sectionDivisors?: number[] };

/** A `numFmtId` → `<numFmt>` lookup of one `styles.numFmts`, built once by a
 *  caller that formats many cells in one pass (the renderer, find) instead
 *  of a linear `numFmts` search per cell. */
export interface StyleNumFmtIndex {
  get(numFmtId: number): NumFmt | undefined;
}

/** Build a {@link StyleNumFmtIndex} that answers as
 *  `numFmts?.find(f => f.numFmtId === id)` does: a repeated id keeps its
 *  FIRST entry, and `NaN` is never indexed (`===` never matches it, whereas
 *  `Map` keys compare by SameValueZero). A collection that is not an array of
 *  objects keeps the linear search, so it succeeds or fails as before.
 *
 *  Contract: `numFmts` is library-owned plain data — parser output decoded
 *  by `JSON.parse` or a structured clone, or the delimited-text loader's own
 *  literal (data properties only, no getters), which no public API hands to
 *  callers for mutation (Node exposes its copy
 *  recursively frozen). The index reflects `numFmts` as it is now; build it
 *  per pass, never cache it across passes. Find reads the workbook's own
 *  parsed styles, so it builds one per sheet it searches. Callers formatting
 *  single cells or caller-supplied styles (`cellText`, validation lists, the
 *  OpenDocument facade) keep the linear search by not passing an index. */
export function indexStyleNumFmts(numFmts: readonly NumFmt[] | undefined): StyleNumFmtIndex {
  if (Array.isArray(numFmts)) {
    let wellFormed = true;
    for (let i = 0; i < numFmts.length; i++) {
      const format: unknown = numFmts[i];
      if (typeof format !== 'object' || format === null) { wellFormed = false; break; }
    }
    if (wellFormed) {
      const index = new Map<number, NumFmt>();
      for (const format of numFmts) {
        if (Number.isNaN(format.numFmtId) || index.has(format.numFmtId)) continue;
        index.set(format.numFmtId, format);
      }
      return index;
    }
  }
  return { get: (numFmtId) => numFmts?.find(f => f.numFmtId === numFmtId) };
}

/**
 * Backward-compatible string entry point. Returns exactly the display string
 * (colour discarded). Kept as the primary export so existing call sites
 * (find, validation-list, workbook.cellText) are unaffected — the renderer,
 * which needs the colour, calls {@link formatCellValueWithColor} instead.
 */
export function formatCellValue(
  cell: Cell,
  styles: Styles,
  cfNumFmt?: CfNumFmt | null,
  date1904 = false,
  regionalFormat = resolveRegionalFormat(),
): string {
  return formatCellValueWithColor(cell, styles, cfNumFmt, date1904, undefined, regionalFormat).text;
}

export function formatCellValueWithColor(
  cell: Cell,
  styles: Styles,
  cfNumFmt?: CfNumFmt | null,
  /** Workbook date system (`<workbookPr date1904>`, §18.2.28). `true` resolves
   *  serial dates against the 1904 epoch (§18.17.4.1). Defaults to false (1900
   *  date system) so callers that don't thread the flag are unaffected. */
  date1904 = false,
  /** {@link indexStyleNumFmts} of `styles.numFmts`, built in the caller's
   *  current pass; absent → a linear search. */
  numFmtIndex?: StyleNumFmtIndex,
  regionalFormat = resolveRegionalFormat(),
): FormattedCell {
  // Resolve the effective format once so both the numeric and text paths
  // honour the same precedence: CF dxf numFmt > style numFmt (§18.8.15).
  const xf = styles.cellXfs[cell.styleIndex ?? 0];
  const styleNumFmtId = xf?.numFmtId ?? 0;
  const styleNumFmt = numFmtIndex
    ? numFmtIndex.get(styleNumFmtId)
    : styles.numFmts?.find(f => f.numFmtId === styleNumFmtId);
  const styleFmt = styleNumFmt?.formatCode ?? null;
  const effectiveFmtId = cfNumFmt?.numFmtId ?? styleNumFmtId;
  // A matched differential format replaces the id/code pair. An absent CF
  // code implies its built-in format, rather than inheriting the base code.
  const effectiveFmt = cfNumFmt ? cfNumFmt.formatCode : styleFmt;
  const effectiveNumFmt = cfNumFmt ?? styleNumFmt;

  // Non-numeric cells still need to honour the 4th format section (text).
  // §18.8.30: format sections are positive;negative;zero;text. An empty text
  // section hides the value (Excel's `;;;` trick used for chart-placeholder
  // cells like D3 in the holiday-budget sample), and `@` substitutes the
  // original text. Cells without a 4-section format pass through unchanged.
  if (cell.value.type !== 'number') {
    const text = cellValueText(cell.value);
    const code = effectiveFmt || BUILTIN_NUMERIC_FMT[effectiveFmtId];
    return code ? applyTextSection(text, code) : { text };
  }

  // Library policy: cell values are rendered from the cached `<v>` only
  // (ECMA-376 §18.3.1.96). Cell formulas (`<f>`, §18.3.1.40) are never
  // calculated, including volatile functions such as TODAY()/NOW(). Replacing
  // one volatile cell with the current time would leave every cell derived from
  // it at its cached value, so the render would be internally inconsistent; the
  // cached values the producing application saved together are authoritative.
  // A formula cell without a cached value is rendered like any other empty
  // cell, regardless of which function it calls.
  return applyFormat(
    cell.value.number, effectiveFmtId, effectiveFmt, date1904,
    effectiveNumFmt?.sectionDivisors, formatSectionLocales(effectiveNumFmt), regionalFormat,
  );
}

/** The divisor of numeric section `index`: a finite positive factor, else 1. */
function sectionDivisor(divisors: readonly number[] | undefined, index: number): number {
  const divisor = divisors?.[index];
  return divisor !== undefined && Number.isFinite(divisor) && divisor > 0 ? divisor : 1;
}

/**
 * Apply the text section of an Excel number format to a text value.
 * ECMA-376 §18.8.30 "Include a section for text entry":
 *   - The text section, if present, is the *last* section.
 *   - With four sections, section[3] is unconditionally the text section (so
 *     the `;;;` "hide everything" idiom hides text via an empty 4th section).
 *   - With fewer sections, the format has a text section only if its last
 *     section contains `@`; otherwise "text entered in a cell is not affected
 *     by the format code" and passes through unchanged.
 *   - `@` substitutes the original text; quoted / escaped literals are emitted;
 *     `[...]` metadata follows the numeric conventions, and `*x` is dropped.
 *   - `_x` at either end insets the text (`_(@_)`): it stays out of the string,
 *     which find, copy and line wrapping read, and becomes {@link FormattedCell.pads}.
 *     Elsewhere it is one space, as in a number.
 */
function applyTextSection(text: string, formatCode: string): FormattedCell {
  const sections = splitFormatSections(formatCode);
  const textIndex = textSectionIndex(sections);
  // Without a text section, text is unaffected by the format.
  if (textIndex < 0) return { text };
  let section = sections[textIndex];
  if (section === '') return { text: '' };
  const pads = sectionPads(section);
  if (pads) section = section.replace(START_PAD, '$1').replace(END_PAD, '$1');
  let out = '';
  let i = 0;
  while (i < section.length) {
    const ch = section[i];
    if (ch === '"') {
      i++;
      while (i < section.length && section[i] !== '"') out += section[i++];
      if (i < section.length) i++;
    } else if (ch === '\\') {
      if (i + 1 < section.length) out += section[i + 1];
      i += 2;
    } else if (ch === '[') {
      while (i < section.length && section[i] !== ']') i++;
      if (i < section.length) i++;
    } else if (ch === '@') {
      out += text;
      i++;
    } else if (ch === '_' || ch === '*') {
      if (ch === '_') out += ' ';
      i += 2;
    } else {
      out += ch;
      i++;
    }
  }
  return pads ? { text: out, pads } : { text: out };
}

const START_PAD = /^((?:\[[^\]]*\])*)_(.)/su;
// Read token by token: `_` is no pad inside quotes or after `\`, `_` or `*`.
const END_PAD = /^((?:"[^"]*"|[\\_*].|[^"\\_*])*?)_(.)$/su;

/** The `_x` pads at the two ends of a format section, if it has any. */
function sectionPads(section: string): FormattedCell['pads'] {
  const start = START_PAD.exec(section)?.[2];
  const end = END_PAD.exec(section)?.[2];
  return start || end ? { start, end } : undefined;
}

// ────────────────────────────────────────────────────────────────
// Date / time formatting  (ECMA-376 §18.8.30)
// ────────────────────────────────────────────────────────────────

// Built-in numFmtId → format code. ID 14 is handled separately because
// ECMA-376 §18.8.30 permits built-in formats to be interpreted differently
// according to the implementing application's UI language. IDs 15-22 use the
// generic table's patterns here; IDs 27-31 and 50-58 are East-Asian (Japanese)
// locale built-ins that Office ships pre-assigned when authored in ja-JP.
const BUILTIN_DATE_FMT: Record<number, string> = {
  15: 'd-mmm-yy',
  16: 'd-mmm',
  17: 'mmm-yy',
  18: 'h:mm AM/PM',
  19: 'h:mm:ss AM/PM',
  20: 'h:mm',
  21: 'h:mm:ss',
  22: 'm/d/yyyy h:mm',
  // Japanese locale built-ins (East-Asian Office). Values mirror what
  // Excel ja-JP writes for these IDs.
  27: '[$-411]ge.m.d',
  28: '[$-411]ggge"年"m"月"d"日"',
  29: '[$-411]ggge"年"m"月"d"日"',
  30: 'm/d/yy',
  31: 'yyyy"年"m"月"d"日"',
  45: 'mm:ss',
  46: '[h]:mm:ss',
  // MS-OE376 §2.1.739(a): Office resolves the ECMA table's `mmss.0`
  // to `mm:ss.0`. Use that documented Office pattern, as for built-in 14.
  47: 'mm:ss.0',
  50: '[$-411]ge.m.d',
  51: '[$-411]ggge"年"m"月"d"日"',
  52: 'yyyy"年"m"月"',
  53: 'm"月"d"日"',
  54: '[$-411]ggge"年"m"月"d"日"',
  55: 'yyyy"年"m"月"',
  56: 'm"月"d"日"',
  57: '[$-411]ge.m.d',
  58: '[$-411]ggge"年"m"月"d"日"',
};

// Built-in numeric numFmtIds with a well-defined pattern (§18.8.30 p.1776
// "All Languages" table, and 5 to 8 and 41 to 44, which it leaves out),
// formatted by the same grammar engine as custom codes. The chart parser's
// `builtin_number_format_code` holds the same codes for labels linked to cells.
const BUILTIN_NUMERIC_FMT: Record<number, string> = {
  1: '0',
  2: '0.00',
  3: '#,##0',
  4: '#,##0.00',
  // Currency, as 42 and 44 below. The currency is that of the region Excel
  // runs in; Excel writes these codes into the files it saves, so a file
  // without one comes from another writer and does not tell the currency. Like
  // the other built-ins of this table they have the en-US rendition, which is
  // also how other readers and writers define these ids. The regional format
  // gives the separators only: it does not name a currency, and another symbol
  // would restate the amount.
  5: '"$"#,##0_);\\("$"#,##0\\)',
  6: '"$"#,##0_);[Red]\\("$"#,##0\\)',
  7: '"$"#,##0.00_);\\("$"#,##0.00\\)',
  8: '"$"#,##0.00_);[Red]\\("$"#,##0.00\\)',
  9: '0%',
  10: '0.00%',
  11: '0.00E+00',
  12: '# ?/?',
  13: '# ??/??',
  37: '#,##0 ;(#,##0)',
  38: '#,##0 ;[Red](#,##0)',
  39: '#,##0.00;(#,##0.00)',
  40: '#,##0.00;[Red](#,##0.00)',
  // Accounting. Excel reports this code for a cell of format 41 whose file has
  // none; 43 is the same with decimals, 42 and 44 with the currency symbol.
  41: '_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)',
  42: '_("$"* #,##0_);_("$"* (#,##0);_("$"* "-"_);_(@_)',
  43: '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)',
  44: '_("$"* #,##0.00_);_("$"* (#,##0.00);_("$"* "-"??_);_(@_)',
  48: '##0.0E+0',
};

// ECMA-376 Part 1 §18.8.30 ("General" format, Numbers) specifies the General
// display of a number:
// - "display the full number up to 11 digits (inc. decimal point)"; its
//   "Floating point rule" makes that a cap of 11 characters, "not including
//   negative sign, but includes leading zeros and decimal separator".
// - A number too large switches to exponential format; too many significant
//   digits truncate (round) the display. "The optimal method of display is based
//   on the available cell width", and when no form fits that width the cell
//   shows "#" across its width.
// - Exponential format needs room for at least five characters (`xE-xx`). It
//   is used when the integer part does not fit, when not even one non-zero
//   digit fits in fixed-point form (negative exponent), and when a lossy
//   fixed-point form of a negative-exponent value would show fewer digits than
//   the exponential form (§18.8.30 conditions 2-4).
// The display works on Excel's 15-significant-digit value (Microsoft KB78113),
// which also keeps binary noise (0.1 + 0.2 = 0.30000000000000004) off screen.
// An exponential mantissa carries at most 6 significant digits
// (`1.23457E+11`), as Excel and the SheetJS SSF / Apache POI General
// emulations show.
const GENERAL_MAX_CHARS = 11;
const GENERAL_EXPONENTIAL_MAX_DECIMALS = 5;
const GENERAL_SOURCE_DIGITS = 15;

/** A positive finite value as 15 significant decimal digits `d0.d1d2… × 10^exp`,
 *  the digits as a string: every General form is a few slices of it. */
interface DecimalDigits { digits: string; exp: number }

function decimalDigits(abs: number): DecimalDigits {
  // `d.dddddddddddddde±x`
  const text = abs.toExponential(GENERAL_SOURCE_DIGITS - 1);
  return {
    digits: text[0] + text.slice(2, GENERAL_SOURCE_DIGITS + 1),
    exp: Number(text.slice(GENERAL_SOURCE_DIGITS + 2)),
  };
}

const ZEROS = '0'.repeat(32);
const zeros = (count: number): string => (count <= ZEROS.length ? ZEROS.slice(0, count) : '0'.repeat(count));

/** `text` without its trailing zeros. */
function withoutTrailingZeros(text: string): string {
  let end = text.length;
  while (end > 0 && text.charCodeAt(end - 1) === 48) end--;
  return end === text.length ? text : text.slice(0, end);
}

/** Rounds `value` half-up to `count` significant digits. `count === 0` rounds
 *  to the decade above the leading digit: one unit there, or zero (no digits);
 *  a negative count is zero. */
function roundSignificant(value: DecimalDigits, count: number): DecimalDigits {
  if (count < 0) return { digits: '', exp: value.exp };
  const { digits } = value;
  if (count >= digits.length) return value;
  const kept = digits.slice(0, count);
  if (digits.charCodeAt(count) < 53) return { digits: kept, exp: value.exp };
  // Add one unit in the last kept place: the nines at the end turn to zeros.
  let i = count - 1;
  while (i >= 0 && kept.charCodeAt(i) === 57) i--;
  // Carry out of the leading digit (or count === 0 rounding up): 10^(exp+1).
  if (i < 0) return { digits: '1', exp: value.exp + 1 };
  return {
    digits: kept.slice(0, i) + String.fromCharCode(kept.charCodeAt(i) + 1) + zeros(count - 1 - i),
    exp: value.exp,
  };
}

/** Fixed-point text of `value` rounded to `decimals` places, trailing
 *  fractional zeros dropped; `null` when the rounded value is zero. */
function fixedText(value: DecimalDigits, decimals: number): string | null {
  const { digits, exp } = roundSignificant(value, value.exp + 1 + decimals);
  if (withoutTrailingZeros(digits) === '') return null;
  let intPart: string;
  let frac: string;
  if (exp >= 0) {
    // The digits down to the units place, then those after it.
    intPart = digits.length > exp ? digits.slice(0, exp + 1) : digits + zeros(exp + 1 - digits.length);
    frac = digits.slice(exp + 1, exp + 1 + decimals);
  } else {
    intPart = '0';
    frac = (zeros(-exp - 1) + digits).slice(0, decimals);
  }
  frac = withoutTrailingZeros(frac);
  return frac ? `${intPart}.${frac}` : intPart;
}

/** Excel's General exponent: uppercase E, always signed, at least two digits. */
function formatExcelExponent(exponent: number): string {
  const sign = exponent >= 0 ? '+' : '-';
  return `E${sign}${Math.abs(exponent).toString().padStart(2, '0')}`;
}

/** The fixed-point General form within `budget` characters, or `null` when the
 *  integer part does not fit or no non-zero digit would remain. */
function generalFixed(value: DecimalDigits, budget: number): string | null {
  if (value.exp >= 0) {
    const intDigits = value.exp + 1;
    if (intDigits > budget) return null;
    // A rounding carry (9999.6 -> 10000) can add an integer digit; drop one
    // more decimal and retry until the text fits the budget.
    for (let decimals = Math.max(0, budget - intDigits - 1); decimals >= 0; decimals--) {
      const text = fixedText(value, decimals);
      if (text !== null && text.length <= budget) return text;
    }
    return null;
  }
  // "0." plus the decimals left in the budget; a one-character budget can only
  // show a value that rounds to 1.
  const text = fixedText(value, Math.max(0, budget - 2));
  return text !== null && text.length <= budget ? text : null;
}

/** The exponential General form within `budget` characters (mantissa up to 6
 *  significant digits, trailing zeros dropped), or `null` when even `dE+xx`
 *  does not fit. */
function generalExponential(value: DecimalDigits, budget: number): string | null {
  // `dE+xx` is the shortest there is, and each mantissa decimal past the
  // first costs a character more than `d.dE+xx`: no wider rounding fits.
  if (budget < 5) return null;
  for (let decimals = Math.min(GENERAL_EXPONENTIAL_MAX_DECIMALS, Math.max(0, budget - 6)); decimals >= 0; decimals--) {
    const { digits, exp } = roundSignificant(value, decimals + 1);
    const frac = withoutTrailingZeros(digits.slice(1));
    const text = `${digits[0]}${frac ? `.${frac}` : ''}${formatExcelExponent(exp)}`;
    if (text.length <= budget) return text;
  }
  return null;
}

/** Number of significant digits a General form shows. */
function shownDigits(text: string): number {
  return text.split('E')[0].replace('.', '').replace(/^0+/, '').length;
}

/** The General form of a positive value within a `budget`-character cap
 *  (§18.8.30 conditions for switching to exponential format). */
function generalForBudget(value: DecimalDigits, budget: number): string | null {
  const fixed = generalFixed(value, budget);
  if (fixed !== null && value.exp >= 0) return fixed;
  const exponential = generalExponential(value, budget);
  if (fixed === null || exponential === null) return fixed ?? exponential;
  // Negative exponent: keep fixed point while it shows every significant
  // digit, or while exponential form would not show more of them.
  const significant = withoutTrailingZeros(value.digits).length;
  const fixedDigits = shownDigits(fixed);
  if (fixedDigits >= significant) return fixed;
  return shownDigits(exponential) > fixedDigits ? exponential : fixed;
}

/** What stands around the forms of a General number: the decimal symbol, the
 *  literals of its section, and whether it is composed (see
 *  {@link generalForms}). */
interface GeneralFormContext {
  decimal: string;
  /** The literals of a General section (§18.8.30), which stand around every
   *  form and are measured with it; its `%` scales the value. */
  affixes?: GeneralSectionAffixes;
  composed?: boolean;
}

/** The widest General form of a positive finite value where that is the
 *  number as written (to General's 15 significant digits): up to eleven
 *  characters without an exponent hold every digit, so no character budget
 *  rounds it. `null` for any other value. */
function writtenGeneralForm(abs: number): string | null {
  let written = String(abs);
  // Binary noise past the 15 digits General works on (205500.82299999997):
  // the number those digits write, which a double holds exactly.
  // (The largest doubles round up out of range there, to `Infinity`: such a
  // text is no number as written, like one with an exponent.)
  if (written.length > GENERAL_SOURCE_DIGITS) written = String(Number(abs.toPrecision(GENERAL_SOURCE_DIGITS)));
  return written.length <= GENERAL_MAX_CHARS && /^[\d.]+$/.test(written) ? written : null;
}

/** The length of the rounded integer after which Excel was measured to show
 *  a composed General's exponential form of the same length (see
 *  {@link generalForms}). */
const MEASURED_TIE_DIGITS = 5;

/**
 * The texts Excel's General format has for a number (ECMA-376 §18.8.30),
 * widest first. Each character budget from the 11-character cap (sign
 * excluded) down to one has a single General form: narrower budgets first
 * drop rounded decimal places, then switch to exponential form as the
 * §18.8.30 conditions require. A positive value below one ends in its
 * rounded integer, `0`: Excel shows that where neither a decimal nor an
 * exponential form fits (issue #2592).
 *
 * A composed General (a number under a text format, or a section with
 * literals) also has, after a rounded integer of five digits, the exponential
 * form of the same length, where plain General takes only a shorter one:
 * Excel shows `1E+04` and `USD 1E+04` for 12345.678 at the one width that
 * holds it and not `12346`, and `#` there under plain General (control
 * workbooks, issue #2592). Which of the two shows is the caller's width test.
 * Five digits is the only length Excel has been measured at: a longer integer
 * (`79312345`, whose same-length exponential would be `7.93E+07`) and a
 * percent section keep the plain General sequence until they are measured.
 *
 * A number has a dozen forms at most, so they are a list; `limit` stops at
 * the first few (the text of a wide enough column is the first alone).
 */
function generalForms(num: number, context: GeneralFormContext, limit = Infinity): string[] {
  const { decimal, affixes } = context;
  // A lone section carries no sign of its own: the minus leads its literals.
  const prefix = (num < 0 ? '-' : '') + (affixes?.prefix ?? '');
  const suffix = affixes?.suffix ?? '';
  // A percent section shows the value times 100: the product is the number
  // whose digits are shown, and one out of range is shown as it is.
  if (affixes?.percent) num *= 100;
  if (!Number.isFinite(num)) return [prefix + String(Math.abs(num)) + suffix];
  const form = (body: string): string => prefix + (decimal === '.' ? body : body.replace('.', decimal)) + suffix;
  if (num === 0) return [form('0')]; // canonicalizes -0 to "0"
  const abs = Math.abs(num);
  const forms: string[] = [];
  let budget = GENERAL_MAX_CHARS;
  // The text of a wide enough column is for most values the number as
  // written; the decimal digits are taken only for a form after that.
  const written = writtenGeneralForm(abs);
  if (written !== null) {
    forms.push(form(written));
    if (limit <= 1) return forms;
    budget = written.length - 1;
  }
  const value = decimalDigits(abs);
  const tie = (body: string): void => {
    if (!context.composed || affixes?.percent || body.length !== MEASURED_TIE_DIGITS || !/^\d+$/.test(body)) return;
    const exponential = generalExponential(value, MEASURED_TIE_DIGITS);
    if (exponential?.length === MEASURED_TIE_DIGITS) forms.push(form(exponential));
  };
  if (written !== null) tie(written);
  while (budget >= 1 && forms.length < limit) {
    const body = generalForBudget(value, budget);
    if (body === null) {
      budget--;
      continue;
    }
    forms.push(form(body));
    tie(body);
    // A form shorter than its budget is the form of every budget down to its
    // own length: each budget takes the longest form it holds.
    budget = Math.min(budget, body.length) - 1;
  }
  // A value that rounds to zero has no digit left to show. Only a positive
  // one is measured: what Excel shows for a negative one (`-0`, `0`, `#`) is
  // not, so it has no such form.
  if (num > 0 && (value.exp < -1 || (value.exp === -1 && value.digits.charCodeAt(0) < 53))) forms.push(form('0'));
  return forms;
}

/** The first General form of `num` that `fits` accepts ({@link generalForms}),
 *  or the widest without `fits`: the text of a wide enough column. `null`
 *  when no form fits (§18.8.30 then shows "#"; {@link fitGeneralNumber} keeps
 *  the shortest form). */
function firstGeneralForm(num: number, context: GeneralFormContext, fits?: GeneralFormFits): string | null {
  if (!fits) return generalForms(num, context, 1)[0] ?? null;
  const test = generalFormTest(num, context, fits);
  for (const text of generalForms(num, context)) {
    if (test(text)) return text;
  }
  return null;
}

/**
 * Whether a General form fits its cell. `text` is the whole form;
 * `numberChars` counts the characters of its number part (digits, decimal
 * symbol and exponent, without the sign and the section's literals) and
 * `affixes` is that sign and those literals, the same for every form of one
 * number. Excel budgets the number part by its character count and the rest
 * by its width (issue #2592; `internal/number-cell-width.ts`).
 */
export type GeneralFormFits = (text: string, numberChars: number, affixes: string) => boolean;

/** `fits` for the forms of `num` ({@link generalForms}), which all stand
 *  between the same sign and literals. */
function generalFormTest(num: number, context: GeneralFormContext, fits: GeneralFormFits): (text: string) => boolean {
  const lead = (num < 0 ? 1 : 0) + (context.affixes?.prefix.length ?? 0);
  const tail = context.affixes?.suffix.length ?? 0;
  let affixes: string | undefined;
  return (text) => {
    affixes ??= text.slice(0, lead) + text.slice(text.length - tail);
    return fits(text, text.length - lead - tail, affixes);
  };
}

/** Formats a number the way Excel's General format does (§18.8.30): the first
 *  of its forms that `fits` accepts ({@link firstGeneralForm}). */
export function formatGeneralNumber(num: number, fits?: GeneralFormFits, regionalFormat = resolveRegionalFormat()): string | null {
  return firstGeneralForm(num, { decimal: numberFormatSymbols(undefined, regionalFormat).decimal }, fits);
}

/** The context of the forms a formatted General cell shortens to. */
function generalFormContext(formatted: FormattedCell, regionalFormat: string): GeneralFormContext {
  return {
    decimal: formatted.generalDecimal ?? numberFormatSymbols(undefined, regionalFormat).decimal,
    affixes: formatted.generalAffixes,
    composed: formatted.generalComposed,
  };
}

/** The General text without a width: the 11-character cap alone. */
function formatGeneralText(num: number, regionalFormat: string): string {
  return formatGeneralNumber(num, undefined, regionalFormat) ?? '';
}

/**
 * Shortens a General number to its available width, as
 * {@link formatGeneralNumber} specifies (§18.8.30). When no form fits, the
 * shortest is returned: whether the cell then shows Excel's "#" fill is the
 * caller's, which saw the last answer of `fits`. Every other number format,
 * non-numeric cells and texts that fit are returned unchanged.
 */
export function fitGeneralNumber(
  cell: Cell,
  formatted: FormattedCell,
  fits: GeneralFormFits,
  regionalFormat = resolveRegionalFormat(),
): FormattedCell {
  if (cell.value.type !== 'number' || !formatted.general) return formatted;
  const value = formatted.generalValue ?? cell.value.number;
  const context = generalFormContext(formatted, regionalFormat);
  // The text of a wide enough column is the first form: most numbers fit as
  // they are, and no other form is produced for them.
  if (generalFormTest(value, context, fits)(formatted.text)) return formatted;
  let shortest: string | null = null;
  const text = firstGeneralForm(value, context, (candidate, numberChars, affixes) => {
    shortest = candidate;
    return fits(candidate, numberChars, affixes);
  });
  const shown = text ?? shortest;
  if (shown === null) return formatted;
  return { ...formatted, text: shown };
}

/** The texts a cell can display: see {@link cellDisplayTexts}. */
export interface CellDisplayTexts {
  /** The unconstrained text: what a wide enough column shows. */
  text: string;
  /** Each further form a General number can shorten to, widest first.
   *  Produced when asked for. Absent when there is none. With a
   *  `query`, none when no form can contain it: the forms are made of the
   *  characters of numbers and of the literals of the format. */
  alternates?: (query?: string) => Iterable<string>;
}

/**
 * Every text a cell can display under its effective number format (the
 * conditional-formatting override included): its text and, for a General
 * number, each distinct form {@link fitGeneralNumber} can shorten it to.
 * Find matches these, because the shown form depends on the column width and
 * font, which only paint knows. The shorter forms are not computed until
 * asked for: Find asks only for a cell whose text does not match, and stops
 * at the first form that does.
 */
export function cellDisplayTexts(
  cell: Cell,
  styles: Styles,
  cfNumFmt?: { numFmtId: number; formatCode: string | null } | null,
  date1904 = false,
  regionalFormat = resolveRegionalFormat(),
  /** {@link indexStyleNumFmts} of `styles.numFmts`, built for the caller's
   *  current pass; absent → a linear search per cell. */
  numFmtIndex?: StyleNumFmtIndex,
): CellDisplayTexts {
  const formatted = formatCellValueWithColor(cell, styles, cfNumFmt, date1904, numFmtIndex, regionalFormat);
  if (cell.value.type !== 'number' || !formatted.general) return { text: formatted.text };
  const value = formatted.generalValue ?? cell.value.number;
  const context = generalFormContext(formatted, regionalFormat);
  return {
    text: formatted.text,
    alternates: (query) => (query !== undefined && !generalFormsCanContain(query, formatted.text, context)
      ? NO_FORMS
      : generalForms(value, context).filter((form) => form !== formatted.text)),
  };
}

const NO_FORMS: readonly string[] = [];

/** The ASCII characters every General form is made of besides its decimal
 *  symbol and the literals of its section, in lowercase. `infinity` is the
 *  text of a value out of range. */
const GENERAL_FORM_CHARACTERS = '0123456789e+-infinity';

/** {@link GENERAL_FORM_CHARACTERS} by character code. */
const GENERAL_FORM_ASCII = new Uint8Array(128);
for (let i = 0; i < GENERAL_FORM_CHARACTERS.length; i++) GENERAL_FORM_ASCII[GENERAL_FORM_CHARACTERS.charCodeAt(i)] = 1;
/**
 * Whether a form of {@link generalForms} shorter than `text`, the widest,
 * can contain `query` as a search folds both. A search without a match asks
 * this of every number of a sheet, so no form is produced for it, and its
 * cost is one pass over the query, itself no longer than `text`, and at most
 * one over the section's literals (two with their lowercase), which `text`
 * contains:
 *
 * - no form is longer than `text`, and the fold of a search keeps lengths,
 *   so a longer query is in none;
 * - a query character that lowercases to an ASCII character is in a form
 *   only if a form character lowercases to it, and what a form is made of is
 *   known: digits, signs, `E`, the decimal symbol and the section's literals.
 *   Lowercasing to ASCII does not depend on the neighbouring characters, so
 *   this holds however the whole text is folded;
 * - any other query character is ruled out only when every form is ASCII.
 *   The fold of a non-ASCII text can depend on its context (a final sigma)
 *   or leave a character as it is (one whose lowercase is longer), so such a
 *   query is left to the search itself.
 *
 * Case is ignored throughout, which only lets more queries through.
 */
function generalFormsCanContain(query: string, text: string, context: GeneralFormContext): boolean {
  if (query.length > text.length) return false;
  // The query, once: the ASCII characters it needs that not every form has,
  // one bit each in four words. They are this question's own: a question
  // that fails, or that another one interrupts, leaves nothing for the next.
  let w0 = 0;
  let w1 = 0;
  let w2 = 0;
  let w3 = 0;
  let wantsNonAscii = false;
  for (let i = 0; i < query.length; i++) {
    let code = query.charCodeAt(i);
    if (code >= 128) {
      const lower = query[i].toLowerCase();
      code = lower.length === 1 ? lower.charCodeAt(0) : 128;
      if (code >= 128) {
        wantsNonAscii = true;
        continue;
      }
    } else if (code >= 65 && code <= 90) code += 32;
    if (GENERAL_FORM_ASCII[code]) continue;
    const bit = 1 << (code & 31);
    if (code < 32) w0 |= bit; else if (code < 64) w1 |= bit; else if (code < 96) w2 |= bit; else w3 |= bit;
  }
  if ((w0 | w1 | w2 | w3) === 0 && !wantsNonAscii) return true;
  // The literals, once: the lowercase of each ASCII character, and whether
  // there is any other. Those are read again in lowercase, since a character
  // other than ASCII can lowercase to ASCII (the Kelvin sign).
  let nonAscii = false;
  const read = (literals: string): void => {
    for (let i = 0; i < literals.length; i++) {
      let code = literals.charCodeAt(i);
      if (code >= 128) {
        nonAscii = true;
        continue;
      }
      if (code >= 65 && code <= 90) code += 32;
      const keep = ~(1 << (code & 31));
      if (code < 32) w0 &= keep; else if (code < 64) w1 &= keep; else if (code < 96) w2 &= keep; else w3 &= keep;
    }
  };
  const { affixes, decimal } = context;
  const parts = affixes ? [affixes.prefix, affixes.suffix, decimal] : [decimal];
  for (const part of parts) read(part);
  if (nonAscii && (w0 | w1 | w2 | w3) !== 0) for (const part of parts) read(part.toLowerCase());
  return (w0 | w1 | w2 | w3) === 0 && (!wantsNonAscii || nonAscii);
}

function applyFormat(
  num: number,
  numFmtId: number,
  formatCode: string | null,
  date1904: boolean,
  divisors: readonly number[] | undefined,
  locales: ReturnType<typeof formatSectionLocales>,
  regionalFormat: string,
): FormattedCell {
  // Built-ins 14 (short date) and 22 (short date and time) are Excel's
  // locale-sensitive formats rather than file-authored patterns. Use the
  // document's regional format, while keeping UTC fields so the Excel serial
  // cannot cross a calendar-day boundary in a non-UTC timezone.
  if ((numFmtId === 14 || numFmtId === 22) && !formatCode) {
    return dateFormattedCell(formatLocalizedExcelBuiltinDate(numFmtId, num, date1904, regionalFormat)!, num, date1904);
  }
  // ECMA-376 §18.8.30: "General" is the reserved General number format regardless
  // of numFmtId. LibreOffice writes a custom numFmt (id ≥ 164) with
  // formatCode="General"; tokenizing it as a literal pattern would render the
  // word "General" instead of the value (issue #358).
  if (formatCode && formatCode.trim().toLowerCase() === 'general') {
    const divisor = sectionDivisor(divisors, 0);
    const decimal = numberFormatSymbols(locales?.[0], regionalFormat).decimal;
    const text = firstGeneralForm(num / divisor, { decimal }) ?? '';
    // Width fitting re-derives the General forms from the divided value.
    if (divisor !== 1) return { text, general: true, generalDecimal: decimal, generalValue: num / divisor };
    return locales?.[0] ? { text, general: true, generalDecimal: decimal } : { text, general: true };
  }
  // §18.8.30 implies a built-in code when no numFmt is authored. An explicit
  // code (including a differential format layered by §18.8.15) takes precedence
  // over that fallback, even when its numFmtId also names a built-in format.
  if (formatCode) return applyFormatCode(num, formatCode, date1904, divisors, locales, regionalFormat);
  const builtinFmt = BUILTIN_DATE_FMT[numFmtId];
  if (builtinFmt) return dateFormattedCell(formatExcelDateTime(num, builtinFmt, date1904, regionalFormat), num, date1904);
  // Built-in numeric numFmtIds without an explicit formatCode. Route the ones
  // that have a well-defined pattern (§18.8.30 p.1776 "All Languages" table)
  // through the same grammar engine as custom codes so their placeholder /
  // sign-section semantics match exactly.
  const builtinNumeric = BUILTIN_NUMERIC_FMT[numFmtId];
  if (builtinNumeric) return applyFormatCode(num, builtinNumeric, date1904, undefined, undefined, regionalFormat);
  // 49 (`@`) has no numeric section: like an authored `@` code, a number
  // under it shows as General.
  if (numFmtId === 49) return { text: formatGeneralText(num, regionalFormat), general: true, generalComposed: true, textFormat: true };
  // 0 (General) and every unknown id.
  return { text: formatGeneralText(num, regionalFormat), general: true };
}

/** Number-format paint texts of a workbook's styles (see
 * {@link numberFormatPaintTexts}). */
export interface NumberFormatPaintTexts {
  /** Per `cellXfs` index, the texts that style's number format can paint. */
  readonly cellXfs: readonly (readonly string[])[];
  /** Texts the conditional-format differential numFmts can paint; any cell
   * may take them, whatever its font. */
  readonly dxfs: readonly string[];
  /** False when some format's output set is not enumerated (a
   * locale/calendar-dependent built-in): scalar demand must then be `'all'`,
   * while the texts still prove the output's scripts. */
  readonly complete: boolean;
}

/**
 * Every non-value text the cell formatter can paint for number cells under
 * `styles`, per style: the input of font-source demand (library policy; see
 * `font-source-load.ts`), which charges it to each style's font as painted
 * cell text. Number cells paint, besides ASCII (digits, signs, separators,
 * `E`, `%`, space, `#` fill, General output), only
 *
 * - characters of the format code that formats them: literals, quoted and
 *   escaped text, currency symbols, `*` fill characters (the whole code is
 *   returned, so bracket metadata adds harmless extra scalars);
 * - the formatter's own name tables for a date / time section (month and
 *   weekday names, AM/PM, Japanese weekdays and eras:
 *   `excelDateTimeSectionNameTexts`);
 * - the regional format's decimal and group separators, which `.` and `,` of a
 *   code and the General format paint (`numberSymbolTexts`);
 * - for built-ins 14 and 22 without a code, the regional format's numeric
 *   short date (`localizedExcelBuiltinDateTexts`): its complete output set for a
 *   Gregorian, ASCII-digit locale; otherwise a sample over the date range,
 *   with `complete: false` (another calendar or numbering system can paint
 *   era names and digits no finite sample proves);
 * - for a `[$-F800]` / `[$-F400]` section, the regional format's system long
 *   date or time (`excelSystemDateTimeTexts`), with the same completeness.
 *
 * Codes come from the style numFmts and the differential formats a
 * conditional format may apply (§18.8.15); built-in ids are resolved as
 * {@link formatCellValueWithColor} resolves them.
 */
export function numberFormatPaintTexts(styles: Pick<Styles, 'numFmts' | 'cellXfs' | 'dxfs'>, regionalFormat = resolveRegionalFormat()): NumberFormatPaintTexts {
  const formatOf = new Map<number, NumFmt>();
  for (const format of styles.numFmts ?? []) {
    if (format.formatCode !== null && format.formatCode !== undefined && !formatOf.has(format.numFmtId)) {
      formatOf.set(format.numFmtId, format);
    }
  }
  let complete = true;
  const separatorTexts = numberSymbolTexts(numberFormatSymbols(undefined, regionalFormat));
  const ofCode = new Map<string, readonly string[]>();
  const codeTexts = (code: string, locales?: ReturnType<typeof formatSectionLocales>): readonly string[] => {
    let texts = locales?.length ? undefined : ofCode.get(code);
    if (!texts) {
      // `.` and `,` in the code paint the regional format's separators.
      const list = [code, ...separatorTexts];
      for (const [index, section] of splitFormatSections(code).entries()) {
        const locale = locales?.[index];
        if (locale) list.push(...numberSymbolTexts(numberFormatSymbols(locale, regionalFormat)));
        if (isDateFormatSection(section)) {
          list.push(...excelDateTimeSectionNameTexts(section, regionalFormat, locale));
          // `[$-F800]` / `[$-F400]` paint the regional format's own system format.
          const system = excelSystemDateTimeTexts(section, regionalFormat);
          if (system) {
            if (!system.complete) complete = false;
            list.push(...system.texts);
          }
        }
      }
      texts = Object.freeze(list);
      if (!locales?.length) ofCode.set(code, texts);
    }
    return texts;
  };
  const ofBuiltin = new Map<number, readonly string[]>();
  const builtinTexts = (id: number): readonly string[] => {
    let texts = ofBuiltin.get(id);
    if (!texts) {
      const localized = localizedExcelBuiltinDateTexts(id, regionalFormat);
      if (localized) {
        if (!localized.complete) complete = false;
        texts = localized.texts;
      } else {
        const code = BUILTIN_DATE_FMT[id] ?? BUILTIN_NUMERIC_FMT[id];
        // General (and an unknown id) paints the decimal separator too.
        texts = code ? codeTexts(code) : Object.freeze([...separatorTexts]);
      }
      ofBuiltin.set(id, texts);
    }
    return texts;
  };
  const ofLocalizedFormat = new Map<NumFmt, readonly string[]>();
  const formatTexts = (format: NumFmt | undefined, id: number): readonly string[] => {
    if (!format?.formatCode) return builtinTexts(id);
    const locales = formatSectionLocales(format);
    if (!locales?.length) return codeTexts(format.formatCode);
    let texts = ofLocalizedFormat.get(format);
    if (!texts) {
      texts = codeTexts(format.formatCode, locales);
      ofLocalizedFormat.set(format, texts);
    }
    return texts;
  };
  const cellXfs = (styles.cellXfs ?? []).map((xf) => {
    const id = xf.numFmtId ?? 0;
    return formatTexts(formatOf.get(id), id);
  });
  const dxfs: string[] = [];
  for (const dxf of styles.dxfs ?? []) {
    if (dxf.numFmt) dxfs.push(...formatTexts(dxf.numFmt, dxf.numFmt.numFmtId));
  }
  return Object.freeze({ cellXfs: Object.freeze(cellXfs), dxfs: Object.freeze(dxfs), complete });
}

/** Invalid dates use '#'. Keep width-dependent painting out of cellText/find;
 * a valid section may also return a literal '#', e.g. g"#" without ja-JP. */
function dateFormattedCell(text: string, serial: number, date1904: boolean): FormattedCell {
  return text === '#' && !isExcelDisplayDateSerial(serial, date1904) ? { text, fill: true } : { text };
}

// (formatExcelDate removed; all date formatting now goes through formatExcelDateCode)

// ════════════════════════════════════════════════════════════════════════════
// Number-format grammar engine (ECMA-376 §18.8.30 / §18.8.31)
//
// A number format is up to four `;`-separated sections (positive;negative;zero;
// text). Each numeric section is a token stream mixing literal text with a
// single numeric placeholder run built from `0` / `#` / `?` (and `.` , `E±`).
// Modifiers attached to a section: a leading colour `[Red]`/`[ColorN]`, a
// condition `[>=100]`, a `%` multiplier, and trailing `,` scaling. The engine
// is a tokenizer → AST → renderer, replacing the old regex-driven `.toFixed`
// approximation so `#`/`?` placeholder semantics, fractions, comma-scaling and
// conditional/coloured sections all follow the spec exactly.
// ════════════════════════════════════════════════════════════════════════════

// Section modifiers (colour, condition) and section selection are shared
// with chart labels: `parseFormatSection` / `selectFormatSection` in core.

/**
 * The lexed pieces of one numeric section. Literal text and placeholder runs
 * are kept in order (`parts`) so digits can be substituted into placeholder
 * positions *in place* — this is what lets embedded literals such as the `-` in
 * a phone mask (`000\-00`) or the parentheses in `(000)` survive at their
 * original spot. `intSpec` / `fracSpec` are the placeholder-only strings (for
 * digit/decimal counting); `exp`, `hasPercent`, `commaScale`, `grouping`,
 * `fraction` are section-wide modifiers.
 */
interface LexedSection {
  parts: SecPart[];
  intSpec: string;    // integer placeholder chars only (0/#/?)
  fracSpec: string;   // fraction placeholder chars only (0/#/?)
  hasPercent: boolean;
  commaScale: number; // trailing commas after the last integer placeholder
  grouping: boolean;  // a grouping comma inside the integer placeholders
  exp?: { plus: boolean; width: number };
  barePoint: boolean; // the point shows also where no decimal does
  fraction?: {
    /** Placeholder run for the whole-number part (`#` in `# ?/?`), or '' when
     *  the format is a pure fraction (`?/?` with no leading whole group). */
    wholeSpec: string;
    /** Placeholder run for the numerator (the group just before `/`). */
    numSpec: string;
    denSpec: string;
    fixedDen: number | null;
  };
}

type SecPart =
  | { kind: 'lit'; text: string }         // verbatim literal (quoted / escaped / symbol / space)
  | { kind: 'intph'; ph: string }          // one integer placeholder char (0/#/?) — positional fill
  | { kind: 'dot' }                        // the decimal point
  | { kind: 'fracph'; ph: string }         // one fraction placeholder char
  | { kind: 'percent' }
  | { kind: 'exp' }                        // marker: emit the exponent block here
  | { kind: 'slash' }                      // the slash of a fraction
  | { kind: 'den' };                       // marker: emit the denominator here

/**
 * Lex one numeric section body (already stripped of `[...]` colour/condition
 * modifiers) into a `LexedSection`. Currency `[$sym-LCID]` brackets that
 * survived `parseFormatSection` are expanded here to their literal symbol.
 */
function lexSection(body: string, omitRepeat = false): LexedSection {
  const parts: SecPart[] = [];
  let intSpec = '';
  let fracSpec = '';
  let hasPercent = false;
  let inFrac = false;   // past the decimal point
  let exp: LexedSection['exp'];
  let sawSlash = false;
  let den = '';         // the denominator of a fraction, placeholders or digits
  let barePoint = true;
  // For fractions: how many placeholders stand before the last run of them.
  // That run is the numerator, so `# ?/?` splits into whole `#` and numerator
  // `?`, also where a literal stands between the numerator and the slash.
  let wholeLen = 0;
  let afterLit = false;
  // Commas trailing the last placeholder (in int or frac position). Each scales
  // the value by 1000 (§18.8.30 comma-scaling rule). Reset by any placeholder.
  let trailingCommas = 0;

  const pushLit = (s: string) => {
    if (!s) return;
    afterLit = true;
    const last = parts[parts.length - 1];
    if (last && last.kind === 'lit') last.text += s;
    else parts.push({ kind: 'lit', text: s });
  };

  let i = 0;
  while (i < body.length) {
    const ch = body[i];
    if (sawSlash && !den && /[0-9#?]/.test(ch)) {
      while (i < body.length && /[0-9#?]/.test(body[i])) den += body[i++];
      parts.push({ kind: 'den' });
    } else if (ch === '"') {
      i++;
      let s = '';
      while (i < body.length && body[i] !== '"') s += body[i++];
      if (i < body.length) i++;
      pushLit(s);
    } else if (ch === '\\') {
      if (i + 1 < body.length) pushLit(body[i + 1]);
      i += 2;
    } else if (ch === '[') {
      const end = body.indexOf(']', i);
      const inner = end > i ? body.slice(i + 1, end) : '';
      // Currency: `[$sym-LCID]` → emit `sym` (between `$` and `-`), drop LCID.
      if (inner.startsWith('$')) {
        const rest = inner.slice(1);
        const dash = rest.indexOf('-');
        pushLit(dash >= 0 ? rest.slice(0, dash) : rest);
      } else if (inner === '.') {
        barePoint = false;
      }
      i = end < 0 ? body.length : end + 1;
    } else if (ch === '_') {
      // `_x` — a space the width of x (§18.8.30 p.1786). Render as one space.
      pushLit(' ');
      i += 2;
    } else if (ch === '*') {
      // `*x` — repeat x to fill the column width (§18.8.30 p.1784). No column
      // width is available in this pure formatter, so emit a single x (Excel's
      // minimum). Layout-driven fill is out of scope for the display string.
      // With `omitRepeat` the token stays where it is and emits nothing: an
      // empty literal, which separates its neighbours as the one copy does.
      const repeated = body[i + 1] ?? '';
      if (repeated) {
        pushLit(repeated);
        if (omitRepeat) {
          const literal = parts[parts.length - 1] as { kind: 'lit'; text: string };
          literal.text = literal.text.slice(0, -repeated.length);
        }
      }
      i += 2;
    } else if (ch === '#' || ch === '0' || ch === '?') {
      if (inFrac) { fracSpec += ch; parts.push({ kind: 'fracph', ph: ch }); }
      else if (!sawSlash) {
        if (afterLit) wholeLen = intSpec.replace(/,/g, '').length;
        afterLit = false;
        intSpec += ch;
        parts.push({ kind: 'intph', ph: ch });
      }
      trailingCommas = 0; // a placeholder after commas cancels trailing scaling
      i++;
    } else if (ch === '.') {
      inFrac = true;
      parts.push({ kind: 'dot' });
      i++;
    } else if (ch === ',') {
      // A comma between integer placeholders is a grouping (thousands) comma;
      // a comma trailing the last placeholder scales the value by 1000 each.
      if (!inFrac) intSpec += ',';
      trailingCommas++;
      i++;
    } else if (ch === '/' && !sawSlash && intSpec) {
      sawSlash = true;
      parts.push({ kind: 'slash' });
      i++;
    } else if (ch === '%') {
      hasPercent = true;
      parts.push({ kind: 'percent' });
      i++;
    } else if ((ch === 'E' || ch === 'e') && (body[i + 1] === '+' || body[i + 1] === '-')) {
      const plus = body[i + 1] === '+';
      i += 2;
      let width = 0;
      while (i < body.length && (body[i] === '0' || body[i] === '#' || body[i] === '?')) { width++; i++; }
      exp = { plus, width: Math.max(width, 1) };
      parts.push({ kind: 'exp' });
    } else {
      pushLit(ch);
      i++;
    }
  }

  // Trailing scaling commas (recorded during the scan, covering both the
  // integer-tail `#,##0,` and the fraction-tail `0.0,,` forms).
  const commaScale = trailingCommas;
  const grouping = /,(?=[#0?])/.test(intSpec);
  const intPlaceholders = intSpec.replace(/,/g, '');

  let fraction: LexedSection['fraction'];
  if (!den) {
    // A slash with no denominator after it is text (`0"m"/"s"`).
    for (const [k, part] of parts.entries()) if (part.kind === 'slash') parts[k] = { kind: 'lit', text: '/' };
  } else {
    fraction = {
      wholeSpec: intPlaceholders.slice(0, wholeLen),
      numSpec: intPlaceholders.slice(wholeLen),
      denSpec: den,
      fixedDen: /[1-9]/.test(den) ? parseInt(den.replace(/[#?]/g, ''), 10) : null,
    };
  }

  return { parts, intSpec: intPlaceholders, fracSpec, hasPercent, commaScale, grouping, exp, fraction, barePoint };
}

// ── Numeric rendering primitives ────────────────────────────────────────────

/**
 * Fill an integer digit string into an integer placeholder template, right to
 * left, per §18.8.30 `0`/`#`/`?` semantics:
 *  - every actual digit is shown (extra digits beyond the placeholders spill
 *    out on the left);
 *  - `0` positions with no digit show `0`; `?` positions show a space; `#`
 *    positions show nothing.
 * When `group` is set, it separates the digits in groups of three.
 */
function fillIntegerTemplate(intDigits: string, phString: string, group: string | null): string {
  const placeholders = phString.split('');
  const digits = intDigits.split('');
  const out: string[] = [];
  let di = digits.length - 1;
  let emitted: string[] = []; // collected actual digits (for grouping)

  // Walk placeholders right→left.
  for (let p = placeholders.length - 1; p >= 0; p--) {
    if (di >= 0) { out.unshift(digits[di]); emitted.unshift(digits[di]); di--; }
    else if (placeholders[p] === '0') { out.unshift('0'); emitted.unshift('0'); }
    else if (placeholders[p] === '?') { out.unshift(' '); }
    // '#' with no digit → nothing.
  }
  // Any remaining (higher-order) digits spill out to the left.
  while (di >= 0) { out.unshift(digits[di]); emitted.unshift(digits[di]); di--; }

  if (group) {
    const grouped = groupDigits(emitted.join(''), group);
    // Re-attach any leading `?` spaces that preceded the digit run.
    const leadSpaces = out.length - emitted.length > 0 ? out.slice(0, out.length - emitted.length).join('') : '';
    return leadSpaces + grouped;
  }
  return out.join('');
}

/** Render the fraction digits into a `fracph` template, keeping `0`, dropping
 *  trailing `#`, and padding trailing `?` with spaces (§18.8.30). */
function fillFractionText(fracDigits: string, fracSpec: string): string {
  const decCount = fracSpec.length;
  if (decCount === 0) return '';
  const chars = fracDigits.padEnd(decCount, '0').slice(0, decCount).split('');
  for (let k = decCount - 1; k >= 0; k--) {
    const ph = fracSpec[k] ?? '#';
    if (chars[k] === '0' && ph === '#') chars[k] = '';
    else if (chars[k] === '0' && ph === '?') chars[k] = ' ';
    else break;
  }
  return chars.join('');
}

/** Best rational approximation of `frac` (0<=frac<1) with a denominator of at
 *  most `maxDenDigits` digits, or an exact fixed denominator. Uses a
 *  Stern-Brocot mediant search (Excel's fraction display algorithm). */
function approximateFraction(frac: number, maxDenDigits: number, fixedDen: number | null): [number, number] {
  if (fixedDen !== null) return [Math.round(frac * fixedDen), fixedDen];
  const maxDen = Math.pow(10, Math.max(maxDenDigits, 1)) - 1;
  // The ends of the search, 0/1 and 1/1, are candidates too: 0.999 with
  // one-digit denominators is 1/1 (the caller carries it), not 8/9.
  let bestN = 0, bestD = 1, bestErr = Math.abs(frac);
  if (Math.abs(1 - frac) < bestErr) { bestN = 1; bestD = 1; bestErr = Math.abs(1 - frac); }
  let lo: [number, number] = [0, 1];
  let hi: [number, number] = [1, 1];
  for (let iter = 0; iter < 100; iter++) {
    const mN = lo[0] + hi[0];
    const mD = lo[1] + hi[1];
    if (mD > maxDen) break;
    const val = mN / mD;
    const err = Math.abs(val - frac);
    if (err < bestErr) { bestErr = err; bestN = mN; bestD = mD; }
    if (val < frac) lo = [mN, mD];
    else if (val > frac) hi = [mN, mD];
    else break;
  }
  return [bestN, bestD];
}

/**
 * Format `num` against one already-parsed numeric section. `useMagnitude`
 * strips the sign (the negative section supplies its own minus / parentheses).
 */
function renderNumericSection(
  num: number, body: string, useMagnitude: boolean, symbols: NumberSymbols, omitRepeat = false,
): string {
  const lex = lexSection(body, omitRepeat);

  let value = useMagnitude ? Math.abs(num) : num;
  if (lex.hasPercent) value = value * 100;
  if (lex.commaScale > 0) value = value / Math.pow(1000, lex.commaScale);

  const negative = value < 0;
  const sign = negative ? '-' : '';
  const abs = Math.abs(value);

  // ── Fraction section (`# ?/?`, `?/8`, …) ──────────────────────────────────
  if (lex.fraction) {
    const { wholeSpec, numSpec, denSpec, fixedDen } = lex.fraction;
    const mixed = wholeSpec.length > 0; // `# ?/?`, not the improper `?/?`
    let whole = mixed ? Math.floor(abs) : 0;
    let [numr, den] = approximateFraction(abs % 1, denSpec.length, fixedDen);
    if (!mixed) numr += Math.floor(abs) * den;
    // A fraction that rounds to a whole carries into the whole part.
    else if (numr === den) { whole += 1; numr = 0; }

    // The rules below are those of Excel for Windows (control workbooks, issue
    // #3183). A `0` in the numerator shows the fraction of an integral value
    // as `0/1`. Otherwise the value shows its whole part, a zero included, and
    // `?` in the numerator blanks the rest with spaces, up to the denominator.
    const integral = mixed && numr === 0 && !numSpec.includes('0');
    const padded = numSpec.includes('?');
    const joined = numSpec[0] === '?'; // pads the gap before a lone fraction
    const wholeText = fillIntegerTemplate(whole > 0 || integral ? String(whole) : '', wholeSpec, lex.grouping ? symbols.group : null);
    const numText = fillIntegerTemplate(String(numr), numSpec, null);
    // The digits of the denominator are left-aligned; `0` pads before them.
    const denText = fixedDen !== null ? String(fixedDen)
      : String(den).padStart(denSpec.replace(/[^0]/g, '').length, '0').padEnd(denSpec.replace(/[^?]/g, '').length);

    let out = mixed || numr > 0 ? sign : '';
    let seen = 0; // placeholders so far
    let inGroup = false; // past the whole part, up to the denominator
    for (const part of lex.parts) {
      let text = '';
      if (part.kind === 'lit') text = part.text;
      else if (part.kind === 'percent') text = '%';
      else if (part.kind === 'slash') text = '/';
      else if (part.kind === 'den') text = denText;
      else if (part.kind === 'intph') {
        const k = ++seen - wholeSpec.length;
        // The whole part fills its placeholders from the right, the first
        // taking the digits that are left over.
        if (k <= 0) text = wholeText.slice(seen === 1 ? 0 : Math.max(0, wholeText.length + k - 1), Math.max(0, wholeText.length + k));
        else if (k === numSpec.length) text = numText;
      }
      // A literal between the whole part and the numerator needs both.
      const lone = part.kind === 'lit' && seen === wholeSpec.length && !/\d/.test(wholeText);
      const hidden = inGroup && (integral || lone);
      out += !hidden ? text : (integral ? padded : joined) ? ' '.repeat(text.length) : '';
      if (part.kind === 'intph' && seen === wholeSpec.length) inGroup = true;
      else if (part.kind === 'den') inGroup = false;
    }
    return out;
  }

  // ── Scientific section ────────────────────────────────────────────────────
  if (lex.exp) {
    const intPlaceCount = Math.max(lex.intSpec.length, 1);
    const decCount = lex.fracSpec.length;
    let mantissa = 0, e = 0;
    if (abs !== 0) {
      e = Math.floor(Math.log10(abs));
      // Engineering grouping: exponent shifts to a multiple of the integer
      // placeholder count so `#0.0E+0` on 1.22e7 → `12.2E+6`.
      e = Math.floor(e / intPlaceCount) * intPlaceCount;
      mantissa = abs / Math.pow(10, e);
      if (parseFloat(roundDecimalHalfUp(mantissa, decCount)) >= Math.pow(10, intPlaceCount)) {
        e += intPlaceCount;
        mantissa = abs / Math.pow(10, e);
      }
    }
    // Round the mantissa's decimals half-UP like the plain section (Excel is
    // consistent across sections); `toFixed` would round the binary double down.
    const mantStr = roundDecimalHalfUp(mantissa, decCount);
    const [mInt, mFrac = ''] = mantStr.split('.');
    const intText = fillIntegerTemplate(mInt, lex.intSpec, null);
    const fracText = fillFractionText(mFrac, lex.fracSpec);
    const expSign = e < 0 ? '-' : (lex.exp.plus ? '+' : '');
    const expText = 'E' + expSign + String(Math.abs(e)).padStart(lex.exp.width, '0');
    return sign + assembleFixed(lex, intText, fracText, expText, symbols.decimal);
  }

  // ── Plain fixed-point section ─────────────────────────────────────────────
  const decCount = lex.fracSpec.length;
  // Excel rounds the displayed decimals half-UP on the decimal value
  // (2.675 under `0.00` → "2.68"); `toFixed` rounds the binary double down.
  const rounded = roundDecimalHalfUp(abs, decCount);
  const [intDigitsRaw, fracDigits = ''] = rounded.split('.');
  let intDigits = intDigitsRaw.replace(/^0+/, '');
  // Keep a leading zero when a `0`/`?` placeholder forces the units digit, or
  // when there is no fraction to lead with a bare dot.
  const forcesLeadingZero = /[0]/.test(lex.intSpec) || (lex.intSpec === '' && false);
  if (intDigits === '' && forcesLeadingZero) intDigits = '0';
  const intText = fillIntegerTemplate(intDigits, lex.intSpec, lex.grouping ? symbols.group : null);
  const fracText = fillFractionText(fracDigits, lex.fracSpec);

  // Excel puts no minus before a number that rounds to zero.
  return (/[1-9]/.test(rounded) ? sign : '') + assembleFixed(lex, intText, fracText, '', symbols.decimal);
}

/**
 * Reassemble a section's literal parts around the rendered integer and fraction
 * blocks, filling `intph`/`fracph` placeholders positionally so embedded
 * literals (the `-` in a phone mask, the `(` `)` around accounting negatives)
 * land at their original positions.
 */
function assembleFixed(lex: LexedSection, intText: string, fracText: string, expText: string, decimal: string): string {
  // Split the pre-rendered integer text back across the intph placeholder
  // positions. We fill from the right: the last intph gets the last char of
  // intText, earlier ones the preceding chars, and the very first intph
  // absorbs all remaining (overflow) characters.
  const intChars = intText.split('');
  const intPhIndices: number[] = [];
  lex.parts.forEach((p, idx) => { if (p.kind === 'intph') intPhIndices.push(idx); });
  const fracChars = fracText.split('');
  const fracPhIndices: number[] = [];
  lex.parts.forEach((p, idx) => { if (p.kind === 'fracph') fracPhIndices.push(idx); });

  const intAssign = new Map<number, string>();
  let ci = intChars.length - 1;
  for (let k = intPhIndices.length - 1; k >= 0; k--) {
    if (k === 0) {
      // First placeholder absorbs everything remaining (overflow digits).
      let s = '';
      while (ci >= 0) s = intChars[ci--] + s;
      intAssign.set(intPhIndices[k], s);
    } else if (ci >= 0) {
      intAssign.set(intPhIndices[k], intChars[ci--]);
    } else {
      intAssign.set(intPhIndices[k], '');
    }
  }
  const fracAssign = new Map<number, string>();
  for (let k = 0; k < fracPhIndices.length; k++) {
    fracAssign.set(fracPhIndices[k], fracChars[k] ?? '');
  }

  let out = '';
  for (let idx = 0; idx < lex.parts.length; idx++) {
    const p = lex.parts[idx];
    if (p.kind === 'lit') out += p.text;
    else if (p.kind === 'intph') out += intAssign.get(idx) ?? '';
    else if (p.kind === 'fracph') out += fracAssign.get(idx) ?? '';
    // Excel's 1 under `0.##` is `1.` (Windows PDF).
    else if (p.kind === 'dot') out += lex.barePoint || fracText ? decimal : '';
    else if (p.kind === 'percent') out += '%';
    else if (p.kind === 'exp') out += expText;
  }
  return out;
}


/**
 * Apply a full custom number-format code (§18.8.30) to a numeric value.
 * Handles section selection (positive/negative/zero + conditional overrides),
 * per-section colour, and the numeric grammar. Returns the display string and
 * any section colour.
 */
function applyFormatCode(
  value: number,
  formatCode: string,
  date1904: boolean,
  divisors: readonly number[] | undefined,
  locales: ReturnType<typeof formatSectionLocales>,
  regionalFormat: string,
): FormattedCell {
  let num = value;
  // Positional (positive;negative;zero) or condition-driven selection, the
  // text section left out (§18.8.30); shared with chart labels.
  const selected = selectFormatSection(num, formatCode);
  // A code with a text section alone (`@`, `"ID "@`): the number shows as General.
  if (selected === null) return { text: formatGeneralText(num, regionalFormat), general: true, generalComposed: true, textFormat: true };
  // No criterion met and no else → Excel shows "#" across the cell.
  if (selected === 'none') return { text: '#', fill: true };
  const { section: chosen, useMagnitude } = selected;
  const locale = locales?.[selected.index];
  const symbols = numberFormatSymbols(locale, regionalFormat);

  // An OpenDocument display factor (ODF 1.3 Part 3 §19.346) divides the
  // value once its section is chosen on the undivided value.
  const divisor = sectionDivisor(divisors, selected.index);
  num /= divisor;
  // Date/time is a property of the selected section (§18.8.30): `0.00;h:mm`
  // formats a positive value as a number and only a negative one as a time.
  const serial = useMagnitude ? Math.abs(num) : num;
  // A section whose number token is the General keyword (`[Red]General`,
  // `General;General`, `"$"General`) formats its (magnitude) value as
  // General between the section's literals (§18.8.30).
  const general = generalSectionAffixes(chosen.body);
  if (general) {
    // A lone section carries no sign of its own: the minus leads it. The
    // literals stay around each shorter form a narrow cell takes.
    const composed = general.prefix !== '' || general.suffix !== '';
    const text = firstGeneralForm(serial, { decimal: symbols.decimal, affixes: general }) ?? '';
    return {
      text, general: true, generalDecimal: symbols.decimal, generalValue: serial, generalAffixes: general,
      ...(composed ? { generalComposed: true } : {}),
      ...(chosen.color ? { color: chosen.color } : {}),
    };
  }
  if (isDateFormatSection(chosen.body)) {
    // A date section never shows its `*x` repeat character, so its text is
    // already what the cell must hold.
    const date = dateFormattedCell(formatExcelDateTime(serial, chosen.body, date1904, regionalFormat, locale), serial, date1904);
    return chosen.color ? { ...date, color: chosen.color } : date;
  }
  const formatted: FormattedCell = { text: renderNumericSection(num, chosen.body, useMagnitude, symbols) };
  const pads = sectionPads(chosen.body);
  if (pads) formatted.pads = { ...pads, inText: true };
  if (chosen.color) formatted.color = chosen.color;
  if (chosen.body.includes('*')) {
    // The same tokens with the repeat emitting nothing. The section is not
    // rewritten: removing `*x` from it would join the tokens around it.
    const required = renderNumericSection(num, chosen.body, useMagnitude, symbols, true);
    if (required !== formatted.text) formatted.required = required;
  }
  return formatted;
}
