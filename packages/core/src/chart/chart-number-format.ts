// Chart value number-formatting. Pure string/number logic (no canvas),
// extracted from the chart renderer so it can be unit-tested and reused.
// Implements the subset of ECMA-376 §18.8.30 number-format codes that chart
// axis ticks and data labels need: section syntax (positive;negative;zero),
// literal escapes, thousands separators, decimals, percent, and Excel serial
// dates.

import { excelSerialToUtcDate, isExcelDisplayDateSerial } from '../excel-date';
import {
  formatExcelDateTime,
  isDateFormatSection,
  generalSectionAffixes,
  selectFormatSection,
  splitFormatSections,
  textSectionIndex,
} from '../excel-number-format';
import { roundDecimalHalfUp } from '../text/round-decimal';
import { formatSectionLocales, numberFormatSymbols, type NumberSymbols } from '../number-symbols';
import { MAX_CACHED_REGIONAL_FORMATS, resolveRegionalFormat } from '../regional-format.js';

const localizedShortDateFormatters = new Map<string, Intl.DateTimeFormat>();

/** Excel built-in number format 14 is locale-sensitive rather than the
 * invariant `m/d/yy` pattern stored in a chart cache.
 *
 * Standalone calls default to the calling realm's regional format.
 */
export function formatLocalizedExcelShortDate(
  serial: number,
  date1904 = false,
  locale = resolveRegionalFormat(),
): string {
  if (!isExcelDisplayDateSerial(serial, date1904)) return '#';
  const cacheKey = locale ?? '';
  let formatter = localizedShortDateFormatters.get(cacheKey);
  if (!formatter) {
    formatter = new Intl.DateTimeFormat([locale, 'en-US'], {
      year: 'numeric', month: 'numeric', day: 'numeric', timeZone: 'UTC',
    });
    if (localizedShortDateFormatters.size === MAX_CACHED_REGIONAL_FORMATS) localizedShortDateFormatters.clear();
    localizedShortDateFormatters.set(cacheKey, formatter);
  }
  return formatter.format(excelSerialToUtcDate(serial, date1904));
}

/**
 * Standalone calls default to the calling realm’s regional format.
 * The texts {@link formatLocalizedExcelShortDate} paints for `locale`, for
 * font-source demand (library policy). `complete` is true when they are the
 * whole output set: a Gregorian calendar with Latin (ASCII) digits paints, for
 * Excel's date range (years 1900–9999), only ASCII digits and the pattern's
 * literal separators, which do not depend on the date. Any other calendar
 * (`roc`, `japanese`, `buddhist`, …) or numbering system can paint era names,
 * signs and digits no finite sample proves, so `complete` is false; the texts
 * are then a sample over every year and month of the range's eras, enough to
 * prove which scripts the output uses (CJK era names, native digits), while
 * scalar demand must be `'all'`.
 */
export function localizedExcelShortDateTexts(
  locale = resolveRegionalFormat(),
): { readonly texts: readonly string[]; readonly complete: boolean } {
  const formatter = new Intl.DateTimeFormat([locale, 'en-US'], {
    year: 'numeric', month: 'numeric', day: 'numeric', timeZone: 'UTC',
  });
  const resolved = formatter.resolvedOptions();
  const sample = (years: Iterable<number>, months: readonly number[]) => {
    const texts: string[] = [];
    for (const year of years) for (const month of months) texts.push(formatter.format(Date.UTC(year, month, 28)));
    return texts;
  };
  const decades = (from: number, to: number, step: number) =>
    Array.from({ length: Math.floor((to - from) / step) + 1 }, (_, index) => from + index * step);
  if (resolved.calendar !== 'gregory' || resolved.numberingSystem !== 'latn') {
    // Every year of 1899–2101 (any era boundary of a modern calendar), then
    // every decade to 9999, each in January and December, and serial 1.
    return Object.freeze({
      texts: Object.freeze([
        formatter.format(Date.UTC(1900, 0, 1)),
        ...sample(decades(1899, 2101, 1), [0, 11]),
        ...sample(decades(2110, 9990, 10), [0]),
      ]),
      complete: false,
    });
  }
  const texts = ['0123456789'];
  for (const date of [Date.UTC(1900, 0, 1), Date.UTC(2000, 11, 31), Date.UTC(9999, 11, 31)]) {
    for (const part of formatter.formatToParts(date)) {
      if (part.type === 'literal') texts.push(part.value);
      else if ((part.type !== 'year' && part.type !== 'month' && part.type !== 'day') || !/^[0-9]+$/.test(part.value)) {
        return Object.freeze({ texts: Object.freeze([...texts, part.value]), complete: false });
      }
    }
  }
  return Object.freeze({ texts: Object.freeze(texts), complete: true });
}

/** Excel's locale-sensitive built-in date formats (§18.8.30 lists their
 * en-US renditions): 14, the short date, and 22, the short date followed by
 * `h:mm`. Excel draws both from the opening machine's regional settings, so
 * they follow the regional format like {@link formatLocalizedExcelShortDate};
 * the time keeps Excel's 24-hour `h:mm`. `undefined` for any other id. With
 * en-US the output equals the en-US codes `m/d/yyyy` and `m/d/yyyy h:mm`.
 * Standalone calls default to the calling realm's regional format. */
export function formatLocalizedExcelBuiltinDate(
  numFmtId: number,
  serial: number,
  date1904 = false,
  locale = resolveRegionalFormat(),
): string | undefined {
  if (numFmtId === 14) return formatLocalizedExcelShortDate(serial, date1904, locale);
  if (numFmtId !== 22) return undefined;
  const date = formatLocalizedExcelShortDate(serial, date1904, locale);
  return date === '#' ? date : `${date} ${formatExcelDateTime(serial, 'h:mm', date1904, locale)}`;
}

/** The texts {@link formatLocalizedExcelBuiltinDate} paints for `numFmtId`,
 * for font-source demand, with the completeness of
 * {@link localizedExcelShortDateTexts}; the `h:mm` of built-in 22 adds only
 * ASCII digits, `:` and the space. `undefined` for any other id. */
export function localizedExcelBuiltinDateTexts(
  numFmtId: number,
  locale = resolveRegionalFormat(),
): { readonly texts: readonly string[]; readonly complete: boolean } | undefined {
  if (numFmtId !== 14 && numFmtId !== 22) return undefined;
  const shortDate = localizedExcelShortDateTexts(locale);
  if (numFmtId === 14) return shortDate;
  return Object.freeze({
    texts: Object.freeze([...shortDate.texts, '0123456789', ' :']),
    complete: shortDate.complete,
  });
}

/** Internal section metadata accompanies a projected ODF format. */
export type ChartFormatSections = readonly number[] | null | {
  divisors?: readonly number[] | null;
  locales: NonNullable<ReturnType<typeof formatSectionLocales>>;
};

export function chartFormatSections(
  owner: object | null | undefined,
  field: 'catAxisFormat' | 'valAxisFormat' | 'format' | 'percentFormat' = 'format',
): ChartFormatSections | undefined {
  const divisors = (owner as Record<string, readonly number[] | null | undefined> | null | undefined)?.[
    `${field}Divisors`
  ];
  const locales = formatSectionLocales(owner, `__${field}Locales`);
  return locales?.length ? { divisors, locales } : divisors;
}

function hasSectionLocales(sections: ChartFormatSections | undefined): sections is Exclude<ChartFormatSections, readonly number[] | null> {
  return sections != null && 'locales' in sections;
}

/** Standalone calls default to the calling realm’s regional format.
 * Excel's default `formatCode="General"` for charts: raw numbers with no
 *  "k"/"M" abbreviation, trailing decimal zeros trimmed. */
export function formatChartVal(v: number, regionalFormat = resolveRegionalFormat()): string {
  return formatGeneralChartVal(v, numberFormatSymbols(undefined, regionalFormat).decimal);
}

function formatGeneralChartVal(v: number, decimal: string): string {
  // Matches Excel's default `<c:valAx><c:numFmt formatCode="General">` which
  // shows raw numbers — no "k"/"M" abbreviation.
  // A large integer's String() is exponential (1.25e+21) and carries a
  // decimal point in its mantissa, which is localized like any other.
  if (Number.isInteger(v)) return String(v).replace('.', decimal);
  // Cap at 6 decimals and trim trailing zeros (0.50 → "0.5"). Round half-UP on
  // the decimal value like Excel (matters only at a `.xxxxxx5` boundary; equal
  // to `toFixed(6)` otherwise), so this path never disagrees with the explicit
  // number-format sections below. The decimal point follows the effective locale,
  // as for worksheet cells (number-symbols.ts).
  return roundDecimalHalfUp(v, 6).replace(/\.?0+$/, '').replace('.', decimal);
}

/**
 * Format a chart value with an Excel number-format code. Honors ECMA-376
 * §18.8.30 section syntax (positive;negative;zero;text), common literal
 * escapes (`"..."`, `\x`, `_x` → space), and numeric patterns built from
 * `#`, `0`, `.`, `,`. Unknown tokens are emitted verbatim so currency
 * symbols like `¥` or `$` keep working even when the workbook stored them
 * unquoted. Returns the default `formatChartVal` output when `code` is null
 * or an empty section tells the caller to hide the value.
 */
export function formatChartValWithCode(
  v: number,
  code: string | null | undefined,
  /** Chart date system (`<c:date1904>`, §21.2.2.38). `true` resolves serial
   *  date codes against the 1904 epoch. Defaults to false (1900 system). */
  date1904 = false,
  /** Each numeric section's locale and display-factor divisor (ODF 1.3
   *  Part 3 §19.346). Section selection uses the undivided value. */
  metadata?: ChartFormatSections,
  /** Standalone calls default to the calling realm’s regional format. */
  regionalFormat = resolveRegionalFormat(),
): string {
  return formatChartValLabel(v, code, date1904, metadata, regionalFormat).text;
}

/**
 * A formatted label together with where the number format generated its
 * group separators: `heldBreaks` are the UTF-16 offsets in `text` of those
 * separators. The positions travel beside the text, never inside it, so a
 * string from the model (a category, a format literal) is painted exactly as
 * supplied whatever characters it carries. Label wrapping (`wrapMeasuredText`)
 * keeps a grouped number together at these positions and nowhere else.
 */
export interface ChartLabelText {
  readonly text: string;
  readonly heldBreaks: readonly number[];
}

/** Label text as a painter receives it: a plain string (from the model, or
 * with nothing to hold) or a formatted label with its held positions. */
export type ChartLabelSource = string | ChartLabelText;

/** The text of a label source. */
export function labelSourceText(source: ChartLabelSource): string {
  return typeof source === 'string' ? source : source.text;
}

/** `text` with the held positions that are spaces replaced by a non-space
 * stand-in, for word tokenizing only (same length, so token offsets apply to
 * `text`); null when no held position is a space and plain tokenizing is
 * already right. Text is always measured and painted from `text` itself. */
export function wordShadowOfHeldSpaces(text: string, heldBreaks: readonly number[]): string | null {
  let shadow: string[] | null = null;
  for (const at of heldBreaks) {
    if (at < text.length && /\s/.test(text[at])) (shadow ??= text.split(''))[at] = '0';
  }
  return shadow ? shadow.join('') : null;
}

const NO_HELD_BREAKS: readonly number[] = Object.freeze([]);

function plainLabel(text: string): ChartLabelText {
  return { text, heldBreaks: NO_HELD_BREAKS };
}

/** Concatenate label parts, shifting each part's held positions. */
export function joinLabelText(parts: readonly (string | ChartLabelText)[]): ChartLabelText {
  let text = '';
  let heldBreaks: number[] | null = null;
  for (const part of parts) {
    if (typeof part === 'string') { text += part; continue; }
    for (const at of part.heldBreaks) (heldBreaks ??= []).push(text.length + at);
    text += part.text;
  }
  return { text, heldBreaks: heldBreaks ?? NO_HELD_BREAKS };
}

/** {@link formatChartValWithCode} with the positions of the group separators
 * it generated. */
export function formatChartValLabel(
  v: number,
  code: string | null | undefined,
  date1904 = false,
  metadata?: ChartFormatSections,
  /** Standalone calls default to the calling realm’s regional format. */
  regionalFormat = resolveRegionalFormat(),
): ChartLabelText {
  const localized = hasSectionLocales(metadata);
  const divisors = localized ? metadata.divisors : metadata;
  const locales = localized ? metadata.locales : undefined;
  // Absent `code`, or the reserved "General" keyword (ECMA-376 §18.8.30), both
  // mean the General number format. LibreOffice charts emit
  // `<c:numFmt formatCode="General">`; tokenizing it as a literal pattern would
  // render the word "General" instead of the value (issue #358).
  if (!code || isGeneralSection(code)) {
    return plainLabel(formatGeneralChartVal(v / sectionDivisor(divisors, 0), numberFormatSymbols(locales?.[0], regionalFormat).decimal));
  }
  // Section selection per §18.8.30, shared with worksheet cells: explicit
  // conditions (`[>=1000]`) when any section has one, else
  // positive;negative;zero, with the text section left out (it never formats
  // a number). When the negative section is omitted, a negative number is
  // formatted with the positive section and a leading minus.
  const selected = selectFormatSection(v, code);
  if (selected === null) return plainLabel(formatChartVal(v, regionalFormat));
  // No condition met and no unconditional section: Excel shows `#`.
  if (selected === 'none') return plainLabel('#');
  const sections = splitFormatSections(code);
  const textIndex = textSectionIndex(sections);
  const section = sections.filter((_, i) => i !== textIndex)[selected.index];
  if (section === '') return plainLabel('');
  // The section formats the magnitude: its literals carry the sign.
  const explicitNegative = selected.useMagnitude;
  const symbols = numberFormatSymbols(locales?.[selected.index], regionalFormat);
  v /= sectionDivisor(divisors, selected.index);
  // A section whose body is the General keyword (`General;General`,
  // `[Red]General`) formats its value as General: the magnitude in a section
  // that carries the sign itself.
  const general = generalSectionAffixes(selected.section.body);
  if (general) {
    const scaled = general.percent ? v * 100 : v;
    const shown = explicitNegative ? Math.abs(scaled) : scaled;
    return plainLabel((shown < 0 ? '-' : '') + general.prefix + formatGeneralChartVal(Math.abs(shown), symbols.decimal) + general.suffix);
  }
  // Date/time is a property of the selected section: the value is a serial
  // date (scatter / time-series axes), rendered by the same formatter as
  // worksheet cells.
  if (isDateFormatSection(section)) {
    return plainLabel(formatExcelDateTime(explicitNegative ? -v : v, section, date1904, regionalFormat, locales?.[selected.index]));
  }
  return applyChartNumberSection(Math.abs(v), section, symbols, v < 0 && !explicitNegative ? '-' : '');
}

/**
 * A raw category string as painted where no number format applies to it.
 *
 * Scope of #2346 for chart category text: separators only. Which text a site
 * paints, and whether a format code applies to it, is unchanged; a site that
 * paints a raw category string passes the provenance of the very list it took
 * that string from (`categoriesNumeric` of the chart or of the series), and
 * the one difference is that the invariant text of a number (`"1.2"`) paints
 * its `.` as the host locale's decimal separator. Raw number text carries no
 * group separator. Text categories, unknown provenance (hand-built models,
 * authored ChartEx strings, hierarchies) and every en-US label are returned
 * as is.
 * A label formatted through a code needs none of this: the formatter paints
 * its separators directly.
 * Standalone calls default to the calling realm’s regional format.
 */
export function localizedCategoryText(raw: string, numeric: boolean | null | undefined, regionalFormat = resolveRegionalFormat()): string {
  return numeric === true ? localizeCachedNumber(raw, numberFormatSymbols(undefined, regionalFormat).decimal) : raw;
}

function localizeCachedNumber(raw: string, decimal: string): string {
  if (decimal === '.' || !raw.includes('.') || !Number.isFinite(Number(raw))) return raw;
  return raw.replace('.', decimal);
}

/**
 * Format a category-axis tick label. Categories arrive as the raw cached
 * strings the workbook stored (`<c:cat><c:strCache>` text, or the numeric
 * text of a `<c:numCache>` on a date/number axis). ECMA-376 §21.2.2.121
 * (`c:numFmt`) lets the category axis carry a number-format code: Excel
 * applies it to the tick labels just as it does on the value axis. When the
 * axis has such a code AND the raw category parses to a finite number, format
 * it (which routes serial dates through `formatExcelDateTime` automatically).
 * With no code, repaint the decimal separator of an explicitly numeric
 * cache without rounding or altering the cached digits.
 */
export function formatCategoryLabel(
  raw: string,
  code: string | null | undefined,
  /** Chart date system (`<c:date1904>`, §21.2.2.38). Threaded to the date
   *  formatter for serial-date category labels. Defaults to false. */
  date1904 = false,
  /** Section metadata for `code` ({@link formatChartValWithCode}). */
  metadata?: ChartFormatSections,
  /** Provenance of `raw` (`categoriesNumeric` of the list it came from),
   *  used only where no code applies ({@link localizedCategoryText}). */
  numeric?: boolean | null,
  /** Standalone calls default to the calling realm’s regional format. */
  regionalFormat = resolveRegionalFormat(),
): string {
  return formatCategoryLabelText(raw, code, date1904, metadata, numeric, regionalFormat).text;
}

/** {@link formatCategoryLabel} for a label handed to `wrapMeasuredText`:
 * the same text, with the positions of the group separators the number
 * format generated ({@link ChartLabelText}). */
export function formatCategoryLabelText(
  raw: string,
  code: string | null | undefined,
  date1904 = false,
  metadata?: ChartFormatSections,
  numeric?: boolean | null,
  /** Standalone calls default to the calling realm’s regional format. */
  regionalFormat = resolveRegionalFormat(),
): ChartLabelText {
  if (!code) {
    const locale = hasSectionLocales(metadata) ? metadata.locales[0] : undefined;
    return plainLabel(numeric === true ? localizeCachedNumber(raw, numberFormatSymbols(locale, regionalFormat).decimal) : raw);
  }
  // Only numeric-looking categories are formatted. `Number('')` and
  // `Number('  ')` are 0 (falsely finite), so reject blank / whitespace text
  // explicitly; keep genuine string categories (e.g. "Q1", "North") verbatim.
  if (raw.trim() === '') return plainLabel(raw);
  const num = Number(raw);
  if (!Number.isFinite(num)) return plainLabel(raw);
  return formatChartValLabel(num, code, date1904, metadata, regionalFormat);
}

/** The divisor of numeric section `index`: a finite positive factor, else 1. */
function sectionDivisor(divisors: readonly number[] | null | undefined, index: number): number {
  const divisor = divisors?.[index];
  return divisor != null && Number.isFinite(divisor) && divisor > 0 ? divisor : 1;
}

/** Whether a code or section is the reserved General keyword (§18.8.30). */
function isGeneralSection(section: string): boolean {
  return section.trim().toLowerCase() === 'general';
}

function applyChartNumberSection(abs: number, section: string, symbols: NumberSymbols, minus: string): ChartLabelText {
  // Tokenize the section, separating numeric-pattern runs (`#`, `0`, `.`,
  // `,`, `?`) from literal runs so percent / decimal handling runs once.
  // A scientific section (§18.8.30 `E+` / `E-` after the digit pattern) has
  // one `exp` token where its exponent goes; a fraction section (`# ?/?`,
  // `?/8`) one `den` token, the digit run before its `/` being the numerator.
  type Tok = { kind: 'lit' | 'num' | 'exp' | 'den' | 'slash'; text: string };
  const toks: Tok[] = [];
  let i = 0;
  let pushedNum = false;
  let percent = false;
  let exponent: { plus: boolean; digits: number } | null = null;
  let fraction = false;
  let barePoint = true;
  const isPlaceholder = (ch: string | undefined): boolean => ch === '0' || ch === '#' || ch === '?';
  while (i < section.length) {
    const c = section[i];
    if (c === '"') {
      i++;
      let s = '';
      while (i < section.length && section[i] !== '"') { s += section[i]; i++; }
      if (i < section.length) i++;
      toks.push({ kind: 'lit', text: s });
      continue;
    }
    if (c === '\\' && i + 1 < section.length) {
      toks.push({ kind: 'lit', text: section[i + 1] });
      i += 2;
      continue;
    }
    if (c === '_' && i + 1 < section.length) {
      // `_x` pads a width of x — render as a single space, matching Excel
      // alignment padding without caring about exact glyph metrics.
      toks.push({ kind: 'lit', text: ' ' });
      i += 2;
      continue;
    }
    if (c === '*' && i + 1 < section.length) {
      // `*x` fills the remaining column width with x; we can't know the
      // column width at this layer so we drop it.
      i += 2;
      continue;
    }
    if (c === '[') {
      const from = ++i;
      while (i < section.length && section[i] !== ']') i++;
      if (section.slice(from, i) === '.') barePoint = false;
      if (i < section.length) i++;
      continue;
    }
    if (c === '%') { percent = true; toks.push({ kind: 'lit', text: '%' }); i++; continue; }
    if (c === '#' || c === '0' || c === '.' || c === ',' || c === '?') {
      let run = '';
      while (
        i < section.length &&
        (section[i] === '#' || section[i] === '0' || section[i] === '.' ||
         section[i] === ',' || section[i] === '?')
      ) { run += section[i]; i++; }
      // A point apart from every placeholder (`0 р.`) is text.
      if (/^\.+$/.test(run)) { toks.push({ kind: 'lit', text: run }); continue; }
      toks.push({ kind: 'num', text: run });
      pushedNum = true;
      continue;
    }
    if ((c === 'E' || c === 'e') && pushedNum && !exponent && !fraction
        && (section[i + 1] === '+' || section[i + 1] === '-') && isPlaceholder(section[i + 2])) {
      let j = i + 2;
      let digits = 0;
      while (isPlaceholder(section[j])) { if (section[j] === '0') digits++; j++; }
      exponent = { plus: section[i + 1] === '+', digits };
      toks.push({ kind: 'exp', text: '' });
      i = j;
      continue;
    }
    if (c === '/' && !fraction && !exponent && toks[toks.length - 1]?.kind === 'num'
        && (isPlaceholder(section[i + 1]) || /[1-9]/.test(section[i + 1] ?? ''))) {
      let j = i + 1;
      while (isPlaceholder(section[j]) || /[0-9]/.test(section[j] ?? '')) j++;
      fraction = true;
      toks.push({ kind: 'slash', text: '/' }, { kind: 'den', text: section.slice(i + 1, j) });
      i = j;
      continue;
    }
    // Everything else (currency symbols like ¥, $, parens, spaces) is literal.
    toks.push({ kind: 'lit', text: c });
    i++;
  }
  if (!pushedNum) {
    // No numeric pattern at all — section is purely literal (e.g. `"N/A"`).
    return plainLabel(minus + toks.map(t => t.text).join(''));
  }
  let pattern = '';
  for (const t of toks) if (t.kind === 'num') pattern += t.text;
  // Each comma after the last placeholder divides by a thousand (§18.8.30).
  const thousandths = /,*$/.exec(pattern)![0].length;
  const value = (percent ? abs * 100 : abs) / 1000 ** thousandths;
  if (fraction) return joinLabelText([minus, formatFractionSection(value, toks, symbols)]);
  if (exponent) {
    // The exponent is a multiple of the integer placeholders (`##0.0E+0`
    // is engineering notation); a mantissa that rounds up to the next
    // power takes the next exponent.
    const places = Math.max(1, (pattern.split('.')[0].match(/[#0?]/g) ?? []).length);
    const [digits, power] = value === 0 ? ['0', '0'] : value.toExponential().split('e');
    let exp = Math.floor(Number(power) / places) * places;
    let mantissa = formatNumericPattern(Number(`${digits}e${Number(power) - exp}`), pattern, symbols, 1, barePoint);
    if (mantissaValue(mantissa, symbols) >= 10 ** places) {
      exp += places;
      mantissa = formatNumericPattern(Number(`${digits}e${Number(power) - exp}`), pattern, symbols, 1, barePoint);
    }
    const sign = exp < 0 ? '-' : exponent.plus ? '+' : '';
    const exponentText = `E${sign}${String(Math.abs(exp)).padStart(exponent.digits, '0')}`;
    let seen = false;
    return joinLabelText([minus, ...toks.map(t => {
      if (t.kind === 'lit') return t.text;
      if (t.kind === 'exp') return exponentText;
      if (seen) return '';
      seen = true;
      return mantissa;
    })]);
  }
  // Merge numeric tokens into one pattern — Excel treats `#,##0.00` as a
  // single pattern even when flanked by literals. We keep the literal tokens
  // where they are and replace the first num token with the formatted number,
  // dropping subsequent num tokens (they're all part of the same pattern).
  const formatted = formatNumericPattern(value, pattern, symbols, 0, barePoint);
  let seenNum = false;
  // Excel puts no minus before a number that rounds to zero.
  return joinLabelText([/[1-9]/.test(formatted.text) ? minus : '', ...toks.map(t => {
    if (t.kind === 'lit') return t.text;
    if (seenNum) return '';
    seenNum = true;
    return formatted;
  })]);
}

/** The fraction `numerator / denominator` nearest to the non-negative
 *  `value` with a denominator of at most `maxDenominator`: the last
 *  convergent of its continued fraction within the bound, or the last
 *  semiconvergent after it, whichever is nearer. The terms of a continued
 *  fraction grow the denominator at least as fast as the Fibonacci numbers,
 *  so the loop is short whatever the bound. */
function nearestFraction(value: number, maxDenominator: number): [number, number] {
  let [p0, q0, p1, q1] = [0, 1, 1, 0];
  let x = value;
  for (let i = 0; i < 64; i++) {
    const term = Math.floor(x);
    const q2 = q0 + term * q1;
    if (q2 > maxDenominator) break;
    [p0, q0, p1, q1] = [p1, q1, p0 + term * p1, q2];
    const rest = x - term;
    if (rest < 1e-12) return [p1, q1];
    x = 1 / rest;
  }
  const steps = Math.floor((maxDenominator - q0) / q1);
  const [sn, sd] = [p0 + steps * p1, q0 + steps * q1];
  return Math.abs(sn / sd - value) < Math.abs(p1 / q1 - value) ? [sn, sd] : [p1, q1];
}

/** A fraction section: the digit run before `/` is the numerator, the runs
 *  before that the whole part (none: an improper fraction), and the
 *  denominator is fixed (`?/8`) or has at most as many digits as its
 *  placeholders. A value without a fractional part shows its whole part
 *  alone, and one below 1 its fraction alone. */
function formatFractionSection(
  value: number,
  toks: { kind: 'lit' | 'num' | 'exp' | 'den' | 'slash'; text: string }[],
  symbols: NumberSymbols,
): ChartLabelText {
  const slash = toks.findIndex(t => t.kind === 'slash');
  const numerator = slash - 1;
  const denominatorSpec = toks[slash + 1].text;
  const wholeToks = toks.slice(0, numerator).filter(t => t.kind === 'num');
  const mixed = wholeToks.length > 0;
  const fixed = /^[0-9]+$/.test(denominatorSpec) && Number(denominatorSpec) > 0 ? Number(denominatorSpec) : null;
  const whole = mixed ? Math.floor(value) : 0;
  const rest = value - whole;
  let [n, d] = fixed !== null
    ? [Math.round(rest * fixed), fixed]
    : nearestFraction(rest, 10 ** Math.min(denominatorSpec.length, 7) - 1);
  let shownWhole = whole;
  if (mixed && n >= d) { shownWhole += 1; n -= d; }
  const wholeText = mixed ? formatNumericPattern(shownWhole, wholeToks.map(t => t.text).join(''), symbols) : plainLabel('');
  const first = toks.findIndex(t => t.kind === 'num');
  const showWhole = mixed && (shownWhole !== 0 || n === 0);
  const showFraction = !mixed || n !== 0;
  return joinLabelText(toks.map((t, index) => {
    // Literals between the whole part and the fraction (the space of
    // `# ?/?`) belong to showing both.
    if (mixed && index > first && index < numerator) return showWhole && showFraction && t.kind === 'lit' ? t.text : '';
    if (index === first && mixed) return showWhole ? (wholeText.text ? wholeText : '0') : '';
    if (index === numerator) return showFraction ? String(n) : '';
    if (t.kind === 'slash') return showFraction ? '/' : '';
    if (t.kind === 'den') return showFraction ? String(d) : '';
    return t.kind === 'lit' ? t.text : '';
  }));
}

/** `leastIntDigits` is 1 for a mantissa, whose zero shows with any placeholder.
 *  `barePoint`: the point shows also where no decimal does, as in a cell. */
function formatNumericPattern(
  value: number, pattern: string, symbols: NumberSymbols, leastIntDigits = 0, barePoint = true,
): ChartLabelText {
  // Detect thousands separator (a `,` between digit placeholders) and the
  // number of decimal places (digit chars after `.`).
  const dotIdx = pattern.indexOf('.');
  const intPart = dotIdx >= 0 ? pattern.slice(0, dotIdx) : pattern;
  const fracPart = dotIdx >= 0 ? pattern.slice(dotIdx + 1) : '';
  const thousands = /,[#0?]/.test(intPart);
  const fracDigits = (fracPart.match(/[#0?]/g) ?? []).length;
  // Minimum integer digits = count of `0` in integer part.
  const minIntDigits = Math.max(leastIntDigits, (intPart.replace(/,/g, '').match(/0/g) ?? []).length);
  // Office rounds a chart label's decimals half-UP on the decimal value
  // (2.675 → "2.68"); `toFixed` would round the binary double down.
  const rounded = roundDecimalHalfUp(value, fracDigits);
  const [ints, fracs = ''] = rounded.split('.');
  // `#` shows nothing and `?` a space for a zero that is not significant
  // (§18.8.30), so the zero section `"-"??` is a dash alone.
  const significant = ints === '0' && minIntDigits === 0 ? '' : ints.padStart(minIntDigits, '0');
  const unfilled = intPart.replace(/,/g, '').slice(0, -significant.length || undefined);
  const paddedInts = ' '.repeat((unfilled.match(/\?/g) ?? []).length) + significant;
  let grouped = paddedInts;
  let heldBreaks = NO_HELD_BREAKS;
  if (thousands) {
    // Group in threes (the same boundaries as `groupDigits`), recording
    // where each generated separator lands.
    const boundary = /\B(?=(\d{3})+(?!\d))/g;
    const positions: number[] = [];
    let from = 0;
    grouped = '';
    for (let match = boundary.exec(paddedInts); match; match = boundary.exec(paddedInts)) {
      grouped += paddedInts.slice(from, match.index);
      positions.push(grouped.length);
      grouped += symbols.group;
      from = match.index;
      boundary.lastIndex = match.index + 1;
    }
    grouped += paddedInts.slice(from);
    if (positions.length > 0) heldBreaks = positions;
  }
  // Trailing zeros show in the places of a `0`, are a space in those of a `?`
  // and nothing in those of a `#` (§18.8.30).
  const places = fracPart.replace(/[^#0?]/g, '');
  let shown = fracs.length;
  while (shown > 0 && fracs[shown - 1] === '0' && places[shown - 1] !== '0') shown--;
  const decimals = fracs.slice(0, shown) + ' '.repeat((places.slice(shown).match(/\?/g) ?? []).length);
  return { text: dotIdx >= 0 && (barePoint || decimals) ? `${grouped}${symbols.decimal}${decimals}` : grouped, heldBreaks };
}

/** The value of a mantissa {@link formatNumericPattern} painted. */
function mantissaValue(mantissa: ChartLabelText, symbols: NumberSymbols): number {
  let digits = '';
  let from = 0;
  for (const at of mantissa.heldBreaks) {
    digits += mantissa.text.slice(from, at);
    from = at + symbols.group.length;
  }
  digits += mantissa.text.slice(from);
  return Number(digits.replace(symbols.decimal, '.'));
}
