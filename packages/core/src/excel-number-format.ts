// Shared SpreadsheetML number-format grammar pieces (ECMA-376 §18.8.30) used
// by worksheet cells and chart labels alike: section splitting, the text
// section, date/time section detection and date/time rendering.

import { excelSerialToUtcDate, isExcelDisplayDateSerial } from './excel-date';
import { hasOwnKey } from './internal/own-key';
import { MAX_CACHED_REGIONAL_FORMATS, resolveRegionalFormat } from './regional-format.js';
import { numberFormatSymbols, resolveFormatSectionLocale } from './number-symbols';
import { EXCEL_LANGUAGE_TAGS } from './excel-language-ids.js';
import { graphemeClusterOffsets } from './text/sea-break.js';

/** §18.8.30 "Specify colors": the eight named section colours (p.1787). */
const NAMED_COLORS: Record<string, string> = {
  black: '#000000', blue: '#0000FF', cyan: '#00FFFF', green: '#008000',
  magenta: '#FF00FF', red: '#FF0000', white: '#FFFFFF', yellow: '#FFFF00',
};

// Legacy indexed colour palette (§18.8.27, indices 0-63). `[ColorN]` maps N→
// indexed=(N+7): the spec note says "[Color1] refers to indexed=8 ... [Color3]
// for Red". Kept in sync with the Rust parser's INDEXED_COLORS.
const INDEXED_COLORS: readonly string[] = [
  '#000000', '#FFFFFF', '#FF0000', '#00FF00', '#0000FF', '#FFFF00', '#FF00FF', '#00FFFF', // 0-7
  '#000000', '#FFFFFF', '#FF0000', '#00FF00', '#0000FF', '#FFFF00', '#FF00FF', '#00FFFF', // 8-15
  '#800000', '#008000', '#000080', '#808000', '#800080', '#008080', '#C0C0C0', '#808080', // 16-23
  '#9999FF', '#993366', '#FFFFCC', '#CCFFFF', '#660066', '#FF8080', '#0066CC', '#CCCCFF', // 24-31
  '#000080', '#FF00FF', '#FFFF00', '#00FFFF', '#800080', '#800000', '#008080', '#0000FF', // 32-39
  '#00CCFF', '#CCFFFF', '#CCFFCC', '#FFFF99', '#99CCFF', '#FF99CC', '#CC99FF', '#FFCC99', // 40-47
  '#3366FF', '#33CCCC', '#99CC00', '#FFCC00', '#FF9900', '#FF6600', '#666699', '#969696', // 48-55
  '#003366', '#339966', '#003300', '#333300', '#993300', '#993366', '#333399', '#333333', // 56-63
];

interface SectionCondition {
  op: '<' | '<=' | '>' | '>=' | '=' | '<>';
  value: number;
}

/** One numeric format section with its leading modifiers read. */
export interface ParsedFormatSection {
  /** Raw section body with colour and condition `[...]` modifiers removed. */
  body: string;
  color?: string;
  condition?: SectionCondition;
}

/** Parse a section's `[...]` modifiers (colour, condition, currency).
 *  Currency `[$sym-LCID]` is left *in* the body (its `$sym` is emitted as a
 *  literal by the tokenizer); only colour and condition brackets are consumed
 *  here. So is `[.]`, which no stored code has: a reader writes it into a section
 *  whose decimal point shows only before a decimal (`0.##[.]`: 1 is `1`, where
 *  `0.##` gives `1.`), and `[/]`, which asks for the nearest fraction. */
export function parseFormatSection(section: string): ParsedFormatSection {
  let body = '';
  let color: string | undefined;
  let condition: SectionCondition | undefined;
  // Once no `]` follows, none follows any later `[` either: an unclosed
  // run of brackets is copied without searching again (linear work).
  let unclosed = false;
  let i = 0;
  while (i < section.length) {
    const ch = section[i];
    if (ch === '"') { // pass a quoted literal straight through
      body += ch; i++;
      while (i < section.length && section[i] !== '"') body += section[i++];
      if (i < section.length) body += section[i++];
    } else if (ch === '\\' || ch === '_' || ch === '*') {
      // An escape or a pad / fill pair: its operand is never a delimiter.
      body += ch;
      if (i + 1 < section.length) body += section[i + 1];
      i += 2;
    } else if (ch === '[') {
      const end = unclosed ? -1 : section.indexOf(']', i);
      if (end < 0) { unclosed = true; body += ch; i++; continue; }
      const inner = section.slice(i + 1, end);
      const lower = inner.toLowerCase();
      const idxMatch = lower.match(/^color(\d{1,2})$/);
      const condMatch = inner.match(/^(<=|>=|<>|<|>|=)\s*([-+]?[0-9.]+(?:[eE][-+]?\d+)?)$/);
      if (hasOwnKey(NAMED_COLORS, lower)) {
        color = NAMED_COLORS[lower];
      } else if (idxMatch) {
        const n = parseInt(idxMatch[1], 10);
        // §18.8.30: [ColorN] → indexed=(N+7); valid N is 1..56.
        if (n >= 1 && n <= 56) color = INDEXED_COLORS[n + 7] ?? color;
      } else if (condMatch) {
        condition = { op: condMatch[1] as SectionCondition['op'], value: Number(condMatch[2]) };
      } else {
        // Currency / locale / elapsed brackets stay in the body for the
        // tokenizer to interpret (`[$sym-LCID]`), so re-emit them verbatim.
        body += section.slice(i, end + 1);
      }
      i = end + 1;
    } else {
      body += ch; i++;
    }
  }
  return { body, color, condition };
}

function takesNegativesOnly({ op, value }: SectionCondition): boolean {
  return op === '<' ? value <= 0 : (op === '<=' || op === '=') && value < 0;
}

function testCondition(cond: SectionCondition, num: number): boolean {
  switch (cond.op) {
    case '<': return num < cond.value;
    case '<=': return num <= cond.value;
    case '>': return num > cond.value;
    case '>=': return num >= cond.value;
    case '=': return num === cond.value;
    case '<>': return num !== cond.value;
  }
}

/** The numeric section a value formats with (§18.8.30). */
export interface SelectedFormatSection {
  section: ParsedFormatSection;
  /** Index among the numeric sections (the text section left out): the
   *  index of the section's display divisor. */
  index: number;
  /** The section formats the value's magnitude (its literals carry the
   *  sign): a section for negative values, by position or condition. */
  useMagnitude: boolean;
}

/**
 * Choose the numeric section of `formatCode` for `value`, as worksheet
 * cells and chart labels both do. `null` when the code has no numeric
 * section; `'none'` when several sections carry conditions, none matches and
 * no section is left to fall back on (Excel shows `#`).
 */
export function selectFormatSection(
  value: number,
  formatCode: string,
): SelectedFormatSection | 'none' | null {
  const raw = splitFormatSections(formatCode);
  // The text section never formats a number (§18.8.30).
  const textIndex = textSectionIndex(raw);
  const parsed = raw.filter((_, i) => i !== textIndex).map(parseFormatSection);
  if (parsed.length === 0) return null;
  // Conditional sections (§18.8.30 "Specify conditions"): the first section
  // whose condition matches wins. Excel for Windows (control workbooks) reads
  // the sections without one as follows: a first section takes the positive
  // values, a second one before a third the negative values, and the last one
  // is the "else". A lone section falls back on General.
  if (parsed.some(s => s.condition)) {
    const conditions = parsed.map((s, i) => s.condition
      ?? (i === 0 ? { op: '>' as const, value: 0 } : i === 1 && parsed.length > 2 ? { op: '<' as const, value: 0 } : null));
    let index = conditions.findIndex(c => !c || testCondition(c, value));
    if (index < 0) {
      if (parsed.length > 1) return 'none';
      parsed.push(parseFormatSection('General'));
      index = 1;
    }
    // A section whose own condition takes negative values alone formats the
    // magnitude, its literals carry the sign, like the positional negative
    // section. Any other keeps the sign (`[<1000]0;0.0,"K"`), except an else
    // in second place that is left with the negative values of `[>=0]`, or
    // that follows a section for negative values.
    const own = conditions[index];
    const first = conditions[0]!;
    const useMagnitude = value < 0 && (own ? takesNegativesOnly(own)
      : index === 1 && first.op !== '=' && (takesNegativesOnly(first) || (first.op[0] === '>' && first.value <= 0)));
    return { section: parsed[index], index, useMagnitude };
  }
  // Positional selection: positive;negative;zero (§18.8.31 p.1783).
  if (value > 0) return { section: parsed[0], index: 0, useMagnitude: false };
  if (value < 0) {
    return parsed.length > 1
      ? { section: parsed[1], index: 1, useMagnitude: true }
      : { section: parsed[0], index: 0, useMagnitude: false };
  }
  const index = parsed.length > 2 ? 2 : 0;
  return { section: parsed[index], index, useMagnitude: false };
}

/** The literal text around the General keyword of a section. */
export interface GeneralSectionAffixes {
  prefix: string;
  suffix: string;
  /** An unquoted `%` scales the value by 100 (§18.8.30). */
  percent: boolean;
}

/**
 * A section whose only number token is the General keyword, with literal
 * text around it (`"$"General`, `General" kg"`, `[$€-407] General`;
 * §18.8.30 lets literals accompany any number format): the literals, or
 * `null` when the section holds anything else (digit placeholders, date or
 * text tokens, no General). Quoted and escaped text, pad (`_x`, a space) and
 * fill (`*x`, nothing) pairs, a currency bracket's symbol and plain
 * punctuation are literal; other brackets are metadata.
 */
export function generalSectionAffixes(body: string): GeneralSectionAffixes | null {
  let prefix = '';
  let suffix = '';
  let seen = false;
  let percent = false;
  const add = (text: string): void => {
    if (seen) suffix += text; else prefix += text;
  };
  let i = 0;
  while (i < body.length) {
    const ch = body[i];
    if (ch === '"') {
      const end = body.indexOf('"', i + 1);
      add(body.slice(i + 1, end < 0 ? body.length : end));
      i = end < 0 ? body.length : end + 1;
    } else if (ch === '\\') {
      add(body[i + 1] ?? '');
      i += 2;
    } else if (ch === '_') {
      add(' ');
      i += 2;
    } else if (ch === '*') {
      i += 2;
    } else if (ch === '[') {
      const end = body.indexOf(']', i);
      if (end < 0) return null;
      const currency = /^\$([^-\]]*)/.exec(body.slice(i + 1, end));
      if (currency) add(currency[1]);
      i = end + 1;
    } else if (/^general/i.test(body.slice(i, i + 7))) {
      if (seen) return null;
      seen = true;
      i += 7;
    } else if (ch === '%') {
      percent = true;
      add(ch);
      i++;
    } else if (/[\s$+\-()/:!^&'~{}<>=]/.test(ch)) {
      add(ch);
      i++;
    } else {
      return null;
    }
  }
  return seen ? { prefix, suffix, percent } : null;
}

/** Index of the text section (§18.8.30), or -1: the fourth section when
 *  there are four, otherwise the last section when it holds an `@`
 *  placeholder outside quotes, escapes and pad / fill pairs. */
export function textSectionIndex(sections: string[]): number {
  if (sections.length >= 4) return 3;
  const last = sections[sections.length - 1];
  let i = 0;
  while (i < last.length) {
    const ch = last[i];
    if (ch === '\\' || ch === '_' || ch === '*') {
      i += 2;
    } else if (ch === '"') {
      const end = last.indexOf('"', i + 1);
      i = end < 0 ? last.length : end + 1;
    } else if (ch === '[') {
      const end = last.indexOf(']', i);
      i = end < 0 ? last.length : end + 1;
    } else if (ch === '@') {
      return sections.length - 1;
    } else {
      i++;
    }
  }
  return -1;
}

/** Resource limit: every cell or label with a format reads the whole code.
 *  Office wants less than 255 characters ([MS-OI29500] on §18.8.30); codes written for an
 *  OpenDocument style can be longer. */
const MAX_FORMAT_CODE_LENGTH = 1024;

/**
 * Split a whole format code into its `;`-separated sections. `;` never appears
 * inside quotes, escapes or `[...]` in a valid code, but we scan structurally
 * so a stray one inside those never splits the section (defensive; matches how
 * Excel lexes). A code over {@link MAX_FORMAT_CODE_LENGTH} reads as General.
 */
export function splitFormatSections(code: string): string[] {
  if (code.length > MAX_FORMAT_CODE_LENGTH) return ['General'];
  const out: string[] = [];
  let cur = '';
  let i = 0;
  while (i < code.length) {
    const ch = code[i];
    if (ch === '"') {
      cur += ch; i++;
      while (i < code.length && code[i] !== '"') cur += code[i++];
      if (i < code.length) cur += code[i++];
    } else if (ch === '\\' || ch === '_' || ch === '*') {
      // An escape or a pad / fill pair: its operand is never a delimiter.
      cur += ch;
      if (i + 1 < code.length) cur += code[i + 1];
      i += 2;
    } else if (ch === '[') {
      cur += ch; i++;
      while (i < code.length && code[i] !== ']') cur += code[i++];
      if (i < code.length) cur += code[i++];
    } else if (ch === ';') {
      out.push(cur); cur = ''; i++;
    } else {
      cur += ch; i++;
    }
  }
  out.push(cur);
  return out;
}

const MONTH_NAMES = [
  'January', 'February', 'March', 'April', 'May', 'June',
  'July', 'August', 'September', 'October', 'November', 'December',
];
const WEEKDAY_NAMES = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
interface DateNames {
  readonly shortMonths: readonly string[];
  readonly longMonths: readonly string[];
  readonly initialMonths: readonly string[];
  readonly shortWeekdays: readonly string[];
  readonly longWeekdays: readonly string[];
}

// Excel's English date names are stable across regions. Keep the original
// tables, including "Sep" in en-GB where Intl may use "Sept".
const ENGLISH_DATE_NAMES: DateNames = {
  shortMonths: MONTH_NAMES.map(month => month.slice(0, 3)),
  longMonths: MONTH_NAMES,
  initialMonths: MONTH_NAMES.map(month => month[0]),
  shortWeekdays: WEEKDAY_NAMES.map(day => day.slice(0, 3)),
  longWeekdays: WEEKDAY_NAMES,
};
const dateNameCache = new Map<string, DateNames>();

function dateNames(tag: string): DateNames {
  if (/^en(?:-|$)/i.test(tag)) return ENGLISH_DATE_NAMES;
  const cached = dateNameCache.get(tag);
  if (cached) return cached;

  // These tokens spell Gregorian fields of the Excel serial date. Keep
  // the calendar fixed even for locales whose Intl default is different.
  // Request each field on its own for standalone (rather than inflected) names.
  const locales = [tag, 'en-US'];
  const options = { timeZone: 'UTC', calendar: 'gregory' };
  const longMonth = new Intl.DateTimeFormat(locales, { ...options, month: 'long' });
  let names = ENGLISH_DATE_NAMES;
  if (!/^en(?:-|$)/i.test(longMonth.resolvedOptions().locale)) {
    const shortMonth = new Intl.DateTimeFormat(locales, { ...options, month: 'short' });
    const shortWeekday = new Intl.DateTimeFormat(locales, { ...options, weekday: 'short' });
    const longWeekday = new Intl.DateTimeFormat(locales, { ...options, weekday: 'long' });
    const months = MONTH_NAMES.map((_, index) => Date.UTC(2000, index, 15));
    const weekdays = WEEKDAY_NAMES.map((_, index) => Date.UTC(2000, 0, 2 + index));
    const longMonths = months.map(date => longMonth.format(date));
    names = {
      shortMonths: months.map(date => shortMonth.format(date)),
      longMonths,
      initialMonths: longMonths.map(name => name.slice(0, graphemeClusterOffsets(name)[0] ?? name.length)),
      shortWeekdays: weekdays.map(date => shortWeekday.format(date)),
      longWeekdays: weekdays.map(date => longWeekday.format(date)),
    };
  }
  // Authored formats can contain arbitrarily many distinct language tags.
  if (dateNameCache.size === MAX_CACHED_REGIONAL_FORMATS) dateNameCache.clear();
  dateNameCache.set(tag, names);
  return names;
}

/** Japanese short weekday names (aaa format code, e.g. "水"). */
const JP_WEEKDAY_SHORT = ['日', '月', '火', '水', '木', '金', '土'];
/** Japanese long weekday names (aaaa format code, e.g. "水曜日"). */
const JP_WEEKDAY_LONG = ['日曜日', '月曜日', '火曜日', '水曜日', '木曜日', '金曜日', '土曜日'];

/** Japanese imperial eras, newest-first. First entry whose `start` is
 *  ≤ the target date wins (ECMA-376 §18.8.30 — g/gg/ggg and e/ee codes). */
const JP_ERAS: Array<{ start: Date; abbr: string; short: string; long: string }> = [
  { start: new Date(Date.UTC(2019, 4,  1)), abbr: 'R', short: '令', long: '令和' },
  { start: new Date(Date.UTC(1989, 0,  8)), abbr: 'H', short: '平', long: '平成' },
  { start: new Date(Date.UTC(1926, 11, 25)), abbr: 'S', short: '昭', long: '昭和' },
  { start: new Date(Date.UTC(1912, 6,  30)), abbr: 'T', short: '大', long: '大正' },
  { start: new Date(Date.UTC(1868, 0,  25)), abbr: 'M', short: '明', long: '明治' },
];

function resolveJpEra(date: Date): { abbr: string; short: string; long: string; year: number } {
  for (const era of JP_ERAS) {
    if (date.getTime() >= era.start.getTime()) {
      return {
        abbr: era.abbr,
        short: era.short,
        long: era.long,
        year: date.getUTCFullYear() - era.start.getUTCFullYear() + 1,
      };
    }
  }
  // Pre-Meiji: fall back to Gregorian year, keep Meiji names as a best effort.
  const last = JP_ERAS[JP_ERAS.length - 1];
  return { abbr: last.abbr, short: last.short, long: last.long, year: date.getUTCFullYear() };
}

/**
 * Calendar fields that SpreadsheetML has no token for, written as bracket
 * tokens by the model sources that have them (OpenDocument
 * `number:quarter`, `number:week-of-year` and `number:month`, ODF 1.3 Part 3
 * §16.29.18 / §16.29.17; a SpreadsheetML parser never produces them, §18.8.30 defines
 * no such bracket):
 *
 *   `[Q]`       the quarter, `Q1` … `Q4`
 *   `[QQ]`      the quarter's name, `1st quarter` … (`第１四半期` in a ja-JP
 *               section), as the other names of this formatter are English
 *               or Japanese
 *   `[WW]`      the week of the year, weeks starting on Sunday, week 1
 *               holding 1 January
 *   `[WW:d,n]`  the same with weeks starting on day `d` (0 Sunday … 6
 *               Saturday) and week 1 the first week with at least `n` days
 *               in the year (`[WW:1,4]` is ISO 8601)
 *   `[MONTH]`   the month's number, where `m` would count minutes
 *   `[MONTH2]`  the same with two digits
 *
 * ODF leaves the week numbering to the application; LibreOffice takes it
 * from the format's locale, so the source resolves the rule and the token
 * carries it.
 */
const CALENDAR_FIELD = /^(?:(Q{1,2})|WW(?::([0-6]),([1-7]))?|(MONTH2?))$/;

const QUARTER_ORDINALS = ['1st', '2nd', '3rd', '4th'];
const JP_QUARTERS = ['第１四半期', '第２四半期', '第３四半期', '第４四半期'];

/** Week of the year of a UTC date: weeks start on `firstDay` (0 Sunday);
 *  week 1 is the first week with at least `minDays` days in the year, so
 *  the days before it belong to the last week of the previous year. */
function weekOfYear(date: Date, firstDay: number, minDays: number): number {
  const DAY = 86_400_000;
  const startOfWeekOne = (year: number): number => {
    const jan1 = Date.UTC(year, 0, 1);
    // Days from the start of its week to 1 January.
    const offset = (new Date(jan1).getUTCDay() - firstDay + 7) % 7;
    const start = jan1 - offset * DAY;
    return 7 - offset < minDays ? start + 7 * DAY : start;
  };
  const day = Date.UTC(date.getUTCFullYear(), date.getUTCMonth(), date.getUTCDate());
  let year = date.getUTCFullYear();
  if (day >= startOfWeekOne(year + 1)) year += 1;
  else if (day < startOfWeekOne(year)) year -= 1;
  return Math.floor((day - startOfWeekOne(year)) / (7 * DAY)) + 1;
}

/** The next field is seconds: only literals, pads, AM/PM and metadata brackets stand before it. */
const SECONDS_FIELD_NEXT = /^(?:"[^"]*"|[\\_*].|\[(?![hms]+\])[^\]]*\]|am\/pm|a\/p|[^a-z"\\_*[])*s/iu;

/**
 * Format an Excel date serial with one date/time format section (callers
 * select the section; see splitFormatSections / isDateFormatSection).
 * Supports: y/yy/yyy/yyyy, m/mm/mmm/mmmm/mmmmm, d/dd/ddd/dddd,
 *           h/hh, m/mm (months or minutes), s/ss, AM/PM, A/P,
 *           quoted literals, bracket escapes, _ padding, * fill, and the
 *           calendar-field brackets above ({@link CALENDAR_FIELD}).
 *
 * `date1904` selects the date system (`<workbookPr date1904>`, §18.2.28). The
 * serial → calendar-date conversion is delegated to the shared core
 * `excelSerialToUtcDate` (§18.17.4.1), which carries the 1900 Lotus
 * leap-year-bug compat and the 1904 epoch. It defaults to false so 1900-system
 * workbooks are unchanged (apart from the serial ≤ 59 leap-bug compat, which is
 * now correct in both systems).
 * Standalone calls default to the calling realm’s regional format.
 */
export function formatExcelDateTime(serial: number, section: string, date1904 = false, regionalFormat = resolveRegionalFormat(), sectionLocale?: string | null): string {
  const symbols = numberFormatSymbols(sectionLocale, regionalFormat);
  const elapsedSection = hasElapsedBracket(section);
  const subSecondDigits = fractionalSecondDigits(section);
  // Elapsed-only sections describe durations (§18.8.30), not calendar dates.
  // Validate after section selection/magnitude handling, before Date or Intl
  // can throw or produce invented/NaN text. '#' is independent of cell width;
  // the worksheet painter expands it across the available width.
  const validCalendar = isExcelDisplayDateSerial(serial, date1904);
  if (!Number.isFinite(serial) || !Number.isFinite(serial * 86_400_000)
      || (!elapsedSection && !validCalendar)) return '#';
  // Duration sections may mix clock and calendar tokens. Check actual
  // calendar fields below in their token context, so quoted calendar letters
  // and minute tokens cannot accidentally restrict a duration.
  // MS-OE376 §2.1.739(b), NFPartSubSecond: one to three zero placeholders
  // after a decimal separator display tenths/hundredths/milliseconds. Round
  // the entire clock once, so a fraction carry also updates seconds/minutes.
  // Formats without subsecond tokens retain the existing millisecond clock.
  const quantumMs = 10 ** (3 - (subSecondDigits || 3));
  const absMs = Math.round(Math.abs(serial) * 86_400_000 / quantumMs) * quantumMs;
  const roundedSerial = (serial < 0 ? -absMs : absMs) / 86_400_000;
  // Preserve the final-day saturation provided by excelSerialToUtcDate: a
  // fractional-second carry must not invent a calendar date in year 10000.
  const dateSerial = subSecondDigits && (!validCalendar || isExcelDisplayDateSerial(roundedSerial, date1904))
    ? roundedSerial : serial;
  const date = excelSerialToUtcDate(dateSerial, date1904);
  const yr = date.getUTCFullYear();
  const mo = date.getUTCMonth() + 1;   // 1-12
  const dy = date.getUTCDate();
  const wd = date.getUTCDay();          // 0=Sun
  // An elapsed-time section (`[h]:mm`, `[mm]:ss`) reads its clock fields as
  // remainders of the same absolute, millisecond-rounded duration as its
  // elapsed total, so a negative duration keeps consistent minutes.
  const hr = elapsedSection ? Math.floor(absMs / 3_600_000) % 24 : date.getUTCHours();
  const mi = elapsedSection ? Math.floor(absMs / 60_000) % 60 : date.getUTCMinutes();
  const sc = elapsedSection ? Math.floor(absMs / 1_000) % 60 : date.getUTCSeconds();

  // Take the first section (positive / no-sign section)
  const hasAmPm = hasAmPmToken(section);
  const locale = parseSectionLocale(section);
  if (locale?.system && paintsSystemFormat(regionalFormat)) {
    if (!validCalendar) return '#';
    return systemDateTimeFormatter(locale.system, regionalFormat).format(date);
  }
  const japaneseEra = locale?.japaneseEra === true;
  let names: DateNames | undefined;
  const getNames = () => names ??= sectionDateNames(locale, regionalFormat, sectionLocale);
  let era: ReturnType<typeof resolveJpEra> | null = null;
  const getEra = (): ReturnType<typeof resolveJpEra> => era ?? (era = resolveJpEra(date));

  let result = '';
  let i = 0;
  // §18.8.30: `m` and `mm` count minutes after an hour field or before a
  // seconds field, otherwise months; longer runs name the month. In Excel,
  // literals do not separate the two (`h"時"mm"分"`), nor do other fields after
  // an hour (`h d mm`), a seconds field without its minutes also takes the next
  // `m` (`ss mm`), and one `m` uses the hour up (`h:mm mm`).
  let minutesPending = false;
  let minutesShown = false;

  while (i < section.length) {
    const ch = section[i];

    if (ch === '"') {
      // Quoted string literal
      i++;
      while (i < section.length && section[i] !== '"') result += section[i++];
      if (i < section.length) i++;

    } else if (ch === '[') {
      // ECMA-376 §18.8.30: `[h]` / `[m]` / `[s]` are elapsed-time tokens that
      // suppress the h < 24 / m < 60 / s < 60 wrap-around and instead render
      // the full duration. Any other bracket content (locale IDs, colours,
      // conditions) is metadata and skipped.
      const end = section.indexOf(']', i);
      const inner = end > i ? section.slice(i + 1, end) : '';
      const elapsed = inner.match(/^([hms])\1*$/i);
      if (elapsed) {
        const kind = elapsed[1].toLowerCase();
        const sign = serial < 0 ? '-' : '';
        // Whole seconds of the millisecond-rounded duration, the same
        // rounding the clock fields above get from excelSerialToUtcDate.
        const absSec = Math.floor(absMs / 1000);
        let v: number;
        if      (kind === 'h') v = Math.floor(absSec / 3600);
        else if (kind === 'm') v = Math.floor(absSec / 60);
        else                   v = absSec;
        const padded = inner.length >= 2 ? String(v).padStart(inner.length, '0') : String(v);
        result += sign + padded;
        i = end + 1;
        const fraction = kind === 's' ? /^\.(0{1,3})(?!0)/.exec(section.slice(i)) : null;
        if (fraction) {
          const digits = fraction[1].length;
          // [MS-OI29500] §2.1.712(b): the fractional-seconds marker is the
          // international decimal separator, the same symbol as numbers.
          result += symbols.decimal
            + String(Math.floor((absMs % 1000) / 10 ** (3 - digits))).padStart(digits, '0');
          i += fraction[0].length;
        }
        if (kind === 'h') minutesPending = true;
        else if (kind === 'm') minutesShown = true;
      } else {
        const field = CALENDAR_FIELD.exec(inner);
        if (field) {
          if (!validCalendar) return '#';
          if (field[1]) {
            const quarter = Math.floor((mo - 1) / 3);
            result += field[1].length === 1 ? `Q${quarter + 1}`
              : japaneseEra ? JP_QUARTERS[quarter] : `${QUARTER_ORDINALS[quarter]} quarter`;
          } else if (field[4]) {
            result += String(mo).padStart(field[4] === 'MONTH2' ? 2 : 1, '0');
          } else {
            result += String(weekOfYear(date, Number(field[2] ?? 0), Number(field[3] ?? 1)));
          }
        }
        while (i < section.length && section[i] !== ']') i++;
        if (i < section.length) i++;
      }

    } else if (ch === '_') {
      i += 2; // _ followed by a padding character — skip both

    } else if (ch === '*') {
      i += 2; // * followed by fill character — skip both

    } else if (ch === '\\') {
      const escaped = section[i + 1];
      if (escaped !== undefined) result += escaped;
      i += 2;

    } else if (ch === 'y' || ch === 'Y') {
      if (!validCalendar) return '#';
      let n = 0;
      while (i < section.length && section[i].toLowerCase() === 'y') { n++; i++; }
      result += n <= 2 ? String(yr).slice(-2) : String(yr).padStart(4, '0');

    } else if (ch === 'm' || ch === 'M') {
      let n = 0;
      while (i < section.length && section[i].toLowerCase() === 'm') { n++; i++; }
      if (n <= 2 && (minutesPending || SECONDS_FIELD_NEXT.test(section.slice(i)))) {
        result += n >= 2 ? String(mi).padStart(2, '0') : String(mi);
        minutesPending = false;
        minutesShown = true;
      } else {
        if (!validCalendar) return '#';
        if      (n === 1) result += String(mo);
        else if (n === 2) result += String(mo).padStart(2, '0');
        else if (n === 3) result += getNames().shortMonths[mo - 1];
        else if (n === 4) result += getNames().longMonths[mo - 1];
        else              result += getNames().initialMonths[mo - 1]; // mmmmm = first grapheme
      }

    } else if (ch === 'd' || ch === 'D') {
      if (!validCalendar) return '#';
      let n = 0;
      while (i < section.length && section[i].toLowerCase() === 'd') { n++; i++; }
      if      (n === 1) result += String(dy);
      else if (n === 2) result += String(dy).padStart(2, '0');
      else if (n === 3) result += getNames().shortWeekdays[wd];
      else              result += getNames().longWeekdays[wd];

    } else if (ch === 'h' || ch === 'H') {
      let n = 0;
      while (i < section.length && section[i].toLowerCase() === 'h') { n++; i++; }
      const h = hasAmPm ? (hr % 12 || 12) : hr;
      result += n >= 2 ? String(h).padStart(2, '0') : String(h);
      minutesPending = true;

    } else if (ch === 's' || ch === 'S') {
      let n = 0;
      while (i < section.length && section[i].toLowerCase() === 's') { n++; i++; }
      result += n >= 2 ? String(sc).padStart(2, '0') : String(sc);
      const fraction = /^\.(0{1,3})(?!0)/.exec(section.slice(i));
      if (fraction) {
        const digits = fraction[1].length;
        const milliseconds = elapsedSection ? absMs % 1000 : date.getUTCMilliseconds();
        result += symbols.decimal
          + String(Math.floor(milliseconds / 10 ** (3 - digits))).padStart(digits, '0');
        i += fraction[0].length;
      }
      if (!minutesShown) minutesPending = true;

    } else if (ch === 'g' || ch === 'G') {
      // Era name. Under a `[$-411]` (ja-JP) section, as Excel renders it:
      //   g → 'R' / 'H' / 'S' / 'T' / 'M', gg → '令' …, ggg → '令和' ….
      // Excel draws no era name in any other section (other LCIDs or none).
      let n = 0;
      while (i < section.length && section[i].toLowerCase() === 'g') { n++; i++; }
      if (japaneseEra) {
        if (!validCalendar) return '#';
        const e = getEra();
        if      (n === 1) result += e.abbr;
        else if (n === 2) result += e.short;
        else              result += e.long;
      }

    } else if (ch === 'e' || ch === 'E') {
      if (!validCalendar) return '#';
      // Era year: under `[$-411]` the Japanese era year (`ee` zero-padded);
      // Excel renders `e` and `ee` as the four-digit year in any other section.
      let n = 0;
      while (i < section.length && section[i].toLowerCase() === 'e') { n++; i++; }
      if (japaneseEra) {
        const y = getEra().year;
        result += n >= 2 ? String(y).padStart(2, '0') : String(y);
      } else {
        result += String(yr).padStart(4, '0');
      }

    } else if (ch === 'r' || ch === 'R') {
      if (!validCalendar) return '#';
      // Under `[$-411]`, `r` is `ee` and `rr` is `gggee` (§18.8.30); Excel
      // renders both as the four-digit year in any other section.
      let n = 0;
      while (i < section.length && section[i].toLowerCase() === 'r') { n++; i++; }
      if (japaneseEra) {
        const e = getEra();
        result += (n >= 2 ? e.long : '') + String(e.year).padStart(2, '0');
      } else {
        result += String(yr).padStart(4, '0');
      }

    } else if (ch === 'A' || ch === 'a') {
      const upper = section.slice(i).toUpperCase();
      // Japanese weekday format codes (Excel ja locale). `aaaa` = "水曜日",
      // `aaa` = "水". Checked before AM/PM because those are shorter matches
      // and would otherwise swallow the leading 'a'.
      if (upper.startsWith('AAAA')) {
        if (!validCalendar) return '#';
        result += JP_WEEKDAY_LONG[wd]; i += 4;
      } else if (upper.startsWith('AAA')) {
        if (!validCalendar) return '#';
        result += JP_WEEKDAY_SHORT[wd]; i += 3;
      } else if (upper.startsWith('AM/PM')) {
        result += hr < 12 ? 'AM' : 'PM'; i += 5;
      } else if (upper.startsWith('A/P')) {
        result += hr < 12 ? 'A' : 'P'; i += 3;
      } else {
        result += ch; i++;
      }

    } else {
      result += ch;
      i++;
    }
  }

  return result;
}

/**
 * Every name-table text {@link formatExcelDateTime} can paint for one date /
 * time section, beyond the section's own characters and ASCII digits: the
 * localized month and weekday names (`mmm…`, `ddd…`), AM/PM and A/P, the
 * Japanese weekday names (`aaa`, `aaaa`), under a ja-JP locale the Japanese
 * era names (`g…`), and the quarter texts (`[Q]`, `[QQ]`). Font-source scalar demand (library policy) uses
 * it so a date cell never paints a scalar the demand left out. The token test
 * deliberately over-approximates (a quoted `"mmm"` also adds the month names):
 * a superset only loads more subsets, a missing scalar would paint a fallback.
 * Standalone calls default to the calling realm’s regional format.
 */
export function excelDateTimeSectionNameTexts(section: string, regionalFormat = resolveRegionalFormat(), sectionLocale?: string | null): string[] {
  const texts: string[] = [];
  const locale = parseSectionLocale(section);
  const months = /m{3}/i.test(section);
  const weekdays = /d{3}/i.test(section);
  if (months || weekdays) {
    const names = sectionDateNames(locale, regionalFormat, sectionLocale);
    if (months) texts.push(...names.shortMonths, ...names.longMonths, ...names.initialMonths);
    if (weekdays) texts.push(...names.shortWeekdays, ...names.longWeekdays);
  }
  if (/a{3}/i.test(section)) texts.push(...JP_WEEKDAY_SHORT, ...JP_WEEKDAY_LONG);
  if (/[ap]/i.test(section)) texts.push('AM', 'PM', 'A', 'P');
  if (/\[QQ?\]/.test(section)) {
    texts.push('Q', ...QUARTER_ORDINALS, ' quarter', ...JP_QUARTERS);
  }
  // Under ja-JP, `g` writes an era name and `rr` (`gggee`) the long one.
  if (/g|r{2}/i.test(section) && locale?.japaneseEra) {
    for (const era of JP_ERAS) texts.push(era.abbr, era.short, era.long);
  }
  return texts;
}

interface SectionLocale {
  tag?: string;
  japaneseEra: boolean;
  legacyJapaneseNames: boolean;
  /** `[$-F800]` / `[$-x-sysdate]` (system long date) or `[$-F400]` /
   * `[$-x-systime]` (system time): see {@link systemDateTimeKind}. */
  system?: SystemDateTimeKind;
}

function sectionDateNames(
  locale: SectionLocale | undefined,
  regionalFormat: string,
  sectionLocale: string | null | undefined,
): DateNames {
  if (sectionLocale) return dateNames(resolveFormatSectionLocale(sectionLocale, regionalFormat));
  // Existing [$-411] codes paint English mmm/dddd; aaa/aaaa paint Japanese.
  // Keep the legacy name tokens byte-stable alongside the existing era rules.
  return locale?.legacyJapaneseNames ? ENGLISH_DATE_NAMES : dateNames(locale?.tag ?? regionalFormat);
}

const sectionTagCache = new Map<string, string | null>();

function supportedSectionTag(candidate: string): string | undefined {
  const cached = sectionTagCache.get(candidate);
  if (cached !== undefined) return cached ?? undefined;
  let tag: string | undefined;
  try {
    tag = Intl.DateTimeFormat.supportedLocalesOf(candidate, { localeMatcher: 'lookup' })[0];
  } catch {
    // Unknown hexadecimal IDs and invalid tags leave the section untagged.
  }
  if (sectionTagCache.size === MAX_CACHED_REGIONAL_FORMATS) sectionTagCache.clear();
  sectionTagCache.set(candidate, tag ?? null);
  return tag;
}

export type SystemDateTimeKind = 'longDate' | 'time';

/** Excel's system date and time format tags. The LANGIDs 0xF800 and 0xF400
 * (and the `x-sysdate` / `x-systime` tags newer Excel writes) name no
 * language: they stand for the operating system's long date and time
 * formats, which Excel reads from the regional settings of the machine that
 * opens the workbook, not from the file. The code that follows the tag is the
 * en-US rendition Excel stores as the file's invariant form. */
function systemDateTimeKind(token: string, langId: number | undefined): SystemDateTimeKind | undefined {
  if (langId === 0xf800 || token.toLowerCase() === 'x-sysdate') return 'longDate';
  if (langId === 0xf400 || token.toLowerCase() === 'x-systime') return 'time';
  return undefined;
}

const systemDateTimeFormatters = new Map<string, Intl.DateTimeFormat>();

/** The regional format's long date (CLDR `full`, with the weekday) or time
 * (CLDR `medium`, with seconds) in UTC fields, as Excel serials carry no
 * zone. Cached per kind and regional format. */
function systemDateTimeFormatter(kind: SystemDateTimeKind, regionalFormat: string): Intl.DateTimeFormat {
  const key = `${kind}|${regionalFormat}`;
  let formatter = systemDateTimeFormatters.get(key);
  if (!formatter) {
    formatter = new Intl.DateTimeFormat([regionalFormat, 'en-US'], kind === 'longDate'
      ? { dateStyle: 'full', timeZone: 'UTC' }
      : { timeStyle: 'medium', timeZone: 'UTC' });
    if (systemDateTimeFormatters.size === 2 * MAX_CACHED_REGIONAL_FORMATS) systemDateTimeFormatters.clear();
    systemDateTimeFormatters.set(key, formatter);
  }
  return formatter;
}

/** An en-US regional format (with or without extensions such as `-u-hc-h23`)
 * keeps the authored code, the en-US rendition the file stores, so its output
 * is unchanged; any other regional format paints its own system format. */
function paintsSystemFormat(regionalFormat: string): boolean {
  return regionalFormat !== 'en-US' && !regionalFormat.startsWith('en-US-');
}

/**
 * The texts a `[$-F800]` / `[$-F400]` section paints under `regionalFormat`,
 * for font-source demand, or `undefined` for any other section (or when the
 * authored code is painted, whose characters the caller already demands).
 * `complete` is true for a Gregorian, ASCII-digit regional format: the long
 * date then paints only digits, the pattern's literals and the twelve month
 * and seven weekday names, all sampled here; the time paints digits, its
 * literals and its day periods. Another calendar or numbering system can
 * paint era names and native digits no finite sample proves, so the texts
 * are a sample over Excel's date range and `complete` is false.
 */
export function excelSystemDateTimeTexts(
  section: string,
  regionalFormat = resolveRegionalFormat(),
): { readonly texts: readonly string[]; readonly complete: boolean } | undefined {
  const kind = parseSectionLocale(section)?.system;
  if (!kind || !paintsSystemFormat(regionalFormat)) return undefined;
  const formatter = systemDateTimeFormatter(kind, regionalFormat);
  const resolved = formatter.resolvedOptions();
  const texts: string[] = [];
  if (kind === 'time') {
    for (let hour = 0; hour < 24; hour += 1) texts.push(formatter.format(Date.UTC(2000, 0, 1, hour, 0, 0)));
  } else {
    // 1–7 January 2001 is Monday to Sunday; the 28th of each month every name.
    for (let day = 1; day <= 7; day += 1) texts.push(formatter.format(Date.UTC(2001, 0, day)));
    for (let month = 0; month < 12; month += 1) texts.push(formatter.format(Date.UTC(2001, month, 28)));
  }
  if (resolved.calendar === 'gregory' && resolved.numberingSystem === 'latn') {
    texts.push('0123456789');
    return Object.freeze({ texts: Object.freeze(texts), complete: true });
  }
  // Every year of 1899–2101 (any era boundary of a modern calendar), then
  // every decade to 9999, as localizedExcelShortDateTexts samples.
  for (let year = 1899; year <= 2101; year += 1) texts.push(formatter.format(Date.UTC(year, 0, 1)), formatter.format(Date.UTC(year, 11, 31)));
  for (let year = 2110; year <= 9990; year += 10) texts.push(formatter.format(Date.UTC(year, 0, 1)));
  return Object.freeze({ texts: Object.freeze(texts), complete: false });
}

/** A locale bracket outside literals. [MS-LCID] §2.2 identifies the language
 * in the low 16 bits. Japanese eras still require LANGID 0x0411, as observed
 * in Excel for macOS: 0x0404, 0x0409 and untagged codes use the Gregorian year.
 * A BCP 47 tag supplies names without changing the era rules. */
function parseSectionLocale(section: string): SectionLocale | undefined {
  if (!section.includes('[$')) return undefined;
  let tag: string | undefined;
  let japaneseEra = false;
  let legacyJapaneseNames = false;
  let i = 0;
  while (i < section.length) {
    const ch = section[i];
    if (ch === '\\' || ch === '_' || ch === '*') {
      i += 2;
    } else if (ch === '"') {
      const end = section.indexOf('"', i + 1);
      i = end < 0 ? section.length : end + 1;
    } else if (ch === '[') {
      const end = section.indexOf(']', i);
      if (end < 0) break;
      const token = /^\$[^-]*-(.+)$/.exec(section.slice(i + 1, end))?.[1];
      if (token) {
        const langId = /^[0-9a-f]+$/i.test(token) ? parseInt(token.slice(-4), 16) : undefined;
        const system = systemDateTimeKind(token, langId);
        if (system) return { japaneseEra: false, legacyJapaneseNames: false, system };
        if (langId === 0x0411) japaneseEra = true;
        if (!tag) {
          const lcidTag = langId === undefined ? undefined : EXCEL_LANGUAGE_TAGS[langId];
          // A bare BCP 47 language such as "de" can also look hexadecimal.
          // Known LANGIDs take priority over the lexical BCP 47 fallback.
          tag = supportedSectionTag(lcidTag ?? token);
          legacyJapaneseNames = tag !== undefined && langId === 0x0411;
        }
      }
      i = end + 1;
    } else {
      i++;
    }
  }
  return tag || japaneseEra ? { tag, japaneseEra, legacyJapaneseNames } : undefined;
}

/** Fractional seconds following an unescaped seconds token. Quoted text and
 * metadata never change clock precision. MS-OE376 limits precision to 3. */
function fractionalSecondDigits(section: string): number {
  let digits = 0;
  for (let i = 0; i < section.length;) {
    const ch = section[i];
    if (ch === '\\' || ch === '_' || ch === '*') {
      i += 2;
    } else if (ch === '[') {
      // ECMA-376 §18.8.30 includes `[ss].00` (elapsed seconds/hundredths).
      const token = /^\[s+\]\.(0{1,3})(?!0)/i.exec(section.slice(i));
      if (token) digits = Math.max(digits, token[1].length);
      const end = section.indexOf(']', i + 1);
      i = token ? i + token[0].length : end < 0 ? section.length : end + 1;
    } else if (ch === '"') {
      const end = section.indexOf('"', i + 1);
      i = end < 0 ? section.length : end + 1;
    } else if (ch === 's' || ch === 'S') {
      const token = /^s+\.(0{1,3})(?!0)/i.exec(section.slice(i));
      if (token) {
        digits = Math.max(digits, token[1].length);
        i += token[0].length;
      } else {
        while (i < section.length && section[i].toLowerCase() === 's') i++;
      }
    } else {
      i++;
    }
  }
  return digits;
}

/** Whether a section holds an AM/PM or A/P token outside quotes, escapes and
 *  pad / fill pairs (a quoted "AM/PM" is literal text). */
function hasAmPmToken(section: string): boolean {
  let i = 0;
  while (i < section.length) {
    const ch = section[i];
    if (ch === '\\' || ch === '_' || ch === '*') {
      i += 2;
    } else if (ch === '"') {
      const end = section.indexOf('"', i + 1);
      i = end < 0 ? section.length : end + 1;
    } else if (ch === '[') {
      const end = section.indexOf(']', i);
      i = end < 0 ? section.length : end + 1;
    } else if (/^(am\/pm|a\/p)/i.test(section.slice(i))) {
      return true;
    } else {
      i++;
    }
  }
  return false;
}

/** Whether a section holds an elapsed-time bracket `[h]` / `[mm]` / `[ss]`
 *  outside quotes, escapes and pad / fill pairs. */
function hasElapsedBracket(section: string): boolean {
  let i = 0;
  while (i < section.length) {
    const ch = section[i];
    if (ch === '\\' || ch === '_' || ch === '*') {
      i += 2;
    } else if (ch === '"') {
      const end = section.indexOf('"', i + 1);
      i = end < 0 ? section.length : end + 1;
    } else if (ch === '[') {
      const end = section.indexOf(']', i);
      if (end < 0) return false;
      if (/^([hms])\1*$/i.test(section.slice(i + 1, end))) return true;
      i = end + 1;
    } else {
      i++;
    }
  }
  return false;
}

/** Whether one format section (§18.8.30) is a date/time format. The body is
 *  scanned left to right so each token is read in context: `\x` escapes,
 *  `_x` padding and `*x` fill pairs (whose operand may itself be `"`), quoted
 *  literals and bracket content are skipped; what remains is date/time when
 *  it holds y / m / d / h / s, AM/PM or A/P, the Japanese weekday code
 *  `aaa+`, the Japanese era `g`, era year `e` and locale codes `r` / `rr`,
 *  an elapsed-time bracket `[h]` / `[mm]` / `[ss]` or a calendar-field
 *  bracket `[Q]` / `[QQ]` / `[WW]` / `[MONTH]`. An `e` after a numeric
 *  placeholder (`0` `#` `?`) or before `+` / `-` / a placeholder is the
 *  scientific exponent, and `General` is the General keyword. */
export function isDateFormatSection(body: string): boolean {
  let i = 0;
  let afterPlaceholder = false;
  while (i < body.length) {
    const ch = body[i];
    if (ch === '\\' || ch === '_' || ch === '*') {
      i += 2;
    } else if (ch === '"') {
      const end = body.indexOf('"', i + 1);
      i = end < 0 ? body.length : end + 1;
    } else if (ch === '[') {
      const end = body.indexOf(']', i);
      if (end < 0) return false;
      const inner = body.slice(i + 1, end);
      if (/^([hms])\1*$/i.test(inner) || CALENDAR_FIELD.test(inner)) return true;
      i = end + 1;
    } else if (/^general/i.test(body.slice(i))) {
      i += 'general'.length;
    } else if (/[ymdhsgr]/i.test(ch)) {
      return true;
    } else if (ch === 'e' || ch === 'E') {
      if (!afterPlaceholder && !/[-+0#?]/.test(body[i + 1] ?? '')) return true;
      i++;
    } else if (ch === '0' || ch === '#' || ch === '?') {
      afterPlaceholder = true;
      i++;
    } else if (/^(am\/pm|a\/p|a{3,})/i.test(body.slice(i))) {
      return true;
    } else {
      i++;
    }
  }
  return false;
}

/** The fraction shown for the non-negative `value` under a denominator of
 *  `digits` placeholders, as Excel for Windows chooses it (300 values with
 *  one to four digits each in a control workbook): the last convergent of the
 *  continued fraction within the bound, so 0.1 under `?/?` is `0/1`, although
 *  1/9 is nearer. The `nearest` fraction, which `[/]` asks for, can also be
 *  the last semiconvergent. The denominators grow at least as fast as the
 *  Fibonacci numbers, so the loop is short whatever the bound. A value that
 *  overflowed (1.7e308 under `# ?/?%`) has no fraction: `0/1`. */
export function fractionWithin(value: number, digits: number, nearest = false): [numerator: number, denominator: number] {
  if (!Number.isFinite(value)) return [0, 1];
  const largest = 10 ** Math.min(digits, 7) - 1;
  let [p0, q0, p1, q1] = [0, 1, 1, 0];
  let x = value;
  for (;;) {
    const term = Math.floor(x);
    const q2 = q0 + term * q1;
    if (q2 > largest) break;
    [p0, q0, p1, q1] = [p1, q1, p0 + term * p1, q2];
    const rest = x - term;
    if (rest < 1e-10) return [p1, q1];
    x = 1 / rest;
  }
  const steps = nearest ? Math.floor((largest - q0) / q1) : 0;
  const [n, d] = [p0 + steps * p1, q0 + steps * q1];
  return steps && Math.abs(n / d - value) < Math.abs(p1 / q1 - value) ? [n, d] : [p1, q1];
}
