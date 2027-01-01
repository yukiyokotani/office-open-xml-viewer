import { formatA1 } from './a1.js';
import { formatCellValue } from './number-format.js';
import {
  earlyDate, type EvalCtx, type EvalScalar, type EvalValue, formulaError, FormulaFailure, type FormulaFunction, MAX_TEXT, numberOf,
  operand, toNum, toStr,
} from './formula-values.js';

// Text functions of the conditional-formatting formula evaluator beyond those
// of formula.ts (ECMA-376 Part 1 §18.17.7; Microsoft's function pages for those
// that Excel added later).

const VALUE = () => formulaError('#VALUE!');
const limited = (s: string): EvalScalar => (s.length > MAX_TEXT ? VALUE() : s);

/** SUBSTITUTE (§18.17.7.304): case-sensitive; with a number, only that
 *  occurrence. */
function substitute(args: EvalValue[]): EvalScalar {
  const [text, from, to] = args.slice(0, 3).map(toStr) as [string, string, string];
  const nth = args.length > 3 ? Math.trunc(toNum(args[3]!)) : 0;
  if (args.length > 3 && nth < 1) return VALUE();
  if (!from) return text;
  if (!nth) {
    const parts = text.split(from);
    // Tested before the text is made.
    return text.length + (parts.length - 1) * (to.length - from.length) > MAX_TEXT ? VALUE() : parts.join(to);
  }
  let at = -from.length;
  for (let i = 0; i < nth; i++) if ((at = text.indexOf(from, at + from.length)) < 0) return text;
  return limited(text.slice(0, at) + to + text.slice(at + from.length));
}

const STYLES = { fonts: [], fills: [], borders: [], cellXfs: [], numFmts: [], dxfs: [] } as unknown as Parameters<typeof formatCellValue>[1];

/** What a format may consist of: a quoted or escaped text, a color, a condition, a
 * locale or elapsed time in brackets, and the codes of digits, dates and times.
 * Another letter is a code of some language or a name as `General`, which Excel
 * localizes. Each character belongs to one alternative: a cell may hold the format. */
const FORMAT = /^(?:"[^"]*"|[\\_*].|\[(?:[$<>=][^\]]*|black|blue|cyan|green|magenta|red|white|yellow|color *\d+|h+|m+|s+)\]|AM\/PM|A\/P|E[-+]|[ymdhs]|a{3,4}(?!a)|g{1,3}e{1,2}|[^a-z"[\]\\_*])*$/iu;
/** The parts of a format that are no code of a digit, a day, a month or a year. */
const LITERAL = /"[^"]*"|[\\_*].|\[[^\]]*\]|AM\/PM|A\/P|E[-+]/giu;

/** TEXT (§18.17.7), by the number formats of cells. The names of days and
 * months, and the separators, are always the English ones: a rule compares the
 * text with one that is written in the file, whoever reads it. */
function text([v, f]: EvalValue[], { date1904 }: EvalCtx): EvalScalar {
  const value = operand(v!);
  let formatCode = toStr(f!);
  if (!formatCode) return '';
  if (formatCode.length > 255 || !FORMAT.test(formatCode)) throw new FormulaFailure('unsupported');
  // The formatter of cells takes an `m` for minutes only with these separators, not
  // escaped before seconds, and
  // for a month elsewhere next to hours or seconds.
  const clock = formatCode.replace(/\\([-:/. ])(?!s)/giu, '$1').replace(LITERAL, (code) => (/^\[[hms]/iu.test(code) ? code.slice(1, -1) : '"'))
    .replace(/h[-:/. ]*mm?(?!m)|mm?(?=:s)/giu, '0');
  if (/h[^a-z]*m|m[^a-z]*s/iu.test(clock)) throw new FormulaFailure('unsupported');
  // The era is Japanese, whatever the days and months are.
  if (/g/iu.test(formatCode) && !formatCode.startsWith('[$')) formatCode = `[$-411]${formatCode}`;
  let number = typeof value === 'boolean' ? value : numberOf(value);
  if (typeof number === 'number' && !date1904 && number >= 0 && number < 61) {
    // An `m` next to hours or seconds stands for minutes.
    const codes = formatCode.replace(/\[[hms]+\]/giu, 'h').replace(LITERAL, ' ').replace(/h[^a-z]*mm?(?!m)|mm?(?=[^a-z]*s)/giu, ' ');
    if (/[ymdae]/iu.test(codes)) {
      // Measured in Excel: 0 is 1900-01-00, a Saturday, and 60 is 1900-02-29. The
      // day is written into the format, which then gets the first of the month.
      if (codes.includes(';') || /\[([hms]+\]|[<>=])/iu.test(formatCode)) throw new FormulaFailure('unsupported');
      const serial = Math.floor(number);
      const { m, d } = earlyDate(serial);
      formatCode = formatCode.replace(/"[^"]*"|[\\_*].|\[[^\]]*\]|AM\/PM|A\/P|d+|a{3,4}|,/giu, (code) => (
        // The days of the week run on from there without a break.
        /^(ddd|a{3})/iu.test(code) ? `"${shownAs(serial + 70, code, date1904)}"` : /^d/iu.test(code) ? `"${String(d).padStart(code.length, '0')}"`
          // With no code of a date left, it would divide.
          : code === ',' ? '","' : code));
      number += (m - 1) * 31 + 1 - serial;
    }
  }
  const out = shownAs(typeof number === 'number' ? number : toStr(value), formatCode, date1904);
  // A cell shows a date out of the calendar as a row of `#`.
  return out === '#' && typeof number === 'number' && !formatCode.includes('#') ? VALUE() : limited(out);
}

const shownAs = (v: number | string, formatCode: string, date1904: boolean | undefined): string => formatCellValue(
  { row: 1, col: 1, value: typeof v === 'number' ? { type: 'number', number: v } : { type: 'text', text: v } }, STYLES, { numFmtId: -1, formatCode }, date1904, 'en-US');

/** ADDRESS (§18.17.7.6) in its plain form, `$B$3`. */
function address(args: EvalValue[]): EvalScalar {
  const [row, col] = args.map((v) => Math.trunc(toNum(v))) as [number, number];
  return row >= 1 && row <= 1_048_576 && col >= 1 && col <= 16_384 ? `$${formatA1(row, col).replace(/(?=\d)/u, '$$')}` : VALUE();
}

export const TEXT_FUNCTIONS: Readonly<Record<string, FormulaFunction>> = {
  SUBSTITUTE: [3, 4, 0, substitute],
  TEXT: [2, 2, 0, text],
  // A letter after anything but a letter is a capital.
  PROPER: [1, 1, 0, ([v]) => toStr(v!).toLowerCase().replace(/\p{L}+/gu, (word) => word[0]!.toUpperCase() + word.slice(1))],
  // §18.17.7: another character depends on the character set of the computer.
  CHAR: [1, 1, 0, ([v]) => {
    const n = Math.trunc(toNum(v!));
    if (n > 126 && n < 256) throw new FormulaFailure('unsupported');
    return n < 1 || n > 255 ? VALUE() : String.fromCharCode(n);
  }],
  ADDRESS: [2, 2, 0, address],
};
