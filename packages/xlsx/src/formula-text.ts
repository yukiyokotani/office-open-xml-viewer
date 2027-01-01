import { formatA1 } from './a1.js';
import { formatCellValue } from './number-format.js';
import {
  type EvalCtx, type EvalScalar, type EvalValue, flatten, formulaError, FormulaFailure, type FormulaFunction, MAX_TEXT, numberOf,
  operand, singleCellValue, toBool, toNum, toStr,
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

function replace(args: EvalValue[]): EvalScalar {
  const text = toStr(args[0]!);
  const [start, count] = [args[1]!, args[2]!].map((v) => Math.trunc(toNum(v))) as [number, number];
  return start < 1 || count < 0 ? VALUE() : limited(text.slice(0, start - 1) + toStr(args[3]!) + text.slice(start - 1 + count));
}

function repeat(args: EvalValue[]): EvalScalar {
  const text = toStr(args[0]!);
  const count = Math.trunc(toNum(args[1]!));
  return count < 0 || text.length * count > MAX_TEXT ? VALUE() : text ? text.repeat(count) : '';
}

const STYLES = { fonts: [], fills: [], borders: [], cellXfs: [], numFmts: [], dxfs: [] } as unknown as Parameters<typeof formatCellValue>[1];

/** A text that Excel may read as a date, a time or an amount of money. */
const mayBeDate = (s: string): boolean => {
  const digit = s.search(/\d/u);
  return digit >= 0 && (/[$¥€£(]|jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec/iu.test(s) || /[-/:.,年月日時]|[ap]m?\b/iu.test(s.slice(digit)));
};

/** TEXT (§18.17.7), by the number formats of cells. The names of days and
 * months, and the separators, are always the English ones: a rule compares the
 * text with one that is written in the file, whoever reads it. */
function text([v, f]: EvalValue[], { date1904 }: EvalCtx): EvalScalar {
  const value = operand(v!);
  const formatCode = toStr(f!);
  if (!formatCode) return '';
  const number = typeof value === 'boolean' ? value : numberOf(value);
  if (typeof value === 'string' && typeof number !== 'number' && mayBeDate(value)) throw new FormulaFailure('unsupported');
  const shown = typeof number === 'number' ? { type: 'number', number } as const : { type: 'text', text: toStr(value) } as const;
  const out = formatCellValue({ row: 1, col: 1, value: shown }, STYLES, { numFmtId: -1, formatCode }, date1904, 'en-US');
  // A cell shows a date before the first one as a row of `#`.
  return out === '#' && typeof number === 'number' && number < 0 ? VALUE() : limited(out);
}

/** TEXTJOIN (Microsoft's function page). */
function textJoin(args: EvalValue[]): EvalScalar {
  const delimiter = toStr(singleCellValue(args[0]!));
  const skip = toBool(singleCellValue(args[1]!));
  const parts = args.slice(2).flatMap((a) => flatten(a)).map(toStr).filter((s) => !skip || s);
  let length = (parts.length - 1) * delimiter.length;
  for (const part of parts) length += part.length;
  return length > MAX_TEXT ? VALUE() : parts.join(delimiter);
}

/** CHAR (§18.17.7) by the Windows character set. */
function char(n: number): EvalScalar {
  return n < 1 || n > 255 ? VALUE() : new TextDecoder('windows-1252').decode(Uint8Array.of(n));
}

/** ADDRESS (§18.17.7.6). */
function address(args: EvalValue[]): EvalScalar {
  const [row, col, kind] = [args[0]!, args[1]!, args[2] ?? 1].map((v) => Math.trunc(toNum(v))) as [number, number, number];
  if (args.length > 3 && !toBool(args[3]!)) throw new FormulaFailure('unsupported');
  if (!(row >= 1 && row <= 1_048_576 && col >= 1 && col <= 16_384 && kind >= 1 && kind <= 4)) return VALUE();
  const sheet = args.length > 4 ? toStr(args[4]!) : '';
  // A name that is not a plain word, or reads as a reference, is quoted.
  const qualifier = !sheet ? '' : `${/^(?!(?:[A-Z]{1,3}\d+|R\d*(?:C\d*)?|C\d*)$)[A-Z_][\w.]*$/iu.test(sheet) ? sheet : `'${sheet.replace(/'/gu, "''")}'`}!`;
  return `${qualifier}${kind % 2 ? '$' : ''}${formatA1(row, col).replace(/(?=\d)/u, kind < 3 ? '$$' : '')}`;
}

export const TEXT_FUNCTIONS: Readonly<Record<string, FormulaFunction>> = {
  SUBSTITUTE: [3, 4, 0, substitute],
  REPLACE: [4, 4, 0, replace],
  REPT: [2, 2, 0, repeat],
  TEXT: [2, 2, 0, text],
  TEXTJOIN: [3, 252, -1, textJoin],
  // A letter after anything but a letter is a capital.
  PROPER: [1, 1, 0, ([v]) => toStr(v!).toLowerCase().replace(/\p{L}+/gu, (word) => word[0]!.toUpperCase() + word.slice(1))],
  // The second range is that of [MS-OI29500] 2.1.898.
  CLEAN: [1, 1, 0, ([v]) => toStr(v!).replace(/[\0-\x1f\x80-\x9f]/gu, '')],
  CHAR: [1, 1, 0, ([v]) => char(Math.trunc(toNum(v!)))],
  UNICHAR: [1, 1, 0, ([v]) => {
    const n = Math.trunc(toNum(v!));
    // Half of a surrogate pair is #N/A (Microsoft's function page).
    if (n >= 0xd800 && n < 0xe000) return formulaError('#N/A');
    return n < 1 || n > 0x10ffff ? VALUE() : String.fromCodePoint(n);
  }],
  CODE: [1, 1, 0, ([v]) => {
    const n = toStr(v!).codePointAt(0);
    if (n === undefined) return VALUE();
    // Another character depends on the character set.
    if (n > 255 || (n > 126 && n < 160)) throw new FormulaFailure('unsupported');
    return n;
  }],
  UNICODE: [1, 1, 0, ([v]) => toStr(v!).codePointAt(0) ?? VALUE()],
  ADDRESS: [2, 5, 0, address],
};
