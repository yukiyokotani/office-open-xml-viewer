import { utcDateToExcelSerial } from '@silurus/ooxml-core';
import type { Cell, TableInfo, WorksheetCellRange } from './types.js';

// Values, coercions and text comparison of the conditional-formatting formula
// evaluator (see formula.ts), shared by its operators and function families.

export interface EvalCtx {
  date1904?: boolean;
  row: number;
  col: number;
  anchorRow: number;
  anchorCol: number;
  cellIndex: ReadonlyMap<string, Cell>;
  /** In-scope names keyed by spelling; see `lookupDefinedName`. */
  definedNames: ReadonlyMap<string, { formula: string }>;
  /** The sheet's own name: a reference qualified with it is a plain one.
   *  Absent: not checked. */
  sheetName?: string;
  /** The other sheets that the formulas name, with the cached values in `ranges`.
   *  Anything else of other sheets is unsupported. */
  sheets?: readonly { name: string; ranges: readonly WorksheetCellRange[]; cells: readonly Cell[]; areas?: string }[];
  /** What structured references need of the sheet's tables. The parser sends
   *  the names beside the public model. */
  tables?: readonly FormulaTable[];
  /** The hidden rows of the sheet and the ranges of its filters that hold a
   *  condition, for SUBTOTAL. Without `filters` it is not known what hid a row. */
  hiddenRows?: Iterable<number>;
  filters?: readonly WorksheetCellRange[];
}

export type FormulaTable = Pick<TableInfo, 'range' | 'headerRowCount' | 'totalsRowCount'> & { name?: string; columns: { name?: string }[] };

/** An ECMA-376 §18.17 error value (`#DIV/0!`, `#N/A`, …), from an error
 *  literal, a cell's cached error or a function/operator domain failure. It
 *  is a value, so IFERROR and the IS* functions can inspect it; every other
 *  consumer coerces through `toNum`/`toBool`/`toStr`, which propagate it. */
export class FormulaErrorValue {
  constructor(readonly code: string) {}
}

export type EvalScalar = number | boolean | string | null | FormulaErrorValue;
/** The cells of one column of the sheet that hold a value, by ascending row. */
export interface Column {
  rows: number[]; values: EvalScalar[]; index?: ColumnIndex;
  /** What the texts of each full block of `TEXT_BLOCK` values are. */
  texts?: Texts[];
}

/** The texts a value may be: the mean length of an element, the longest one,
 *  the part of them with a character that is special in a criterion, the
 *  longest with a `?`, and how many are too long to be hashed. Of a part of the
 *  sheet: the sum of the lengths, and the number of special ones. */
export interface Texts { chars: number; longest: number; special: number; wild: number; long: number }

/** The sheet rows of a column, ascending, by what they hold. */
export interface ColumnIndex {
  /** By number, folded text, logical, error code, or the number a text spells. */
  equal: Map<number | string | boolean, number[]>;
  /** The length of the longest list in `equal`. */
  largest: number;
  errors: number[];
  /** Whether `equal` has the numbers with more than 15 digits too. */
  long?: true;
}

/** How many values of an ascending list are below `x`. */
export function below(values: number[], x: number): number {
  // Rows usually follow each other without a gap.
  const guess = x - values[0]!;
  if (values[guess] === x) return guess;
  let lo = 0;
  let hi = values.length;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if (values[mid]! < x) lo = mid + 1; else hi = mid;
  }
  return lo;
}

/** A rectangle of values: computed `elements` in row-major order, or an area
 * of the sheet, which refers to the sheet's columns and is written out only
 * for an element-wise use. `more` counts the rows a long reference leaves out
 * (`keptRows`): every one of them is blank and is represented by the last row
 * kept, so an element-wise result represents them the same way. How many rows
 * are kept follows from the data of the sheet: the size of the area that a
 * formula names is `height` by `cols`. */
export class EvalArray {
  constructor(
    readonly rows: number, readonly cols: number, readonly more: number, private elements?: EvalScalar[],
    /** The columns of the sheet, and the area's first row and column. */
    readonly sheet?: { columns: ReadonlyMap<number, Column>; top: number; left: number },
  ) {}

  get length(): number { return this.rows * this.cols; }
  get height(): number { return this.rows + this.more; }

  /** The same area with `rows` rows kept, which are no fewer. */
  keeping(rows: number): EvalArray {
    if (rows === this.rows) return this;
    const { length, cols, elements } = this;
    return new EvalArray(rows, cols, this.height - rows,
      elements && Array.from({ length: rows * cols }, (_, i) => elements[i < length ? i : length - cols + i % cols]!), this.sheet);
  }

  /** Calls `f` for each column that has values, with the range of its entries
   *  that lie in the area. */
  eachColumn(f: (column: Column, c: number, from: number, to: number) => void): void {
    const { columns, top, left } = this.sheet!;
    const visit = (column: Column | undefined, c: number) => {
      if (column) f(column, c, below(column.rows, top), below(column.rows, top + this.rows));
    };
    if (this.cols < columns.size) for (let c = 0; c < this.cols; c++) visit(columns.get(left + c), c);
    else for (const [col, column] of columns) if (col >= left && col < left + this.cols) visit(column, col - left);
  }

  /** Every element, row by row. */
  get values(): EvalScalar[] {
    if (this.elements) return this.elements;
    if (this.length > MAX_AREA_CELLS) throw new FormulaFailure('unsupported');
    const out = this.elements = new Array<EvalScalar>(this.length).fill(null);
    this.eachColumn(({ rows, values }, c, from, to) => {
      for (let i = from; i < to; i++) out[(rows[i]! - this.sheet!.top) * this.cols + c] = values[i]!;
    });
    return out;
  }

  at(i: number): EvalScalar {
    if (this.elements) return this.elements[i]!;
    const { columns, top, left } = this.sheet!;
    const column = columns.get(left + i % this.cols);
    if (!column) return null;
    const row = top + Math.floor(i / this.cols);
    const k = below(column.rows, row);
    return column.rows[k] === row ? column.values[k]! : null;
  }
}
export type EvalValue = EvalScalar | EvalArray;
export type PlainScalar = Exclude<EvalScalar, FormulaErrorValue>;

type FailureKind = 'unsupported' | 'invalid' | 'error';

/** Internal CF boundary, not a claim of complete formula support (#1547).
 * ECMA-376 §18.17.2 requires the whole expression to be consumed. Unsupported
 * syntax/functions/names and invalid expressions are never numeric placeholders:
 * NOT, comparison or arithmetic could turn 0 into TRUE and make stopIfTrue
 * suppress valid lower-priority rules (§18.3.1.10). An expression whose value
 * is an error value is `error`: a CF formula applies only when it is TRUE.
 */
export type FormulaEvaluation =
  | { kind: 'value'; value: EvalValue }
  | { kind: FailureKind; code?: string };

/** What an evaluation step throws; `evaluateFormula` catches every one. Not an
 *  Error, whose stack capture would dominate an element-wise evaluation. */
export class FormulaFailure {
  constructor(readonly kind: FailureKind, readonly code?: string) {}
}

/** A function: its argument counts, a bit mask of the arguments that take an
 * area (-1: every one; over any other argument an area makes the call
 * element-wise), and its implementation outside formula.ts. */
export type FormulaFunction = readonly [
  min: number, max: number, areas?: number,
  run?: (args: EvalValue[], ctx: EvalCtx, isReference: (i: number) => boolean) => EvalValue,
];

export function evalArray(values: EvalScalar[], cols: number, more = 0): EvalArray {
  return new EvalArray(values.length / cols, cols, more, values);
}

/** Whether `v` has more than one element: a 1x1 area behaves as its cell. */
export function isMulti(v: EvalValue): v is EvalArray {
  return v instanceof EvalArray && v.length > 1;
}

/** Library resource policy, not an Excel limit: the elements an
 * element-wise operand or result may have. A larger one is unsupported rather than
 * truncated, because a partial range silently changes COUNTIF/SUM/...
 * results. */
export const MAX_AREA_CELLS = 1 << 19;

/** The characters a cell can hold (Microsoft "Excel specifications and
 *  limits"); a longer result of a text function is #VALUE!. */
export const MAX_TEXT = 32_767;

/** Applies a scalar function to its arguments element by element. A
 * conditional-formatting formula is an array formula, so an operator or a
 * scalar argument that receives an area yields an array: a single row or
 * column extends to the other operand's size, and a position outside a
 * larger-than-one operand is #N/A. An element's error stays in that element.
 * Operands of different height of which one leaves rows out are unsupported. */
export function broadcast(args: EvalValue[], f: (values: EvalScalar[]) => EvalScalar): EvalValue {
  let rows = 1;
  let cols = 1;
  let height = 1;
  let clipped = false;
  for (const a of args) {
    if (!isMulti(a)) continue;
    if (a.rows > 1) {
      clipped ||= a.more > 0;
      if (clipped && rows > 1 && height !== a.height) throw new FormulaFailure('unsupported');
      height = Math.max(height, a.height);
    }
    rows = Math.max(rows, a.rows);
    cols = Math.max(cols, a.cols);
  }
  if (rows * cols > MAX_AREA_CELLS) throw new FormulaFailure('unsupported');
  const out = new Array<EvalScalar>(rows * cols);
  // One argument list serves every element: this loop is the hot path of
  // SUMPRODUCT rules, and `f` never keeps it.
  const values = args.map(toScalar);
  const areas = args.flatMap((a, i) => (isMulti(a)
    ? [{ a: (a.more ? a.keeping(rows) : a).values, width: a.cols, i, row: a.rows === 1 ? 0 : a.cols, col: a.cols === 1 ? 0 : 1 }] : []));
  const aligned = areas.every(({ a, width }) => a.length === out.length && width === cols);
  for (let k = 0, r = 0, c = 0; k < out.length; k++) {
    for (const { a, width, i, row, col } of areas) {
      const at = aligned ? k : r * row + c * col;
      values[i] = aligned || (at < a.length && c * col < width) ? a[at]! : formulaError('#N/A');
    }
    try {
      out[k] = f(values);
    } catch (error) {
      out[k] = errorOf(error);
    }
    if (++c === cols) { c = 0; r++; }
  }
  return out.length === 1 ? out[0]! : evalArray(out, cols, height - rows);
}

/** The value of an Excel error that a step raised; library admission and
 *  programming failures remain exceptions. */
export function errorOf(error: unknown): FormulaErrorValue {
  if (error instanceof FormulaFailure && error.kind === 'error') return formulaError(error.code ?? '#VALUE!');
  throw error;
}

/** The elements of a value. The rows a whole-column area leaves out repeat its
 * last one: a value there would have to be counted that often, so only blanks
 * are accepted, or with `zeros` anything that adds nothing to the result. */
export function flatten(v: EvalValue, zeros = false): EvalScalar[] {
  if (!(v instanceof EvalArray)) return [v];
  const { values } = v;
  if (v.more && values.slice(-v.cols).some((x) => (zeros ? x : x !== null))) throw new FormulaFailure('unsupported');
  return values;
}

export const CLIPPED_AREA_CELLS = 4096;

/** How many rows of an area are kept: of a larger one no more than reach a blank
 * row below the last value of the sheet from wherever the area begins, so that
 * areas of one size keep the same number, and never one of several. */
export const keptRows = (height: number, cols: number, lastRow: number): number => (
  height * cols > CLIPPED_AREA_CELLS ? Math.min(height, Math.max(lastRow, 1) + 1) : height);

/** The elements of a value for a function that ignores blanks. Of an area of
 *  the sheet only the cells that hold a value are read, which is what `measure`
 *  charges for, unless it is small or mostly filled: row by row, or for a larger
 *  one column by column. */
export function filled(v: EvalValue, zeros = false): EvalScalar[] {
  if (!(v instanceof EvalArray && v.sheet) || v.length <= 64) return flatten(v, zeros);
  const { cols, sheet: { top } } = v;
  const byRow = cols > 1 && v.length <= CLIPPED_AREA_CELLS;
  const out: EvalScalar[] = [];
  const places: number[] = [];
  v.eachColumn(({ rows, values }, c, from, to) => {
    for (let i = from; i < to; i++) if (byRow) places.push((rows[i]! - top) * cols + c); else out.push(values[i]!);
  });
  if (!byRow) return out;
  return places.length * 16 > v.length ? flatten(v, zeros) : places.sort((a, b) => a - b).map((i) => v.at(i));
}

/** The value of a scalar position. An array there takes its first element, as
 *  Excel does with the array result of a conditional-formatting formula. */
export function toScalar(v: EvalValue): EvalScalar {
  return v instanceof EvalArray ? v.at(0) : v;
}

/** A scalar argument that has no array form here. An area with one cell
 * retains its blank or error; a larger area is unsupported. */
export function singleCellValue(v: EvalValue): EvalScalar {
  if (isMulti(v)) throw new FormulaFailure('unsupported');
  return toScalar(v);
}

/** Scalar value of an operand, propagating an error value (the operators
 *  and the functions modeled here return the first error operand). */
export function operand(v: EvalValue): PlainScalar {
  const s = toScalar(v);
  if (s instanceof FormulaErrorValue) throw new FormulaFailure('error', s.code);
  return s;
}

/** The numbers among the arguments' elements. An error anywhere, including
 *  inside a referenced range, propagates. */
export function numbersOf(args: EvalValue[], zeros = false): number[] {
  const out: number[] = [];
  for (const values of args.map(a => filled(a, zeros))) {
    for (const v of values) {
      if (typeof v === 'number') out.push(v);
      else if (v instanceof FormulaErrorValue) throw new FormulaFailure('error', v.code);
    }
  }
  return out;
}

/** The numbers of a data set. Text, logicals and blanks of an area are
 *  ignored, while a number, logical or numeric text written as an argument
 *  counts (§18.17.7.209 MEDIAN, §18.17.7.299 STDEV). */
export function dataOf(args: EvalValue[], isReference: (i: number) => boolean, zeros = false): number[] {
  return args.flatMap((a, i) => (isReference(i) ? numbersOf([a], zeros) : [toNum(a)]));
}

/** Logical operand (§18.17.2.2: 0 tests FALSE, any other number TRUE; an
 * empty cell is FALSE). Neither ECMA-376 nor Microsoft's documentation says
 * how other text converts to a logical (OASIS OpenFormula §6.3.12 calls it
 * implementation-defined), so only the spellings of the logical constants
 * convert, case-insensitively as the formula grammar reads them; any other
 * text, including a CF formula whose result is text, is unsupported rather
 * than read as TRUE. */
export function toBool(v: EvalValue): boolean {
  const s = operand(v);
  if (typeof s === 'boolean') return s;
  if (typeof s === 'number') return s !== 0;
  if (typeof s === 'string') return textLogical(s);
  return false;
}

/** Whether text spells TRUE or FALSE in any case (length-checked first, so
 *  long text is not folded). */
export function isLogicalSpelling(s: string): boolean {
  return (s.length === 4 || s.length === 5) && (asciiFold(s) === 'true' || asciiFold(s) === 'false');
}

export function textLogical(s: string): boolean {
  if (s.length === 4 && asciiFold(s) === 'true') return true;
  if (s.length === 5 && asciiFold(s) === 'false') return false;
  throw new FormulaFailure('unsupported');
}

/** Number operand for arithmetic, unary operators and number-typed function
 * arguments (§18.17.7: an incompatible argument type is #VALUE!). Each failure
 * is an Excel error value, never a placeholder 0: NOT, a comparison or
 * stopIfTrue could otherwise turn the error into a match. Comparison operands
 * do not use this conversion; see applyCmp. */
export function toNum(v: EvalValue): number {
  if (typeof v === 'number' && Number.isFinite(v)) return v;
  const n = numberOf(toScalar(v));
  if (n instanceof FormulaErrorValue) throw new FormulaFailure('error', n.code);
  return n;
}

/** `toNum` of an element. Its error is a value: raising one for each element
 *  takes far longer. */
export function numberOf(s: EvalScalar): number | FormulaErrorValue {
  if (typeof s === 'number') {
    // §18.17.2.6 numbers are real numbers. An IEEE Infinity or NaN can only
    // come from an overflowed or undefined intermediate result, which §18.17.3
    // classifies as #NUM!. This also guards cached/range operands and chain
    // accumulators when numeric coercion is required.
    return Number.isFinite(s) ? s : formulaError('#NUM!');
  }
  if (typeof s === 'boolean') return s ? 1 : 0;
  if (s == null) return 0;
  if (s instanceof FormulaErrorValue) return s;
  // §18.17.3 #VALUE!: text is an incompatible operand unless converted. §18.17.2.6
  // leaves the conversion open. Excel reads every format of a constant; those that
  // no locale reads differently convert here.
  const n = criterionNumber(s);
  if (n !== null) return n;
  const moment = momentOf(s);
  if (moment) return (moment[0] ?? 0) + moment[1];
  if (s.length < 64 && CONSTANT.test(s) && !IDENTIFIER.test(s)) throw new FormulaFailure('unsupported');
  return formulaError('#VALUE!');
}

/** Text that may be a date, a time, a fraction or an amount of money to Excel: it
 *  consists of digits, separators and the words of a date. Each character belongs to
 *  one alternative. Only short texts are tested, as spaces are passed again. */
const CONSTANT = /^(?=.*[\d０-９])(?:[\p{Sc}\d０-９ .,:/()+%年月日時分秒円元／：．，－　-]|(?<=\d *)[ap]m?(?![a-z])|[mtshr](?=\d+[-./年])|明治|大正|昭和|平成|令和|(?:jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|june?|july?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)(?![a-z]))*$/iu;
/** Of these, what has too many digits for a date: an identifier, an address or a telephone number. */
const IDENTIFIER = /\d-(?:\d{3}(?!\d)|\d{5})|(?:^|\D)\d{3}-\d|\d{5}-\d|\d{4}[- ]\d{4}|\d([-.])\d+\1\d+\1\d/u;

/** The date system of the sheet whose formula is computed: numbers are read from
 *  texts in places that know no sheet. */
let dates1904 = false;
export function useDateSystem(date1904: boolean | undefined): void { dates1904 = !!date1904; }

/** The day, if there is one, and the time of a text in the spelling that no locale
 *  reads differently: year first, and hours first. */
export function momentOf(s: string): [day: number | undefined, time: number] | null {
  // The spaces could be divided in many ways.
  const m = s.length < 64 && /^ *(?:(\d{4})([-/])(\d{1,2})\2(\d{1,2}))?(?:(?:^| +)(\d{1,2}):(\d{2})(?::(\d{2}))?)? *$/u.exec(s);
  if (!m || (!m[1] && !m[5])) return null;
  const [year, month, day, hour, minute, second] = [m[1], m[3], m[4], m[5], m[6], m[7]].map((part) => Number(part ?? 0)) as [number, number, number, number, number, number];
  const time = (hour * 3600 + minute * 60 + second) / 86_400;
  if (minute > 59 || second > 59 || hour > 23) return null;
  if (!m[1]) return [undefined, time];
  const date = new Date(Date.UTC(year, month - 1, day));
  return date.getUTCMonth() !== month - 1 || date.getUTCDate() !== day || year < (dates1904 ? 1904 : 1900) ? null
    : [Math.floor(utcDateToExcelSerial(date, dates1904)), time];
}

/** A day before March 1900, in which Excel's calendar has a 0 January and a 29
 *  February. */
export const earlyDate = (serial: number) => ({ y: 1900, m: serial < 32 ? 1 : 2, d: serial < 32 ? serial : serial - 31 });

/** A number at the 15 significant digits by which Excel compares. */
export const shown = (n: number): number => Number(n.toPrecision(15));
/** The same where it makes a whole number of one that is just beside it. */
export const settled = (n: number): number => {
  const off = Math.abs(n - Math.round(n));
  return off && off < 1e-14 * Math.abs(n) ? shown(n) : n;
};

/** The locale-independent spelling of a number (§18.17.2.1 numeric-constant) with
 * an optional sign and surrounding U+0020 spaces; underflow reads as 0, as the
 * literal tokenizer does. */
export function parseNumericText(s: string): number | null {
  if (!/^ *[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)? *$/u.test(s)) return null;
  const n = Number(s);
  return Number.isFinite(n) ? n : null;
}

/** The number a criterion or a cell text spells for COUNTIF and its relatives.
 *  Measured in Excel for Windows: also with full-width digits, a percent sign or
 *  thousands separators, and with 15 significant digits, so longer identifiers
 *  that agree in those are equal. A currency or a date, which Excel reads as its
 *  locale does, is not read; `,` groups digits, as `.` is the decimal point, but not
 *  after a leading 0 (`0,005` of a locale with a decimal comma). */
export function criterionNumber(s: string): number | null {
  if (!/^ *[+-]?[.\d\uff10-\uff19]/u.test(s)) return null;
  const text = !/[,%\uff10-\uff19]/u.test(s) ? s : s.replace(/[\uff10-\uff19]/gu, (c) => String.fromCharCode(c.charCodeAt(0) - 0xfee0))
    .replace(/^ *[+-]?[1-9]\d{0,2}(?:,\d{3})+(?![\d,])/u, (grouped) => grouped.replace(/,/gu, ''))
    .replace(/([\d.])%( *)$/u, '$1e-2$2');
  const n = parseNumericText(text);
  if (n === null || text.length <= 15) return n;
  let digits = 0;
  return parseNumericText(text.replace(/[eE].*|\d/gsu, (c) => (
    c <= '9' && (digits || c !== '0') && ++digits > 15 ? '0' : c)));
}

/** The number of an argument for which a logical or digits in groups are not
 *  documented. */
export function extendedNumber(value: EvalValue): number {
  const v = operand(singleCellValue(value));
  if (typeof v === 'boolean' || (typeof v === 'string' && v.includes(','))) throw new FormulaFailure('unsupported');
  return toNum(v);
}

export function toStr(v: EvalValue): string {
  const s = operand(v);
  if (s == null) return '';
  if (typeof s === 'boolean') return s ? 'TRUE' : 'FALSE';
  if (typeof s === 'number') return numberToText(s);
  return s;
}

/** A number converted to text (the `&` operator, text functions). Excel keeps
 * 15 significant digits (Microsoft "Excel specifications and limits": number
 * precision), so the value is rounded to 15 significant digits first:
 * 0.1+0.2 spells "0.3", not JavaScript's "0.30000000000000004". Below 1E15
 * the plain decimal spelling of that rounded value is kept, as before. Where
 * Excel switches to its exponent form (`1E+16`) is not documented, and the
 * JavaScript exponent spelling (`1e+21`, `1e-7`) is not Excel's, so a value
 * of 1E15 or more, or one whose rounded spelling needs an exponent, is
 * unsupported. */
function numberToText(n: number): string {
  if (!Number.isFinite(n)) throw new FormulaFailure('error', '#NUM!');
  // A whole number of up to 15 digits is spelled the same without rounding.
  const rounded = Number.isInteger(n) && Math.abs(n) < 1e15 ? n : Number(n.toPrecision(15));
  const text = String(rounded);
  if (Math.abs(rounded) >= 1e15 || text.includes('e')) throw new FormulaFailure('unsupported');
  return text;
}

export function formulaError(code: string): FormulaErrorValue {
  return new FormulaErrorValue(code);
}

/** ASCII folding shared by defined names and the bounded text-criteria domain. */
export function asciiFold(name: string): string {
  return name.replace(/[A-Z]+/gu, (letters) => letters.toLowerCase());
}

function typeRank(v: PlainScalar): number {
  return typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : 2;
}

/** Comparison operators (§18.17.2.2). ECMA-376 and Microsoft's operator
 * documentation do not define how they treat differently typed operands; the
 * OASIS OpenFormula specification (§6.4.7–6.4.9, written to describe the
 * spreadsheet behaviour Excel shares) does, and is followed here:
 * - An empty cell takes the other operand's type: 0, "" or FALSE (two empty
 *   cells are equal).
 * - Two numbers compare numerically; two logicals as 0/1.
 * - Two texts compare without regard to case (Microsoft: comparisons and
 *   criteria are not case-sensitive; EXACT is the case-sensitive test).
 * - Operands of different types are never equal: `=` is FALSE and `<>` TRUE
 *   ("1"=1 and TRUE=1 are FALSE). Their order is implementation-defined; it
 *   is taken from the ascending order ECMA-376 gives for lookup tables
 *   (§18.17.7.204): numbers, text, FALSE, TRUE.
 * Error operands have already propagated (see `operand`). */
export function applyCmp(op: string, a: PlainScalar, b: PlainScalar): boolean {
  if (a === null && b === null) return op === '=' || op === '<=' || op === '>=';
  if (a === null) a = typeof b === 'number' ? 0 : typeof b === 'string' ? '' : false;
  if (b === null) b = typeof a === 'number' ? 0 : typeof a === 'string' ? '' : false;
  let order: number;
  if (typeof a !== typeof b) {
    if (op === '=') return false;
    if (op === '<>') return true;
    order = typeRank(a) - typeRank(b);
  } else if (typeof a === 'string') {
    const t = b as string;
    if (op === '=' || op === '<>') return textEquals(a, t) === (op === '=');
    order = textOrder(a, t);
  } else {
    const x = Number(a);
    const y = Number(b);
    // An unordered (NaN) intermediate equals nothing, as before.
    if (Number.isNaN(x) || Number.isNaN(y)) return op === '<>';
    // Measured in Excel: 0.1+0.2 is equal to 0.3.
    order = x === y || (Math.abs(x - y) < 1e-14 * Math.abs(x) && shown(x) === shown(y)) ? 0 : x < y ? -1 : 1;
  }
  switch (op) {
    case '<':  return order < 0;
    case '>':  return order > 0;
    case '<=': return order <= 0;
    case '>=': return order >= 0;
    case '=':  return order === 0;
    default:   return order !== 0;
  }
}

// ── Text folding and order ─────────────────────────────────────────────────

const ASCII_TEXT = /^[\u0000-\u007f]*$/u;
// Final sigma folds contextually in JavaScript (Σ lowers to ς at a word end).
const CONTEXTUAL_CASE = /[\u03a3\u03c2\u03c3]/u;

const foldsAlone = (s: string, lower: string, upper: string): boolean => (
  // Both round trips: upper→lower rejects a lowercase letter that is not its
  // uppercase partner's lowering (long s), lower→upper rejects a compatibility
  // capital that shares a lowering with another letter (Kelvin sign, Ohm sign).
  lower.length === s.length && upper.length === s.length && upper.toLowerCase() === lower && lower.toUpperCase() === upper);

/** Text with case differences removed, for case-insensitive equality and
 * wildcard matching. Microsoft documents that text comparisons ignore case
 * but not which Unicode case mapping Excel applies. ASCII folds A–Z. Another
 * character folds only where the mapping is one-to-one and length-preserving (so
 * character positions are unchanged) and both case round trips are stable;
 * otherwise (ß, dotless ı, final sigma, ligatures, …) it equals only itself.
 * Width, kana and diacritic differences are not folded, as before; whether
 * Excel folds them is not documented. */
export function foldText(s: string): string {
  // For ASCII text the native lowering is exactly the A–Z fold.
  if (ASCII_TEXT.test(s)) return s.toLowerCase();
  const lower = s.toLowerCase();
  if (foldsAlone(s, lower, s.toUpperCase()) && !CONTEXTUAL_CASE.test(s)) return lower;
  let folded = '';
  for (const c of s) {
    const l = c.toLowerCase();
    folded += foldsAlone(c, l, c.toUpperCase()) ? l : c;
  }
  return folded;
}

export function textEquals(a: string, b: string): boolean {
  return a === b || foldText(a) === foldText(b);
}

let collator: Intl.Collator | undefined;

/** Case-insensitive text order. Excel sorts by the rules of the user's language
 * (Microsoft's sort-order page: digits before letters, accented letters beside
 * the plain ones), which code unit order does not reproduce. The order here is
 * the one common to most languages, whatever the viewer's is. */
export function textOrder(a: string, b: string): number {
  collator ??= new Intl.Collator('en', { sensitivity: 'accent' });
  return collator.compare(a, b);
}

/** A wildcard operand compiled once per criterion: the case-folded texts
 * between its `*`, in which `ANY` stands for a `?`. A literal operand (no
 * unescaped wildcard) is returned as its folded text. A tilde before any other
 * character, or at the end, is not documented and is unsupported. */
type WildcardPattern = string[];

// Not characters of an XML text.
const ANY = '\uffff';
const STAR = '\ufffe';

export function compilePattern(operand: string): WildcardPattern | string {
  let wild = false;
  const folded = foldText(operand).replace(/~[^]?|[*?]/gu, (syntax) => {
    if (syntax[0] === '~') {
      if (!/^~[*?~]$/u.test(syntax)) throw new FormulaFailure('unsupported');
      return syntax[1]!;
    }
    wild = true;
    return syntax === '*' ? STAR : ANY;
  });
  return wild ? folded.split(STAR) : folded;
}

/** Where `part` first occurs in `text` from `from` on and not after `last`, or
 *  -1. */
function findPart(part: string, text: string, from: number, last: number): number {
  if (!part.includes(ANY)) {
    if (last > from) return text.indexOf(part, from);
    return last === from && text.startsWith(part, from) ? from : -1;
  }
  // `?` is one UTF-16 unit, as LEN counts them, so a character outside the BMP
  // is two; a workbook of Compatibility Version 2 counts one.
  for (let at = from; at <= Math.min(last, text.length - part.length); at++) {
    let i = 0;
    while (i < part.length && (part[i] === ANY || part[i] === text[at + i])) i++;
    if (i === part.length) return at;
  }
  return -1;
}

/** Where `pattern` first matches in a folded `text` from `from` on, or -1;
 * with `whole`, 0 if it matches all of the text. Each part is taken where it
 * first occurs after the one before: a later occurrence leaves the rest of the
 * pattern fewer characters. */
export function findPattern(pattern: WildcardPattern, text: string, from: number, whole = false): number {
  let start = -1;
  let end = from;
  for (const [i, part] of pattern.entries()) {
    // The first part of a whole match begins the text, and the last ends it.
    const close = whole && i === pattern.length - 1;
    const first = close ? text.length - part.length : end;
    const at = first < end || (whole && !i && first) ? -1 : findPart(part, text, first, close || (whole && !i) ? first : Infinity);
    if (at < 0) return -1;
    if (!i) start = at;
    end = at + part.length;
  }
  return start;
}

/** Equality of a text cell with a text operand (`=`, `<>` or no operator). */
export function textOperandMatch(pattern: WildcardPattern | string, text: string): boolean {
  const folded = foldText(text);
  return typeof pattern === 'string' ? folded === pattern : findPattern(pattern, folded, 0, true) === 0;
}

// ── Text that may be a number ──────────────────────────────────────────────

// Library policy: a criterion with an order whose text Excel reads as a number in
// some locale only (currency, dates, times) is not compared as either: Excel with
// a Japanese locale orders the text 1/2/2024, and reads 2024/1/2 as a date.
const NUMBER_LIKE_CHARS = /^[\s\d.,:/+\-%$¥€£()eE]*$/u;
const DIGIT = /\d/u;

export function isNumberLikeText(s: string): boolean {
  return NUMBER_LIKE_CHARS.test(s) && DIGIT.test(s);
}
