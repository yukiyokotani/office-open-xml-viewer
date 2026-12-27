import {
  applyCmp, below, cellTextIsNumberLike, type Column, type ColumnIndex, compilePattern, criterionNumber, EvalArray, evalArray, type EvalScalar,
  type EvalValue, foldText, formulaError, FormulaErrorValue, FormulaFailure, type FormulaFunction, isLogicalSpelling, MAX_AREA_CELLS, operand,
  type PlainScalar, singleCellValue, textOperandMatch, textOrder, toBool, toNum,
} from './formula-values.js';

// Lookup functions of the conditional-formatting formula evaluator
// (ECMA-376 Part 1 §18.17.7: CHOOSE, HLOOKUP, INDEX, LOOKUP, MATCH, VLOOKUP).

/** One row or column of an area: `n` elements from `start`, `step` apart. A
 *  column stands for `size` elements, those past `n` equal to the last one, and
 *  every row past the ones kept is the last one. */
interface Vector {
  area: EvalArray; start: number; step: number; n: number; size: number;
  /** The rows of the sheet that hold a value, for a column of it. */
  filled?: number[];
}

function column(area: EvalArray, c: number): Vector {
  const { sheet } = area;
  return {
    area, start: c, step: area.cols, n: area.rows, size: area.height,
    ...(sheet && { filled: sheet.columns.get(sheet.left + c)?.rows ?? [] }),
  };
}
function row(area: EvalArray, r: number): Vector {
  return { area, start: Math.min(r, area.rows - 1) * area.cols, step: 1, n: area.cols, size: area.cols };
}
function at(v: Vector, i: number): EvalScalar {
  return v.area.at(v.start + Math.min(i, v.n - 1) * v.step);
}

/** The first position from `i` on that may hold a value. A blank is not equal
 *  to a lookup value, nor above or below it, so a search passes over it. */
function next({ area, filled, n }: Vector, i: number): number {
  if (!filled || i >= n) return i;
  const { top } = area.sheet!;
  return (filled[below(filled, top + i)] ?? Infinity) - top;
}

/** The area an argument denotes; an error value there is the result. */
function areaOf(v: EvalValue): EvalArray {
  if (v instanceof EvalArray) return v;
  if (v instanceof FormulaErrorValue) throw new FormulaFailure('error', v.code);
  return evalArray([v], 1);
}

/** Runs a step, or reports that it is unsupported. */
function settled(step: () => void): boolean {
  try { step(); return true; } catch (error) {
    if (error instanceof FormulaFailure) return false;
    throw error;
  }
}

/** What the index can answer a criterion with: the number, the folded text or
 *  the logical it is equal to. */
export type Key = number | string | boolean;
/** Marks the key of an error value. Not a character of an XML text. */
const ERROR = '\ufffe';
/** Marks the key of a text that spells a number. */
const SPELLED = '\uffff';

/** The index of a column, for the equality tests a rule repeats for every row it
 *  formats. It serves every range that lies in the column. */
export function columnIndex(column: Column): ColumnIndex {
  if (column.index) return column.index;
  const index: ColumnIndex = { equal: new Map(), largest: 0, numberLike: [], unfoldable: [], errors: [] };
  const list = (key: Key, r: number) => {
    const rows = index.equal.get(key);
    // An array that begins empty reserves far more room than for one row.
    if (!rows) index.equal.set(key, [r]);
    index.largest = Math.max(index.largest, rows ? rows.push(r) : 1);
  };
  column.values.forEach((v, i) => {
    const r = column.rows[i]!;
    let key: Key | undefined;
    if (typeof v === 'string') {
      if (!settled(() => { key = foldText(v); })) index.unfoldable.push(r);
      let numberLike = true;
      const n = settled(() => { numberLike = cellTextIsNumberLike(v); }) && numberLike ? criterionNumber(v) : null;
      if (n !== null) list(SPELLED + n, r); else if (numberLike) index.numberLike.push(r);
    } else if (v instanceof FormulaErrorValue) {
      index.errors.push(r);
      key = ERROR + v.code.toLowerCase();
    } else key = v!;
    if (key !== undefined) list(key, r);
  });
  return column.index = index;
}

type Lists = (number[] | undefined)[];

/** Calls `f` for each part of the lists of an area's columns that lies in the
 *  area, a part of the sheet. */
function spans(area: EvalArray, lists: (index: ColumnIndex) => Lists, f: (rows: number[], from: number, to: number, c: number) => void): void {
  const { top } = area.sheet!;
  area.eachColumn((column, c) => {
    for (const rows of lists(columnIndex(column))) if (rows) f(rows, below(rows, top), below(rows, top + area.rows), c);
  });
}

/** The positions in the area of what the lists name, at most `most` of each. */
function positions(area: EvalArray, lists: (index: ColumnIndex) => Lists, most = Infinity): number[] {
  const out: number[] = [];
  spans(area, lists, (rows, from, to, c) => {
    for (let i = from; i < Math.min(to, from + most); i++) out.push((rows[i]! - area.sheet!.top) * area.cols + c);
  });
  return out.sort((a, b) => a - b);
}

/** The lists of all elements a criterion with this key may match or leave
 *  undecided, which is the same for all of one list. */
const listsOf = (key: Key) => ({ equal, numberLike, unfoldable }: ColumnIndex): Lists => [
  equal.get(key),
  ...(typeof key === 'boolean' ? [equal.get('true'), equal.get('false')]
    // An *IFS function may read a logical as a number.
    : typeof key === 'number' ? [equal.get(SPELLED + key), numberLike, key === 0 || key === 1 ? equal.get(!!key) : undefined]
    : [unfoldable, equal.get(ERROR + key), ...(isLogicalSpelling(key) ? [equal.get(true), equal.get(false)] : [])]),
];

export function countBlanks(area: EvalArray): number {
  let n = area.height * area.cols;
  area.eachColumn((_, c, from, to) => { n -= to - from; });
  return n;
}

/** The positions in an area of the sheet, ascending, of the elements to test for
 *  a criterion with this key, which does not match a blank. */
export const candidates = (area: EvalArray, key: Key): number[] => positions(area, listsOf(key));

/** How many of them satisfy `test`. */
export function countCandidates(area: EvalArray, key: Key, test: (v: EvalScalar) => boolean): number {
  let n = 0;
  spans(area, listsOf(key), (rows, from, to, c) => {
    if (to > from && test(area.at((rows[from]! - area.sheet!.top) * area.cols + c))) n += to - from;
  });
  return n;
}

/** `=` or `<>` between an area of the sheet and one value, or undefined where
 *  all elements have to be compared one by one. */
export function areaEquality(area: EvalArray, value: EvalScalar, equal: boolean): EvalArray | undefined {
  if (!area.sheet || area.length > MAX_AREA_CELLS || value instanceof FormulaErrorValue
    || (typeof value === 'string' && !settled(() => foldText(value)))) return undefined;
  // A blank equals 0, FALSE, empty text and another blank.
  const out = new Array<EvalScalar>(area.length).fill(value ? !equal : equal);
  if (!value) {
    area.eachColumn(({ rows }, c, from, to) => {
      for (let i = from; i < to; i++) out[(rows[i]! - area.sheet!.top) * area.cols + c] = !equal;
    });
  }
  for (const i of positions(area, (index) => (value === null ? [0, '', false]
    : [typeof value === 'string' ? foldText(value) : value]).map((key) => index.equal.get(key)))) out[i] = equal;
  if (value === null || typeof value === 'string') {
    for (const i of positions(area, (index) => [index.unfoldable])) out[i] = applyCmp(equal ? '=' : '<>', area.at(i) as string, value);
  }
  for (const i of positions(area, (index) => [index.errors])) out[i] = area.at(i);
  return evalArray(out, area.cols, area.more);
}

/** The position of the first element equal to `value`: same type, text
 * without regard to case and with the wildcards of a criterion. */
function exactPosition(value: PlainScalar, v: Vector): number {
  // Microsoft MATCH/VLOOKUP: a lookup text over 255 characters is #VALUE!.
  if (typeof value === 'string' && value.length > 255) throw new FormulaFailure('error', '#VALUE!');
  const pattern = typeof value === 'string' ? compilePattern(value) : null;
  const { area } = v;
  const key = pattern ?? value;
  let rows: number[] | undefined;
  if (v.filled && !Array.isArray(key)) {
    const line = new EvalArray(area.rows, 1, 0, undefined, { ...area.sheet!, left: area.sheet!.left + v.start });
    rows = positions(line, (index) => [index.equal.get(key!)], 1)
      .concat(typeof key === 'string' ? positions(line, (index) => [index.unfoldable]) : []).sort((a, b) => a - b);
  }
  let j = 0;
  const after = rows ? () => rows![j++] ?? Infinity : (i: number) => next(v, i + 1);
  for (let i = after(-1); i < v.n; i = after(i)) {
    const x = at(v, i);
    if (typeof x !== typeof value) continue;
    if (pattern === null ? x === value
      // Texts of different length differ: a foldable text keeps its length.
      : !(typeof pattern === 'string' && pattern.length !== (x as string).length)
        && textOperandMatch(pattern, x as string)) return i;
  }
  return -1;
}

function order(a: EvalScalar, b: PlainScalar): number {
  return typeof b === 'string' ? textOrder(a as string, b) : Number(a) - Number(b);
}

/** The position of the last element not above `value` in an ascending vector.
 * Elements of another type, blanks and errors are passed over, which the
 * LOOKUP(2,1/(condition),…) form relies on. The halving order decides the
 * result for unsorted data, which §18.17.7.204 leaves open. */
function ascendingPosition(value: PlainScalar, v: Vector): number {
  let lo = 0;
  let hi = v.size - 1;
  let best = -1;
  while (lo <= hi) {
    const mid = (lo + hi) >> 1;
    let i = next(v, mid);
    const last = Math.min(hi, v.n - 1);
    while (i < last && typeof at(v, i) !== typeof value) i = next(v, i + 1);
    if ((i === mid || i <= last) && typeof at(v, i) === typeof value && order(at(v, i), value) <= 0) { best = i; lo = i + 1; } else hi = mid - 1;
  }
  return best;
}

/** The position of the last element not below `value` in a descending vector,
 *  or of the first equal one. */
function descendingPosition(value: PlainScalar, v: Vector): number {
  let best = -1;
  for (let i = next(v, 0); i < v.n; i = next(v, i + 1)) {
    const x = at(v, i);
    if (typeof x !== typeof value) continue;
    const c = order(x, value);
    if (c < 0) break;
    best = i;
    if (c === 0) break;
  }
  return best;
}

/** A lookup value; an empty cell looks up 0. */
function lookupValue(v: EvalValue): PlainScalar {
  return operand(singleCellValue(v)) ?? 0;
}

const notFound = () => formulaError('#N/A');

/** VLOOKUP and HLOOKUP (§18.17.7.343/143). */
function tableLookup(vertical: boolean): (args: EvalValue[]) => EvalScalar {
  return (args) => {
    const value = lookupValue(args[0]!);
    const table = areaOf(args[1]!);
    const k = Math.trunc(toNum(args[2]!));
    const approximate = args.length < 4 || toBool(args[3]!);
    const line = vertical ? column : row;
    if (k < 1) return formulaError('#VALUE!');
    if (k > (vertical ? table.cols : table.height)) return formulaError('#REF!');
    const i = (approximate ? ascendingPosition : exactPosition)(value, line(table, 0));
    return i < 0 ? notFound() : at(line(table, k - 1), i);
  };
}

function match(args: EvalValue[]): EvalScalar {
  const value = lookupValue(args[0]!);
  const area = areaOf(args[1]!);
  const type = args.length < 3 ? 1 : toNum(args[2]!);
  if (area.cols > 1 && area.rows > 1) return notFound();
  const position = type === 0 ? exactPosition : type > 0 ? ascendingPosition : descendingPosition;
  const i = position(value, area.cols > 1 ? row(area, 0) : column(area, 0));
  return i < 0 ? notFound() : i + 1;
}

/** LOOKUP: the vector form, or the array form, which searches the first row
 * of an area wider than high, else its first column, and returns from the
 * last one (§18.17.7.202). */
function lookup(args: EvalValue[]): EvalScalar {
  const value = lookupValue(args[0]!);
  const area = areaOf(args[1]!);
  const line = area.cols > area.height ? row : column;
  const i = ascendingPosition(value, line(area, 0));
  if (args.length < 3) return i < 0 ? notFound() : at(line(area, (line === row ? area.height : area.cols) - 1), i);
  const result = areaOf(args[2]!);
  if (Math.min(area.rows, area.cols) > 1 || Math.min(result.cols, result.rows) > 1) return notFound();
  if (i < 0) return notFound();
  // §18.17.7.202 requires both vectors to have the same size.
  if (i >= Math.max(result.height, result.cols)) throw new FormulaFailure('unsupported');
  return result.at(Math.min(i, result.length - 1));
}

/** The part of a `rows` x `cols` area that INDEX selects (§18.17.7.166): a
 * zero or omitted number takes the whole column or row, and a single number
 * counts along an area of one row. */
export function indexPart(rows: number, cols: number, args: EvalValue[]): { r: number; c: number; rows: number; cols: number } {
  const number = (i: number) => (args[i] === undefined ? 0 : Math.trunc(toNum(singleCellValue(args[i]!))));
  let r = number(1);
  let c = number(2);
  if (args.length === 2 && rows === 1) { c = r; r = 0; }
  if (r < 0 || c < 0) throw new FormulaFailure('error', '#VALUE!');
  // A union is not allowed in a rule, so there is one area.
  if (r > rows || c > cols || (args[3] !== undefined && toNum(args[3]) !== 1)) throw new FormulaFailure('error', '#REF!');
  return { r: Math.max(r - 1, 0), c: Math.max(c - 1, 0), rows: r ? 1 : rows, cols: c ? 1 : cols };
}

/** INDEX of a computed array; formula.ts resolves INDEX of a reference. */
function index(args: EvalValue[]): EvalValue {
  const area = areaOf(args[0]!);
  if (area.more) throw new FormulaFailure('unsupported');
  const part = indexPart(area.rows, area.cols, args);
  const out: EvalScalar[] = [];
  for (let r = 0; r < part.rows; r++) {
    for (let c = 0; c < part.cols; c++) out.push(area.at((part.r + r) * area.cols + part.c + c));
  }
  return out.length === 1 ? out[0]! : evalArray(out, part.cols);
}

export const LOOKUP_FUNCTIONS: Readonly<Record<string, FormulaFunction>> = {
  MATCH: [2, 3, 2, match],
  VLOOKUP: [3, 4, 2, tableLookup(true)],
  HLOOKUP: [3, 4, 2, tableLookup(false)],
  LOOKUP: [2, 3, 6, lookup],
  INDEX: [2, 4, -1, index],
};
