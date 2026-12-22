import {
  applyCmp, below, cellTextIsNumberLike, type Column, type ColumnIndex, compilePattern, EvalArray, evalArray, type EvalCtx, type EvalScalar,
  type EvalValue, foldText, formulaError, FormulaErrorValue, FormulaFailure, type FormulaFunction, MAX_AREA_CELLS, operand, type PlainScalar, singleCellValue,
  spend, textOperandMatch, textOrder, toBool, toNum,
} from './formula-values.js';

// Lookup functions of the conditional-formatting formula evaluator
// (ECMA-376 Part 1 §18.17.7: CHOOSE, HLOOKUP, INDEX, LOOKUP, MATCH, VLOOKUP).

/** One row or column of an area: `n` elements from `start`, `step` apart. A
 *  whole column has `size` elements, those past `n` equal to the last one. */
interface Vector { area: EvalArray; start: number; step: number; n: number; size: number }

function column(area: EvalArray, c: number): Vector {
  return { area, start: c, step: area.cols, n: area.rows, size: area.rows + area.more };
}
function row(area: EvalArray, r: number): Vector {
  return { area, start: r * area.cols, step: 1, n: area.cols, size: area.cols };
}
function at(v: Vector, i: number): EvalScalar {
  return v.area.at(v.start + Math.min(i, v.n - 1) * v.step);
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

/** The index of a column, for the equality tests a rule repeats for every row it
 *  formats. It serves every range that lies in the column. */
function columnIndex(column: Column): ColumnIndex {
  if (column.index) return column.index;
  const index: ColumnIndex = { equal: new Map(), numberLike: [], unfoldable: [], logicals: [], errors: [] };
  column.values.forEach((v, i) => {
    const r = column.rows[i]!;
    let key: number | string | undefined;
    if (typeof v === 'number') key = v;
    else if (typeof v === 'string') {
      // No key is longer than 255, and folding keeps a text's length.
      if (v.length < 256 && !settled(() => { key = foldText(v); })) index.unfoldable.push(r);
      let numberLike = true;
      if (!settled(() => { numberLike = cellTextIsNumberLike(v); }) || numberLike) index.numberLike.push(r);
    } else (typeof v === 'boolean' ? index.logicals : index.errors).push(r);
    if (key === undefined) return;
    const rows = index.equal.get(key);
    if (rows) rows.push(r);
    else index.equal.set(key, [r]);
  });
  return column.index = index;
}

/** The positions in an area of the sheet of the elements `rows` lists for each
 *  of its columns, ascending; at most `most` of each. */
function positions(area: EvalArray, rowsOf: (index: ColumnIndex) => number[] | undefined, most = Infinity): number[] {
  const out: number[] = [];
  const { top } = area.sheet!;
  area.eachColumn((column, c) => {
    const rows = rowsOf(columnIndex(column)) ?? [];
    const from = below(rows, top);
    for (let i = from; i < Math.min(rows.length, from + most) && rows[i]! < top + area.rows; i++) out.push((rows[i]! - top) * area.cols + c);
  });
  return area.cols > 1 ? out.sort((a, b) => a - b) : out;
}

/** The elements of an area of the sheet that a criterion for the number or
 * folded text `key` may select. Those of a single-range criterion are certain:
 * it gives no result at all once a text that may be the number, or has no case
 * fold, is in the range. For one of an *IFS function the caller tests each,
 * and such texts and the logicals, which may count as 1, are among them. */
export function candidates(area: EvalArray, key: number | string, single: boolean): number[] {
  const open = positions(area, (index) => (typeof key === 'string' ? index.unfoldable : index.numberLike));
  if (single && open.length) throw new FormulaFailure('unsupported');
  return positions(area, (index) => index.equal.get(key))
    .concat(open, !single && key === 1 ? positions(area, (index) => index.logicals) : []);
}

/** How many elements such a single-range criterion selects. */
export function countEqual(area: EvalArray, key: number | string): number {
  if (positions(area, (index) => (typeof key === 'string' ? index.unfoldable : index.numberLike), 1).length) throw new FormulaFailure('unsupported');
  let n = 0;
  area.eachColumn((column) => {
    const rows = columnIndex(column).equal.get(key);
    if (rows) n += below(rows, area.sheet!.top + area.rows) - below(rows, area.sheet!.top);
  });
  return n;
}

/** `=` or `<>` between an area of the sheet and one value, or undefined where
 * all elements have to be compared one by one: a blank equals 0, FALSE and
 * empty text. */
export function areaEquality(area: EvalArray, value: EvalScalar, equal: boolean, ctx: EvalCtx): EvalArray | undefined {
  let key = value;
  if (!area.sheet || area.length > MAX_AREA_CELLS || !key || typeof key === 'boolean' || key instanceof FormulaErrorValue) return undefined;
  if (typeof key === 'string') {
    const text = key;
    if (text.length > 255 || !settled(() => { key = foldText(text); })) return undefined;
  }
  spend(ctx, area.length >> 3);
  const out = new Array<EvalScalar>(area.length).fill(!equal);
  for (const i of positions(area, (index) => index.equal.get(key as number | string))) out[i] = equal;
  if (typeof key === 'string') {
    for (const i of positions(area, (index) => index.unfoldable)) out[i] = applyCmp(equal ? '=' : '<>', area.at(i) as string, key, ctx);
  }
  for (const i of positions(area, (index) => index.errors)) out[i] = area.at(i);
  return evalArray(out, area.cols, area.more);
}

/** The position of the first element equal to `value`: same type, text
 * without regard to case and with the wildcards of a criterion. */
function exactPosition(value: PlainScalar, v: Vector, ctx: EvalCtx): number {
  // Microsoft MATCH/VLOOKUP: a lookup text over 255 characters is #VALUE!.
  if (typeof value === 'string' && value.length > 255) throw new FormulaFailure('error', '#VALUE!');
  const pattern = typeof value === 'string' ? compilePattern(value) : null;
  const { area } = v;
  const key = pattern ?? value;
  let rows: number[] | undefined;
  if (area.sheet && v.step === area.cols && v.n === area.rows && (typeof key === 'number' || typeof key === 'string')) {
    const line = new EvalArray(area.rows, 1, 0, undefined, { ...area.sheet, left: area.sheet.left + v.start });
    rows = positions(line, (index) => index.equal.get(key), 1);
    if (typeof key === 'string') rows = rows.concat(positions(line, (index) => index.unfoldable)).sort((a, b) => a - b);
  }
  const n = rows ? rows.length : v.n;
  for (let j = 0; j < n; j++) {
    spend(ctx, 1);
    const i = rows ? rows[j]! : j;
    const x = at(v, i);
    if (typeof x !== typeof value) continue;
    if (pattern === null ? x === value
      // Texts of different length differ: a foldable text keeps its length.
      : !(typeof pattern === 'string' && pattern.length !== (x as string).length)
        && textOperandMatch(pattern, x as string, ctx)) return i;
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
function ascendingPosition(value: PlainScalar, v: Vector, ctx: EvalCtx): number {
  let lo = 0;
  let hi = v.size - 1;
  let best = -1;
  while (lo <= hi) {
    const mid = (lo + hi) >> 1;
    let i = mid;
    const last = Math.min(hi, v.n - 1);
    while (i < last && typeof at(v, i) !== typeof value) i++;
    spend(ctx, i - mid + 1);
    if (typeof at(v, i) === typeof value && order(at(v, i), value) <= 0) { best = i; lo = i + 1; } else hi = mid - 1;
  }
  return best;
}

/** The position of the last element not below `value` in a descending vector,
 *  or of the first equal one. */
function descendingPosition(value: PlainScalar, v: Vector, ctx: EvalCtx): number {
  spend(ctx, v.n);
  let best = -1;
  for (let i = 0; i < v.n; i++) {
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
function tableLookup(vertical: boolean): (args: EvalValue[], ctx: EvalCtx) => EvalScalar {
  return (args, ctx) => {
    const value = lookupValue(args[0]!);
    const table = areaOf(args[1]!);
    const k = Math.trunc(toNum(args[2]!));
    const approximate = args.length < 4 || toBool(args[3]!);
    const line = vertical ? column : row;
    if (k < 1) return formulaError('#VALUE!');
    if (k > (vertical ? table.cols : table.rows)) return formulaError('#REF!');
    const i = (approximate ? ascendingPosition : exactPosition)(value, line(table, 0), ctx);
    return i < 0 ? notFound() : at(line(table, k - 1), i);
  };
}

function match(args: EvalValue[], ctx: EvalCtx): EvalScalar {
  const value = lookupValue(args[0]!);
  const area = areaOf(args[1]!);
  const type = args.length < 3 ? 1 : toNum(args[2]!);
  if (area.cols > 1 && area.rows > 1) return notFound();
  const position = type === 0 ? exactPosition : type > 0 ? ascendingPosition : descendingPosition;
  const i = position(value, area.cols > 1 ? row(area, 0) : column(area, 0), ctx);
  return i < 0 ? notFound() : i + 1;
}

/** LOOKUP: the vector form, or the array form, which searches the first row
 * of an area wider than high, else its first column, and returns from the
 * last one (§18.17.7.202). */
function lookup(args: EvalValue[], ctx: EvalCtx): EvalScalar {
  const value = lookupValue(args[0]!);
  const area = areaOf(args[1]!);
  const line = area.cols > area.rows ? row : column;
  const i = ascendingPosition(value, line(area, 0), ctx);
  if (args.length < 3) return i < 0 ? notFound() : at(line(area, (line === row ? area.rows : area.cols) - 1), i);
  const result = areaOf(args[2]!);
  if (Math.min(area.rows, area.cols) > 1 || Math.min(result.cols, result.rows) > 1) return notFound();
  if (i < 0) return notFound();
  // §18.17.7.202 requires both vectors to have the same size.
  if (i >= result.length + result.more) throw new FormulaFailure('unsupported');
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
