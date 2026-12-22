import {
  cellTextIsNumberLike, compilePattern, type EvalArray, evalArray, type EvalCtx, type EvalScalar, type EvalValue,
  foldText, formulaError, FormulaErrorValue, FormulaFailure, type FormulaFunction, operand, type PlainScalar, singleCellValue, spend,
  textOperandMatch, textOrder, toBool, toNum, type ValueIndex,
} from './formula-values.js';

// Lookup functions of the conditional-formatting formula evaluator
// (ECMA-376 Part 1 §18.17.7: CHOOSE, HLOOKUP, INDEX, LOOKUP, MATCH, VLOOKUP).

/** One row or column of an area: `n` elements from `start`, `step` apart. A
 *  whole column has `size` elements, those past `n` equal to the last one. */
interface Vector { area: EvalArray; start: number; step: number; n: number; size: number }

function column(area: EvalArray, c: number): Vector {
  const n = area.length / area.cols;
  return { area, start: c, step: area.cols, n, size: n + area.more };
}
function row(area: EvalArray, r: number): Vector {
  return { area, start: r * area.cols, step: 1, n: area.cols, size: area.cols };
}
function at(v: Vector, i: number): EvalScalar {
  return v.area[v.start + Math.min(i, v.n - 1) * v.step]!;
}

/** The area an argument denotes; an error value there is the result. */
function areaOf(v: EvalValue): EvalArray {
  if (Array.isArray(v)) return v;
  if (v instanceof FormulaErrorValue) throw new FormulaFailure('error', v.code);
  return evalArray([v], 1);
}

/** An index of an area's numbers and texts by value, for the exact lookups
 * and equality criteria a rule repeats for every cell it formats. Only an
 * area the sheet store keeps has one, built once. */
export function valueIndex(area: EvalArray, start = 0, step = 1, n = area.length): ValueIndex | undefined {
  if (!area.indexes) return undefined;
  const key = `${start}:${step}`;
  let index = area.indexes.get(key);
  if (!index) {
    index = { entries: new Map(), numberLike: false, unfoldable: false };
    const unmetered = { budget: { remaining: Infinity } } as EvalCtx;
    const settled = (step: () => void): boolean => {
      try { step(); return true; } catch (error) {
        if (error instanceof FormulaFailure) return false;
        throw error;
      }
    };
    for (let i = 0; i < n; i++) {
      const v = area[start + i * step]!;
      let entry: number | string | undefined;
      if (typeof v === 'number') entry = v;
      else if (typeof v === 'string') {
        // No key is longer than 255, and folding keeps a text's length.
        if (v.length < 256 && !settled(() => { entry = foldText(v); })) index.unfoldable = true;
        if (!settled(() => { if (cellTextIsNumberLike(v, unmetered)) index!.numberLike = true; })) index.numberLike = true;
      }
      if (entry === undefined) continue;
      const known = index.entries.get(entry);
      if (known) known.count++;
      else index.entries.set(entry, { first: i, count: 1 });
    }
    area.indexes.set(key, index);
  }
  return index;
}

/** The position of the first element equal to `value`: same type, text
 * without regard to case and with the wildcards of a criterion. */
function exactPosition(value: PlainScalar, v: Vector, ctx: EvalCtx): number {
  // Microsoft MATCH/VLOOKUP: a lookup text over 255 characters is #VALUE!.
  if (typeof value === 'string' && value.length > 255) throw new FormulaFailure('error', '#VALUE!');
  const pattern = typeof value === 'string' ? compilePattern(value) : null;
  if (typeof value === 'number' || typeof pattern === 'string') {
    const index = v.step === v.area.cols ? valueIndex(v.area, v.start, v.step, v.n) : undefined;
    if (index && (typeof value === 'number' || !index.unfoldable)) {
      return index.entries.get(typeof value === 'number' ? value : pattern as string)?.first ?? -1;
    }
  }
  spend(ctx, v.n);
  for (let i = 0; i < v.n; i++) {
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
    if (k > (vertical ? table.cols : table.length / table.cols)) return formulaError('#REF!');
    const i = (approximate ? ascendingPosition : exactPosition)(value, line(table, 0), ctx);
    return i < 0 ? notFound() : at(line(table, k - 1), i);
  };
}

function match(args: EvalValue[], ctx: EvalCtx): EvalScalar {
  const value = lookupValue(args[0]!);
  const area = areaOf(args[1]!);
  const type = args.length < 3 ? 1 : toNum(args[2]!);
  if (area.cols > 1 && area.length > area.cols) return notFound();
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
  const rows = area.length / area.cols;
  const line = area.cols > rows ? row : column;
  const i = ascendingPosition(value, line(area, 0), ctx);
  if (args.length < 3) return i < 0 ? notFound() : at(line(area, (line === row ? rows : area.cols) - 1), i);
  const result = areaOf(args[2]!);
  if (Math.min(rows, area.cols) > 1 || Math.min(result.cols, result.length / result.cols) > 1) return notFound();
  if (i < 0) return notFound();
  // §18.17.7.202 requires both vectors to have the same size.
  if (i >= result.length + result.more) throw new FormulaFailure('unsupported');
  return result[Math.min(i, result.length - 1)]!;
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
  const part = indexPart(area.length / area.cols, area.cols, args);
  const out: EvalScalar[] = [];
  for (let r = 0; r < part.rows; r++) {
    for (let c = 0; c < part.cols; c++) out.push(area[(part.r + r) * area.cols + part.c + c]!);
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
