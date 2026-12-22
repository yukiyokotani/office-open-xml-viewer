import {
  EvalArray, type EvalCtx, type EvalScalar, type EvalValue, formulaError, FormulaErrorValue, FormulaFailure,
  type FormulaFunction, numbersOf, spend, toNum,
} from './formula-values.js';

// SUMPRODUCT, rank and statistical functions of the conditional-formatting
// formula evaluator (ECMA-376 Part 1 §18.17.7).

/** The numbers of a data set. Text, logicals and blanks of an area are
 *  ignored, while a number, logical or numeric text written as an argument
 *  counts (§18.17.7.209 MEDIAN, §18.17.7.299 STDEV). */
function dataOf(args: EvalValue[], ctx: EvalCtx, isReference: (i: number) => boolean): number[] {
  return args.flatMap((a, i) => (isReference(i) ? numbersOf([a], ctx) : [toNum(a)]));
}

/** The numbers of a data set in ascending order. */
function ascending(values: number[], ctx: EvalCtx): Float64Array {
  spend(ctx, values.length * 4);
  return Float64Array.from(values).sort();
}

/** SUMPRODUCT (§18.17.7.309): every element that is not a number counts as 0,
 *  and arrays of different dimensions are #VALUE! ([MS-OI29500] 2.1.1006). */
function sumProduct(args: EvalValue[], ctx: EvalCtx): EvalScalar {
  const shape = (v: EvalValue) => (v instanceof EvalArray ? [v.length, v.cols, v.more] : [1, 1, 0]);
  const [length, cols, more] = shape(args[0]!) as [number, number, number];
  if (args.some((a) => shape(a).join() !== shape(args[0]!).join())) return formulaError('#VALUE!');
  // The rows `more` counts repeat the last one, whose product has to be 0;
  // the elements themselves need not be.
  const values = args.map((a) => (a instanceof EvalArray ? a.values : [a]));
  spend(ctx, length * args.length);
  let sum = 0;
  for (let i = 0; i < length; i++) {
    let product = 1;
    for (const v of values) {
      const x = v[i]!;
      if (x instanceof FormulaErrorValue) return x;
      product *= typeof x === 'number' ? x : 0;
    }
    if (product && more && i >= length - cols) throw new FormulaFailure('unsupported');
    sum += product;
  }
  return sum;
}

/** LARGE and SMALL (§18.17.7.189/295). A fractional position selects the next
 *  smaller element (observed in a PDF export; not documented). */
function kth(largest: boolean): FormulaFunction {
  return [2, 2, 1, (args, ctx) => {
    const values = ascending(numbersOf([args[0]!], ctx), ctx);
    const k = toNum(args[1]!);
    if (k < 1) return formulaError('#NUM!');
    return values[largest ? values.length - Math.ceil(k) : Math.floor(k) - 1] ?? formulaError('#NUM!');
  }];
}

/** RANK (§18.17.7.269). A tie takes the first position, or with `average`
 *  the mean of the positions it covers. */
function rank(average: boolean): FormulaFunction {
  return [2, 3, 2, (args, ctx) => {
    const x = toNum(args[0]!);
    const up = args.length > 2 && toNum(args[2]!) !== 0;
    let equal = 0;
    let before = 0;
    for (const v of numbersOf([args[1]!], ctx)) {
      if (v === x) equal++;
      else if (up ? v < x : v > x) before++;
    }
    return equal === 0 ? formulaError('#N/A') : before + 1 + (average ? (equal - 1) / 2 : 0);
  }];
}

/** The value at a 0-based fractional position, by linear interpolation. The
 * position keeps 15 significant digits, as Excel's numbers do: 0.7 of 90
 * steps is the 63rd element, not a point just beside it. */
function interpolate(values: Float64Array, at: number): EvalScalar {
  const position = Number(at.toPrecision(15));
  const i = Math.floor(position);
  if (!(position >= 0 && position <= values.length - 1)) return formulaError('#NUM!');
  return i === position ? values[i]! : values[i]! + (position - i) * (values[i + 1]! - values[i]!);
}

/** PERCENTILE and QUARTILE (§18.17.7.248/264) and their `.EXC` forms, which
 * place the k-th percentile at k(n + 1) instead of k(n - 1) + 1. An empty data
 * set is #NUM! (observed in a PDF export). */
function quantile(quartile: boolean, exclusive = false): FormulaFunction {
  return [2, 2, 1, (args, ctx) => {
    const values = ascending(numbersOf([args[0]!], ctx), ctx);
    const k = toNum(args[1]!);
    const p = quartile ? Math.trunc(k) / 4 : k;
    return interpolate(values, exclusive ? p * (values.length + 1) - 1 : p * (values.length - 1));
  }];
}

/** VAR and STDEV of a sample (n - 1) or, with `population`, of n values. */
function spread(population: boolean, root: boolean): FormulaFunction {
  return [1, 255, -1, (args, ctx, isReference) => {
    const values = dataOf(args, ctx, isReference);
    const n = population ? values.length : values.length - 1;
    if (n < 1) return formulaError('#DIV/0!');
    const mean = values.reduce((a, b) => a + b, 0) / values.length;
    const variance = values.reduce((sum, v) => sum + (v - mean) ** 2, 0) / n;
    return root ? Math.sqrt(variance) : variance;
  }];
}

const RANK = rank(false);
const PERCENTILE = quantile(false);
const QUARTILE = quantile(true);
const STDEV = spread(false, true);
const STDEVP = spread(true, true);
const VAR = spread(false, false);
const VARP = spread(true, false);

export const STATISTICAL_FUNCTIONS: Readonly<Record<string, FormulaFunction>> = {
  SUMPRODUCT: [1, 255, -1, sumProduct],
  LARGE: kth(true),
  SMALL: kth(false),
  RANK, 'RANK.EQ': RANK, 'RANK.AVG': rank(true),
  MEDIAN: [1, 255, -1, (args, ctx, isReference) => {
    const values = ascending(dataOf(args, ctx, isReference), ctx);
    return interpolate(values, (values.length - 1) / 2);
  }],
  PERCENTILE, 'PERCENTILE.INC': PERCENTILE, 'PERCENTILE.EXC': quantile(false, true),
  QUARTILE, 'QUARTILE.INC': QUARTILE, 'QUARTILE.EXC': quantile(true, true),
  STDEV, 'STDEV.S': STDEV, STDEVP, 'STDEV.P': STDEVP, VAR, 'VAR.S': VAR, VARP, 'VAR.P': VARP,
};
