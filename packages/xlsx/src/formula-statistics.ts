import {
  EvalArray, evalArray, type EvalScalar, type EvalValue, filled, formulaError, FormulaErrorValue, FormulaFailure,
  type FormulaFunction, MAX_AREA_CELLS, numbersOf, toNum,
} from './formula-values.js';

// SUMPRODUCT, rank and statistical functions of the conditional-formatting
// formula evaluator (ECMA-376 Part 1 §18.17.7).

/** The numbers of a data set. Text, logicals and blanks of an area are
 *  ignored, while a number, logical or numeric text written as an argument
 *  counts (§18.17.7.209 MEDIAN, §18.17.7.299 STDEV). */
function dataOf(args: EvalValue[], isReference: (i: number) => boolean): number[] {
  return args.flatMap((a, i) => (isReference(i) ? numbersOf([a]) : [toNum(a)]));
}

/** The numbers of a data set in ascending order. */
const ascending = (values: number[]) => Float64Array.from(values).sort();

/** SUMPRODUCT (§18.17.7.309): every element that is not a number counts as 0,
 *  and arrays of different dimensions are #VALUE! ([MS-OI29500] 2.1.1006). */
function sumProduct(args: EvalValue[]): EvalScalar {
  const areas = args.map((a) => (a instanceof EvalArray ? a : evalArray([a], 1)));
  const [{ height, cols }] = areas as [EvalArray];
  if (areas.some((a) => a.height !== height || a.cols !== cols)) return formulaError('#VALUE!');
  const rows = Math.max(...areas.map((a) => a.rows));
  if (rows * cols > MAX_AREA_CELLS) throw new FormulaFailure('unsupported');
  const values = areas.map((a) => a.keeping(rows).values);
  let sum = 0;
  for (let i = 0; i < rows * cols; i++) {
    let product = 1;
    for (const v of values) {
      const x = v[i]!;
      if (x instanceof FormulaErrorValue) return x;
      product *= typeof x === 'number' ? x : 0;
    }
    // The last row also stands for the ones left out.
    sum += i < (rows - 1) * cols ? product : product * (1 + height - rows);
  }
  return sum;
}

/** LARGE and SMALL (§18.17.7.189/295). A fractional position selects the next
 *  smaller element (observed in a PDF export; not documented). */
function kth(largest: boolean): FormulaFunction {
  return [2, 2, 1, (args) => {
    const values = ascending(numbersOf([args[0]!]));
    const k = toNum(args[1]!);
    if (k < 1) return formulaError('#NUM!');
    return values[largest ? values.length - Math.ceil(k) : Math.floor(k) - 1] ?? formulaError('#NUM!');
  }];
}

/** RANK (§18.17.7.269). A tie takes the first position, or with `average`
 *  the mean of the positions it covers. */
function rank(average: boolean): FormulaFunction {
  return [2, 3, 2, (args) => {
    const x = toNum(args[0]!);
    const up = args.length > 2 && toNum(args[2]!) !== 0;
    let equal = 0;
    let before = 0;
    for (const v of numbersOf([args[1]!])) {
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
 * set, and a probability outside 0 to 1 whatever the size of the set, is #NUM!
 * (§18.17.7.248; observed in a PDF export). */
function quantile(quartile: boolean, exclusive = false): FormulaFunction {
  return [2, 2, 1, (args) => {
    const values = ascending(numbersOf([args[0]!]));
    const k = toNum(args[1]!);
    const p = quartile ? Math.trunc(k) / 4 : k;
    if (p < 0 || p > 1) return formulaError('#NUM!');
    return interpolate(values, exclusive ? p * (values.length + 1) - 1 : p * (values.length - 1));
  }];
}

/** VAR and STDEV of a sample (n - 1) or, with `population`, of n values. */
function spread(population: boolean, root: boolean): FormulaFunction {
  return [1, 255, -1, (args, _, isReference) => {
    const values = dataOf(args, isReference);
    const n = population ? values.length : values.length - 1;
    if (n < 1) return formulaError('#DIV/0!');
    const mean = values.reduce((a, b) => a + b, 0) / values.length;
    const variance = values.reduce((sum, v) => sum + (v - mean) ** 2, 0) / n;
    return root ? Math.sqrt(variance) : variance;
  }];
}

/** MODE (§18.17.7.217): of the numbers that occur most often, and more than once,
 *  the one that comes first. */
const MODE: FormulaFunction = [1, 255, -1, (args, _, isReference) => {
  const counts = new Map<number, number>();
  for (const v of dataOf(args, isReference)) counts.set(v, (counts.get(v) ?? 0) + 1);
  let most = 1;
  let mode: EvalScalar = formulaError('#N/A');
  for (const [v, n] of counts) if (n > most) { most = n; mode = v; }
  return mode;
}];

/** PERCENTRANK (§18.17.7.249; Microsoft's function pages) and its `.EXC` form:
 *  the inverse of `quantile`, cut off after `digits` digits. */
function percentRank(exclusive: boolean): FormulaFunction {
  return [2, 3, 1, (args) => {
    const values = ascending(numbersOf([args[0]!]));
    const x = toNum(args[1]!);
    const digits = args.length > 2 ? Math.trunc(toNum(args[2]!)) : 3;
    const n = values.length;
    if (!n || digits < 1) return formulaError('#NUM!');
    // [MS-OI29500] for §18.17.7.249.
    if (digits > 308) return formulaError('#DIV/0!');
    if (!(x >= values[0]! && x <= values[n - 1]!)) return formulaError('#N/A');
    const i = values.findIndex((v) => v >= x);
    const position = values[i] === x ? i : i - (values[i]! - x) / (values[i]! - values[i - 1]!);
    const share = exclusive ? (position + 1) / (n + 1) : n === 1 ? 1 : position / (n - 1);
    // No number has more digits.
    const scale = 10 ** Math.min(digits, 15);
    return Math.floor(Number((share * scale).toPrecision(15))) / scale;
  }];
}

/** A mean or a deviation, or #NUM! for a data set it is not defined for. */
function summary(f: (values: number[], mean: number) => number, positive = false): FormulaFunction {
  return [1, 255, -1, (args, _, isReference) => {
    const values = dataOf(args, isReference);
    if (!values.length || (positive && values.some((v) => v <= 0))) return formulaError('#NUM!');
    return f(values, sum(values) / values.length);
  }];
}
const sum = (values: number[]) => values.reduce((a, b) => a + b, 0);

/** AVERAGEA, MAXA and MINA (§18.17.7.17/207/213): a text of an area counts as 0 and
 *  a logical as 0 or 1. */
function withTexts(f: (values: number[]) => EvalScalar): FormulaFunction {
  return [1, 255, -1, (args, _, isReference) => f(args.flatMap((a, i) => (isReference(i)
    ? filled(a).filter((v) => v !== null).map((v) => (typeof v === 'string' ? 0 : toNum(v))) : [toNum(a)])))];
}

const RANK = rank(false);
const PERCENTRANK = percentRank(false);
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
  MEDIAN: [1, 255, -1, (args, _, isReference) => {
    const values = ascending(dataOf(args, isReference));
    return interpolate(values, (values.length - 1) / 2);
  }],
  PERCENTILE, 'PERCENTILE.INC': PERCENTILE, 'PERCENTILE.EXC': quantile(false, true),
  QUARTILE, 'QUARTILE.INC': QUARTILE, 'QUARTILE.EXC': quantile(true, true),
  PERCENTRANK, 'PERCENTRANK.INC': PERCENTRANK, 'PERCENTRANK.EXC': percentRank(true),
  MODE, 'MODE.SNGL': MODE,
  GEOMEAN: summary((values) => Math.exp(sum(values.map(Math.log)) / values.length), true),
  HARMEAN: summary((values) => values.length / sum(values.map((v) => 1 / v)), true),
  AVEDEV: summary((values, mean) => sum(values.map((v) => Math.abs(v - mean))) / values.length),
  DEVSQ: summary((values, mean) => sum(values.map((v) => (v - mean) ** 2))),
  // §18.17.7.338: half of the share is left out at each end.
  TRIMMEAN: [2, 2, 1, (args) => {
    const values = ascending(numbersOf([args[0]!]));
    const share = toNum(args[1]!);
    if (!values.length || share < 0 || share >= 1) return formulaError('#NUM!');
    const cut = Math.floor(Number((values.length * share).toPrecision(15)) / 2);
    return sum([...values.subarray(cut, values.length - cut)]) / (values.length - 2 * cut);
  }],
  AVERAGEA: withTexts((values) => (values.length ? sum(values) / values.length : formulaError('#DIV/0!'))),
  MAXA: withTexts((values) => (values.length ? values.reduce((a, b) => Math.max(a, b)) : 0)),
  MINA: withTexts((values) => (values.length ? values.reduce((a, b) => Math.min(a, b)) : 0)),
  STDEV, 'STDEV.S': STDEV, STDEVP, 'STDEV.P': STDEVP, VAR, 'VAR.S': VAR, VARP, 'VAR.P': VARP,
};
