import {
  type EvalScalar, type EvalValue, formulaError, FormulaErrorValue, type FormulaFunction, numbersOf, toNum, toScalar,
} from './formula-values.js';

// Rounding, arithmetic and information functions of the conditional-formatting
// formula evaluator beyond those of formula.ts (ECMA-376 Part 1 §18.17.7;
// Microsoft's function pages for those that Excel added later).

const finite = (n: number): EvalScalar => (Number.isFinite(n) ? n : formulaError('#NUM!'));
const scalar = (min: number, max: number, f: (...n: number[]) => EvalScalar): FormulaFunction => (
  [min, max, 0, (args) => f(...args.map(toNum))]);

/** A multiple of `step`, whatever its sign: up, or with `away` a negative
 *  number away from zero. */
const ceiling = (n: number, step = 1, away = 0): number => {
  const s = Math.abs(step);
  return s === 0 ? 0 : (n < 0 && away ? -Math.ceil(-n / s) : Math.ceil(n / s)) * s;
};
const floor = (n: number, step = 1, toward = 0): number => {
  const s = Math.abs(step);
  return s === 0 ? 0 : (n < 0 && toward ? -Math.floor(-n / s) : Math.floor(n / s)) * s;
};
/** The next even number (or odd one) away from zero. */
const parity = (odd: number) => (n: number) => {
  const size = Math.ceil((Math.abs(n) - odd) / 2) * 2 + odd;
  return n < 0 ? -Math.max(size, odd) : Math.max(size, odd);
};

const numbers = (f: (n: number[]) => EvalScalar): FormulaFunction => [1, 255, -1, (args: EvalValue[]) => f(numbersOf(args))];

const ERRORS = ['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A', '#GETTING_DATA'];
const CEILING_PRECISE = scalar(1, 2, (n, step) => ceiling(n, step));

export const MATH_FUNCTIONS: Readonly<Record<string, FormulaFunction>> = {
  'CEILING.MATH': scalar(1, 3, ceiling),
  'FLOOR.MATH': scalar(1, 3, floor),
  'CEILING.PRECISE': CEILING_PRECISE,
  'ISO.CEILING': CEILING_PRECISE,
  'FLOOR.PRECISE': scalar(1, 2, (n, step) => floor(n, step)),
  EVEN: scalar(1, 1, parity(0)),
  ODD: scalar(1, 1, parity(1)),
  // §18.17.7.219: the signs have to agree.
  MROUND: scalar(2, 2, (n, step) => (n * step < 0 ? formulaError('#NUM!') : step === 0 ? 0 : Math.round(n / step) * step)),
  QUOTIENT: scalar(2, 2, (n, d) => (d === 0 ? formulaError('#DIV/0!') : Math.trunc(n / d))),
  LOG: scalar(1, 2, (n, base = 10) => (n <= 0 || base <= 0 ? formulaError('#NUM!') : base === 1 ? formulaError('#DIV/0!')
    : base === 10 ? Math.log10(n) : Math.log(n) / Math.log(base))),
  // No number at all gives 0.
  PRODUCT: numbers((all) => (all.length ? finite(all.reduce((a, b) => a * b, 1)) : 0)),
  SUMSQ: numbers((all) => finite(all.reduce((a, b) => a + b * b, 0))),
  // §18.17.7.325: an area with more than one cell is an array.
  TYPE: [1, 1, 0, ([v]) => {
    const x = toScalar(v!);
    return typeof x === 'string' ? 2 : typeof x === 'boolean' ? 4 : x instanceof FormulaErrorValue ? 16 : 1;
  }],
  'ERROR.TYPE': [1, 1, 0, ([v]) => {
    const x = toScalar(v!);
    return (x instanceof FormulaErrorValue && ERRORS.indexOf(x.code) + 1) || formulaError('#N/A');
  }],
  STANDARDIZE: scalar(3, 3, (x, mean, deviation) => (deviation <= 0 ? formulaError('#NUM!') : (x - mean) / deviation)),
};
