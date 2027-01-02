import {
  dataOf, EvalArray, filled, numberOf, settled, shown,
  type EvalScalar, formulaError, FormulaErrorValue, type FormulaFunction, toNum, toScalar,
} from './formula-values.js';

// Rounding, arithmetic and information functions of the conditional-formatting
// formula evaluator beyond those of formula.ts (ECMA-376 Part 1 §18.17.7;
// Microsoft's function pages for those that Excel added later).

/** CEILING.MATH and FLOOR.MATH: the next multiple of a step, whatever its sign,
 * and for a negative number the one on the other side if `mirrored`. An empty
 * argument is the default, as measured in Excel. */
const multiple = (round: (n: number) => number): FormulaFunction => [1, 3, 0, (args, _, isReference) => {
  const [n, step = 1, mirrored] = args.map((v, i) => (v === null && !isReference(i) ? undefined : toNum(v))) as [number?, number?, number?];
  const size = Math.abs(step);
  const sign = n! < 0 && mirrored ? -1 : 1;
  return size && sign * round(settled(sign * (n ?? 0) / size)) * size;
}];

const numbers = (f: (n: number[]) => EvalScalar): FormulaFunction => [1, 255, -1, (args, _, isReference) => f(dataOf(args, isReference, true))];
const sum = (all: number[]) => all.reduce((a, b) => a + b, 0);

export const MATH_FUNCTIONS: Readonly<Record<string, FormulaFunction>> = {
  'CEILING.MATH': multiple(Math.ceil),
  'FLOOR.MATH': multiple(Math.floor),
  // The signs have to agree. Microsoft's page: MROUND(6.05,0.1) is 6.0. Measured in
  // Excel too, where 0.35 gives 0.4: the quotients are just under 60.5 and 3.5, and
  // only the fraction of the second is a half at 15 digits.
  MROUND: [2, 2, 0, (args) => {
    const [n, step] = args.map(toNum) as [number, number];
    const quotient = step && n / step;
    const whole = Math.floor(quotient);
    return n * step < 0 ? formulaError('#NUM!') : (whole + Number(shown(quotient - whole) >= 0.5)) * step;
  }],
  // Measured in Excel: 0.3/0.1, which is just under 3, gives 2.
  QUOTIENT: [2, 2, 0, (args) => {
    const [n, d] = args.map(toNum) as [number, number];
    return d ? Math.trunc(n / d) : formulaError('#DIV/0!');
  }],
  // No number at all gives 0, but AVERAGE has none to divide by.
  SUM: numbers(sum),
  PRODUCT: numbers((all) => (all.length ? all.reduce((a, b) => a * b) : 0)),
  MIN: numbers((all) => all.reduce((a, b) => Math.min(a, b), Infinity) % Infinity || 0),
  MAX: numbers((all) => all.reduce((a, b) => Math.max(a, b), -Infinity) % Infinity || 0),
  AVERAGE: [1, 255, -1, (args, _, isReference) => {
    const all = dataOf(args, isReference);
    return all.length ? sum(all) / all.length : formulaError('#DIV/0!');
  }],
  // Of the arguments that are no reference, the texts of numbers count too.
  COUNT: [1, 255, -1, (args, _, isReference) => args.flatMap((a, i) => (isReference(i) ? filled(a) : [numberOf(toScalar(a))]))
    .filter((v) => typeof v === 'number').length],
  // §18.17.7.334: an area with more than one cell is an array.
  TYPE: [1, 1, 1, ([v]) => {
    if (v instanceof EvalArray && v.length > 1) return 64;
    const x = toScalar(v!);
    return typeof x === 'string' ? 2 : typeof x === 'boolean' ? 4 : x instanceof FormulaErrorValue ? 16 : 1;
  }],
};
