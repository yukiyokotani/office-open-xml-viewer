import type { Cell, DefinedName } from './types.js';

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
  definedNames: ReadonlyMap<string, DefinedName>;
  /** Recursion guard for nested defined-name resolution. */
  depth: number;
  /** Work budget shared by every evaluation of one render pass; see
   *  `FormulaWorkBudget`. Absent: each call gets its own budget. */
  budget?: FormulaWorkBudget;
  /** The sheet's own name: a reference qualified with it is a plain one, and
   *  one qualified with another sheet is unsupported. Absent: not checked. */
  sheetName?: string;
}

/** Library resource policy, not an Excel limit (#1547): the evaluation work
 * a render pass may spend on CF formulas. Every formula node, cell read, text
 * character scanned and wildcard step costs one unit. Each check is a
 * decrement, so a supported formula pays no measurable per-cell overhead,
 * while adversarial input (many rules over large ranges, wildcard patterns
 * over long text) cannot stall rendering: once the pass budget is spent, the
 * evaluation in progress and every later one in the pass is `unsupported`,
 * so those rules neither format nor stop lower rules. The renderer resets the
 * budget at the start of each pass (`beginCfPass`), so a given viewport
 * always renders the same way. 2^26 units take a few seconds at most:
 * far beyond an ordinary viewport (2,000 cells each counting a 4,096-cell
 * range spend 2^23), so the budget only stops pathological input. Whole-sheet
 * sweeps (row auto-fit, Find) start a pass per cell instead; the work the
 * evaluator adds beyond the previous one (wildcards, folding) is bounded
 * linearly per evaluation (see wildcardStepLimit), so a sweep costs the same
 * order as before.
 */
export interface FormulaWorkBudget { remaining: number }
export const FORMULA_PASS_WORK_UNITS = 1 << 26;

export function createFormulaWorkBudget(units = FORMULA_PASS_WORK_UNITS): FormulaWorkBudget {
  return { remaining: units };
}

/** Debits `units` of work; an exhausted budget leaves the formula unsupported. */
export function spend(ctx: EvalCtx, units: number): void {
  const budget = ctx.budget!;
  budget.remaining -= units;
  if (budget.remaining < 0) throw new FormulaFailure('unsupported');
}

/** An ECMA-376 §18.17 error value (`#DIV/0!`, `#N/A`, …), from an error
 *  literal, a cell's cached error or a function/operator domain failure. It
 *  is a value, so IFERROR and the IS* functions can inspect it; every other
 *  consumer coerces through `toNum`/`toBool`/`toStr`, which propagate it. */
export class FormulaErrorValue {
  constructor(readonly code: string) {}
}

export type EvalScalar = number | boolean | string | null | FormulaErrorValue;
export interface ValueIndex {
  /** By number, or by folded text. */
  entries: Map<number | string, { first: number; count: number }>;
  /** Some text may be read as a number, or has no established case fold.
   *  A criterion then decides cell by cell. */
  numberLike: boolean;
  unfoldable: boolean;
}

/** A rectangle of values in row-major order, `cols` wide. `more` counts the
 * rows a whole-column reference leaves out: every one of them is blank and is
 * represented by the last row kept, so an element-wise result represents them
 * the same way. */
export interface EvalArray extends Array<EvalScalar> {
  cols: number;
  more: number;
  /** Equality indexes by vector; present on an area the sheet store keeps. */
  indexes?: Map<string, ValueIndex>;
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
  | { kind: FailureKind };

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
  return Object.assign(values, { cols, more });
}

/** Whether `v` has more than one element: a 1x1 area behaves as its cell. */
export function isMulti(v: EvalValue): v is EvalArray {
  return Array.isArray(v) && v.length > 1;
}

// Library resource policy, not an Excel limit: the elements one element-wise
// result, or one range read for a single cell, may have. A larger one is
// unsupported rather than truncated, because a partial range silently changes
// COUNTIF/SUM/... results.
export const MAX_RANGE_CELLS = 4096;

/** Applies a scalar function to its arguments element by element. A
 * conditional-formatting formula is an array formula, so an operator or a
 * scalar argument that receives an area yields an array: a single row or
 * column extends to the other operand's size, and a position outside a
 * larger-than-one operand is #N/A. An element's error stays in that element. */
export function broadcast(args: EvalValue[], ctx: EvalCtx, f: (values: EvalScalar[]) => EvalScalar): EvalValue {
  let rows = 1;
  let cols = 1;
  let more = 0;
  for (const a of args) {
    if (!isMulti(a)) continue;
    const height = a.length / a.cols;
    if (height > 1) {
      if (rows > 1 && more !== a.more) throw new FormulaFailure('unsupported');
      more = a.more;
    }
    rows = Math.max(rows, height);
    cols = Math.max(cols, a.cols);
  }
  if (rows * cols > MAX_RANGE_CELLS) throw new FormulaFailure('unsupported');
  spend(ctx, rows * cols);
  const out: EvalScalar[] = [];
  // One argument list serves every element: this loop is the hot path of
  // SUMPRODUCT rules, and `f` never keeps it.
  const values = args.map(toScalar);
  const areas = args.flatMap((a, i) => (isMulti(a) ? [{ a, i, row: a.length === a.cols ? 0 : a.cols, col: a.cols === 1 ? 0 : 1 }] : []));
  for (let r = 0; r < rows; r++) {
    for (let c = 0; c < cols; c++) {
      for (const { a, i, row, col } of areas) {
        const at = r * row + c * col;
        values[i] = at < a.length && c * col < a.cols ? a[at]! : formulaError('#N/A');
      }
      try {
        out.push(f(values));
      } catch (error) {
        out.push(errorOf(error));
        spend(ctx, 8); // a raised error costs about that many plain elements
      }
    }
  }
  return out.length === 1 ? out[0]! : evalArray(out, cols, more);
}

/** Runs an evaluation step, turning a raised Excel error into its value;
 *  library admission and programming failures remain exceptions. */
export function errorValue<T>(step: () => T): T | FormulaErrorValue {
  try {
    return step();
  } catch (error) {
    return errorOf(error);
  }
}

function errorOf(error: unknown): FormulaErrorValue {
  if (error instanceof FormulaFailure && error.kind === 'error') return formulaError(error.code ?? '#VALUE!');
  throw error;
}

/** The elements of a value, charged to the budget when the value is an area
 * the sheet store keeps. The rows a whole-column area leaves out repeat its
 * last one: a value there would have to be counted that often, so only blanks
 * are accepted, or with `zeros` anything that adds nothing to the result. */
export function flatten(v: EvalValue, ctx: EvalCtx, zeros = false): EvalScalar[] {
  if (!Array.isArray(v)) return [v];
  if (v.indexes) spend(ctx, v.length);
  if (v.more && v.slice(-v.cols).some((x) => (zeros ? x : x !== null))) throw new FormulaFailure('unsupported');
  return v;
}

/** The value of a scalar position. An array there takes its first element, as
 *  Excel does with the array result of a conditional-formatting formula. */
export function toScalar(v: EvalValue): EvalScalar {
  return Array.isArray(v) ? v[0]! : v;
}

/** A scalar argument that has no array form here. An area with one cell
 * retains its blank or error; a larger area is unsupported. */
export function singleCellValue(v: EvalValue): EvalScalar {
  if (!Array.isArray(v)) return v;
  if (v.length !== 1) throw new FormulaFailure('unsupported');
  return v[0];
}

/** Scalar value of an operand, propagating an error value (the operators
 *  and the functions modeled here return the first error operand). */
export function operand(v: EvalValue): PlainScalar {
  const s = toScalar(v);
  if (s instanceof FormulaErrorValue) throw new FormulaFailure('error', s.code);
  return s;
}

/** SUM/MIN/MAX/AVERAGE/AND/OR propagate an error anywhere in their
 *  arguments, including inside a referenced range. */
export function flattenPropagatingErrors(args: EvalValue[], ctx: EvalCtx, zeros = false): PlainScalar[] {
  return args.flatMap(a => flatten(a, ctx, zeros)).map(v => operand(v));
}

/** The numbers among the arguments' elements; the first error propagates. */
export function numbersOf(args: EvalValue[], ctx: EvalCtx, zeros = false): number[] {
  return flattenPropagatingErrors(args, ctx, zeros).filter(v => typeof v === 'number') as number[];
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
  const s = operand(v);
  if (typeof s === 'number') {
    // §18.17.2.6 numbers are real numbers. An IEEE Infinity or NaN can only
    // come from an overflowed or undefined intermediate result, which §18.17.3
    // classifies as #NUM!. This also guards cached/range operands and chain
    // accumulators when numeric coercion is required.
    if (!Number.isFinite(s)) throw new FormulaFailure('error', '#NUM!');
    return s;
  }
  if (typeof s === 'boolean') return s ? 1 : 0;
  if (s == null) return 0;
  // §18.17.3 #VALUE!: text is an incompatible operand unless converted.
  const n = parseNumericText(s);
  if (n === null) throw new FormulaFailure('error', '#VALUE!');
  return n;
}

/** Library policy, not an Excel rule: §18.17.2.6 leaves text-to-number
 * conversion implementation-defined. Only the locale-independent §18.17.2.1
 * numeric-constant spelling converts, with an optional sign and surrounding
 * U+0020 spaces; underflow reads as 0, as the literal tokenizer does. Other
 * spellings Excel may convert through locale or number formats (percent,
 * currency, grouping, dates, times) fail as #VALUE!, as does a numeric
 * prefix ("1x") or overflow, rather than as a guess. */
export function parseNumericText(s: string): number | null {
  if (!/^ *[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)? *$/u.test(s)) return null;
  const n = Number(s);
  return Number.isFinite(n) ? n : null;
}

// Excel also accepts a trailing percent for these four functions. Formatted
// numeric text outside this grammar can depend on the workbook locale.
export function extendedNumber(value: EvalValue, parity = false): number {
  const v = operand(singleCellValue(value));
  if (typeof v === 'boolean') throw new FormulaFailure('unsupported');
  if (typeof v !== 'string') return toNum(v);
  let end = v.length;
  while (end > 0 && v[end - 1] === ' ') end--;
  const percent = v[end - 1] === '%';
  if (percent && v[end - 2] === ' ') throw new FormulaFailure('unsupported');
  const number = parseNumericText(percent ? v.slice(0, end - 1) : v);
  if (number !== null) return percent ? number / 100 : number;
  // ISEVEN/ISODD document #VALUE! for nonnumeric text. Leave possible
  // dates, currencies and localized number formats to Excel.
  if (parity && /^ *[A-Za-z]+ *$/u.test(v)) throw new FormulaFailure('error', '#VALUE!');
  throw new FormulaFailure('unsupported');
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
  const rounded = Number(n.toPrecision(15));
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
export function applyCmp(op: string, a: PlainScalar, b: PlainScalar, ctx: EvalCtx): boolean {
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
    spend(ctx, a.length + t.length);
    if (op === '=' || op === '<>') return textEquals(a, t) === (op === '=');
    // Empty text precedes any other.
    order = a && t ? textOrder(a, t) : a.length - t.length;
  } else {
    const x = Number(a);
    const y = Number(b);
    // An unordered (NaN) intermediate equals nothing, as before.
    if (Number.isNaN(x) || Number.isNaN(y)) return op === '<>';
    order = x < y ? -1 : x > y ? 1 : 0;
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

/** Text with case differences removed, for case-insensitive equality and
 * wildcard matching. Microsoft documents that text comparisons ignore case
 * but not which Unicode case mapping Excel applies. ASCII folds A–Z. Other
 * text folds only where the mapping is one-to-one and length-preserving (so
 * character positions are unchanged) and both case round trips are stable;
 * otherwise (ß, dotless ı, final sigma, ligatures, …) it is unsupported.
 * Width, kana and diacritic differences are not folded, as before; whether
 * Excel folds them is not documented. */
export function foldText(s: string): string {
  // For ASCII text the native lowering is exactly the A–Z fold.
  if (ASCII_TEXT.test(s)) return s.toLowerCase();
  const lower = s.toLowerCase();
  const upper = s.toUpperCase();
  // Both round trips: upper→lower rejects a lowercase letter that is not its
  // uppercase partner's lowering (long s), lower→upper rejects a compatibility
  // capital that shares a lowering with another letter (Kelvin sign, Ohm sign).
  if (lower.length !== s.length || upper.length !== s.length || upper.toLowerCase() !== lower
    || lower.toUpperCase() !== upper || CONTEXTUAL_CASE.test(s)) {
    throw new FormulaFailure('unsupported');
  }
  return lower;
}

export function textEquals(a: string, b: string): boolean {
  return a === b || foldText(a) === foldText(b);
}

const ORDERABLE_TEXT = /^[A-Za-z0-9]*$/u;

/** Case-insensitive text order. Microsoft's sort-order documentation places
 * digits before letters, and space and punctuation between them, which code
 * unit order does not reproduce. Only text of ASCII letters and digits, whose
 * order the documentation and code units agree on once case is folded, is
 * ordered; any other text is unsupported. */
export function textOrder(a: string, b: string): number {
  const x = orderKey(a);
  const y = orderKey(b);
  return x < y ? -1 : x > y ? 1 : 0;
}

/** The folded key text is ordered by, or unsupported outside [A-Za-z0-9]. */
export function orderKey(s: string): string {
  if (!ORDERABLE_TEXT.test(s)) throw new FormulaFailure('unsupported');
  // Validated ASCII: the native lowering is exactly the A–Z fold.
  return s.toLowerCase();
}

/** A wildcard operand compiled once per criterion: `kinds` holds 0 for a
 * literal code unit (in `units`, case-folded), 1 for `?` and 2 for `*`. A
 * literal operand (no unescaped wildcard) is returned as its folded text.
 * A tilde before any other character, or at the end, is not documented and
 * is unsupported. */
interface WildcardPattern { units: string; kinds: Uint8Array; single: boolean }

const WILDCARD_SYNTAX = /[*?~]/u;

export function compilePattern(operand: string): WildcardPattern | string {
  const folded = foldText(operand);
  // A literal operand needs no wildcard state.
  if (!WILDCARD_SYNTAX.test(folded)) return folded;
  let units = '';
  const kinds = new Uint8Array(folded.length);
  let k = 0;
  let wild = false;
  let single = false;
  for (let i = 0; i < folded.length; i++) {
    const c = folded[i]!;
    if (c === '~') {
      const next = folded[i + 1];
      if (next !== '*' && next !== '?' && next !== '~') throw new FormulaFailure('unsupported');
      units += next; kinds[k++] = 0; i++;
    } else if (c === '*' && k > 0 && kinds[k - 1] === 2) {
      // Consecutive stars match what one star does.
    } else if (c === '*' || c === '?') {
      units += ' '; kinds[k++] = c === '*' ? 2 : 1; wild = true;
      if (c === '?') single = true;
    } else {
      units += c; kinds[k++] = 0;
    }
  }
  return wild ? { units, kinds: kinds.subarray(0, k), single } : units;
}

const SURROGATE = /[\ud800-\udfff]/;

/** `?` is one character; whether a character outside the BMP is one or two
 * (Compatibility Version 2) is not settled here. Checked once per text. */
export function checkSingleWildcard(pattern: WildcardPattern, text: string): void {
  if (pattern.single && SURROGATE.test(text)) throw new FormulaFailure('unsupported');
}

/** Whether `pattern` matches `text` (already folded) from `from` to the end,
 * or, with `prefix`, any text starting at `from` (SEARCH). Greedy matching
 * with backtracking to the last `*`; every step is debited from the budget. */
export function wildcardMatch(pattern: WildcardPattern, text: string, from: number, prefix: boolean, ctx: EvalCtx): boolean {
  const { units, kinds } = pattern;
  const n = kinds.length;
  const limit = wildcardStepLimit(text.length - from, n, ctx);
  let steps = limit;
  let p = 0;
  let t = from;
  let star = -1;
  let mark = 0;
  while (true) {
    if (prefix && p === n) break;
    if (t === text.length) break;
    if (--steps < 0) {
      spend(ctx, limit);
      throw new FormulaFailure('unsupported');
    }
    const k = p < n ? kinds[p] : -1;
    if (k === 1 || (k === 0 && units[p] === text[t])) { p++; t++; }
    else if (k === 2) { star = p++; mark = t; }
    else if (star >= 0) { p = star + 1; t = ++mark; }
    else { p = -1; break; }
  }
  spend(ctx, limit - steps + 1);
  if (p < 0) return false;
  if (prefix && p === n) return true;
  while (p < n && kinds[p] === 2) p++;
  return p === n;
}

/** Library resource policy (#1547): one wildcard match may take a small
 * multiple of its text and pattern length. Main compared criteria and SEARCH
 * needles literally, in linear time; a pattern whose backtracking needs more
 * (`a*a*a*…b` over long text) is unsupported rather than quadratic, so every
 * evaluation, including whole-sheet sweeps, costs the same order as before. */
/** The steps one wildcard scan or match may take: linear in its input, and
 * never more than the pass budget has left, so the loop stops before it
 * could overrun the budget it is then charged to. */
export function wildcardStepLimit(textLength: number, patternLength: number, ctx: EvalCtx): number {
  return Math.max(0, Math.min(16 * (textLength + patternLength) + 256, ctx.budget!.remaining));
}

/** Equality of a text cell with a text operand (`=`, `<>` or no operator). */
export function textOperandMatch(pattern: WildcardPattern | string, text: string, ctx: EvalCtx): boolean {
  spend(ctx, text.length);
  const folded = foldText(text);
  if (typeof pattern === 'string') return folded === pattern;
  checkSingleWildcard(pattern, folded);
  return wildcardMatch(pattern, folded, 0, false, ctx);
}

// ── Text that may be a number ──────────────────────────────────────────────

// Library policy: text that Excel might read as a number in some locale
// (separators, currency, percent, dates, times, exponents) is not compared
// as either a number or a text without Excel evidence.
const NUMBER_LIKE_CHARS = /^[\s\d.,:/+\-%$¥€£()eE]*$/u;
const DIGIT = /\d/u;

export function isNumberLikeText(s: string): boolean {
  return NUMBER_LIKE_CHARS.test(s) && DIGIT.test(s);
}

// Library resource bound, not an Excel rule: a cell text is classified from
// at most this many characters at each end, and charged that bounded scan
// on every evaluation (no cache, so the charge never depends on earlier
// passes). A longer text whose ends could both belong to a number is
// unsupported: whether Excel reads such text as a number is not documented.
const NUMBER_LIKE_SCAN = 32;

/** Whether a cell text may be read as a number (see isNumberLikeText). */
export function cellTextIsNumberLike(s: string, ctx: EvalCtx): boolean {
  if (s.length <= 2 * NUMBER_LIKE_SCAN) {
    spend(ctx, s.length);
    return isNumberLikeText(s);
  }
  spend(ctx, 2 * NUMBER_LIKE_SCAN);
  if (!NUMBER_LIKE_CHARS.test(s.slice(0, NUMBER_LIKE_SCAN))) return false;
  if (!NUMBER_LIKE_CHARS.test(s.slice(-NUMBER_LIKE_SCAN))) return false;
  throw new FormulaFailure('unsupported');
}
