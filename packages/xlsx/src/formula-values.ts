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
  /** The sheet's own name: a reference qualified with it is a plain one, and
   *  one qualified with another sheet is unsupported. Absent: not checked. */
  sheetName?: string;
}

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
  /** Text that may be read as a number in some locale, or has no established
   *  case fold. An equality test over such a row decides element by element. */
  numberLike: number[];
  unfoldable: number[];
  errors: number[];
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

const CLIPPED_AREA_CELLS = 4096;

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
  // §18.17.3 #VALUE!: text is an incompatible operand unless converted.
  return parseNumericText(s) ?? formulaError('#VALUE!');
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

/** The number a criterion or a cell text spells for COUNTIF and its relatives.
 *  Excel keeps 15 significant digits and replaces the further ones with 0
 *  (Microsoft "Excel specifications and limits"), so longer identifiers that
 *  agree in the first 15 are equal there. */
export function criterionNumber(s: string): number | null {
  if (s.length <= 15) return parseNumericText(s);
  let digits = 0;
  return parseNumericText(s.replace(/[eE].*|\d/gsu, (c) => (
    c <= '9' && (digits || c !== '0') && ++digits > 15 ? '0' : c)));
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

const SURROGATE = /[\ud800-\udfff]/;

/** Where `part` first occurs in `text` from `from` on and not after `last`, or
 *  -1. */
function findPart(part: string, text: string, from: number, last: number): number {
  if (!part.includes(ANY)) {
    if (last > from) return text.indexOf(part, from);
    return last === from && text.startsWith(part, from) ? from : -1;
  }
  // `?` is one character; whether a character outside the BMP is one or two
  // (Compatibility Version 2) is not settled here.
  if (SURROGATE.test(text)) throw new FormulaFailure('unsupported');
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

// Library policy: text that Excel might read as a number in some locale
// (separators, currency, percent, dates, times, exponents) is not compared
// as either a number or a text without Excel evidence.
const NUMBER_LIKE_CHARS = /^[\s\d.,:/+\-%$¥€£()eE]*$/u;
const DIGIT = /\d/u;

export function isNumberLikeText(s: string): boolean {
  return NUMBER_LIKE_CHARS.test(s) && DIGIT.test(s);
}

// Library resource bound, not an Excel rule: a cell text is classified from
// at most this many characters at each end. A longer
// text whose ends could both belong to a number is unsupported: whether Excel
// reads such text as a number is not documented.
const NUMBER_LIKE_SCAN = 32;

/** Whether a cell text may be read as a number (see isNumberLikeText). */
export function cellTextIsNumberLike(s: string): boolean {
  if (s.length <= 2 * NUMBER_LIKE_SCAN) return isNumberLikeText(s);
  if (!NUMBER_LIKE_CHARS.test(s.slice(0, NUMBER_LIKE_SCAN))) return false;
  if (!NUMBER_LIKE_CHARS.test(s.slice(-NUMBER_LIKE_SCAN))) return false;
  throw new FormulaFailure('unsupported');
}
