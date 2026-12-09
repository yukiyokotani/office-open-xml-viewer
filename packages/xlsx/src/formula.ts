import { excelSerialToUtcDate, isExcelDisplayDateSerial, utcDateToExcelSerial } from '@silurus/ooxml-core';
import { ownValue } from '@silurus/ooxml-core/internal/own-key';
import type { Cell, DefinedName } from './types.js';
// OOXML's fixed address grammar bounds belong to lexical reference parsing,
// independently of renderer geometry and its shared layout runtime.
const MAX_WORKSHEET_ROW = 1_048_576;
const MAX_WORKSHEET_COL = 16_384;

// ────────────────────────────────────────────────────────────────
// Formula evaluator (conditional-formatting `expression` rules)
//
// Handles the narrow subset of Excel formulas used by CF expression rules:
// numeric/boolean literals, cell references (A1-style, with $ absolute
// markers), defined-name resolution, comparison/arithmetic operators, error
// values, and the functions listed in `FUNCTION_ARITY`. An expression is
// parsed completely before it is evaluated against cached cell values.
// Formula strings embed relative references that shift based on
// the evaluation cell's offset from an anchor cell:
//   - CF formulas use the top-left of the rule's `sqref` as anchor
//   - Workbook-level defined names are anchored at A1 (row 1, col 1)
// Column letters outside the defined-name anchor case are also shifted by
// the (col - anchorCol) delta; rows similarly. `$` markers pin the coord.
// ────────────────────────────────────────────────────────────────

interface EvalCtx {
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
 * always renders the same way. 2^26 units take on the order of a second:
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
function spend(ctx: EvalCtx, units: number): void {
  const budget = ctx.budget!;
  budget.remaining -= units;
  if (budget.remaining < 0) throw new FormulaFailure('unsupported');
}

/** An ECMA-376 §18.17 error value (`#DIV/0!`, `#N/A`, …), from an error
 *  literal, a cell's cached error or a function/operator domain failure. It
 *  is a value, so IFERROR and the IS* functions can inspect it; every other
 *  consumer coerces through `toNum`/`toBool`/`toStr`, which propagate it. */
class FormulaErrorValue {
  constructor(readonly code: string) {}
}

type EvalScalar = number | boolean | string | null | FormulaErrorValue;
type EvalValue = EvalScalar | EvalScalar[];
type PlainScalar = Exclude<EvalScalar, FormulaErrorValue>;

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

class FormulaFailure extends Error {
  constructor(readonly kind: FailureKind, readonly code?: string) {
    super(`CF formula ${kind}`);
  }
}

/** Flatten nested scalars and arrays to a flat list of scalars. */
function flatten(v: EvalValue): EvalScalar[] {
  return Array.isArray(v) ? v : [v];
}

/** Unwrap an array value to its first scalar element (Excel's intersection
 *  behavior is not modeled; we collapse ranges to the first cell when a
 *  scalar is required). */
function toScalar(v: EvalValue): EvalScalar {
  return Array.isArray(v) ? (v[0] ?? 0) : v;
}

/** A scalar argument of the extended CF functions. An area with one cell
 * retains its blank or error. A larger area needs intersection/array
 * semantics that this evaluator does not model (§18.17.2.4). */
function singleCellValue(v: EvalValue): EvalScalar {
  if (!Array.isArray(v)) return v;
  if (v.length !== 1) throw new FormulaFailure('unsupported');
  return v[0];
}

/** Scalar value of an operand, propagating an error value (the operators
 *  and the functions modeled here return the first error operand). */
function operand(v: EvalValue): PlainScalar {
  const s = toScalar(v);
  if (s instanceof FormulaErrorValue) throw new FormulaFailure('error', s.code);
  return s;
}

/** SUM/MIN/MAX/AVERAGE/AND/OR propagate an error anywhere in their
 *  arguments, including inside a referenced range. */
function flattenPropagatingErrors(args: EvalValue[]): PlainScalar[] {
  return args.flatMap(flatten).map(v => operand(v));
}

const MAX_DEFINED_NAME_DEPTH = 8;
// Library admission policy, not an Excel grammar limit. Bound recursive
// descent before an untrusted CF expression can exhaust the JS call stack.
// The budget covers grouping, unary operators and defined-name expansion,
// and therefore also the depth of the tree that `evaluate` walks.
const MAX_FORMULA_PARSE_DEPTH = 128;
// Library resource policy: retain at most 64 Ki UTF-16 source units from
// expanded defined-name bodies per CF expression. A depth guard alone does
// not bound a branching name graph's exponentially duplicated AST. Debit
// the shared budget before tokenizing each body; reject the entire expression
// instead of truncating its meaning. This does not cap the outer formula.
const MAX_EXPANDED_NAME_SOURCE_UNITS = 64 * 1024;
interface ParseBudget {
  depth: number;
  remainingNameSourceUnits: number;
}

/** The CF match of an already computed evaluation, so a caller that needs
 *  the evaluation kind (for the #1547 diagnostics) does not evaluate twice.
 *  Only a value converts; unsupported, invalid and error results are false. */
export function formulaEvaluationToBool(result: FormulaEvaluation): boolean {
  if (result.kind !== 'value') return false;
  try {
    return toBool(result.value);
  } catch (error) {
    // A range whose first cell is an error value.
    if (error instanceof FormulaFailure) return false;
    throw error;
  }
}

export function evaluateFormula(formula: string, ctx: EvalCtx): FormulaEvaluation {
  try {
    const value = evalFormula(formula, withBudget(ctx));
    if (value instanceof FormulaErrorValue) return { kind: 'error' };
    return { kind: 'value', value };
  } catch (error) {
    if (error instanceof FormulaFailure) return { kind: error.kind };
    // Do not silently misclassify a programming/resource failure as no match.
    throw error;
  }
}

function withBudget(ctx: EvalCtx): EvalCtx {
  return ctx.budget ? ctx : { ...ctx, budget: createFormulaWorkBudget() };
}

// Inspect an Excel error code directly without changing the CF matcher's result
// contract or doing any additional work on its evaluation path.
evaluateFormula.withErrorCode = (formula: string, ctx: EvalCtx) => {
  try {
    const value = evalFormula(formula, withBudget(ctx));
    return value instanceof FormulaErrorValue
      ? { kind: 'error', code: value.code } as const
      : { kind: 'value', value } as const;
  } catch (error) {
    if (error instanceof FormulaFailure) return { kind: error.kind, code: error.code } as const;
    throw error;
  }
};

/** Logical operand (§18.17.2.2: 0 tests FALSE, any other number TRUE; an
 * empty cell is FALSE). Neither ECMA-376 nor Microsoft's documentation says
 * how other text converts to a logical (OASIS OpenFormula §6.3.12 calls it
 * implementation-defined), so only the spellings of the logical constants
 * convert, case-insensitively as the formula grammar reads them; any other
 * text, including a CF formula whose result is text, is unsupported rather
 * than read as TRUE. */
function toBool(v: EvalValue): boolean {
  const s = operand(v);
  if (typeof s === 'boolean') return s;
  if (typeof s === 'number') return s !== 0;
  if (typeof s === 'string') return textLogical(s);
  return false;
}

/** Whether text spells TRUE or FALSE in any case (length-checked first, so
 *  long text is not folded). */
function isLogicalSpelling(s: string): boolean {
  return (s.length === 4 || s.length === 5) && (asciiFold(s) === 'true' || asciiFold(s) === 'false');
}

function textLogical(s: string): boolean {
  if (s.length === 4 && asciiFold(s) === 'true') return true;
  if (s.length === 5 && asciiFold(s) === 'false') return false;
  throw new FormulaFailure('unsupported');
}

/** Number operand for arithmetic, unary operators and number-typed function
 * arguments (§18.17.7: an incompatible argument type is #VALUE!). Each failure
 * is an Excel error value, never a placeholder 0: NOT, a comparison or
 * stopIfTrue could otherwise turn the error into a match. Comparison operands
 * do not use this conversion; see applyCmp. */
function toNum(v: EvalValue): number {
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
function parseNumericText(s: string): number | null {
  if (!/^ *[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)? *$/u.test(s)) return null;
  const n = Number(s);
  return Number.isFinite(n) ? n : null;
}

// Excel also accepts a trailing percent for these four functions. Formatted
// numeric text outside this grammar can depend on the workbook locale.
function extendedNumber(value: EvalValue, parity = false): number {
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

function toStr(v: EvalValue): string {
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

function formulaError(code: string): FormulaErrorValue {
  return new FormulaErrorValue(code);
}

interface Tok {
  kind: 'num' | 'str' | 'op' | 'lparen' | 'rparen' | 'comma' | 'ref' | 'name' | 'bool' | 'colon' | 'error';
  text: string;
  /** For 'ref': pre-parsed reference. */
  ref?: { colAbs: boolean; col: number; rowAbs: boolean; row: number };
}

const OP_CHARS = new Set(['<', '>', '=', '+', '-', '*', '/', '&', '^', '%']);

function tokenize(formula: string): Tok[] {
  const toks: Tok[] = [];
  let i = 0;
  const s = formula;
  while (i < s.length) {
    const c = s[i];
    if (c === ' ' || c === '\t' || c === '\n' || c === '\r') { i++; continue; }
    if (c === '(') { toks.push({ kind: 'lparen', text: c }); i++; continue; }
    if (c === ')') { toks.push({ kind: 'rparen', text: c }); i++; continue; }
    if (c === ',') { toks.push({ kind: 'comma', text: c }); i++; continue; }
    if (c === ':') { toks.push({ kind: 'colon', text: c }); i++; continue; }
    if (c === '"') {
      let j = i + 1; let buf = '';
      while (j < s.length) {
        if (s[j] === '"' && s[j + 1] === '"') { buf += '"'; j += 2; continue; }
        if (s[j] === '"') break;
        buf += s[j]; j++;
      }
      if (j === s.length) throw new FormulaFailure('invalid');
      toks.push({ kind: 'str', text: buf });
      i = j + 1;
      continue;
    }
    if (c === '#') {
      // ECMA-376 §18.17.2 error literals (e.g. `#REF!` left by a deleted
      // reference). Skipping the `#` would read `REF` as an unknown name
      // worth 0 and let the rule match.
      const m = /^#(?:NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|GETTING_DATA)/u.exec(s.slice(i));
      if (!m) throw new FormulaFailure('unsupported');
      toks.push({ kind: 'error', text: m[0] });
      i += m[0].length;
      continue;
    }
    if ((c >= '0' && c <= '9') || (c === '.' && /[0-9]/u.test(s[i + 1] ?? ''))) {
      // §18.17.2.1 numerical-constant: retain decimal/exponent spellings
      // while rejecting adjacent numbers rather than accepting a prefix.
      const m = /^(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?/u.exec(s.slice(i));
      if (!m || !Number.isFinite(Number(m[0]))) throw new FormulaFailure('invalid');
      toks.push({ kind: 'num', text: m[0] });
      i += m[0].length;
      continue;
    }
    if (OP_CHARS.has(c)) {
      // Multi-char operators: <=, >=, <>
      if ((c === '<' || c === '>') && (s[i + 1] === '=' || (c === '<' && s[i + 1] === '>'))) {
        toks.push({ kind: 'op', text: s.slice(i, i + 2) });
        i += 2;
      } else {
        toks.push({ kind: 'op', text: c });
        i++;
      }
      continue;
    }
    // Reference or identifier: may start with $, letters, or letters+digits.
    // Defined names allow letters, digits, '_', '.'; cell refs are
    // `$?[A-Z]+\$?[0-9]+` (case-insensitive) inside the worksheet grid. A
    // name cannot be spelled as a cell reference (§18.2.5, §18.17.5.1), so a
    // spelling inside the grid is a cell and one outside it may be a name.
    // A cell-like spelling directly before '(' is a function name (LOG10).
    if (c === '$' || isIdentStart(c)) {
      let j = i;
      while (j < s.length && (s[j] === '$' || isIdentPart(s[j]))) j++;
      const text = s.slice(i, j);
      i = j;
      const ref = s[i] === '(' ? null : tryParseCellRef(text);
      if (ref) {
        toks.push({ kind: 'ref', text, ref });
      } else {
        const up = text.toUpperCase();
        if ((up === 'TRUE' || up === 'FALSE') && s[i] !== '(') toks.push({ kind: 'bool', text: up });
        else toks.push({ kind: 'name', text });
      }
      continue;
    }
    // Sheet-qualified references, arrays and future syntax are outside this
    // evaluator. Skipping a token would evaluate a different expression.
    throw new FormulaFailure('unsupported');
  }
  return toks;
}

function isIdentStart(c: string): boolean {
  return (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z') || c === '_';
}

function isIdentPart(c: string): boolean {
  return isIdentStart(c) || (c >= '0' && c <= '9') || c === '.';
}

function tryParseCellRef(s: string): { colAbs: boolean; col: number; rowAbs: boolean; row: number } | null {
  // $?[A-Z]+\$?[0-9]+
  let i = 0;
  let colAbs = false, rowAbs = false;
  if (s[i] === '$') { colAbs = true; i++; }
  const colStart = i;
  while (i < s.length && s[i] >= 'A' && s[i].toUpperCase() <= 'Z') {
    if (!(s[i] >= 'A' && s[i] <= 'Z') && !(s[i] >= 'a' && s[i] <= 'z')) break;
    i++;
  }
  if (i === colStart) return null;
  const colLetters = s.slice(colStart, i).toUpperCase();
  if (s[i] === '$') { rowAbs = true; i++; }
  const rowStart = i;
  while (i < s.length && s[i] >= '0' && s[i] <= '9') i++;
  if (i === rowStart) return null;
  if (i !== s.length) return null;
  const rowNum = parseInt(s.slice(rowStart, i), 10);
  let col = 0;
  for (let k = 0; k < colLetters.length; k++) {
    col = col * 26 + (colLetters.charCodeAt(k) - 64);
  }
  // The worksheet grid (MAX_WORKSHEET_ROW x MAX_WORKSHEET_COL) bounds cell
  // references. Outside it the spelling is not a cell (§18.2.5, §18.17.5.1),
  // so `Limit1` resolves as a defined name instead of reading a blank that
  // comparisons would treat as 0.
  if (rowNum < 1 || rowNum > MAX_WORKSHEET_ROW || col > MAX_WORKSHEET_COL) return null;
  return { colAbs, col, rowAbs, row: rowNum };
}

type CellRef = { colAbs: boolean; col: number; rowAbs: boolean; row: number };

// The whole expression is parsed into a tree before anything is evaluated, so
// IF evaluates only the selected branch and IFERROR/IS* observe an error
// value produced anywhere inside their argument (see `callFunc`).
type FormulaNode =
  | { t: 'lit'; v: EvalScalar }
  | { t: 'ref'; ref: CellRef }
  | { t: 'range'; a: CellRef; b: CellRef }
  | { t: 'neg' | 'pos'; e: FormulaNode }
  /** A comparison (not chained: a second comparison operator is unsupported). */
  | { t: 'bin'; op: string; l: FormulaNode; r: FormulaNode }
  /** A left-associative `&`, `+`/`-` or `*`/`/` run, kept flat so evaluation
   *  loops over it instead of recursing once per operator. */
  | { t: 'chain'; first: FormulaNode; rest: { op: string; r: FormulaNode }[] }
  | { t: 'call'; name: string; args: FormulaNode[] }
  /** A workbook defined name; its body anchors relative references at A1. */
  | { t: 'name'; body: FormulaNode };

interface Parser {
  toks: Tok[];
  pos: number;
  budget: ParseBudget;
  names: ReadonlyMap<string, DefinedName>;
  nameDepth: number;
}

// §18.17.2.5: defined names are case-insensitive. The caller keys its map by
// the stored spelling, so resolve through ASCII-folded keys. Folding only
// ASCII is library policy: formula tokens are ASCII here, and Unicode case
// equivalence (e.g. KELVIN SIGN vs "k") is not established. A later case
// variant wins, as an exact duplicate already does in the caller's map and
// in internal-hyperlink name resolution (the existing shadowing policy).
//
// The index is built once per caller-owned map, not per evaluated cell. The
// map is treated as fixed after construction; a size change rebuilds the
// index, and a stale key whose definition was removed fails closed.
interface FoldedNameIndex {
  size: number;
  keys: Map<string, string>;
}
const foldedNameIndexes = new WeakMap<ReadonlyMap<string, DefinedName>, FoldedNameIndex>();

/** ASCII folding shared by defined names and the bounded text-criteria domain. */
function asciiFold(name: string): string {
  return name.replace(/[A-Z]+/gu, (letters) => letters.toLowerCase());
}

function lookupDefinedName(names: ReadonlyMap<string, DefinedName>, spelling: string): DefinedName | undefined {
  let index = foldedNameIndexes.get(names);
  if (!index || index.size !== names.size) {
    const keys = new Map<string, string>();
    for (const key of names.keys()) keys.set(asciiFold(key), key);
    index = { size: names.size, keys };
    foldedNameIndexes.set(names, index);
  }
  const key = index.keys.get(asciiFold(spelling));
  return key === undefined ? undefined : names.get(key);
}

function evalFormula(formula: string, ctx: EvalCtx): EvalValue {
  // Parsing costs the source length; an exhausted pass parses nothing.
  spend(ctx, formula.length + 1);
  return evaluate(parseFormula(formula, ctx.definedNames, ctx.depth,
    { depth: 0, remainingNameSourceUnits: MAX_EXPANDED_NAME_SOURCE_UNITS }), ctx);
}

function parseFormula(
  formula: string,
  names: ReadonlyMap<string, DefinedName>,
  nameDepth: number,
  budget: ParseBudget,
): FormulaNode {
  // The stored grammar is an expression; accept the conventional display '='
  // prefix too, without interpreting a second '=' as an empty operand.
  const source = formula.trim();
  const toks = tokenize(source.startsWith('=') ? source.slice(1) : source);
  const p: Parser = { toks, pos: 0, budget, names, nameDepth };
  const node = parseExpr(p);
  if (p.pos !== toks.length) throw new FormulaFailure('unsupported');
  return node;
}

function peek(p: Parser): Tok | undefined { return p.toks[p.pos]; }
function consume(p: Parser): Tok | undefined { return p.toks[p.pos++]; }

function parseExpr(p: Parser): FormulaNode {
  if (p.budget.depth >= MAX_FORMULA_PARSE_DEPTH) throw new FormulaFailure('unsupported');
  p.budget.depth++;
  try {
    return parseCmp(p);
  } finally {
    p.budget.depth--;
  }
}

function parseCmp(p: Parser): FormulaNode {
  const left = parseConcat(p);
  const t = peek(p);
  if (t && t.kind === 'op' && (t.text === '<' || t.text === '>' || t.text === '<=' || t.text === '>=' || t.text === '=' || t.text === '<>')) {
    consume(p);
    return { t: 'bin', op: t.text, l: left, r: parseConcat(p) };
  }
  return left;
}

function parseChain(p: Parser, ops: readonly string[], parseOperand: (p: Parser) => FormulaNode): FormulaNode {
  const first = parseOperand(p);
  const rest: { op: string; r: FormulaNode }[] = [];
  while (true) {
    const t = peek(p);
    if (!t || t.kind !== 'op' || !ops.includes(t.text)) break;
    consume(p);
    rest.push({ op: t.text, r: parseOperand(p) });
  }
  return rest.length ? { t: 'chain', first, rest } : first;
}

function parseConcat(p: Parser): FormulaNode { return parseChain(p, ['&'], parseAdd); }
function parseAdd(p: Parser): FormulaNode { return parseChain(p, ['+', '-'], parseMul); }
function parseMul(p: Parser): FormulaNode { return parseChain(p, ['*', '/'], parseUnary); }

// §18.17.3: a numeric result outside the representable range is #NUM!.
// Use only for direct arithmetic and the EXP/POWER results below. A blanket
// node-level conversion would misclassify legacy rounding helpers whose
// intermediate can overflow although the mathematical result is finite.
// Correcting those algorithms and aggregate overflow is separate work.
function numericResult(value: number): EvalScalar {
  return Number.isFinite(value) ? value : formulaError('#NUM!');
}

function applyBinary(op: string, a: EvalValue, b: EvalValue, ctx: EvalCtx): EvalValue {
  // Operands are coerced left to right, so the left operand's error wins.
  switch (op) {
    case '&': {
      const text = toStr(a) + toStr(b);
      spend(ctx, text.length);
      return text;
    }
    case '+': return numericResult(toNum(a) + toNum(b));
    case '-': return numericResult(toNum(a) - toNum(b));
    case '*': return numericResult(toNum(a) * toNum(b));
    case '/': {
      const n = toNum(a);
      const d = toNum(b);
      // ECMA-376 §18.17 error values: #DIV/0! is the result of dividing by
      // zero (a blank divisor reads as 0), never a numeric placeholder.
      return d === 0 ? formulaError('#DIV/0!') : numericResult(n / d);
    }
    default:  return applyCmp(op, operand(a), operand(b), ctx);
  }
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
 *   ("1"=1 and TRUE=1 are FALSE). Their order is implementation-defined, so
 *   `<`, `<=`, `>`, `>=` across types are unsupported.
 * Error operands have already propagated (see `operand`). */
function applyCmp(op: string, a: PlainScalar, b: PlainScalar, ctx: EvalCtx): boolean {
  if (a === null && b === null) return op === '=' || op === '<=' || op === '>=';
  // A blank equals empty text, but how it orders against text is not
  // established (the previous evaluator read it as 0 against digit text).
  if ((a === null && typeof b === 'string') || (b === null && typeof a === 'string')) {
    if (op !== '=' && op !== '<>') throw new FormulaFailure('unsupported');
  }
  if (a === null) a = typeof b === 'number' ? 0 : typeof b === 'string' ? '' : false;
  if (b === null) b = typeof a === 'number' ? 0 : typeof a === 'string' ? '' : false;
  let order: number;
  if (typeof a !== typeof b) {
    if (op === '=') return false;
    if (op === '<>') return true;
    throw new FormulaFailure('unsupported');
  }
  if (typeof a === 'string') {
    const t = b as string;
    spend(ctx, a.length + t.length);
    if (op === '=' || op === '<>') return textEquals(a, t) === (op === '=');
    order = textOrder(a, t);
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
 * character positions are unchanged) and lower→upper→lower round-trips;
 * otherwise (ß, dotless ı, final sigma, ligatures, …) it is unsupported.
 * Width, kana and diacritic differences are not folded, as before; whether
 * Excel folds them is not documented. */
function foldText(s: string): string {
  // For ASCII text the native lowering is exactly the A–Z fold.
  if (ASCII_TEXT.test(s)) return s.toLowerCase();
  const lower = s.toLowerCase();
  const upper = s.toUpperCase();
  if (lower.length !== s.length || upper.length !== s.length || upper.toLowerCase() !== lower
    || CONTEXTUAL_CASE.test(s)) {
    throw new FormulaFailure('unsupported');
  }
  return lower;
}

function textEquals(a: string, b: string): boolean {
  return a === b || foldText(a) === foldText(b);
}

const ORDERABLE_TEXT = /^[A-Za-z0-9]*$/u;

/** Case-insensitive text order. Microsoft's sort-order documentation places
 * digits before letters, and space and punctuation between them, which code
 * unit order does not reproduce. Only text of ASCII letters and digits, whose
 * order the documentation and code units agree on once case is folded, is
 * ordered; any other text is unsupported. */
function textOrder(a: string, b: string): number {
  const x = orderKey(a);
  const y = orderKey(b);
  return x < y ? -1 : x > y ? 1 : 0;
}

/** The folded key text is ordered by, or unsupported outside [A-Za-z0-9]. */
function orderKey(s: string): string {
  if (!ORDERABLE_TEXT.test(s)) throw new FormulaFailure('unsupported');
  return asciiFold(s);
}

function parseUnary(p: Parser): FormulaNode {
  if (p.budget.depth >= MAX_FORMULA_PARSE_DEPTH) throw new FormulaFailure('unsupported');
  p.budget.depth++;
  try {
    const t = peek(p);
    if (t && t.kind === 'op' && t.text === '-') { consume(p); return { t: 'neg', e: parseUnary(p) }; }
    if (t && t.kind === 'op' && t.text === '+') { consume(p); return { t: 'pos', e: parseUnary(p) }; }
    return parsePrimary(p);
  } finally {
    p.budget.depth--;
  }
}

function parsePrimary(p: Parser): FormulaNode {
  const t = consume(p);
  if (!t) throw new FormulaFailure('invalid');
  if (t.kind === 'num') return { t: 'lit', v: parseFloat(t.text) };
  if (t.kind === 'str') return { t: 'lit', v: t.text };
  if (t.kind === 'bool') return { t: 'lit', v: t.text === 'TRUE' };
  if (t.kind === 'error') return { t: 'lit', v: formulaError(t.text) };
  if (t.kind === 'lparen') {
    const v = parseExpr(p);
    const next = consume(p);
    if (!next || next.kind !== 'rparen') throw new FormulaFailure('invalid');
    return v;
  }
  if (t.kind === 'ref') {
    // Range: `A1:B5` — resolve as array of cell values.
    if (peek(p)?.kind === 'colon') {
      consume(p);
      const right = consume(p);
      if (right?.kind !== 'ref' || !right.ref) throw new FormulaFailure('invalid');
      return { t: 'range', a: t.ref!, b: right.ref };
    }
    return { t: 'ref', ref: t.ref! };
  }
  if (t.kind === 'name') {
    // Function call: NAME(args)
    if (peek(p)?.kind === 'lparen') {
      consume(p);
      const args: FormulaNode[] = [];
      if (peek(p)?.kind !== 'rparen') {
        args.push(parseExpr(p));
        while (peek(p)?.kind === 'comma') {
          consume(p);
          args.push(parseExpr(p));
        }
      }
      const next = consume(p);
      if (!next || next.kind !== 'rparen') throw new FormulaFailure('invalid');
      const name = functionName(t.text);
      checkArity(name, args.length);
      return { t: 'call', name, args };
    }
    // Library admission is whole-expression, independently of IF's lazy
    // value evaluation: an unsupported name/body cannot be hidden in the
    // branch not taken and then incorrectly suppress another CF rule.
    const dn = lookupDefinedName(p.names, t.text);
    if (!dn || p.nameDepth >= MAX_DEFINED_NAME_DEPTH) throw new FormulaFailure('unsupported');
    if (dn.formula.length > p.budget.remainingNameSourceUnits) throw new FormulaFailure('unsupported');
    p.budget.remainingNameSourceUnits -= dn.formula.length;
    // Strip `SheetName!` prefix if present; keep just the ref body.
    return { t: 'name', body: parseFormula(stripSheetPrefix(dn.formula), p.names, p.nameDepth + 1, p.budget) };
  }
  throw new FormulaFailure('invalid');
}

function evaluate(n: FormulaNode, ctx: EvalCtx): EvalValue {
  try {
    return evaluateNode(n, ctx);
  } catch (error) {
    // Excel errors are values at every expression boundary, including a
    // compound operator expression. ISNUMBER/COUNT must inspect them just
    // as they inspect a cached error cell. Only operand coercion propagates
    // them; library admission and programming failures remain exceptions.
    if (error instanceof FormulaFailure && error.kind === 'error') {
      return formulaError(error.code ?? '#VALUE!');
    }
    throw error;
  }
}

function evaluateNode(n: FormulaNode, ctx: EvalCtx): EvalValue {
  spend(ctx, 1);
  switch (n.t) {
    case 'lit': return n.v;
    case 'ref': return resolveRef(n.ref, ctx);
    case 'range': return resolveRange(n.a, n.b, ctx);
    case 'neg': return -toNum(evaluate(n.e, ctx));
    case 'pos': return toNum(evaluate(n.e, ctx));
    case 'bin': return applyBinary(n.op, evaluate(n.l, ctx), evaluate(n.r, ctx), ctx);
    case 'chain': {
      let acc = evaluate(n.first, ctx);
      for (const { op, r } of n.rest) acc = applyBinary(op, acc, evaluate(r, ctx), ctx);
      return acc;
    }
    case 'call': return callFunc(n.name, n.args, ctx);
    // Workbook-level defined names anchor at A1 for relative-ref shifts.
    case 'name': return evaluate(n.body, { ...ctx, anchorRow: 1, anchorCol: 1 });
  }
}

// Argument counts of the supported functions, from their signatures in
// ECMA-376 Part 1 §18.17.7 (IFS and CONCAT are later Excel functions with the
// same documented form). A call outside them is not a valid formula, so it is
// invalid rather than evaluated with a missing argument read as blank (which
// made NOT() TRUE). The 255-argument ceiling is library admission policy,
// not a normative maximum: §18.17.2 encourages support for at least 255.
// IF requires its logical test and value-if-true slot (§18.17.7.147);
// empty argument slots remain outside this evaluator's grammar. Names not
// listed are not implemented and fail as
// unsupported during whole-expression admission, including an unused IF branch.
const FUNCTION_ARITY: Readonly<Record<string, readonly [min: number, max: number]>> = {
  AND: [1, 255], OR: [1, 255], NOT: [1, 1], IF: [2, 3], IFERROR: [2, 2], IFS: [2, 254],
  TRUE: [0, 0], FALSE: [0, 0],
  ISBLANK: [1, 1], ISNUMBER: [1, 1], ISTEXT: [1, 1], ISNONTEXT: [1, 1],
  ISERROR: [1, 1], ISERR: [1, 1], ISNA: [1, 1], ISLOGICAL: [1, 1],
  ROUNDDOWN: [2, 2], ROUNDUP: [2, 2], ROUND: [2, 2], INT: [1, 1], TRUNC: [1, 2],
  CEILING: [2, 2], FLOOR: [2, 2], MOD: [2, 2], POWER: [2, 2], SQRT: [1, 1],
  ABS: [1, 1], SIGN: [1, 1], EXP: [1, 1], LN: [1, 1], LOG10: [1, 1],
  MIN: [1, 255], MAX: [1, 255], SUM: [1, 255], AVERAGE: [1, 255],
  COUNT: [1, 255], COUNTA: [1, 255], COUNTBLANK: [1, 1],
  COUNTIF: [2, 2], SUMIF: [2, 3], AVERAGEIF: [2, 3],
  LEN: [1, 1], LEFT: [1, 2], RIGHT: [1, 2], MID: [3, 3], UPPER: [1, 1], LOWER: [1, 1],
  TRIM: [1, 1], EXACT: [2, 2], FIND: [2, 3], SEARCH: [2, 3],
  CONCATENATE: [1, 255],
  // Later Excel CONCAT syntax admits at most 253 text arguments:
  // https://support.microsoft.com/en-us/excel/functions/concat-function
  CONCAT: [1, 253], T: [1, 1], N: [1, 1], VALUE: [1, 1],
  ROW: [0, 1], COLUMN: [0, 1],
  TODAY: [0, 0], NOW: [0, 0], DATE: [3, 3], YEAR: [1, 1], MONTH: [1, 1], DAY: [1, 1],
  WEEKDAY: [1, 2], EDATE: [2, 2], EOMONTH: [2, 2],
  IFNA: [2, 2], NA: [0, 0],
  COUNTIFS: [2, 254], SUMIFS: [3, 255], AVERAGEIFS: [3, 255], MAXIFS: [3, 255], MINIFS: [3, 255],
  ISEVEN: [1, 1], ISODD: [1, 1], ROWS: [1, 1], COLUMNS: [1, 1],
};

// Functions added after ECMA-376 are stored with the `_xlfn.` prefix
// ([MS-XLSX] 2.2.2 future functions); the unprefixed spelling stays accepted
// as before. Any other prefixed name is unsupported.
const FUTURE_FUNCTIONS = new Set(['IFNA', 'IFS', 'CONCAT', 'MAXIFS', 'MINIFS']);

function functionName(spelling: string): string {
  const name = spelling.toUpperCase();
  if (!name.startsWith('_XLFN.')) return name;
  const bare = name.slice(6);
  return FUTURE_FUNCTIONS.has(bare) ? bare : name;
}

function checkArity(name: string, count: number): void {
  const arity = ownValue(FUNCTION_ARITY, name);
  if (!arity) throw new FormulaFailure('unsupported');
  // IFS takes condition/value pairs.
  // IFS and COUNTIFS take condition/value or range/criteria pairs; the other
  // *IFS functions add a leading target range.
  const pairs = name === 'IFS' || name === 'COUNTIFS';
  const targetPairs = name === 'SUMIFS' || name === 'AVERAGEIFS' || name === 'MAXIFS' || name === 'MINIFS';
  if (count < arity[0] || count > arity[1] || (pairs && count % 2 !== 0) || (targetPairs && count % 2 !== 1)) {
    throw new FormulaFailure('invalid');
  }
}

function stripSheetPrefix(formula: string): string {
  // Match `'Sheet Name'!ref` or `SheetName!ref`. Only the leading reference
  // prefix is stripped; we don't need cross-sheet lookups because defined
  // names here point to cells on the active sheet.
  const m = formula.match(/^(?:'[^']*'|[A-Za-z_][A-Za-z0-9_.]*)!(.*)$/);
  return m ? m[1] : formula;
}

/** Sheet coordinates of a reference evaluated at `ctx`'s cell. */
function refCoord(ref: CellRef, ctx: EvalCtx): { row: number; col: number } {
  return {
    col: ref.colAbs ? ref.col : ref.col + (ctx.col - ctx.anchorCol),
    row: ref.rowAbs ? ref.row : ref.row + (ctx.row - ctx.anchorRow),
  };
}

function resolveRef(ref: CellRef, ctx: EvalCtx): EvalScalar {
  const { row, col } = refCoord(ref, ctx);
  return cellValueToEval(ctx.cellIndex.get(`${row}:${col}`));
}

// Library resource policy, not an Excel limit: bound the per-cell work of a
// pathological range. A larger range is unsupported rather than truncated,
// because a partial range silently changes COUNTIF/SUM/... results.
const MAX_RANGE_CELLS = 4096;

interface CellRect { r1: number; c1: number; r2: number; c2: number }

function rangeRect(a: CellRef, b: CellRef, ctx: EvalCtx): CellRect {
  const pa = refCoord(a, ctx);
  const pb = refCoord(b, ctx);
  return {
    r1: Math.min(pa.row, pb.row), c1: Math.min(pa.col, pb.col),
    r2: Math.max(pa.row, pb.row), c2: Math.max(pa.col, pb.col),
  };
}

/** Cached values of `rect` in row-major order. */
function readRect({ r1, c1, r2, c2 }: CellRect, ctx: EvalCtx): EvalScalar[] {
  const cells = (r2 - r1 + 1) * (c2 - c1 + 1);
  if (cells > MAX_RANGE_CELLS) throw new FormulaFailure('unsupported');
  spend(ctx, cells);
  const out: EvalScalar[] = [];
  for (let r = r1; r <= r2; r++) {
    for (let c = c1; c <= c2; c++) {
      out.push(cellValueToEval(ctx.cellIndex.get(`${r}:${c}`)));
    }
  }
  return out;
}

function resolveRange(a: CellRef, b: CellRef, ctx: EvalCtx): EvalScalar[] {
  return readRect(rangeRect(a, b, ctx), ctx);
}

/** The cell rectangle a reference node denotes at `ctx`, or null for any
 *  other expression. A defined name's body anchors at A1, as in `evaluate`. */
function referenceRect(n: FormulaNode, ctx: EvalCtx): CellRect | null {
  switch (n.t) {
    case 'ref': { const { row, col } = refCoord(n.ref, ctx); return { r1: row, c1: col, r2: row, c2: col }; }
    case 'range': return rangeRect(n.a, n.b, ctx);
    case 'name': return referenceRect(n.body, { ...ctx, anchorRow: 1, anchorCol: 1 });
    default: return null;
  }
}

function containsRange(n: FormulaNode): boolean {
  switch (n.t) {
    case 'range': return true;
    case 'name': return containsRange(n.body);
    case 'neg': case 'pos': return containsRange(n.e);
    case 'bin': return containsRange(n.l) || containsRange(n.r);
    case 'chain': return containsRange(n.first) || n.rest.some(part => containsRange(part.r));
    case 'call': return n.args.some(containsRange);
    default: return false;
  }
}

// Preserve the selected rectangle for ROWS/COLUMNS only. A null shape is
// a scalar. Cell contents matter only in a condition or scalar expression.
function referenceShape(n: FormulaNode, ctx: EvalCtx): CellRect | FormulaErrorValue | null {
  if (n.t === 'name') return referenceShape(n.body, { ...ctx, anchorRow: 1, anchorCol: 1 });
  const rect = referenceRect(n, ctx);
  if (rect) {
    return rect.r1 < 1 || rect.c1 < 1 || rect.r2 > MAX_WORKSHEET_ROW || rect.c2 > MAX_WORKSHEET_COL
      ? formulaError('#REF!') : rect;
  }
  if (n.t === 'call') {
    const args = n.args;
    if (n.name === 'IF' || n.name === 'IFS') {
      const isIf = n.name === 'IF';
      for (let i = 0; i < (isIf ? 1 : args.length); i += 2) {
        // An array condition selects element-wise (an array result whose
        // shape this flat value model does not keep).
        // A computed condition over a range (A1:A2>0) is an array too, even
        // though the comparison collapses it to one value here.
        if (containsRange(args[i])) throw new FormulaFailure('unsupported');
        const test = singleCellValue(evaluate(args[i], ctx));
        if (test instanceof FormulaErrorValue) return test;
        const condition = isIf ? toBool(test) : ifsCondition(test);
        if (condition instanceof FormulaErrorValue) return condition;
        if (condition) return referenceShape(args[i + 1], ctx);
      }
      if (!isIf) return formulaError('#N/A');
      return args[2] ? referenceShape(args[2], ctx) : null;
    }
  }
  // IFERROR/IFNA and other functions return values, not references: a
  // scalar result counts as 1x1 and an error result propagates. A multi-cell
  // range anywhere below can make the result an array, whose shape this
  // evaluator collapses (e.g. IFERROR keeps the first cell), so it is
  // unsupported rather than counted as 1.
  if (containsRange(n)) throw new FormulaFailure('unsupported');
  const value = evaluate(n, ctx);
  if (Array.isArray(value)) throw new FormulaFailure('unsupported');
  return value instanceof FormulaErrorValue ? value : null;
}

/** SUMIF sum_range / AVERAGEIF average_range. Microsoft's SUMIF and
 * AVERAGEIF documentation: the supplied range need not match `range` in size
 * or shape; the cells used start at its top-left cell and take `range`'s
 * dimensions (A1:B4 with C1:C2 reads C1:D4). Only that rectangle is read.
 * https://support.microsoft.com/en-us/excel/functions/sumif-function
 * https://support.microsoft.com/en-us/excel/functions/averageif-function
 * Only direct references (including reference-valued defined names) retain
 * rectangle provenance here. Computed expressions keep their existing
 * evaluate/flatten pairing; this preserves IF/IFS/IFERROR selection and lazy
 * branch behavior without re-evaluating a condition to infer a rectangle.
 * Library policy, without Excel evidence: a resized rectangle outside the
 * worksheet grid is unsupported. */
function resizedTargetValues(rangeNode: FormulaNode, targetNode: FormulaNode, ctx: EvalCtx): EvalScalar[] | null {
  const range = referenceRect(rangeNode, ctx);
  const target = referenceRect(targetNode, ctx);
  if (!range || !target) return null;
  const r2 = target.r1 + (range.r2 - range.r1);
  const c2 = target.c1 + (range.c2 - range.c1);
  if (target.r1 < 1 || target.c1 < 1 || r2 > MAX_WORKSHEET_ROW || c2 > MAX_WORKSHEET_COL) {
    throw new FormulaFailure('unsupported');
  }
  return readRect({ r1: target.r1, c1: target.c1, r2, c2 }, ctx);
}

function cellValueToEval(cell: Cell | undefined): EvalScalar {
  // An empty / missing cell is *not* the same as 0. CF expressions like
  // `=$C5=0` or `NOT(ISBLANK($C5))` will match a missing cell if we return
  // 0 here, which is exactly the bug that turned C5-C8 beige on sample-10.
  // Return null and let the arithmetic / comparison operators coerce as
  // needed (null+0 → 0, null="" → true, null=0 → false). See ECMA-376
  // §18.18.62 and the actual Excel evaluation behaviour.
  if (!cell) return null;
  switch (cell.value.type) {
    case 'number': return cell.value.number;
    case 'bool':   return cell.value.bool;
    case 'text':   return cell.value.text;
    // A cached error is an error value, not a blank: `=$A2=0` must not match
    // an `#N/A` cell, and ISNA/ISERR must see its code.
    case 'error':  return formulaError(cell.value.error);
    case 'empty':
    default:       return null;
  }
}

function callFunc(name: string, argNodes: FormulaNode[], ctx: EvalCtx): EvalValue {
  const arg = (i: number) => evaluate(argNodes[i], ctx);
  // Functions that must not evaluate every argument first.
  switch (name) {
    // IF returns the selected branch only (§18.17.7.147): an error in a branch
    // not taken, e.g. the division in IF(B1=0,FALSE,A1/B1>1), does not
    // become the result. An error in a condition does.
    case 'IF':
      if (toBool(arg(0))) return arg(1);
      return argNodes.length > 2 ? arg(2) : false;
    // IFERROR and ISERROR/ISERR/ISNA test for an error value; a blank is not
    // one. ISERR excludes #N/A and ISNA accepts only #N/A.
    case 'IFERROR': {
      const v = toScalar(arg(0));
      // §18.17.7.148: an empty-cell argument is treated as empty text,
      // rather than remaining an empty-cell value for ISBLANK to observe.
      return (v instanceof FormulaErrorValue ? arg(1) : v) ?? '';
    }
    case 'IFNA': {
      const v = singleCellValue(arg(0));
      return (v instanceof FormulaErrorValue && v.code === '#N/A' ? singleCellValue(arg(1)) : v) ?? '';
    }
    case 'ROWS':
    case 'COLUMNS': {
      const shape = referenceShape(argNodes[0], ctx);
      if (shape instanceof FormulaErrorValue) return shape;
      if (!shape) return 1;
      return name === 'ROWS' ? shape.r2 - shape.r1 + 1 : shape.c2 - shape.c1 + 1;
    }
    case 'ISERROR':    return toScalar(arg(0)) instanceof FormulaErrorValue;
    case 'ISERR':      { const v = toScalar(arg(0)); return v instanceof FormulaErrorValue && v.code !== '#N/A'; }
    case 'ISNA':       { const v = toScalar(arg(0)); return v instanceof FormulaErrorValue && v.code === '#N/A'; }
    // ROW()/COLUMN() are the evaluated cell; with a reference argument they
    // are that reference's row/column. Other argument forms are not modeled.
    case 'ROW':
    case 'COLUMN': {
      const node = argNodes[0];
      const at = node === undefined ? ctx : node.t === 'ref' ? refCoord(node.ref, ctx) : null;
      if (!at) throw new FormulaFailure('unsupported');
      return name === 'ROW' ? at.row : at.col;
    }
    // Direct target references are resized; computed targets retain evaluation.
    case 'SUMIF':
    case 'AVERAGEIF': {
      const source = flatten(arg(0));
      const criteria = arg(1);
      const target = argNodes.length > 2
        ? resizedTargetValues(argNodes[0], argNodes[2], ctx) ?? flatten(arg(2))
        : null;
      return name === 'SUMIF' ? sumIf(source, criteria, target, ctx) : averageIf(source, criteria, target, ctx);
    }
    case 'COUNTIFS':
    case 'SUMIFS':
    case 'AVERAGEIFS':
    case 'MAXIFS':
    case 'MINIFS':
      return ifsFunction(name, argNodes, ctx);
    case 'IFS': return ifs(argNodes, ctx);
    case 'AND':
    case 'OR': {
      const values = logicalArguments(argNodes, ctx);
      return name === 'AND' ? values.every(Boolean) : values.some(Boolean);
    }
  }
  const args = argNodes.map(n => evaluate(n, ctx));
  switch (name) {
    // ── Logic ───────────────────────────────────────────────────────────────
    case 'NOT':        return !toBool(args[0]);
    case 'TRUE':       return true;
    case 'FALSE':      return false;
    // ── Type checks ─────────────────────────────────────────────────────────
    // ISBLANK tests for an empty cell: an empty-text value is not one.
    case 'ISBLANK':    return toScalar(args[0]) === null;
    case 'ISNUMBER':   return typeof toScalar(args[0]) === 'number';
    case 'ISTEXT':     return typeof toScalar(args[0]) === 'string';
    case 'ISNONTEXT':  return typeof toScalar(args[0]) !== 'string';
    case 'ISLOGICAL':  return typeof toScalar(args[0]) === 'boolean';
    // ── Rounding / math ─────────────────────────────────────────────────────
    case 'ROUNDDOWN': {
      const n = toNum(args[0]); const d = toNum(args[1]);
      const p = Math.pow(10, d);
      return (n >= 0 ? Math.floor(n * p) : Math.ceil(n * p)) / p;
    }
    case 'ROUNDUP': {
      const n = toNum(args[0]); const d = toNum(args[1]);
      const p = Math.pow(10, d);
      return (n >= 0 ? Math.ceil(n * p) : Math.floor(n * p)) / p;
    }
    case 'ROUND':      return roundHalfAwayFromZero(toNum(args[0]), toNum(args[1]));
    case 'INT':        return Math.floor(toNum(args[0]));
    case 'TRUNC':      { const n = toNum(args[0]); const d = toNum(args[1] ?? 0); const p = Math.pow(10, d); return (n >= 0 ? Math.floor(n * p) : Math.ceil(n * p)) / p; }
    case 'CEILING':    { const n = toNum(args[0]); const sig = toNum(args[1]); return sig === 0 ? 0 : Math.ceil(n / sig) * sig; }
    case 'FLOOR': {
      const n = toNum(args[0]); const sig = toNum(args[1]);
      // Documented Excel FLOOR returns #NUM! for a positive number with
      // negative significance:
      // https://support.microsoft.com/en-us/excel/functions/floor-function
      // ECMA-376 §18.17.7.125 specifies mismatched-sign errors generally;
      // retain the existing modern-Excel negative-number/positive-significance
      // result and zero handling outside this bounded domain correction.
      if (n > 0 && sig < 0) return formulaError('#NUM!');
      return sig === 0 ? 0 : Math.floor(n / sig) * sig;
    }
    // Domain failures are §18.17 error values (#DIV/0!, #NUM!), not blanks
    // that a comparison would read as 0.
    case 'MOD':        { const a = toNum(args[0]); const b = toNum(args[1]); return b === 0 ? formulaError('#DIV/0!') : a - Math.floor(a / b) * b; }
    case 'POWER': {
      const base = toNum(args[0]); const exponent = toNum(args[1]);
      // §18.17.7.255: zero to a nonpositive power is #DIV/0!; negative
      // bases with fractional exponents and unrepresentable results are #NUM!.
      // The section explicitly includes exponent zero in the #DIV/0! domain.
      if (base === 0 && exponent <= 0) return formulaError('#DIV/0!');
      return numericResult(Math.pow(base, exponent));
    }
    case 'SQRT':       { const n = toNum(args[0]); return n < 0 ? formulaError('#NUM!') : Math.sqrt(n); }
    case 'ABS':        return Math.abs(toNum(args[0]));
    case 'SIGN':       { const n = toNum(args[0]); return n > 0 ? 1 : n < 0 ? -1 : 0; }
    case 'EXP':        return numericResult(Math.exp(toNum(args[0]))); // §18.17.7.113: overflow is #NUM!.
    case 'LN':         { const n = toNum(args[0]); return n <= 0 ? formulaError('#NUM!') : Math.log(n); }
    case 'LOG10':      { const n = toNum(args[0]); return n <= 0 ? formulaError('#NUM!') : Math.log10(n); }
    // ── Aggregates ──────────────────────────────────────────────────────────
    case 'MIN':        { const ns = flattenPropagatingErrors(args).filter(v => typeof v === 'number') as number[]; return ns.length ? Math.min(...ns) : 0; }
    case 'MAX':        { const ns = flattenPropagatingErrors(args).filter(v => typeof v === 'number') as number[]; return ns.length ? Math.max(...ns) : 0; }
    case 'SUM':        return flattenPropagatingErrors(args).reduce<number>((s, v) => s + (typeof v === 'number' ? v : 0), 0);
    case 'AVERAGE':    { const ns = flattenPropagatingErrors(args).filter(v => typeof v === 'number') as number[]; return ns.length ? ns.reduce((s, v) => s + v, 0) / ns.length : formulaError('#DIV/0!'); }
    case 'COUNT':      return args.flatMap(flatten).filter(v => typeof v === 'number').length;
    // Microsoft COUNTA documentation counts empty text, including cached "";
    // an absent/empty cell is null, which remains excluded.
    case 'COUNTA':     return args.flatMap(flatten).filter(v => v != null).length;
    case 'COUNTBLANK': return args.flatMap(flatten).filter(v => v == null || v === '').length;
    case 'COUNTIF':    return countIf(flatten(args[0]), args[1], ctx);
    // ── Text ────────────────────────────────────────────────────────────────
    case 'LEN':        return toStr(args[0]).length;
    // ECMA-376 §18.17.7.191/275: negative LEFT/RIGHT counts are #VALUE!,
    // not empty text that a CF comparison could turn into a stopIfTrue match.
    // Positive fractional slicing is unchanged; no new integer-coercion rule.
    case 'LEFT':       { const s = toStr(args[0]); const n = toNum(args[1] ?? 1); return n < 0 ? formulaError('#VALUE!') : s.slice(0, n); }
    case 'RIGHT':      { const s = toStr(args[0]); const n = toNum(args[1] ?? 1); return n < 0 ? formulaError('#VALUE!') : n >= s.length ? s : s.slice(s.length - n); }
    // §18.17.7.210: MID requires a position >= 1 and a nonnegative count.
    case 'MID':        { const s = toStr(args[0]); const start = toNum(args[1]); const len = toNum(args[2]); return start < 1 || len < 0 ? formulaError('#VALUE!') : s.slice(start - 1, start - 1 + len); }
    case 'UPPER':      return toStr(args[0]).toUpperCase();
    case 'LOWER':      return toStr(args[0]).toLowerCase();
    // Excel TRIM removes only ASCII spaces (Microsoft TRIM documentation).
    // NBSP and controls are text, not separators to collapse or strip.
    case 'TRIM': {
      const s = toStr(args[0]).replace(/ +/g, ' ');
      return s.slice(s.startsWith(' ') ? 1 : 0, s.endsWith(' ') ? s.length - 1 : s.length);
    }
    case 'EXACT':      return toStr(args[0]) === toStr(args[1]);
    // A text not found is #VALUE! (so ISNUMBER(SEARCH(...)) stays FALSE).
    // §18.17.7.119: a FIND position below 1 is #VALUE!, not position 1.
    case 'FIND':       { const needle = toStr(args[0]); const hay = toStr(args[1]); const start = toNum(args[2] ?? 1); if (start < 1) return formulaError('#VALUE!'); const idx = hay.indexOf(needle, start - 1); return idx < 0 ? formulaError('#VALUE!') : idx + 1; }
    case 'SEARCH': {
      const needle = toStr(args[0]); const text = toStr(args[1]);
      const start = toNum(args[2] ?? 1);
      // §18.17.7.285: start >= 1 and outside positions are #VALUE!, even
      // for an empty needle. Bound the upper correction to integer positions
      // in nonempty text: fractional truncation/validation order and the
      // empty-text endpoint remain unverified and retain existing behavior.
      // Check original text length: lowercase mapping can expand its length.
      if (start < 1 || (text.length > 0 && Number.isInteger(start) && start > text.length)) return formulaError('#VALUE!');
      return search(needle, text, start, ctx);
    }
    case 'CONCATENATE':
    case 'CONCAT': {
      const parts = args.flatMap(flatten).map(v => toStr(v));
      let length = 0;
      for (const part of parts) length += part.length;
      spend(ctx, length);
      // Microsoft CONCAT: a result over 32,767 characters is #VALUE!.
      if (name === 'CONCAT' && length > 32_767) return formulaError('#VALUE!');
      return parts.join('');
    }
    case 'T':          { const s = operand(args[0]); return typeof s === 'string' ? s : ''; }
    case 'N':          { const s = operand(args[0]); return typeof s === 'number' ? s : typeof s === 'boolean' ? (s ? 1 : 0) : 0; }
    case 'VALUE':      return toNum(args[0]);
    // ── Date / time ─────────────────────────────────────────────────────────
    case 'NA':         return formulaError('#N/A');
    case 'ISEVEN':
    case 'ISODD': {
      return (Math.trunc(extendedNumber(args[0], true)) % 2 === 0) === (name === 'ISEVEN');
    }
    case 'EOMONTH':
    case 'EDATE':      return shiftMonths(args[0], args[1], name === 'EOMONTH', ctx.date1904);
    case 'TODAY':      return todaySerial(ctx.date1904);
    case 'NOW':        return nowSerial(ctx.date1904);
    case 'DATE':       return dateToSerial(toNum(args[0]), toNum(args[1]), toNum(args[2]), ctx.date1904);
    case 'YEAR':       return serialToDate(toNum(args[0]), ctx.date1904).y;
    case 'MONTH':      return serialToDate(toNum(args[0]), ctx.date1904).m;
    case 'DAY':        return serialToDate(toNum(args[0]), ctx.date1904).d;
    case 'WEEKDAY':    {
      // return type 1 (Sun=1..Sat=7) default; type 2 = Mon=1..Sun=7; type 3 = Mon=0..Sun=6.
      const d = serialToJsDate(toNum(args[0]), ctx.date1904);
      const jsDow = d.getUTCDay(); // Sun=0..Sat=6
      const rt = toNum(args[1] ?? 1);
      if (rt === 2) return jsDow === 0 ? 7 : jsDow;
      if (rt === 3) return jsDow === 0 ? 6 : jsDow - 1;
      return jsDow + 1;
    }
    default:
      throw new FormulaFailure('unsupported');
  }
}

/** An IFS condition. Microsoft IFS: a logical_test that "resolves to a value
 * other than TRUE or FALSE" is #VALUE!. Text is #VALUE!, except the spellings
 * TRUE/FALSE, which other logical arguments accept (see textLogical), so they
 * are unsettled. A number is unsettled too: the sentence reads it as
 * #VALUE!, while §18.17.2.2 tests numbers as logicals. An empty cell and an
 * array condition are not documented. */
function ifsCondition(v: EvalValue): boolean | FormulaErrorValue {
  if (Array.isArray(v)) throw new FormulaFailure('unsupported');
  if (v instanceof FormulaErrorValue || typeof v === 'boolean') return v;
  if (typeof v === 'string') {
    if (isLogicalSpelling(v)) throw new FormulaFailure('unsupported');
    return formulaError('#VALUE!');
  }
  throw new FormulaFailure('unsupported');
}

function containsError(v: EvalValue): boolean {
  return Array.isArray(v) ? v.some(e => e instanceof FormulaErrorValue) : v instanceof FormulaErrorValue;
}

/** IFS returns the value paired with the first TRUE condition, #N/A when
 * there is none, and the error of a condition reached before it (Microsoft
 * IFS). Whether Excel evaluates the arguments after the selected pair (or the
 * values of FALSE pairs) is not documented: every argument is evaluated, as
 * before, and an error value in an argument the result does not depend on
 * makes the result unsupported instead of propagating it. */
function ifs(argNodes: FormulaNode[], ctx: EvalCtx): EvalValue {
  const values = argNodes.map(n => evaluate(n, ctx));
  let result: EvalValue = formulaError('#N/A');
  let used = values.length;
  for (let i = 0; i < values.length; i += 2) {
    const condition = ifsCondition(values[i]!);
    if (condition instanceof FormulaErrorValue) { result = condition; used = i; break; }
    if (condition) { result = values[i + 1]!; used = i + 1; break; }
  }
  // Arguments the result does not depend on: values of FALSE pairs and
  // everything after the deciding argument.
  for (let i = 0; i < values.length; i++) {
    const deciding = i === used || (i < used && i % 2 === 0);
    if (!deciding && containsError(values[i]!)) throw new FormulaFailure('unsupported');
  }
  // A selected range keeps its first error, as the previous evaluator's
  // error propagation did, rather than an array whose first cell a caller
  // would read.
  if (Array.isArray(result)) {
    const error = result.find(v => v instanceof FormulaErrorValue);
    if (error) return error;
  }
  return result;
}

/** The logical values of AND/OR arguments (ECMA-376 §18.17.7.9/246): numbers
 * and logicals count; in an array or cell reference, text and empty cells are
 * ignored; no logical value at all is #VALUE!. An error propagates. A direct
 * text argument is not specified (see textLogical) and is unsupported. */
function logicalArguments(argNodes: FormulaNode[], ctx: EvalCtx): boolean[] {
  const out: boolean[] = [];
  // §18.17.7.9: every argument is evaluated before any value is inspected,
  // so an unsupported argument is not hidden behind an earlier error.
  const values = argNodes.map(node => evaluate(node, ctx));
  for (let i = 0; i < argNodes.length; i++) {
    const value = values[i]!;
    const reference = Array.isArray(value) || referenceRect(argNodes[i]!, ctx) !== null;
    for (const v of flatten(value)) {
      if (v instanceof FormulaErrorValue) throw new FormulaFailure('error', v.code);
      if (typeof v === 'boolean') out.push(v);
      else if (typeof v === 'number') out.push(v !== 0);
      else if (!reference) throw new FormulaFailure('unsupported');
    }
  }
  if (out.length === 0) throw new FormulaFailure('error', '#VALUE!');
  return out;
}

/** SEARCH (§18.17.7.285): case-insensitive, with `?`, `*` and `~` as in
 * criteria (see compilePattern), returning the first position at or after
 * `start` where `needle` matches. */
function search(needle: string, text: string, start: number, ctx: EvalCtx): EvalScalar {
  spend(ctx, needle.length + text.length);
  const hay = foldText(text);
  const pattern = compilePattern(needle);
  const from = Math.max(0, Math.trunc(start - 1));
  if (typeof pattern === 'string') {
    const idx = hay.indexOf(pattern, from);
    return idx < 0 ? formulaError('#VALUE!') : idx + 1;
  }
  // A start greater than the text length is #VALUE! (Microsoft's SEARCH
  // page); whether a fractional start there is #VALUE! or truncates into
  // range is not established. Checking first also keeps the scan's debit
  // below nonnegative.
  if (from >= hay.length) {
    if (Number.isInteger(start)) return formulaError('#VALUE!');
    throw new FormulaFailure('unsupported');
  }
  checkSingleWildcard(pattern, hay);
  // The match starts where the text before the first `*` (with `?` as any
  // character) first occurs: a later occurrence leaves every later part of
  // the pattern fewer characters, so if the first one cannot complete the
  // match, none can. One scan and one match bound the work linearly.
  const { units, kinds } = pattern;
  let head = 0;
  while (head < kinds.length && kinds[head] !== 2) head++;
  const limit = wildcardStepLimit(hay.length - from, kinds.length);
  let steps = limit;
  let at = -1;
  for (let p = from; p + head <= hay.length; p++) {
    let q = 0;
    while (q < head && (kinds[q] === 1 || units[q] === hay[p + q])) {
      steps--;
      q++;
    }
    if (--steps < 0) {
      spend(ctx, limit);
      throw new FormulaFailure('unsupported');
    }
    if (q === head) { at = p; break; }
  }
  spend(ctx, limit - steps + 1);
  if (at < 0 || !wildcardMatch(pattern, hay, at, true, ctx)) return formulaError('#VALUE!');
  return at + 1;
}

/** §18.17.7.278 ROUND. Normative: digits 0–4 round down and 5–9 round up by
 * magnitude, so ties round away from zero (ROUND(-1.475,2) = -1.48).
 * Library policy: the digits are x's shortest round-trip decimal spelling.
 * Round that spelling directly, converting back to a double only once:
 * binary products can lose a written tie, while exponent-shifting through
 * intermediate doubles can change x even when no decimal digit is discarded.
 * Unsupported: fractional number-digits has no rule established here.
 * Callers pass finite operands; a result outside the finite-double range is
 * the §18.17.3 #NUM! error. */
function roundHalfAwayFromZero(x: number, digits: number): number {
  if (!Number.isInteger(digits)) throw new FormulaFailure('unsupported');
  if (x === 0) return 0;
  // Finite doubles' shortest spellings fit in decimal exponents -324..308
  // with at most 17 significant digits. This resource bound covers every
  // place that can change them and keeps exponents in integer spelling.
  const d = Math.max(-400, Math.min(400, digits));
  const [mantissa, exponent = '0'] = String(Math.abs(x)).split('e');
  const point = mantissa.indexOf('.');
  const decimalDigits = mantissa.replace('.', '');
  const integerPlaces = (point === -1 ? mantissa.length : point) + Number(exponent);
  const retainedPlaces = integerPlaces + d;
  // No discarded digit: preserve the original double exactly.
  if (retainedPlaces >= decimalDigits.length) return x;
  if (retainedPlaces < 0) return 0;
  const retained = retainedPlaces === 0 ? 0n : BigInt(decimalDigits.slice(0, retainedPlaces));
  const rounded = retained + (decimalDigits[retainedPlaces]! >= '5' ? 1n : 0n);
  const value = Number(`${rounded}e${-d}`);
  if (!Number.isFinite(value)) throw new FormulaFailure('error', '#NUM!');
  return value === 0 ? 0 : Math.sign(x) * value;
}

// ── Criteria (COUNTIF, SUMIF, AVERAGEIF and the *IFS functions) ─────────────
//
// ECMA-376 §18.17.7.55 COUNTIF (and the sections of the other criteria
// functions) and Microsoft's function pages: a criterion is a number, a
// logical, or text that is a comparison operator followed by an operand.
// Text operands match without regard to case (Microsoft COUNTIF: "Criteria
// aren't case sensitive") and with the wildcards `?` (one character) and `*`
// (any sequence); `~` before `?`, `*` or `~` makes it literal. Microsoft
// COUNTIF: "Excel ignores blank and text values" for a numeric criterion, and
// the function "returns incorrect results ... to match strings longer than 255
// characters", so a criterion longer than that is unsupported. Where neither source settles a
// pairing of criterion and cell value, the criterion is unsupported (the rule
// does not apply), never a guess; the remaining pairings keep the previous
// evaluator's results. Each pairing is commented below.

/** A whole-cell predicate; throws `unsupported` where Excel's result is not
 *  established. */
type Criterion = (v: EvalScalar) => boolean;

// Library policy: text that Excel might read as a number in some locale
// (separators, currency, percent, dates, times, exponents) is not compared
// as either a number or a text without Excel evidence.
const NUMBER_LIKE_CHARS = /^[\s\d.,:/+\-%$¥€£()eE]*$/u;
const DIGIT = /\d/u;
const MAX_CRITERIA_TEXT = 255;
const ERROR_CODES = new Set(['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A', '#GETTING_DATA']);

function isNumberLikeText(s: string): boolean {
  return NUMBER_LIKE_CHARS.test(s) && DIGIT.test(s);
}

// Library resource bound, not an Excel rule: a cell text is classified from
// at most this many characters at each end. A longer text whose ends could
// both belong to a number is unsupported: whether Excel reads such text as
// a number is not documented anyway.
const NUMBER_LIKE_SCAN = 256;
// Cached cell text is immutable and every evaluation over one sheet reads
// the same string objects, so their classification is kept per cell index
// (and dies with it). JavaScript engines hash a string once and keep the
// hash, but give very long strings a length-only hash, so only texts below
// that length are cached; longer ones pay the bounded end scan.
const NUMBER_LIKE_CACHE_MAX_LENGTH = 16_383;
const numberLikeCaches = new WeakMap<object, Map<string, boolean>>();

function classifyCellText(s: string): boolean {
  if (s.length <= 2 * NUMBER_LIKE_SCAN) return isNumberLikeText(s);
  if (!NUMBER_LIKE_CHARS.test(s.slice(0, NUMBER_LIKE_SCAN))) return false;
  if (!NUMBER_LIKE_CHARS.test(s.slice(-NUMBER_LIKE_SCAN))) return false;
  throw new FormulaFailure('unsupported');
}

/** Whether a cell text may be read as a number (see isNumberLikeText). */
function cellTextIsNumberLike(s: string, ctx: EvalCtx): boolean {
  if (s.length > NUMBER_LIKE_CACHE_MAX_LENGTH) {
    spend(ctx, 2 * NUMBER_LIKE_SCAN);
    return classifyCellText(s);
  }
  let cache = numberLikeCaches.get(ctx.cellIndex);
  if (!cache) numberLikeCaches.set(ctx.cellIndex, cache = new Map());
  spend(ctx, 1);
  const cached = cache.get(s);
  if (cached !== undefined) return cached;
  spend(ctx, Math.min(s.length, 2 * NUMBER_LIKE_SCAN));
  let result: boolean;
  try {
    result = classifyCellText(s);
  } catch (failure) {
    // Unsupported is cached as "number-like": the criterion then fails the
    // same way.
    cache.set(s, true);
    throw failure;
  }
  cache.set(s, result);
  return result;
}

function compareNumbers(op: string, a: number, b: number): boolean {
  switch (op) {
    case '<':  return a < b;
    case '>':  return a > b;
    case '<=': return a <= b;
    case '>=': return a >= b;
    case '<>': return a !== b;
    default:   return a === b;
  }
}

/** A wildcard operand compiled once per criterion: `kinds` holds 0 for a
 * literal code unit (in `units`, case-folded), 1 for `?` and 2 for `*`. A
 * literal operand (no unescaped wildcard) is returned as its folded text.
 * A tilde before any other character, or at the end, is not documented and
 * is unsupported. */
interface WildcardPattern { units: string; kinds: Uint8Array; single: boolean }

const WILDCARD_SYNTAX = /[*?~]/u;

function compilePattern(operand: string): WildcardPattern | string {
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
function checkSingleWildcard(pattern: WildcardPattern, text: string): void {
  if (pattern.single && SURROGATE.test(text)) throw new FormulaFailure('unsupported');
}

/** Whether `pattern` matches `text` (already folded) from `from` to the end,
 * or, with `prefix`, any text starting at `from` (SEARCH). Greedy matching
 * with backtracking to the last `*`; every step is debited from the budget. */
function wildcardMatch(pattern: WildcardPattern, text: string, from: number, prefix: boolean, ctx: EvalCtx): boolean {
  const { units, kinds } = pattern;
  const n = kinds.length;
  const limit = wildcardStepLimit(text.length - from, n);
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
function wildcardStepLimit(textLength: number, patternLength: number): number {
  return 16 * (textLength + patternLength) + 256;
}

/** Equality of a text cell with a text operand (`=`, `<>` or no operator). */
function textOperandMatch(pattern: WildcardPattern | string, text: string, ctx: EvalCtx): boolean {
  spend(ctx, text.length);
  const folded = foldText(text);
  if (typeof pattern === 'string') return folded === pattern;
  checkSingleWildcard(pattern, folded);
  return wildcardMatch(pattern, folded, 0, false, ctx);
}

/** A number criterion with comparison `op`. */
function numberCriterion(op: string, n: number, ctx: EvalCtx): Criterion {
  return (v) => {
    if (typeof v === 'number') return compareNumbers(op, v, n);
    // Numeric text: whether Excel reads it as the number is not documented.
    if (typeof v === 'string' && cellTextIsNumberLike(v, ctx)) throw new FormulaFailure('unsupported');
    // A logical against an ordered number criterion is not documented.
    if (typeof v === 'boolean' && op !== '=' && op !== '<>') throw new FormulaFailure('unsupported');
    // Text, blank, logical and error cells are not that number: only `<>`
    // matches them (the previous evaluator's result; OpenFormula §4.11.8).
    return op === '<>';
  };
}

/** A text criterion with `=`/`<>`/no operator: wildcard text equality. */
function textEqualityCriterion(op: string, operand: string, ctx: EvalCtx): Criterion {
  const pattern = compilePattern(operand);
  const equal = op !== '<>';
  const logicalSpelling = isLogicalSpelling(operand);
  const foldedOperand = asciiFold(operand);
  return (v) => {
    if (typeof v === 'string') return textOperandMatch(pattern, v, ctx) === equal;
    if (typeof v === 'boolean') {
      // "TRUE"/"FALSE" as written match the logical (the previous
      // evaluator's result); another case of those spellings is unsettled.
      if (operand === 'TRUE' || operand === 'FALSE') return (operand === (v ? 'TRUE' : 'FALSE')) === equal;
      if (logicalSpelling) throw new FormulaFailure('unsupported');
      return !equal;
    }
    if (v instanceof FormulaErrorValue) {
      // An error code as written matches the error (previous result).
      if (operand === v.code) return equal;
      // Compare lengths first: a cached error string can be long.
      if (operand.length === v.code.length && foldedOperand === asciiFold(v.code)) {
        throw new FormulaFailure('unsupported');
      }
      return !equal;
    }
    // A number or a blank is never equal to non-numeric text.
    return !equal;
  };
}

/** An empty operand ("", "=" or "<>"): `=` matches a blank cell, `<>` any
 * other value (previous result). A cell holding empty text is not
 * established for either. */
function emptyOperandCriterion(op: string): Criterion {
  const equal = op !== '<>';
  return (v) => {
    if (v === '') throw new FormulaFailure('unsupported');
    return (v === null) === equal;
  };
}

/** A text criterion with an ordered operator: case-insensitive order of text
 * cells (see textOrder). Other cell types against a text order are not
 * documented. */
function textOrderCriterion(op: string, operand: string, ctx: EvalCtx): Criterion {
  if (operand.length > MAX_CRITERIA_TEXT) throw new FormulaFailure('unsupported');
  // The operand is validated and folded once; each cell pays for its own text.
  const folded = orderKey(operand);
  return (v) => {
    if (typeof v !== 'string') throw new FormulaFailure('unsupported');
    spend(ctx, v.length);
    const key = orderKey(v);
    return compareNumbers(op, key < folded ? -1 : key > folded ? 1 : 0, 0);
  };
}

/**
 * Compiles a criterion argument. `emptyAsZero`: AVERAGEIF (ECMA-376
 * §18.17.7.20) and the *IFS functions (§18.17.7.21/56, Microsoft COUNTIFS and
 * AVERAGEIFS) read a reference to an empty cell as 0; for COUNTIF and SUMIF
 * that is not documented, and the criterion is unsupported.
 */
function compileCriterion(criteria: EvalValue, emptyAsZero: boolean, ctx: EvalCtx): Criterion {
  // A multi-cell criterion needs array evaluation.
  const raw = singleCellValue(criteria);
  // An error-valued criterion is not modeled.
  if (raw instanceof FormulaErrorValue) throw new FormulaFailure('unsupported');
  if (raw === null) {
    if (!emptyAsZero) throw new FormulaFailure('unsupported');
    return numberCriterion('=', 0, ctx);
  }
  if (typeof raw === 'number') return numberCriterion('=', raw, ctx);
  if (typeof raw === 'boolean') {
    return (v) => {
      if (typeof v === 'boolean') return v === raw;
      if (typeof v === 'string' && isLogicalSpelling(v)) {
        throw new FormulaFailure('unsupported');
      }
      return false;
    };
  }
  if (raw.length > MAX_CRITERIA_TEXT) throw new FormulaFailure('unsupported');
  const m = /^(<=|>=|<>|<|>|=)?([\s\S]*)$/u.exec(raw)!;
  const op = m[1] ?? '=';
  const operand = m[2]!;
  if (operand === '') {
    if (op !== '=' && op !== '<>') throw new FormulaFailure('unsupported');
    return emptyOperandCriterion(op);
  }
  const n = parseNumericText(operand);
  if (n !== null) return numberCriterion(op, n, ctx);
  if (isNumberLikeText(operand)) throw new FormulaFailure('unsupported');
  return op === '=' || op === '<>' ? textEqualityCriterion(op, operand, ctx) : textOrderCriterion(op, operand, ctx);
}

/** The *IFS functions: Microsoft AVERAGEIFS documents that an empty cell in a
 * criteria range is read as 0 and TRUE/FALSE as 1/0 (ECMA-376 §18.17.7.56 says
 * the same of empty cells), while the single-range functions compare them as
 * blanks and logicals. Where the two readings give different results the
 * match is unsupported; where they agree it stands. */
function ifsCriterion(criterion: Criterion): Criterion {
  return (v) => {
    const result = criterion(v);
    if (v === null || typeof v === 'boolean') {
      if (criterion(v === true ? 1 : 0) !== result) throw new FormulaFailure('unsupported');
    }
    return result;
  };
}

/** ECMA-376 §18.17.7.20: AVERAGEIF ignores logical and empty cells of its
 * cell range, so they never select a cell to average. */
function averageIfCriterion(criterion: Criterion): Criterion {
  return (v) => v !== null && typeof v !== 'boolean' && criterion(v);
}

function countIf(source: EvalScalar[], criteria: EvalValue, ctx: EvalCtx): number {
  const pred = compileCriterion(criteria, false, ctx);
  let n = 0;
  for (const v of source) if (pred(v)) n++;
  return n;
}

function sumIf(source: EvalScalar[], criteria: EvalValue, sumRange: EvalScalar[] | null, ctx: EvalCtx): number {
  const pred = compileCriterion(criteria, false, ctx);
  const target = sumRange ?? source;
  let sum = 0;
  for (let i = 0; i < source.length; i++) {
    if (pred(source[i])) {
      const t = target[i];
      if (typeof t === 'number') sum += t;
    }
  }
  return sum;
}

// Microsoft AVERAGEIF documentation: an empty average_range cell is excluded,
// so a matched blank (null) is not in the denominator while a matched 0 is,
// and no remaining matched cell is #DIV/0!.
// https://support.microsoft.com/en-us/excel/functions/averageif-function
// A direct-reference average_range is resized to `source`'s dimensions;
// computed expressions retain prior index pairing (see `resizedTargetValues`).
// Unresolved, kept as before without Excel evidence: an index past a shorter
// computed target is counted instead of treated as a blank. A matched text,
// logical or error target used to add nothing to the numerator but count in
// the denominator; Microsoft documents #DIV/0! for text-only cells and
// ignored logicals, which contradicts that, so such a target is unsupported.
function averageIf(source: EvalScalar[], criteria: EvalValue, averageRange: EvalScalar[] | null, ctx: EvalCtx): EvalScalar {
  const pred = averageIfCriterion(compileCriterion(criteria, true, ctx));
  const target = averageRange ?? source;
  let sum = 0;
  let count = 0;
  for (let i = 0; i < source.length; i++) {
    if (pred(source[i])) {
      const t = target[i];
      if (t === null) continue;
      if (typeof t === 'number') sum += t;
      else if (t !== undefined) throw new FormulaFailure('unsupported');
      count++;
    }
  }
  return count === 0 ? formulaError('#DIV/0!') : sum / count;
}

/** The rectangle of a *IFS range argument, which must be a reference (ECMA-376
 * §18.17.7.21/56/309: "reference"); a computed range is unsupported, as is a
 * rectangle shifted outside the worksheet grid. */
function ifsRect(node: FormulaNode, ctx: EvalCtx): CellRect {
  const rect = referenceRect(node, ctx);
  if (!rect || rect.r1 < 1 || rect.c1 < 1 || rect.r2 > MAX_WORKSHEET_ROW || rect.c2 > MAX_WORKSHEET_COL) {
    throw new FormulaFailure('unsupported');
  }
  return rect;
}

/**
 * COUNTIFS, SUMIFS, AVERAGEIFS, MAXIFS and MINIFS (Microsoft function pages;
 * ECMA-376 §18.17.7.56/308/21 for the first three). Ranges are paired cell by
 * cell, and a target cell counts only if every criterion matches.
 * - Every range must have the shape of the first criteria range. MAXIFS and
 *   MINIFS document #VALUE! otherwise. For the others Microsoft requires the
 *   same shape without naming the result, while ECMA-376 resizes the target
 *   range from its top-left cell, so a different shape is unsupported.
 * - SUMIFS adds the matched numbers and skips blank and text cells; Microsoft
 *   says TRUE/FALSE targets "evaluate to 1/0" but warns of unexpected
 *   results, so a matched logical, like a matched error, is unsupported.
 * - AVERAGEIFS averages the matched numbers, ignoring empty cells; no number
 *   is #DIV/0!. ECMA-376 leaves text targets unspecified: a matched text,
 *   logical or error target is unsupported.
 * - MAXIFS/MINIFS: no matched number is 0 (Microsoft example). A matched
 *   empty target is unsupported when reading it as 0 would change the result;
 *   matched text, logical or error targets are unsupported.
 */
function ifsFunction(name: string, argNodes: FormulaNode[], ctx: EvalCtx): EvalScalar {
  const first = name === 'COUNTIFS' ? 0 : 1;
  const shapeError = name === 'MAXIFS' || name === 'MINIFS'
    ? () => formulaError('#VALUE!')
    : () => { throw new FormulaFailure('unsupported'); };
  const criteria: { values: EvalScalar[]; match: Criterion }[] = [];
  let shape: CellRect | null = null;
  const sameShape = (a: CellRect, b: CellRect) => a.r2 - a.r1 === b.r2 - b.r1 && a.c2 - a.c1 === b.c2 - b.c1;
  for (let i = first; i < argNodes.length; i += 2) {
    const rect = ifsRect(argNodes[i]!, ctx);
    if (!shape) shape = rect;
    else if (!sameShape(rect, shape)) return shapeError();
    const match = ifsCriterion(compileCriterion(evaluate(argNodes[i + 1]!, ctx), true, ctx));
    criteria.push({ values: readRect(rect, ctx), match });
  }
  let target: EvalScalar[] | null = null;
  if (first === 1) {
    const rect = ifsRect(argNodes[0]!, ctx);
    if (!sameShape(rect, shape!)) return shapeError();
    target = readRect(rect, ctx);
  }
  const length = criteria[0]!.values.length;
  let count = 0;
  let sum = 0;
  let extreme: number | null = null;
  let blank = false;
  for (let i = 0; i < length; i++) {
    let all = true;
    for (const c of criteria) {
      if (!c.match(c.values[i]!)) { all = false; break; }
    }
    if (!all) continue;
    if (!target) { count++; continue; }
    const t = target[i]!;
    if (typeof t === 'number') {
      count++;
      sum += t;
      extreme = extreme === null ? t : name === 'MINIFS' ? Math.min(extreme, t) : Math.max(extreme, t);
    } else if (t === null) {
      blank = true;
    } else if (!(name === 'SUMIFS' && typeof t === 'string')) {
      throw new FormulaFailure('unsupported');
    }
  }
  switch (name) {
    case 'COUNTIFS': return count;
    case 'SUMIFS': return numericResult(sum);
    case 'AVERAGEIFS': return count === 0 ? formulaError('#DIV/0!') : numericResult(sum / count);
    default: {
      const result = extreme ?? 0;
      if (blank && extreme !== null && (name === 'MAXIFS' ? extreme < 0 : extreme > 0)) {
        throw new FormulaFailure('unsupported');
      }
      return result;
    }
  }
}

// CF date functions use the workbook epoch (§18.17.4.1), including its
// default of 1900. Cell formulas continue to display their cached values.

function todaySerial(date1904?: boolean): number {
  const d = new Date();
  const utcMid = new Date(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()));
  return utcDateToExcelSerial(utcMid, date1904);
}

// NOW is the local wall-clock time, as TODAY is the local calendar day:
// Excel serials carry no time zone (§18.17.4.1).
function nowSerial(date1904?: boolean): number {
  const d = new Date();
  const wall = Date.UTC(d.getFullYear(), d.getMonth(), d.getDate(),
    d.getHours(), d.getMinutes(), d.getSeconds(), d.getMilliseconds());
  return utcDateToExcelSerial(new Date(wall), date1904);
}

function dateToSerial(y: number, m: number, d: number, date1904?: boolean): number {
  // Excel rolls over out-of-range months/days (e.g. DATE(2019, 13, 1) = Jan 2020).
  // `Date.UTC` performs the same normalization. Whole days only (no time), so
  // floor to drop any sub-day residue the leap-bug boundary could introduce.
  return Math.floor(utcDateToExcelSerial(new Date(Date.UTC(y, m - 1, d)), date1904));
}

function serialToJsDate(serial: number, date1904?: boolean): Date {
  return excelSerialToUtcDate(Math.floor(serial), date1904);
}

function serialToDate(serial: number, date1904?: boolean): { y: number; m: number; d: number } {
  const d = serialToJsDate(serial, date1904);
  return { y: d.getUTCFullYear(), m: d.getUTCMonth() + 1, d: d.getUTCDate() };
}

// §18.17.7.105/107: shift whole months and clamp the day to the target month.
function shiftMonths(start: EvalValue, offset: EvalValue, endOfMonth: boolean, date1904 = false): EvalScalar {
  const serial = extendedNumber(start);
  if (!isExcelDisplayDateSerial(serial, date1904)) return formulaError('#NUM!');
  const shift = Math.trunc(extendedNumber(offset));
  // Serial zero in 1900 has no ordinary start day; serial 60 is fictitious.
  if (!date1904 && (serial < 1 || Math.floor(serial) === 60)) throw new FormulaFailure('unsupported');
  const { y, m, d } = serialToDate(serial, date1904);
  const target = y * 12 + m - 1 + shift;
  const year = Math.floor(target / 12);
  const month = target % 12;
  // In 1904 workbooks Excel accepts December 1903 results (-31 through -1).
  // Earlier result months have no established lower bound.
  if (date1904 && target < 1903 * 12 + 11) throw new FormulaFailure('unsupported');
  if (year < 1900 || year > 9999) return formulaError('#NUM!');
  // A February 1900 month end or a day clamped to its fictitious 29th
  // needs serial 60. Ordinary February days map directly in either direction.
  // Observed in Excel for Mac: EDATE(31,1) and EOMONTH(1,1) are 59, not 60;
  // one observation is not a documented rule, so these stay unsupported.
  if (!date1904 && year === 1900 && month === 1 && (endOfMonth || d >= 29)) {
    throw new FormulaFailure('unsupported');
  }
  const last = new Date(Date.UTC(year, month + 1, 0));
  if (!endOfMonth) last.setUTCDate(Math.min(d, last.getUTCDate()));
  return utcDateToExcelSerial(last, date1904);
}
