import { excelSerialToUtcDate, isExcelDisplayDateSerial, utcDateToExcelSerial } from '@silurus/ooxml-core';
import { ownValue } from '@silurus/ooxml-core/internal/own-key';
import type { Cell, DefinedName, WorksheetCellRange } from './types.js';
import { DATE_FUNCTIONS } from './formula-dates.js';
import { areaEquality, candidates, indexPart, LOOKUP_FUNCTIONS } from './formula-lookup.js';
import { STATISTICAL_FUNCTIONS } from './formula-statistics.js';
import {
  applyCmp, asciiFold, broadcast, cellTextIsNumberLike, checkSingleWildcard, compilePattern,
  createFormulaWorkBudget, errorValue, evalArray, type EvalArray, type EvalCtx, type EvalScalar, type EvalValue,
  extendedNumber, flatten, foldText, formulaError, FormulaErrorValue,
  type FormulaEvaluation, FormulaFailure, type FormulaFunction, type FormulaWorkBudget, isLogicalSpelling,
  isMulti, isNumberLikeText, MAX_AREA_CELLS, numbersOf, operand, orderKey, parseNumericText, singleCellValue, spend,
  textEquals, textOperandMatch, toBool, toNum, toScalar, toStr, wildcardMatch, wildcardStepLimit,
} from './formula-values.js';
export {
  createFormulaWorkBudget, FORMULA_WORK_UNITS, type FormulaEvaluation, type FormulaWorkBudget,
} from './formula-values.js';
// OOXML's fixed address grammar bounds belong to lexical reference parsing,
// independently of renderer geometry and its shared layout runtime.
const MAX_WORKSHEET_ROW = 1_048_576;
const MAX_WORKSHEET_COL = 16_384;

// ────────────────────────────────────────────────────────────────
// Formula evaluator (conditional-formatting rules)
//
// Handles the formulas of conditional-formatting rules: literals, A1-style
// references to the rule's own sheet (with $ absolute markers, whole columns
// and rows), defined names, operators, error values, and the functions listed
// in `FUNCTIONS`. An area where a scalar is expected makes an operator or a
// function element-wise. An expression is parsed completely before it is
// evaluated against cached cell values.
// Formula strings embed relative references that shift based on
// the evaluation cell's offset from an anchor cell:
//   - CF formulas use the top-left of the rule's `sqref` as anchor
//   - Workbook-level defined names are anchored at A1 (row 1, col 1)
// Column letters outside the defined-name anchor case are also shifted by
// the (col - anchorCol) delta; rows similarly. `$` markers pin the coord.
// ────────────────────────────────────────────────────────────────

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
  return toEvaluation(() => evalFormula(formula, singleContext(ctx)));
}

function toEvaluation(step: () => EvalValue): FormulaEvaluation {
  try {
    const value = step();
    if (value instanceof FormulaErrorValue) return { kind: 'error' };
    return { kind: 'value', value };
  } catch (error) {
    if (error instanceof FormulaFailure) return { kind: error.kind };
    // Do not silently misclassify a programming/resource failure as no match.
    throw error;
  }
}

/** Results kept for reuse, by formula node and by the row and column they
 *  depend on, or by the criteria of an *IFS function. `held` counts them in units of `MAX_HELD_UNITS`. */
interface Memo {
  results: Map<object, Map<number | string, EvalValue | FormulaFailure>>;
  ranges: Map<string, EvalArray>;
  held: number;
}
const newMemo = (): Memo => ({ results: new Map(), ranges: new Map(), held: 0 });

/** What the evaluator keeps for one sheet, so that nothing is read, sorted,
 * indexed or computed again for a cell or a paint it does not depend on.
 * - Validity: the cached values, names and date system of a loaded sheet
 *   never change. The store belongs to one cell index, which the renderer
 *   replaces together with the rules when it rebuilds a sheet's caches, and is
 *   replaced here if the names or the date system differ. Results that use
 *   TODAY or NOW live in `passing`, which every render pass empties.
 * - Memory: see `MAX_HELD_UNITS`. The entries go with the cell index. */
interface SheetStore {
  names: ReadonlyMap<string, DefinedName>;
  date1904?: boolean;
  formulas: Map<string, RuleFormula>;
  lasting: Memo;
  passing: Memo;
  lastRow?: number;
}
const sheetStores = new WeakMap<ReadonlyMap<string, Cell>, SheetStore>();

/** Library resource policy: a kept result counts 4 units, a kept area 4 for
 * each cell, which covers its index and sorted copy (about 100 bytes a cell).
 * At 2^21 units, two sheets of the default 250,000-cell limit or 50 MB, the
 * memo is emptied and fills again with what is still in use. */
const MAX_HELD_UNITS = 1 << 21;

function hold(memo: Memo, entries: number): void {
  if (memo.held + 4 * entries > MAX_HELD_UNITS) {
    memo.results.clear();
    memo.ranges.clear();
    memo.held = 0;
  }
  memo.held += 4 * entries;
}

function remember(memo: Memo, owner: object, key: number | string, result: EvalValue | FormulaFailure, cells = 1): void {
  hold(memo, cells);
  let results = memo.results.get(owner);
  if (!results) memo.results.set(owner, results = new Map());
  results.set(key, result);
}

export type SheetCtx = EvalCtx & { budget: FormulaWorkBudget; store: SheetStore };

export function sheetContext(ctx: EvalCtx): SheetCtx {
  let store = sheetStores.get(ctx.cellIndex);
  if (store?.names !== ctx.definedNames || store.date1904 !== ctx.date1904) {
    store = {
      names: ctx.definedNames, date1904: ctx.date1904, formulas: new Map(), lasting: newMemo(), passing: newMemo(),
    };
    sheetStores.set(ctx.cellIndex, store);
  }
  return { ...ctx, budget: ctx.budget ?? createFormulaWorkBudget(), store: store! };
}

/** Starts a render pass or a sheet sweep: TODAY and NOW may have moved. */
export function beginFormulaPass(ctx: SheetCtx): void {
  if (ctx.store.passing.held) ctx.store.passing = newMemo();
}

/** The context of an evaluation outside a render pass. */
function singleContext(ctx: EvalCtx): SheetCtx {
  const sheet = sheetContext(ctx);
  beginFormulaPass(sheet);
  return sheet;
}

// ── Rules ──────────────────────────────────────────────────────────────────
//
// Library resource policy, not an Excel limit (#1547). A rule is drawn for
// every cell it matches or for none: whether it is evaluated is decided once,
// from the most work any of its cells can need (`measure`), so the answer does
// not depend on the scroll position or on earlier paints (see `admitRules` in
// conditional-format.ts).

/** A formula of a rule. `once` bounds the units one cell needs, `paint` those
 *  of a viewport of `PAINT_ROWS` by `PAINT_COLS` cells painted first, and
 *  `sweep` those of every cell of the rule that is in the sheet's rows. */
export interface RuleFormula {
  node: FormulaNode | FormulaFailure;
  anchorRow: number;
  anchorCol: number;
  once: number;
  paint: number;
  sweep: number;
}

const PAINT_ROWS = 64;
const PAINT_COLS = 32;

/** Parses a rule's formula, whose relative references are anchored at the
 *  top-left of its first range, and measures its work over `sqref`. */
export function compileRuleFormula(formula: string, ctx: SheetCtx, sqref: WorksheetCellRange[]): RuleFormula {
  const first = sqref[0];
  const rule: RuleFormula = {
    node: new FormulaFailure('invalid'), anchorRow: first?.top ?? 1, anchorCol: first?.left ?? 1, once: 0, paint: 0, sweep: 0,
  };
  if (!first) return rule;
  try {
    rule.node = parseFormula(formula, ctx.definedNames, ctx.depth,
      { depth: 0, remainingNameSourceUnits: MAX_EXPANDED_NAME_SOURCE_UNITS }, ctx.sheetName);
  } catch (error) {
    if (!(error instanceof FormulaFailure)) throw error;
    rule.node = error;
    return rule;
  }
  const all = { ...first };
  for (const r of sqref) {
    all.top = Math.min(all.top, r.top);
    all.left = Math.min(all.left, r.left);
    all.bottom = Math.max(all.bottom, r.bottom);
    all.right = Math.max(all.right, r.right);
  }
  const rows = Math.max(1, Math.min(all.bottom, lastRow(ctx)) - all.top + 1);
  const cols = all.right - all.left + 1;
  measure(rule.node, -1, {
    corners: [{ ...ctx, row: all.top, col: all.left }, { ...ctx, row: all.bottom, col: all.right }],
    anchorRow: rule.anchorRow, anchorCol: rule.anchorCol, rule,
    painted: distinct(Math.min(PAINT_ROWS, rows), Math.min(PAINT_COLS, cols)), swept: distinct(rows, cols),
  });
  return rule;
}

/** The value of a rule's formula at a cell. The units `measure` allows, and
 * those of reading the longest cell text, are the evaluation's own; what the
 * data needs beyond them (long texts in a searched column) is taken from the
 * rule's `extra` for the pass, which bounds the time over hostile data. */
export function evaluateRule(
  rule: RuleFormula, sheet: SheetCtx, row: number, col: number, extra: FormulaWorkBudget,
): FormulaEvaluation {
  const { node, anchorRow, anchorCol } = rule;
  if (node instanceof FormulaFailure) return { kind: node.kind };
  const own = 2 * rule.once + 65536;
  const budget = { remaining: own + extra.remaining };
  const result = toEvaluation(() => evaluate(node, { ...sheet, row, col, anchorRow, anchorCol, budget }));
  extra.remaining = Math.max(0, Math.min(extra.remaining, budget.remaining));
  return result;
}

// Inspect an Excel error code directly without changing the CF matcher's result
// contract or doing any additional work on its evaluation path.
evaluateFormula.withErrorCode = (formula: string, ctx: EvalCtx) => {
  try {
    const value = evalFormula(formula, singleContext(ctx));
    return value instanceof FormulaErrorValue
      ? { kind: 'error', code: value.code } as const
      : { kind: 'value', value } as const;
  } catch (error) {
    if (error instanceof FormulaFailure) return { kind: error.kind, code: error.code } as const;
    throw error;
  }
};

interface Tok {
  kind: 'num' | 'str' | 'op' | 'lparen' | 'rparen' | 'comma' | 'ref' | 'name' | 'bool' | 'colon' | 'error';
  text: string;
  /** For 'ref': pre-parsed reference. */
  ref?: { colAbs: boolean; col: number; rowAbs: boolean; row: number };
}

const OP_CHARS = new Set(['<', '>', '=', '+', '-', '*', '/', '&', '^', '%']);

function tokenize(formula: string, sheetName?: string): Tok[] {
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
    // A reference qualified with this sheet's own name is a plain reference.
    // [MS-OI29500] 3.2.3.1.2 excludes sheet-qualified references from a
    // cfRule, but a defined name's formula always carries them. The cached
    // values of another sheet are not available here (each sheet is parsed on
    // its own), so its cells are unsupported, never read from this sheet.
    if (c === "'") {
      const m = /^'((?:[^']|'')*)'!/u.exec(s.slice(i));
      if (!m) throw new FormulaFailure('unsupported');
      checkSheet(m[1]!.replace(/''/gu, "'"), sheetName);
      i += m[0].length;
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
      if (s[i] === '!') { checkSheet(text, sheetName); i++; continue; }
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
    // External references, arrays and future syntax are outside this
    // evaluator. Skipping a token would evaluate a different expression.
    throw new FormulaFailure('unsupported');
  }
  return toks;
}

function checkSheet(qualifier: string, sheetName: string | undefined): void {
  if (sheetName !== undefined && qualifier !== sheetName && !textEquals(qualifier, sheetName)) {
    throw new FormulaFailure('unsupported');
  }
}

// Names and sheet names may use any letter; every non-ASCII character is
// taken as one, and a spelling that names nothing is unsupported.
function isIdentStart(c: string): boolean {
  return (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z') || c === '_' || c > '\x7f';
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

/** The two corners of a whole-column (`$A:$C`) or whole-row (`1:3`) range. */
function wholeRange(from: string, to: string | undefined): FormulaNode {
  const spelling = /^(\$?)(?:([A-Za-z]{1,3})|(\d{1,7}))$/u;
  const a = spelling.exec(from);
  const b = spelling.exec(to ?? '');
  if (!a || !b || !a[2] !== !b[2]) throw new FormulaFailure('unsupported');
  const corner = (m: RegExpExecArray, last: boolean): CellRef => {
    const ref = m[2]
      ? tryParseCellRef(`${m[0]}$${last ? MAX_WORKSHEET_ROW : 1}`)
      : tryParseCellRef(`$${last ? 'XFD' : 'A'}${m[0]}`);
    if (!ref) throw new FormulaFailure('unsupported');
    return ref;
  };
  return { t: 'range', a: corner(a, false), b: corner(b, true) };
}

// The whole expression is parsed into a tree before anything is evaluated, so
// IF evaluates only the selected branch and IFERROR/IS* observe an error
// value produced anywhere inside their argument (see `callFunc`).
type FormulaNode = {
  /** What the value depends on; see `traits`. */
  k?: number;
  /** The result is kept for the cells it is the same for; see `measure`. */
  shared?: boolean;
} & (
  | { t: 'lit'; v: EvalScalar }
  | { t: 'ref'; ref: CellRef }
  | { t: 'range'; a: CellRef; b: CellRef }
  | { t: 'neg' | 'pos'; e: FormulaNode }
  /** `times` percent signs in a row. */
  | { t: 'pct'; e: FormulaNode; times: number }
  /** A comparison (not chained: a second comparison operator is unsupported). */
  | { t: 'bin'; op: string; l: FormulaNode; r: FormulaNode }
  /** A left-associative `&`, `+`/`-`, `*`/`/` or `^` run, kept flat so
   *  evaluation loops over it instead of recursing once per operator. */
  | { t: 'chain'; first: FormulaNode; rest: { op: string; r: FormulaNode }[] }
  | { t: 'call'; name: string; args: FormulaNode[] }
  /** A workbook defined name; its body anchors relative references at A1. */
  | { t: 'name'; body: FormulaNode }
);

interface Parser {
  toks: Tok[];
  pos: number;
  budget: ParseBudget;
  names: ReadonlyMap<string, DefinedName>;
  sheetName?: string;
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

function evalFormula(formula: string, ctx: SheetCtx): EvalValue {
  // An exhausted budget parses nothing.
  spend(ctx, formula.length + 1);
  const { row, col, anchorRow, anchorCol, store } = ctx;
  const key = `${row}:${col}:${anchorRow}:${anchorCol}:${formula}`;
  let rule = store.formulas.get(key);
  if (!rule) {
    rule = compileRuleFormula(formula, ctx, [{ top: anchorRow, left: anchorCol, bottom: row, right: col }]);
    store.formulas.set(key, rule);
  }
  if (rule.node instanceof FormulaFailure) throw rule.node;
  return evaluate(rule.node, ctx);
}

function parseFormula(
  formula: string,
  names: ReadonlyMap<string, DefinedName>,
  nameDepth: number,
  budget: ParseBudget,
  sheetName?: string,
): FormulaNode {
  // The stored grammar is an expression; accept the conventional display '='
  // prefix too, without interpreting a second '=' as an empty operand.
  const source = formula.trim();
  const toks = tokenize(source.startsWith('=') ? source.slice(1) : source, sheetName);
  const p: Parser = { toks, pos: 0, budget, names, nameDepth, sheetName };
  const node = parseExpr(p);
  if (p.pos !== toks.length) throw new FormulaFailure('unsupported');
  return node;
}

/** Functions whose value changes without their arguments changing. */
const VOLATILE_FUNCTIONS = new Set(['TODAY', 'NOW']);

const ROW_DEPENDENT = 1;
const COL_DEPENDENT = 2;
const VOLATILE = 4;
/** An area is read somewhere below the node, so its result is worth keeping. */
const HEAVY = 8;

/** Which of the formatted cell's row, its column and the clock the value of
 *  a node depends on, and whether it is heavy. */
function traits(n: FormulaNode): number {
  const all = (nodes: FormulaNode[]) => nodes.reduce((k, e) => k | traits(e), 0);
  const corner = (r: CellRef) => (r.rowAbs ? 0 : ROW_DEPENDENT) | (r.colAbs ? 0 : COL_DEPENDENT);
  const of = (): number => {
    switch (n.t) {
      case 'lit': return 0;
      case 'ref': return corner(n.ref);
      case 'range': return corner(n.a) | corner(n.b) | HEAVY;
      case 'neg': case 'pos': case 'pct': return traits(n.e);
      case 'bin': return all([n.l, n.r]);
      case 'chain': return traits(n.first) | all(n.rest.map((part) => part.r));
      case 'name': return traits(n.body);
      case 'call': return all(n.args) | (VOLATILE_FUNCTIONS.has(n.name) ? VOLATILE : 0)
        | (n.args.length ? 0 : n.name === 'ROW' ? ROW_DEPENDENT : n.name === 'COLUMN' ? COL_DEPENDENT : 0);
    }
  };
  return n.k ??= of();
}

type Extent = readonly [rows: number, cols: number];

interface Measured {
  /** The rule's first and last cell. */
  corners: readonly [SheetCtx, SheetCtx];
  anchorRow: number;
  anchorCol: number;
  rule: RuleFormula;
  painted: Distinct;
  swept: Distinct;
}

/** How many of `rows` by `cols` cells have a value of their own, by what the
 *  value depends on: nothing, the row, the column or both. */
type Distinct = readonly [number, number, number, number];
const distinct = (rows: number, cols: number): Distinct => [1, rows, cols, rows * cols];

/** The largest extent a range has for any cell of the rule. */
function rangeExtent(n: FormulaNode & { t: 'range' }, { corners, anchorRow, anchorCol }: Measured): Extent {
  let rows = 1;
  let cols = 1;
  for (const corner of corners) {
    const { r1, c1, r2, c2 } = rangeRect(n.a, n.b, { ...corner, anchorRow, anchorCol });
    cols = Math.max(cols, c2 - c1 + 1);
    rows = Math.max(rows, (r2 - r1 + 1) * cols > CLIPPED_AREA_CELLS ? Math.min(r2, Math.max(r1, lastRow(corner) + 1)) - r1 + 1 : r2 - r1 + 1);
  }
  return [rows, cols];
}

/** The expression a defined name stands for. */
const named = (n: FormulaNode) => (n.t === 'name' ? n.body : n);

const SORTING = /^(LARGE|SMALL|MEDIAN|RANK|PERCENTILE|QUARTILE)/u;
const SEARCHING = /^(MATCH|.?LOOKUP)$/u;
const SELECTING = /IFS?$/u;

/** The units a function spends on `cells` cells of its areas. An equality
 * test, a lookup or a rank in rows that stay the same for the rule is read off
 * an index or a sorted copy, built once. */
function areaUnits({ name, args }: FormulaNode & { t: 'call' }, cells: number): number {
  const indexed = Math.min(cells, 64 + cells / 4096);
  if (SELECTING.test(name)) {
    // An operator or wildcard written in the criterion makes it a scan.
    const written = args.map((a) => JSON.stringify(a.t === 'range' ? a.t : a));
    if (args.some((a, i) => named(a).t !== 'range' && a.t !== 'lit' && !/"v":"[^"]*[<>*?]/u.test(written[i]!))) return indexed;
    // A wildcard reads the characters of each text.
    return written.some((a) => /"v":"[^"]*[*?]/u.test(a)) ? 8 * cells : 2 * cells;
  }
  const area = args.find((a) => traits(a) & HEAVY);
  const plain = area && named(area);
  const kept = plain?.t === 'range' && plain.a.rowAbs && plain.b.rowAbs;
  return SORTING.test(name) ? (kept ? indexed : 6 * cells) : SEARCHING.test(name) && plain?.t === 'range' ? indexed : cells;
}

/** Adds the units of a node to its rule, marks the nodes whose results are
 * kept, and returns the largest extent of its value. `outer`: what the
 * closest kept node around it depends on. A node is kept if it depends on
 * less than that: a call, whose result is one value for each row or column,
 * or any node that is the same for the whole rule. */
function measure(n: FormulaNode, outer: number, m: Measured): Extent {
  const k = traits(n);
  if (!(k & HEAVY)) return [1, 1];
  const depends = k & ~HEAVY;
  n.shared = n.t !== 'range' && n.t !== 'name' && depends !== outer && (outer < 0 || n.t === 'call' || !(k & 3));
  if (n.shared) outer = depends;
  const repeat = (units: number, dependence: number) => {
    m.rule.paint += units * m.painted[(dependence & 3) as 0];
    m.rule.sweep += units * m.swept[(dependence & 3) as 0];
  };
  const add = (units: number) => {
    m.rule.once += units;
    repeat(units, outer);
  };
  const widest = (extents: Extent[]): Extent => [Math.max(1, ...extents.map((e) => e[0])), Math.max(1, ...extents.map((e) => e[1]))];
  switch (n.t) {
    case 'range': {
      const e = rangeExtent(n, m);
      const cells = e[0] * e[1];
      if (cells > MAX_AREA_CELLS) add(Infinity);
      const kept = n.a.rowAbs && n.b.rowAbs;
      // Reading, indexing or sorting kept columns is done once for the sheet.
      const read = kept ? cells : cells > 64 ? (lastRow(m.corners[0]) + 1) * e[1] : 0;
      repeat(16 * read, k & COL_DEPENDENT);
      if (!kept) add(cells > 64 ? cells / 8 : cells);
      return e;
    }
    case 'name': return measure(n.body, outer, { ...m, anchorRow: 1, anchorCol: 1 });
    case 'neg': case 'pos': case 'pct': case 'bin': case 'chain': {
      const parts = n.t === 'bin' ? [n.l, n.r] : n.t === 'chain' ? [n.first, ...n.rest.map((part) => part.r)] : [n.e];
      const e = widest(parts.map((part) => measure(part, outer, m)));
      // An equality with an area of the sheet is read off its index.
      const indexed = n.t === 'bin' && (n.op === '=' || n.op === '<>') && parts.filter((part) => named(part).t === 'range').length === 1;
      add(e[0] * e[1] * (indexed ? 1 / 4 : parts.length));
      return e;
    }
    case 'call': {
      const areas = ownValue(FUNCTIONS, n.name)![2] ?? 0;
      // These take the place of an area, not its cells.
      const placed = /^(ROWS?|COLUMNS?|INDEX)$/u.test(n.name);
      const extents = n.args.map((a, i) => (!i && placed && a.t === 'range' ? rangeExtent(a, m) : measure(a, outer, m)));
      if (placed) {
        const [rows, cols] = extents[0] ?? [1, 1];
        const whole = (a?: FormulaNode) => !a || (a.t === 'lit' && !a.v);
        const [, r, c] = n.args;
        const e: Extent = n.name === 'ROW' ? [rows, 1] : n.name === 'COLUMN' ? [1, cols] : n.name !== 'INDEX' ? [1, 1]
          : [whole(r) ? rows : 1, whole(c) && !(n.args.length === 2 && rows === 1) ? cols : 1];
        add(e[0] * e[1]);
        return e;
      }
      const isArea = (i: number) => ((areas >> i) & 1) === 1;
      const own = widest(extents.filter((_, i) => !isArea(i)));
      const cells = extents.reduce((sum, e, i) => sum + (isArea(i) ? e[0] * e[1] : 0), 0);
      add(own[0] * own[1] * (1 + areaUnits(n, cells)));
      return n.name === 'IFS' ? widest(extents) : own;
    }
    default: return [1, 1];
  }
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
function parseMul(p: Parser): FormulaNode { return parseChain(p, ['*', '/'], parsePow); }
// Microsoft's operator precedence: negation binds tighter than `%`, `%` than
// `^`, and `^` than `*` and `/`, so -2^2 is 4. Equal operators run left to right.
function parsePow(p: Parser): FormulaNode { return parseChain(p, ['^'], parsePercent); }
function parsePercent(p: Parser): FormulaNode {
  const e = parseUnary(p);
  let times = 0;
  while (peek(p)?.kind === 'op' && peek(p)!.text === '%') { consume(p); times++; }
  // Any number has reached 0 after 400 divisions by 100.
  if (times) return { t: 'pct', e, times: Math.min(times, 400) };
  return e;
}

// §18.17.3: a numeric result outside the representable range is #NUM!.
// Use only for direct arithmetic and the EXP/POWER results below. A blanket
// node-level conversion would misclassify legacy rounding helpers whose
// intermediate can overflow although the mathematical result is finite.
// Correcting those algorithms and aggregate overflow is separate work.
function numericResult(value: number): EvalScalar {
  return Number.isFinite(value) ? value : formulaError('#NUM!');
}

function applyBinary(op: string, a: EvalScalar, b: EvalScalar, ctx: EvalCtx): EvalScalar {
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
    case '^': return power(toNum(a), toNum(b));
    default:
      if (typeof a === 'number' && typeof b === 'number') return compareNumbers(op, a, b);
      return applyCmp(op, operand(a), operand(b), ctx);
  }
}

/** An operator on two values, element by element when either is an array. */
function binary(op: string, l: EvalValue, r: EvalValue, ctx: EvalCtx): EvalValue {
  if (isMulti(l) !== isMulti(r) && (op === '=' || op === '<>')) {
    const [area, value] = (isMulti(l) ? [l, r] : [r, l]) as [EvalArray, EvalValue];
    const result = areaEquality(area, toScalar(value), op === '=', ctx);
    if (result) return result;
  }
  return isMulti(l) || isMulti(r)
    ? broadcast([l, r], ctx, (v) => applyBinary(op, v[0]!, v[1]!, ctx))
    : applyBinary(op, toScalar(l), toScalar(r), ctx);
}

function power(base: number, exponent: number): EvalScalar {
  // §18.17.7.255: zero to a nonpositive power is #DIV/0!; negative
  // bases with fractional exponents and unrepresentable results are #NUM!.
  // The section explicitly includes exponent zero in the #DIV/0! domain.
  if (base === 0 && exponent <= 0) return formulaError('#DIV/0!');
  return numericResult(Math.pow(base, exponent));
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

/** An empty argument, as in `MATCH(A1,$B:$B,)`: a blank, which reads as 0,
 *  FALSE or empty text ([MS-OI29500] 3.2.3.1.2 admits them in a rule). */
const EMPTY_ARGUMENT: FormulaNode = { t: 'lit', v: null };

function parseArgument(p: Parser): FormulaNode {
  const next = peek(p)?.kind;
  return next === 'comma' || next === 'rparen' ? EMPTY_ARGUMENT : parseExpr(p);
}

function parsePrimary(p: Parser): FormulaNode {
  const t = consume(p);
  if (!t) throw new FormulaFailure('invalid');
  if ((t.kind === 'num' || t.kind === 'name') && peek(p)?.kind === 'colon') {
    consume(p);
    return wholeRange(t.text, consume(p)?.text);
  }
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
        args.push(parseArgument(p));
        while (peek(p)?.kind === 'comma') {
          consume(p);
          args.push(parseArgument(p));
        }
      }
      const next = consume(p);
      if (!next || next.kind !== 'rparen') throw new FormulaFailure('invalid');
      const name = functionName(t.text);
      checkArity(name, args.length);
      // An aggregate counts an empty argument in its own way.
      if (args.includes(EMPTY_ARGUMENT) && FUNCTIONS[name]![2] === -1 && name !== 'INDEX') {
        throw new FormulaFailure('unsupported');
      }
      // An empty branch of IF is the number 0.
      if (name === 'IF') args.forEach((a, i) => { if (a === EMPTY_ARGUMENT) args[i] = { t: 'lit', v: 0 }; });
      return { t: 'call', name, args };
    }
    // Library admission is whole-expression, independently of IF's lazy
    // value evaluation: an unsupported name/body cannot be hidden in the
    // branch not taken and then incorrectly suppress another CF rule.
    const dn = lookupDefinedName(p.names, t.text);
    if (!dn || p.nameDepth >= MAX_DEFINED_NAME_DEPTH) throw new FormulaFailure('unsupported');
    if (dn.formula.length > p.budget.remainingNameSourceUnits) throw new FormulaFailure('unsupported');
    p.budget.remainingNameSourceUnits -= dn.formula.length;
    return { t: 'name', body: parseFormula(dn.formula, p.names, p.nameDepth + 1, p.budget, p.sheetName) };
  }
  throw new FormulaFailure('invalid');
}

function evaluate(n: FormulaNode, ctx: SheetCtx): EvalValue {
  return n.shared ? sharedResult(n, ctx) : evaluateAfresh(n, ctx);
}

/** The result of a shared node, computed for the first cell that needs it. */
function sharedResult(n: FormulaNode, ctx: SheetCtx): EvalValue {
  const k = traits(n);
  const memo = k & VOLATILE ? ctx.store.passing : ctx.store.lasting;
  const cell = (k & ROW_DEPENDENT ? ctx.row : 0) * (MAX_WORKSHEET_COL + 1) + (k & COL_DEPENDENT ? ctx.col : 0);
  let result = memo.results.get(n)?.get(cell);
  if (result === undefined) {
    try {
      result = evaluateAfresh(n, ctx);
    } catch (error) {
      // Work that ran out may be granted another time.
      if (!(error instanceof FormulaFailure) || ctx.budget.remaining <= 0) throw error;
      result = error;
    }
    // An array for each row is only an intermediate result.
    const cells = Array.isArray(result) ? result.length : 1;
    if (cells === 1 || !(k & 3)) {
      remember(memo, n, cell, result, cells);
    }
  }
  if (result instanceof FormulaFailure) throw result;
  return result;
}

function evaluateAfresh(n: FormulaNode, ctx: SheetCtx): EvalValue {
  // Excel errors are values at every expression boundary, including a
  // compound operator expression. ISNUMBER/COUNT must inspect them just
  // as they inspect a cached error cell. Only operand coercion raises them.
  return errorValue(() => evaluateNode(n, ctx));
}

function evaluateNode(n: FormulaNode, ctx: SheetCtx): EvalValue {
  spend(ctx, 1);
  switch (n.t) {
    case 'lit': return n.v;
    case 'ref': return resolveRef(n.ref, ctx);
    case 'range': return readRect(rangeRect(n.a, n.b, ctx), ctx);
    case 'neg': return unary(n.e, ctx, (v) => -v);
    case 'pos': return unary(n.e, ctx, (v) => v);
    case 'pct': return unary(n.e, ctx, (v) => { for (let i = 0; i < n.times; i++) v /= 100; return v; });
    case 'bin': return binary(n.op, evaluate(n.l, ctx), evaluate(n.r, ctx), ctx);
    case 'chain': {
      let acc = evaluate(n.first, ctx);
      for (const { op, r } of n.rest) acc = binary(op, acc, evaluate(r, ctx), ctx);
      return acc;
    }
    case 'call': return callFunc(n.name, n.args, ctx);
    // Workbook-level defined names anchor at A1 for relative-ref shifts.
    case 'name': return evaluate(n.body, { ...ctx, anchorRow: 1, anchorCol: 1 });
  }
}

function unary(e: FormulaNode, ctx: SheetCtx, f: (v: number) => number): EvalValue {
  return broadcast([evaluate(e, ctx)], ctx, (v) => f(toNum(v[0]!)));
}

// Argument counts of the supported functions, from their signatures in
// ECMA-376 Part 1 §18.17.7 (IFS and CONCAT are later Excel functions with the
// same documented form). A call outside them is not a valid formula, so it is
// invalid rather than evaluated with a missing argument read as blank (which
// made NOT() TRUE). The 255-argument ceiling is library admission policy,
// not a normative maximum: §18.17.2 encourages support for at least 255.
// IF requires its logical test and value-if-true slot (§18.17.7.147). Names
// not listed are not implemented and fail as
// unsupported during whole-expression admission, including an unused IF branch.
// The third entry says which arguments take an area; see `FormulaFunction`.
const FUNCTIONS: Readonly<Record<string, FormulaFunction>> = {
  AND: [1, 255, -1], OR: [1, 255, -1], NOT: [1, 1], IF: [2, 3], IFERROR: [2, 2], IFS: [2, 254, -1],
  TRUE: [0, 0], FALSE: [0, 0],
  ISBLANK: [1, 1], ISNUMBER: [1, 1], ISTEXT: [1, 1], ISNONTEXT: [1, 1],
  ISERROR: [1, 1], ISERR: [1, 1], ISNA: [1, 1], ISLOGICAL: [1, 1],
  ROUNDDOWN: [2, 2], ROUNDUP: [2, 2], ROUND: [2, 2], INT: [1, 1], TRUNC: [1, 2],
  CEILING: [2, 2], FLOOR: [2, 2], MOD: [2, 2], POWER: [2, 2], SQRT: [1, 1],
  ABS: [1, 1], SIGN: [1, 1], EXP: [1, 1], LN: [1, 1], LOG10: [1, 1],
  MIN: [1, 255, -1], MAX: [1, 255, -1], SUM: [1, 255, -1], AVERAGE: [1, 255, -1],
  COUNT: [1, 255, -1], COUNTA: [1, 255, -1], COUNTBLANK: [1, 1, -1],
  COUNTIF: [2, 2, 1], SUMIF: [2, 3, 5], AVERAGEIF: [2, 3, 5],
  LEN: [1, 1], LEFT: [1, 2], RIGHT: [1, 2], MID: [3, 3], UPPER: [1, 1], LOWER: [1, 1],
  TRIM: [1, 1], EXACT: [2, 2], FIND: [2, 3], SEARCH: [2, 3],
  CONCATENATE: [1, 255],
  // Later Excel CONCAT syntax admits at most 253 text arguments:
  // https://support.microsoft.com/en-us/excel/functions/concat-function
  CONCAT: [1, 253, -1], T: [1, 1, -1], N: [1, 1, -1], VALUE: [1, 1],
  ROW: [0, 1, -1], COLUMN: [0, 1, -1],
  TODAY: [0, 0], NOW: [0, 0], DATE: [3, 3], YEAR: [1, 1], MONTH: [1, 1], DAY: [1, 1],
  WEEKDAY: [1, 2], EDATE: [2, 2, -1], EOMONTH: [2, 2, -1],
  IFNA: [2, 2], NA: [0, 0],
  COUNTIFS: [2, 254, -1], SUMIFS: [3, 255, -1], AVERAGEIFS: [3, 255, -1], MAXIFS: [3, 255, -1], MINIFS: [3, 255, -1],
  ISEVEN: [1, 1, -1], ISODD: [1, 1, -1], ROWS: [1, 1, -1], COLUMNS: [1, 1, -1],
  CHOOSE: [2, 255], ...LOOKUP_FUNCTIONS, ...STATISTICAL_FUNCTIONS, ...DATE_FUNCTIONS,
};

// Functions added after ECMA-376 are stored with the `_xlfn.` prefix
// ([MS-XLSX] 2.2.2 future functions); the unprefixed spelling stays accepted
// as before. Any other prefixed name is unsupported.
const FUTURE_FUNCTIONS = new Set([
  'IFNA', 'IFS', 'CONCAT', 'MAXIFS', 'MINIFS', 'ISOWEEKNUM', 'RANK.EQ', 'RANK.AVG', 'PERCENTILE.INC',
  'PERCENTILE.EXC', 'QUARTILE.INC', 'QUARTILE.EXC', 'STDEV.S', 'STDEV.P', 'VAR.S', 'VAR.P',
]);

function functionName(spelling: string): string {
  const name = spelling.toUpperCase();
  if (!name.startsWith('_XLFN.')) return name;
  const bare = name.slice(6);
  return FUTURE_FUNCTIONS.has(bare) ? bare : name;
}

function checkArity(name: string, count: number): void {
  const arity = ownValue(FUNCTIONS, name);
  if (!arity) throw new FormulaFailure('unsupported');
  // IFS and COUNTIFS take condition/value or range/criteria pairs; the other
  // *IFS functions add a leading target range.
  const pairs = name === 'IFS' || name === 'COUNTIFS';
  const targetPairs = name === 'SUMIFS' || name === 'AVERAGEIFS' || name === 'MAXIFS' || name === 'MINIFS';
  if (count < arity[0] || count > arity[1] || (pairs && count % 2 !== 0) || (targetPairs && count % 2 !== 1)) {
    throw new FormulaFailure('invalid');
  }
}

/** Sheet coordinates of a reference evaluated at `ctx`'s cell. An offset that
 * leaves the sheet continues from its opposite edge ([MS-XLSB] 2.5.98.92
 * RgceLocRel): Excel writes the cell above a rule anchored in row 1 as row
 * 1048576. */
function refCoord(ref: CellRef, ctx: EvalCtx): { row: number; col: number } {
  return {
    col: ref.colAbs ? ref.col : wrap(ref.col + (ctx.col - ctx.anchorCol), MAX_WORKSHEET_COL),
    row: ref.rowAbs ? ref.row : wrap(ref.row + (ctx.row - ctx.anchorRow), MAX_WORKSHEET_ROW),
  };
}

function wrap(n: number, size: number): number {
  return ((n - 1) % size + size) % size + 1;
}

function resolveRef(ref: CellRef, ctx: EvalCtx): EvalScalar {
  const { row, col } = refCoord(ref, ctx);
  return cellValueToEval(ctx.cellIndex.get(`${row}:${col}`));
}

// An area above this size is not read past the row below the sheet's last cell.
const CLIPPED_AREA_CELLS = 4096;

/** `keep`: the rows are absolute, so the area may be kept for the sheet. */
interface CellRect { r1: number; c1: number; r2: number; c2: number; keep?: boolean }

function rangeRect(a: CellRef, b: CellRef, ctx: EvalCtx): CellRect {
  const pa = refCoord(a, ctx);
  const pb = refCoord(b, ctx);
  return {
    r1: Math.min(pa.row, pb.row), c1: Math.min(pa.col, pb.col),
    r2: Math.max(pa.row, pb.row), c2: Math.max(pa.col, pb.col),
    keep: a.rowAbs && b.rowAbs,
  };
}

/** The last row of the sheet that has a cell. */
function lastRow(ctx: SheetCtx): number {
  let last = ctx.store.lastRow;
  if (last === undefined) {
    last = 0;
    for (const cell of ctx.cellIndex.values()) last = Math.max(last, cell.row);
    ctx.store.lastRow = last;
  }
  return last;
}

/** Cached values of `rect`. A large area stops one row below the last cell of
 * the sheet; see `EvalArray.more`. An area with absolute rows is the same for
 * many cells, so it is kept; one that moves or grows with the row is cut out of
 * the kept columns it lies in. */
function readRect({ r1, c1, r2, c2, keep }: CellRect, ctx: SheetCtx): EvalArray {
  const cols = c2 - c1 + 1;
  let end = r2;
  if ((r2 - r1 + 1) * cols > CLIPPED_AREA_CELLS) end = Math.min(r2, Math.max(r1, lastRow(ctx) + 1));
  const cells = (end - r1 + 1) * cols;
  if (cells > MAX_AREA_CELLS) throw new FormulaFailure('unsupported');
  const memo = ctx.store.lasting;
  const key = `${r1}:${c1}:${r2}:${c2}`;
  const kept = keep && memo.ranges.get(key);
  if (kept) return kept;
  const depth = lastRow(ctx) + 1;
  if (!keep && cells > 64 && end <= depth && depth * cols <= MAX_AREA_CELLS) {
    const area = readRect({ r1: 1, c1, r2: depth, c2, keep: true }, ctx);
    spend(ctx, cells >> 3);
    const part = evalArray(area.slice((r1 - 1) * cols, end * cols), cols, r2 - end);
    part.source = { area, row: r1 - 1 };
    return part;
  }
  if (!keep) spend(ctx, cells);
  const out: EvalScalar[] = [];
  for (let r = r1; r <= end; r++) {
    for (let c = c1; c <= c2; c++) {
      out.push(cellValueToEval(ctx.cellIndex.get(`${r}:${c}`)));
    }
  }
  const values = evalArray(out, cols, r2 - end);
  if (keep) {
    values.source = { area: values, row: 0 };
    hold(memo, cells);
    memo.ranges.set(key, values);
  }
  return values;
}

/** The cell rectangle a reference node denotes at `ctx`, or null for any
 *  other expression. A defined name's body anchors at A1, as in `evaluate`. */
function referenceRect(n: FormulaNode, ctx: SheetCtx): CellRect | null {
  switch (n.t) {
    case 'ref': { const { row, col } = refCoord(n.ref, ctx); return { r1: row, c1: col, r2: row, c2: col, keep: n.ref.rowAbs }; }
    case 'range': return rangeRect(n.a, n.b, ctx);
    case 'name': return referenceRect(n.body, { ...ctx, anchorRow: 1, anchorCol: 1 });
    case 'call': {
      // INDEX of a reference is itself a reference (§18.17.7.166).
      const area = n.name === 'INDEX' ? referenceRect(n.args[0]!, ctx) : null;
      if (!area) return null;
      const part = indexPart(area.r2 - area.r1 + 1, area.c2 - area.c1 + 1,
        n.args.map((node, i) => (i ? evaluate(node, ctx) : null)));
      const r1 = area.r1 + part.r;
      const c1 = area.c1 + part.c;
      return {
        r1, c1, r2: r1 + part.rows - 1, c2: c1 + part.cols - 1,
        keep: area.keep && r1 === area.r1 && part.rows > 1,
      };
    }
    default: return null;
  }
}

/** ROWS or COLUMNS. A selected reference is measured without reading it:
 * cell contents matter only in a condition or in a computed argument. */
function extent(n: FormulaNode, ctx: SheetCtx, vertical: boolean): EvalScalar {
  if (n.t === 'name') return extent(n.body, { ...ctx, anchorRow: 1, anchorCol: 1 }, vertical);
  const rect = referenceRect(n, ctx);
  if (rect) return vertical ? rect.r2 - rect.r1 + 1 : rect.c2 - rect.c1 + 1;
  if (n.t === 'call' && (n.name === 'IF' || n.name === 'IFS')) {
    const isIf = n.name === 'IF';
    for (let i = 0; i < (isIf ? 1 : n.args.length); i += 2) {
      const test = evaluate(n.args[i]!, ctx);
      if (isIf && isMulti(test)) break;
      const condition = isIf ? toBool(test) : ifsCondition(test);
      if (condition instanceof FormulaErrorValue) return condition;
      if (condition) return extent(n.args[i + 1]!, ctx, vertical);
      if (isIf) return n.args[2] ? extent(n.args[2], ctx, vertical) : 1;
    }
  }
  const value = evaluate(n, ctx);
  if (value instanceof FormulaErrorValue) return value;
  if (!Array.isArray(value)) return 1;
  return vertical ? value.length / value.cols + value.more : value.cols;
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
function resizedTargetValues(rangeNode: FormulaNode, targetNode: FormulaNode, ctx: SheetCtx): EvalArray | null {
  const range = referenceRect(rangeNode, ctx);
  const target = referenceRect(targetNode, ctx);
  if (!range || !target) return null;
  const r2 = target.r1 + (range.r2 - range.r1);
  const c2 = target.c1 + (range.c2 - range.c1);
  if (r2 > MAX_WORKSHEET_ROW || c2 > MAX_WORKSHEET_COL) {
    throw new FormulaFailure('unsupported');
  }
  return readRect({ r1: target.r1, c1: target.c1, r2, c2, keep: range.keep && target.keep }, ctx);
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

function callFunc(name: string, argNodes: FormulaNode[], ctx: SheetCtx): EvalValue {
  const arg = (i: number) => evaluate(argNodes[i]!, ctx);
  // Functions that must not evaluate every argument first.
  switch (name) {
    // IF returns the selected branch only (§18.17.7.147): an error in a branch
    // not taken, e.g. the division in IF(B1=0,FALSE,A1/B1>1), does not
    // become the result. An error in a condition does.
    case 'IF': {
      const test = arg(0);
      if (!isMulti(test)) return toBool(test) ? arg(1) : argNodes.length > 2 ? arg(2) : false;
      // An element that selects an empty cell is 0, as in MIN(IF(…)).
      return broadcast([test, arg(1), argNodes.length > 2 ? arg(2) : false], ctx,
        ([t, a, b]) => (toBool(t!) ? a : b) ?? 0);
    }
    case 'CHOOSE': {
      const index = arg(0);
      const pick = (v: EvalValue): number => {
        const k = Math.trunc(toNum(v));
        if (k < 1 || k >= argNodes.length) throw new FormulaFailure('error', '#VALUE!');
        return k;
      };
      if (!isMulti(index)) return arg(pick(index));
      return broadcast([index, ...argNodes.slice(1).map((n) => evaluate(n, ctx))], ctx, (v) => v[pick(v[0]!)] ?? 0);
    }
    // §18.17.7.148: IFERROR reads an empty-cell argument as empty text,
    // rather than leaving an empty-cell value for ISBLANK to observe.
    case 'IFERROR':
    case 'IFNA': {
      const replaced = (v: EvalScalar) => v instanceof FormulaErrorValue && (name === 'IFERROR' || v.code === '#N/A');
      const v = arg(0);
      if (isMulti(v)) return broadcast([v, arg(1)], ctx, ([x, y]) => (replaced(x!) ? y : x) ?? '');
      const s = toScalar(v);
      return (replaced(s) ? arg(1) : s) ?? '';
    }
    case 'ROWS':
    case 'COLUMNS':    return extent(argNodes[0]!, ctx, name === 'ROWS');
    // ROW()/COLUMN() are the evaluated cell; with a reference argument they
    // are that reference's row or column numbers.
    case 'ROW':
    case 'COLUMN': {
      const node = argNodes[0];
      const rect = node ? referenceRect(node, ctx) : { r1: ctx.row, c1: ctx.col, r2: ctx.row, c2: ctx.col };
      if (!rect) throw new FormulaFailure('unsupported');
      const [from, to] = name === 'ROW' ? [rect.r1, rect.r2] : [rect.c1, rect.c2];
      const n = to - from + 1;
      if (n === 1) return from;
      if (n > MAX_AREA_CELLS) throw new FormulaFailure('unsupported');
      spend(ctx, n);
      return evalArray(Array.from({ length: n }, (_, i) => from + i), name === 'ROW' ? 1 : n);
    }
    case 'INDEX': {
      const rect = referenceRect({ t: 'call', name, args: argNodes }, ctx);
      if (!rect) break;
      const values = readRect(rect, ctx);
      return values.length === 1 ? values[0]! : values;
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
  // Direct target references of SUMIF and AVERAGEIF are resized.
  const args = argNodes.map((n, i) => (i === 2 && (name === 'SUMIF' || name === 'AVERAGEIF')
    && resizedTargetValues(argNodes[0]!, n, ctx)) || evaluate(n, ctx));
  const [, , areas = 0, run] = ownValue(FUNCTIONS, name)!;
  const isArea = (i: number) => ((areas >> i) & 1) === 1;
  const call = (values: EvalValue[]) => (run
    ? run(values, ctx, (i) => Array.isArray(values[i]) || referenceRect(argNodes[i]!, ctx) !== null)
    : callBuiltin(name, values, ctx));
  if (!args.some((a, i) => isMulti(a) && !isArea(i))) return call(args);
  return broadcast(args.map((a, i) => (isArea(i) ? null : a)), ctx,
    (values) => toScalar(call(values.map((v, i) => (isArea(i) ? args[i]! : v)))));
}

/** Functions of already evaluated arguments. An area reaches only the
 *  arguments that `FUNCTIONS` marks. */
function callBuiltin(name: string, args: EvalValue[], ctx: SheetCtx): EvalValue {
  switch (name) {
    // ── Logic ───────────────────────────────────────────────────────────────
    case 'NOT':        return !toBool(args[0]);
    case 'TRUE':       return true;
    case 'FALSE':      return false;
    // ── Type checks ─────────────────────────────────────────────────────────
    // A blank is not an error value. ISERR excludes #N/A and ISNA accepts
    // only #N/A.
    case 'ISERROR':    return toScalar(args[0]) instanceof FormulaErrorValue;
    case 'ISERR':      { const v = toScalar(args[0]); return v instanceof FormulaErrorValue && v.code !== '#N/A'; }
    case 'ISNA':       { const v = toScalar(args[0]); return v instanceof FormulaErrorValue && v.code === '#N/A'; }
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
    case 'POWER':      return power(toNum(args[0]), toNum(args[1]));
    case 'SQRT':       { const n = toNum(args[0]); return n < 0 ? formulaError('#NUM!') : Math.sqrt(n); }
    case 'ABS':        return Math.abs(toNum(args[0]));
    case 'SIGN':       { const n = toNum(args[0]); return n > 0 ? 1 : n < 0 ? -1 : 0; }
    case 'EXP':        return numericResult(Math.exp(toNum(args[0]))); // §18.17.7.113: overflow is #NUM!.
    case 'LN':         { const n = toNum(args[0]); return n <= 0 ? formulaError('#NUM!') : Math.log(n); }
    case 'LOG10':      { const n = toNum(args[0]); return n <= 0 ? formulaError('#NUM!') : Math.log10(n); }
    // ── Aggregates ──────────────────────────────────────────────────────────
    // No number at all is 0 (`Infinity % Infinity` is NaN).
    case 'MIN':        return numbersOf(args, ctx, true).reduce((a, b) => Math.min(a, b), Infinity) % Infinity || 0;
    case 'MAX':        return numbersOf(args, ctx, true).reduce((a, b) => Math.max(a, b), -Infinity) % Infinity || 0;
    case 'SUM':        return numbersOf(args, ctx, true).reduce((a, b) => a + b, 0);
    case 'AVERAGE':    { const ns = numbersOf(args, ctx); return ns.length ? ns.reduce((a, b) => a + b, 0) / ns.length : formulaError('#DIV/0!'); }
    case 'COUNT':      return args.flatMap(a => flatten(a, ctx)).filter(v => typeof v === 'number').length;
    // Microsoft COUNTA documentation counts empty text, including cached "";
    // an absent/empty cell is null, which remains excluded.
    case 'COUNTA':     return args.flatMap(a => flatten(a, ctx)).filter(v => v != null).length;
    case 'COUNTBLANK': return countWhere(args[0]!, v => v == null || v === '', ctx);
    case 'COUNTIF':    return countIf(args[0]!, args[1]!, ctx);
    case 'SUMIF':
    case 'AVERAGEIF': {
      const [source, , target] = args;
      if (Array.isArray(source) && Array.isArray(target) && source.more !== target.more) throw new FormulaFailure('unsupported');
      return (name === 'SUMIF' ? sumIf : averageIf)(source!, args[1]!,
        target === undefined ? null : flatten(target, ctx, true, 0), ctx);
    }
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
      const parts = args.flatMap(a => flatten(a, ctx)).map(v => toStr(v));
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
    case 'WEEKDAY': {
      // §18.17.7.344. The count runs over serial numbers, so it is also what
      // Excel shows for its 1900 days before March (Microsoft KB 214326).
      const serial = Math.floor(toNum(args[0]));
      if (!isExcelDisplayDateSerial(serial, ctx.date1904)) return formulaError('#NUM!');
      const type = Math.trunc(toNum(args[1] ?? 1));
      const sunday = (serial + (ctx.date1904 ? 5 : 6)) % 7;
      if (type === 3) return (sunday + 6) % 7;
      const first = type === 1 ? 0 : type === 2 ? 1 : type >= 11 && type <= 17 ? type - 10 : -1;
      return first < 0 ? formulaError('#NUM!') : (sunday + 7 - first % 7) % 7 + 1;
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
function ifs(argNodes: FormulaNode[], ctx: SheetCtx): EvalValue {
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
function logicalArguments(argNodes: FormulaNode[], ctx: SheetCtx): boolean[] {
  const out: boolean[] = [];
  // §18.17.7.9: every argument is evaluated before any value is inspected,
  // so an unsupported argument is not hidden behind an earlier error.
  const values = argNodes.map(node => evaluate(node, ctx));
  for (let i = 0; i < argNodes.length; i++) {
    const value = values[i]!;
    const reference = Array.isArray(value) || referenceRect(argNodes[i]!, ctx) !== null;
    for (const v of flatten(value, ctx, true)) {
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
  const limit = wildcardStepLimit(hay.length - from, kinds.length, ctx);
  let steps = limit;
  let at = -1;
  for (let p = from; p + head <= hay.length; p++) {
    let q = 0;
    while (q < head && (kinds[q] === 1 || units[q] === hay[p + q])) {
      if (--steps < 0) break;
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
interface Criterion {
  (v: EvalScalar): boolean;
  /** The criterion matches exactly the numbers, or the folded texts, equal
   *  to this; set only where a value index can answer it. */
  key?: number | string;
}

const MAX_CRITERIA_TEXT = 255;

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

/** A number criterion with comparison `op`. */
function numberCriterion(op: string, n: number, ctx: EvalCtx): Criterion {
  return Object.assign((v: EvalScalar) => {
    if (typeof v === 'number') return compareNumbers(op, v, n);
    // Numeric text: whether Excel reads it as the number is not documented.
    if (typeof v === 'string' && cellTextIsNumberLike(v, ctx)) throw new FormulaFailure('unsupported');
    // A logical against an ordered number criterion is not documented.
    if (typeof v === 'boolean' && op !== '=' && op !== '<>') throw new FormulaFailure('unsupported');
    // Text, blank, logical and error cells are not that number: only `<>`
    // matches them (the previous evaluator's result; OpenFormula §4.11.8).
    return op === '<>';
  }, op === '=' ? { key: n } : {});
}

/** A text criterion with `=`/`<>`/no operator: wildcard text equality. */
function textEqualityCriterion(op: string, operand: string, ctx: EvalCtx): Criterion {
  const pattern = compilePattern(operand);
  const equal = op !== '<>';
  const logicalSpelling = isLogicalSpelling(operand);
  const foldedOperand = asciiFold(operand);
  // A spelling that may also name a logical or an error value has no key.
  const key = equal && typeof pattern === 'string' && !logicalSpelling && operand[0] !== '#' ? pattern : undefined;
  return Object.assign((v: EvalScalar) => {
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
  }, { key });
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
  return Object.assign((v: EvalScalar) => {
    const result = criterion(v);
    if (v === null || typeof v === 'boolean') {
      if (criterion(v === true ? 1 : 0) !== result) throw new FormulaFailure('unsupported');
    }
    return result;
    // For 0 the blanks of the range decide too.
  }, { key: criterion.key === 0 ? undefined : criterion.key });
}

/** ECMA-376 §18.17.7.20: AVERAGEIF ignores logical and empty cells of its
 * cell range, so they never select a cell to average. */
function averageIfCriterion(criterion: Criterion): Criterion {
  return (v) => v !== null && typeof v !== 'boolean' && criterion(v);
}

/** The positions of the elements that satisfy `pred`. */
function selected(source: EvalValue, pred: Criterion, ctx: EvalCtx): number[] {
  const { key } = pred;
  const some = key !== undefined && Array.isArray(source) ? candidates(source, key, 'if') : undefined;
  if (some) {
    // Each of them is certain; see `candidateRows`.
    spend(ctx, some.length >> 3);
    return some;
  }
  const out: number[] = [];
  flatten(source, ctx, true).forEach((v, i) => { if (pred(v)) out.push(i); });
  return out;
}

/** How many elements satisfy `pred`, with the rows a whole-column area leaves
 *  out counted as its last one. */
function countWhere(source: EvalValue, pred: Criterion, ctx: EvalCtx): number {
  const positions = selected(source, pred, ctx);
  let n = positions.length;
  if (!Array.isArray(source) || !source.more) return n;
  for (let i = n - 1; i >= 0 && positions[i]! >= source.length - source.cols; i--) n += source.more;
  return n;
}

function countIf(source: EvalValue, criteria: EvalValue, ctx: EvalCtx): number {
  return countWhere(source, compileCriterion(criteria, false, ctx), ctx);
}

function sumIf(source: EvalValue, criteria: EvalValue, sumRange: EvalScalar[] | null, ctx: EvalCtx): number {
  const pred = compileCriterion(criteria, false, ctx);
  const target = sumRange ?? flatten(source, ctx, true, 0);
  let sum = 0;
  for (const i of selected(source, pred, ctx)) {
    const t = target[i];
    if (typeof t === 'number') sum += t;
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
function averageIf(source: EvalValue, criteria: EvalValue, averageRange: EvalScalar[] | null, ctx: EvalCtx): EvalScalar {
  const criterion = compileCriterion(criteria, true, ctx);
  const pred = Object.assign(averageIfCriterion(criterion), { key: criterion.key });
  const target = averageRange ?? flatten(source, ctx, true, 0);
  let sum = 0;
  let count = 0;
  for (const i of selected(source, pred, ctx)) {
    const t = target[i];
    if (t === null) continue;
    if (typeof t === 'number') sum += t;
    else if (t !== undefined) throw new FormulaFailure('unsupported');
    count++;
  }
  return count === 0 ? formulaError('#DIV/0!') : sum / count;
}

/** The rectangle of a *IFS range argument, which must be a reference (ECMA-376
 * §18.17.7.21/56/309: "reference"); a computed range is unsupported. */
function ifsRect(node: FormulaNode, ctx: SheetCtx): CellRect {
  const rect = referenceRect(node, ctx);
  if (!rect) throw new FormulaFailure('unsupported');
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
function ifsFunction(name: string, argNodes: FormulaNode[], ctx: SheetCtx): EvalScalar {
  const first = name === 'COUNTIFS' ? 0 : 1;
  const shapeError = name === 'MAXIFS' || name === 'MINIFS'
    ? () => formulaError('#VALUE!')
    : () => { throw new FormulaFailure('unsupported'); };
  const criteria: IfsCriterion[] = [];
  const selection: unknown[] = [];
  let more = 0;
  const read = (rect: CellRect): EvalArray => {
    const area = readRect(rect, ctx);
    if (criteria.length && area.more !== more) throw new FormulaFailure('unsupported');
    more = area.more;
    return area;
  };
  let shape: CellRect | null = null;
  const sameShape = (a: CellRect, b: CellRect) => a.r2 - a.r1 === b.r2 - b.r1 && a.c2 - a.c1 === b.c2 - b.c1;
  for (let i = first; i < argNodes.length; i += 2) {
    const rect = ifsRect(argNodes[i]!, ctx);
    if (!shape) shape = rect;
    else if (!sameShape(rect, shape)) return shapeError();
    const criterion = evaluate(argNodes[i + 1]!, ctx);
    const match = ifsCriterion(compileCriterion(criterion, true, ctx));
    criteria.push({ values: read(rect), match });
    selection.push(rect, criterion);
  }
  let target: EvalScalar[] | null = null;
  if (first === 1) {
    const rect = ifsRect(argNodes[0]!, ctx);
    if (!sameShape(rect, shape!)) return shapeError();
    target = read(rect);
    selection.push(rect);
  }
  // Rows with the same criteria, such as a status and a region, have the same
  // result, and the fewer different ones there are, the more rows each selects.
  const memo = ctx.store.lasting;
  const key = JSON.stringify(selection);
  const known = memo.results.get(argNodes)?.get(key);
  if (known !== undefined) return known as EvalScalar;
  const result = selectIfs(name, criteria, target, more, ctx);
  remember(memo, argNodes, key, result);
  return result;
}

interface IfsCriterion { values: EvalArray; match: Criterion }

/** The result of an *IFS function over the elements its criteria select. */
function selectIfs(name: string, criteria: IfsCriterion[], target: EvalScalar[] | null, more: number, ctx: EvalCtx): EvalScalar {
  const length = criteria[0]!.values.length;
  let count = 0;
  let sum = 0;
  let extreme: number | null = null;
  let blank = false;
  // An element one criterion rejects is not selected, whatever the others
  // are, so the elements an index offers for one of them are enough.
  let found: number[] | undefined;
  for (const { values, match } of criteria) {
    const some = match.key === undefined ? undefined : candidates(values, match.key, 'ifs');
    if (some && some.length <= (found?.length ?? Infinity)) found = some;
  }
  const n = found?.length ?? length;
  spend(ctx, n >> 3);
  for (let j = 0; j < n; j++) {
    spend(ctx, criteria.length);
    const i = found ? found[j]! : j;
    if (!criteria.every((c) => c.match(c.values[i]!))) continue;
    // The last row also stands for the blank ones a whole column leaves out.
    if (!target) { count += i < length - criteria[0]!.values.cols ? 1 : 1 + more; continue; }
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
