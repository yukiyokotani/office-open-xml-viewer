import { excelSerialToUtcDate, isExcelDisplayDateSerial, utcDateToExcelSerial } from '@silurus/ooxml-core';
import { ownValue } from '@silurus/ooxml-core/internal/own-key';
import type { Cell, WorksheetCellRange } from './types.js';
import { DATE_FUNCTIONS } from './formula-dates.js';
import { areaEquality, candidates, columnIndex, countBlanks, countCandidates, indexPart, type Key, LOOKUP_FUNCTIONS } from './formula-lookup.js';
import { MATH_FUNCTIONS } from './formula-math.js';
import { STATISTICAL_FUNCTIONS } from './formula-statistics.js';
import { TEXT_FUNCTIONS } from './formula-text.js';
import {
  applyCmp, asciiFold, broadcast, type Column, compilePattern, criterionNumber, EvalArray, errorOf, evalArray, type EvalCtx,
  type EvalScalar, type EvalValue, extendedNumber, filled, findPattern, flatten, foldText, formulaError, FormulaErrorValue,
  type FormulaEvaluation, FormulaFailure, type FormulaFunction, isLogicalSpelling, isMulti, isNumberLikeText,
  CLIPPED_AREA_CELLS, keptRows, MAX_AREA_CELLS, MAX_TEXT, numberOf, operand, settled, singleCellValue, type Texts, textEquals, textLogical, textOperandMatch, textOrder, toBool, toNum,
  toScalar, toStr, useDateSystem,
} from './formula-values.js';
export type { FormulaEvaluation } from './formula-values.js';
// OOXML's fixed address grammar bounds belong to lexical reference parsing,
// independently of renderer geometry and its shared layout runtime.
const MAX_WORKSHEET_ROW = 1_048_576;
const MAX_WORKSHEET_COL = 16_384;

// ────────────────────────────────────────────────────────────────
// Formula evaluator (conditional-formatting rules)
//
// Handles the formulas of conditional-formatting rules: literals, A1-style
// references to the rule's own sheet or another (with $ absolute markers, whole
// columns and rows), defined names, operators, error values, and the functions listed
// in `FUNCTIONS`. Excel admits no structured reference in a rule itself
// ([MS-OI29500] 3.2.3.1.2), but a defined name or INDIRECT may hold one. The
// unions, intersections and array constants of names are left out. An area where a scalar is expected makes an operator or a
// function element-wise. An expression is parsed completely before it is
// evaluated against cached cell values.
// Formula strings embed relative references that shift based on
// the evaluation cell's offset from an anchor cell:
//   - CF formulas use the top-left of all of the rule's ranges as anchor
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

// ── Rules ──────────────────────────────────────────────────────────────────
//
// Library resource policy, not an Excel limit (#1547). A formula is evaluated
// for every cell of its rule or for none. That is decided once, when it is
// compiled, from the formula and the sheet alone; evaluation has no limit.

/** The cells of a sheet that hold a value. It refers to each of them once,
 *  whatever ranges the rules name, so the sheet's cell limit bounds it. */
interface Grid { columns: Map<number, Column>; lastRow: number; lastCol: number }

/** The results of one call by what they depend on; see `inputValue`. */
type Results = Map<string, EvalValue | FormulaFailure>;

/** What the evaluator keeps for the rules of one sheet. The cached values,
 * names and date system of a loaded sheet never change, and the renderer
 * replaces the store together with the rules when it rebuilds a sheet's caches. */
interface SheetStore {
  /** That of the sheet itself, without a key. */
  grids: Map<string | undefined, Grid>;
  /** What `measure` has asked about parts of the sheet. */
  facts: Map<string, Facts>;
  /** The results of each call, for all rules that contain it. They save repeated
   *  work only: a dropped one is computed again. */
  results: Map<string, Results>;
  held: number;
  subtotals?: SubtotalFacts;
  /** The estimates of the formulas admitted for a viewport and for the whole
   *  sheet. */
  admitted: [number, number];
  /** The clock of the current pass over the sheet, as serial numbers. */
  TODAY: number;
  NOW: number;
}

/** Bounds `held`, one unit for a result and for every 16 characters of its key
 *  and of its text, to some 100 MB. */
const MAX_HELD_UNITS = 1 << 20;
const heldUnits = (key: string, result: unknown): number => (
  1 + ((key.length + (typeof result === 'string' ? result.length : 0)) >> 4));

/** The context of a sheet's rules; `evaluateRule` sets the cell. */
export type SheetCtx = EvalCtx & { store: SheetStore };

export function sheetContext(sheet: Omit<EvalCtx, 'row' | 'col' | 'anchorRow' | 'anchorCol'>): SheetCtx {
  const ctx: SheetCtx = {
    ...sheet, row: 1, col: 1, anchorRow: 1, anchorCol: 1,
    store: { grids: new Map(), facts: new Map(), results: new Map(), held: 0, admitted: [0, 0], TODAY: 0, NOW: 0 },
  };
  beginFormulaPass(ctx);
  return ctx;
}

/** Starts a paint or another pass over the sheet. */
export function beginFormulaPass({ store, date1904 }: SheetCtx): void {
  store.TODAY = todaySerial(date1904);
  store.NOW = nowSerial(date1904);
}

/** The grids of other sheets, by the areas that a worksheet names, for all worksheets
 *  that name the same. Nothing else keeps them, so that they are never more than
 *  `MAX_GRIDS` times the cells; a dropped one is built again. */
const sharedGrids = new WeakMap<readonly Cell[], Map<string, Grid>>();
const MAX_GRIDS = 4;

/** Forgets the grids of cells that are given up. */
export const dropGrids = (cells: readonly Cell[]): void => { sharedGrids.delete(cells); };

function gridOf({ store, cellIndex, sheets }: SheetCtx, sheet?: string): Grid {
  const other = sheet === undefined ? undefined : sheets!.find(({ name }) => name === sheet)!;
  let grids: Map<string | undefined, Grid> = store.grids;
  let key: string | undefined;
  if (other) {
    grids = sharedGrids.get(other.cells) ?? new Map<string, Grid>();
    if (!grids.size) sharedGrids.set(other.cells, grids as Map<string, Grid>);
    key = other.areas ?? JSON.stringify(other.ranges);
  }
  const known = grids.get(key);
  if (known) return known;
  const grid: Grid = { columns: new Map(), lastRow: 0, lastCol: 0 };
  if (other && grids.size >= MAX_GRIDS) grids.delete(grids.keys().next().value);
  grids.set(key, grid);
  const unordered = new Set<Column>();
  for (const cell of other?.cells ?? cellIndex.values()) {
    // What else other worksheets name of it changes nothing here.
    if (other && !other.ranges.some(({ top, left, bottom, right }) => top <= cell.row && left <= cell.col && bottom >= cell.row && right >= cell.col)) continue;
    const v = cellValueToEval(cell);
    if (v === null) continue;
    let column = grid.columns.get(cell.col);
    if (!column) grid.columns.set(cell.col, column = { rows: [], values: [] });
    if (cell.row < column.rows.at(-1)!) unordered.add(column);
    column.rows.push(cell.row);
    column.values.push(v);
    grid.lastRow = Math.max(grid.lastRow, cell.row);
    grid.lastCol = Math.max(grid.lastCol, cell.col);
  }
  for (const column of unordered) {
    const entries = column.rows.map((row, i) => [row, column.values[i]!] as const).sort((a, b) => a[0] - b[0]);
    column.rows = entries.map((entry) => entry[0]);
    column.values = entries.map((entry) => entry[1]);
  }
  return grid;
}

/** A formula of a rule. */
export interface RuleFormula { node: FormulaNode | FormulaFailure; anchorRow: number; anchorCol: number }

/** The work, in units of about ten nanoseconds, a formula may need for a
 * viewport of `PAINT_ROWS` by `PAINT_COLS` cells, and for all cells of a rule
 * that also takes part in the passes over the whole sheet, which run once. The
 * second is 5,000 rows each compared with 5,000 others in two columns. All
 * formulas of a sheet may need twice as much together: they are admitted in the
 * order of the rules' priorities, and one that does not fit is left out.
 *
 * Neither counts a formula whose work is in proportion to the cells of the sheet
 * and of the rule, `LINEAR_UNITS` for each. */
const FORMULA_UNITS = [2 ** 27, 2 ** 28] as const;
const LINEAR_UNITS = 64;
const PAINT_ROWS = 64;
const PAINT_COLS = 32;

/** Parses a rule's formula and decides whether it is evaluated. Its relative
 * references are anchored at the top row and left column of all ranges
 * together, whichever comes first (observed in a PDF export for rows).
 * `everywhere`: the rule is evaluated for all its cells, not only for painted
 * ones. */
export function compileRuleFormula(formula: string, sheet: SheetCtx, sqref: WorksheetCellRange[], everywhere: boolean): RuleFormula {
  const rule: RuleFormula = { node: new FormulaFailure('invalid'), anchorRow: Infinity, anchorCol: Infinity };
  let bottom = 0;
  let right = 0;
  for (const r of sqref) {
    rule.anchorRow = Math.min(rule.anchorRow, r.top);
    rule.anchorCol = Math.min(rule.anchorCol, r.left);
    bottom = Math.max(bottom, r.bottom);
    right = Math.max(right, r.right);
  }
  if (!sqref.length) return rule;
  useDateSystem(sheet.date1904);
  try {
    const node = parseFormula(formula, sheet, 0, newBudget());
    refuseReferenceArrays(node);
    if (exceedsItsCells(node)) admit(node, sheet, rule, bottom, right, everywhere ? 1 : 0);
    rule.node = node;
  } catch (error) {
    if (!(error instanceof FormulaFailure)) throw error;
    rule.node = error;
  }
  return rule;
}

/** Whether a formula can need more work for a cell than the cells it names and
 *  its own length account for: with an area, or with a search that takes more
 *  than linear time. `measure` also resolves the computed references. */
const exceedsItsCells = (n: FormulaNode): boolean => (
  /^(range|span)$/u.test(n.t) || (n.t === 'call' && /^(OFFSET|INDIRECT)$/u.test(n.name)) || (n.t === 'call' && /^(SEARCH|FIND)$/u.test(n.name) && !(n.args[0]!.t === 'lit' && !slowest(literal(n.args[0]!.v))))
    || operandsOf(n).some(exceedsItsCells));

/** Leaves a formula unsupported that needs too much work for its rule's cells. */
function admit(node: FormulaNode, sheet: SheetCtx, { anchorRow: row, anchorCol: col }: RuleFormula, bottom: number, right: number, kind: 0 | 1): void {
  const at = { ...sheet, anchorRow: row, anchorCol: col };
  const { store, cellIndex } = sheet;
  const { lastRow, lastCol } = gridOf(sheet);
  const count = (from: number, to: number, last: number, painted: number) => (
    Math.max(1, Math.min(to, last, kind ? Infinity : from + painted - 1) - from + 1));
  const rows = count(row, bottom, lastRow, PAINT_ROWS);
  const cols = count(col, right, lastCol, PAINT_COLS);
  const budget = FORMULA_UNITS[kind];
  const estimate: Estimate = {
    limit: Math.min(budget, 2 * budget - store.admitted[kind]),
    corners: [{ ...at, row, col }, { ...at, row: bottom, col: right }], units: 0, spent: 0,
    times: (byRow, byCol) => (byRow ? rows : 1) * (byCol ? cols : 1),
  };
  let units = Infinity;
  try {
    units = measure(node, estimate).units * rows * cols + estimate.units;
    if (units > estimate.limit) throw new FormulaFailure('unsupported');
  } finally {
    if (units > estimate.limit) store.admitted[kind] += estimate.spent;
    else if (units > LINEAR_UNITS * (cellIndex.size + rows * cols)) store.admitted[kind] += units;
  }
}

/** The value of a rule's formula at a cell. */
export function evaluateRule(rule: RuleFormula, sheet: SheetCtx, row: number, col: number): FormulaEvaluation {
  const { node } = rule;
  if (node instanceof FormulaFailure) return node;
  sheet.row = row;
  sheet.col = col;
  sheet.anchorRow = rule.anchorRow;
  sheet.anchorCol = rule.anchorCol;
  useDateSystem(sheet.date1904);
  try {
    const value = evaluate(node, sheet);
    return value instanceof FormulaErrorValue ? { kind: 'error', code: value.code } : { kind: 'value', value };
  } catch (error) {
    if (error instanceof FormulaFailure) return error;
    throw error;
  }
}

interface Tok {
  kind: 'num' | 'str' | 'op' | 'lparen' | 'rparen' | 'comma' | 'ref' | 'name' | 'bool' | 'colon' | 'error';
  text: string;
  /** For 'name': the brackets of a structured reference. */
  items?: string;
  /** For 'ref': pre-parsed reference. */
  ref?: CellRef;
  /** The other sheet that qualifies it. */
  sheet?: string;
}

const PUNCTUATION: Readonly<Record<string, Tok['kind']>> = {
  '(': 'lparen', ')': 'rparen', ',': 'comma', ':': 'colon',
};
const OP_CHARS = new Set(['<', '>', '=', '+', '-', '*', '/', '&', '^', '%']);

function tokenize(formula: string, scope: Scope): Tok[] {
  const toks: Tok[] = [];
  let i = 0;
  /** The qualifier before the next token. */
  let qualifier: { at: number; sheet: string | undefined } | undefined;
  const s = formula;
  while (i < s.length) {
    if (qualifier && toks.length > qualifier.at) {
      qualify(toks[qualifier.at]!, qualifier.sheet);
      qualifier = undefined;
    }
    const c = s[i];
    if (c === ' ' || c === '\t' || c === '\n' || c === '\r') { i++; continue; }
    const punctuation = ownValue(PUNCTUATION, c);
    if (punctuation) { toks.push({ kind: punctuation, text: c }); i++; continue; }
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
    // A defined name's formula always carries the name of a sheet, and an x14
    // rule may name another one ([MS-XLSX] 2.6.27).
    if (c === "'") {
      const m = /^'((?:[^']|'')*)'!/u.exec(s.slice(i));
      if (!m) throw new FormulaFailure('unsupported');
      qualifier = { at: toks.length, sheet: sheetOf(m[1]!.replace(/''/gu, "'"), scope) };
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
      if (s[i] === '!') { qualifier = { at: toks.length, sheet: sheetOf(text, scope) }; i++; continue; }
      const ref = s[i] === '(' ? null : tryParseCellRef(text);
      if (ref) {
        toks.push({ kind: 'ref', text, ref });
      } else {
        const up = text.toUpperCase();
        if ((up === 'TRUE' || up === 'FALSE') && s[i] !== '(') toks.push({ kind: 'bool', text: up });
        else {
          // §18.17.6.2 structured reference: brackets, in which `'` escapes.
          const items = s[i] === '[' ? /^\[(?:'[^]|[^'[\]])*\]/u.exec(s.slice(i))?.[0] : '';
          if (items === undefined) throw new FormulaFailure('unsupported');
          i += items.length;
          toks.push({ kind: 'name', text, ...(items && { items }) });
        }
      }
      continue;
    }
    // External references and future syntax are outside this evaluator. Skipping a token would evaluate a different expression.
    throw new FormulaFailure('unsupported');
  }
  if (qualifier) qualify(toks[qualifier.at], qualifier.sheet);
  return toks;
}

/** The sheet a qualifier names, undefined for the rule's own one. */
function sheetOf(qualifier: string, { sheetName, sheets }: Scope): string | undefined {
  if (sheetName === undefined || textEquals(qualifier, sheetName)) return undefined;
  const other = sheets?.[placeOf(sheets, qualifier)];
  if (!other) throw new FormulaFailure('unsupported');
  return other.name;
}

/** Puts a reference on another sheet. */
function qualify(token: Tok | undefined, sheet: string | undefined): void {
  if (!token) throw new FormulaFailure('invalid');
  if (sheet === undefined) return;
  token.sheet = sheet;
  if (token.ref) token.ref.sheet = sheet;
}

// Names and sheet names may use any letter; every non-ASCII character is
// taken as one, and a spelling that names nothing is unsupported.
function isIdentStart(c: string): boolean {
  return (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z') || c === '_' || c > '\x7f';
}

function isIdentPart(c: string): boolean {
  return isIdentStart(c) || (c >= '0' && c <= '9') || c === '.';
}

function tryParseCellRef(s: string): CellRef | null {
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

/** `sheet`: the other sheet it is on. */
interface CellRef { colAbs: boolean; col: number; rowAbs: boolean; row: number; sheet?: string }

/** The two corners of a whole-column (`$A:$C`) or whole-row (`1:3`) range. */
function wholeRange(from: string, to: string | undefined, sheet: string | undefined): FormulaNode {
  const spelling = /^(\$?)(?:([A-Za-z]{1,3})|(\d{1,7}))$/u;
  const a = spelling.exec(from);
  const b = spelling.exec(to ?? '');
  if (!a || !b || !a[2] !== !b[2]) throw new FormulaFailure('unsupported');
  const corner = (m: RegExpExecArray, last: boolean): CellRef => {
    const ref = m[2]
      ? tryParseCellRef(`${m[0]}$${last ? MAX_WORKSHEET_ROW : 1}`)
      : tryParseCellRef(`$${last ? 'XFD' : 'A'}${m[0]}`);
    if (!ref) throw new FormulaFailure('unsupported');
    return sheet === undefined ? ref : { ...ref, sheet };
  };
  return { t: 'range', a: corner(a, false), b: corner(b, true) };
}

// The whole expression is parsed into a tree before anything is evaluated, so
// IF evaluates only the selected branch and IFERROR/IS* observe an error
// value produced anywhere inside their argument (see `callFunc`).
type FormulaNode = {
  /** The result is kept by the values of these; see `measure`. */
  kept?: { inputs: Input[]; results: Results };
  /** The rows and columns that `measureComputed` counted with for a moving reference. */
  most?: [rows: number, cols: number];
  /** Whether it counted with the defined names that an INDIRECT may name. */
  names?: boolean;
} & (
  | { t: 'lit'; v: EvalScalar }
  | { t: 'ref'; ref: CellRef }
  | { t: 'range'; a: CellRef; b: CellRef }
  /** The smallest area around two references of which one is computed. */
  | { t: 'span'; l: FormulaNode; r: FormulaNode }
  | { t: 'neg' | 'pos'; e: FormulaNode }
  /** `times` percent signs in a row. */
  | { t: 'pct'; e: FormulaNode; times: number }
  /** A comparison. */
  | { t: 'bin'; op: string; l: FormulaNode; r: FormulaNode }
  /** A left-associative `&`, `+`/`-`, `*`/`/`, `^` or comparison run, kept flat so
   *  evaluation loops over it instead of recursing once per operator. */
  | { t: 'chain'; first: FormulaNode; rest: { op: string; r: FormulaNode }[] }
  | { t: 'call'; name: string; args: FormulaNode[] }
  /** A workbook defined name; its body anchors relative references at A1. */
  | { t: 'name'; body: FormulaNode }
);

type Scope = Pick<EvalCtx, 'definedNames' | 'sheetName' | 'sheets' | 'tables'>;

interface Parser {
  toks: Tok[];
  pos: number;
  budget: ParseBudget;
  scope: Scope;
  /** 0 in a rule's own formula. */
  nameDepth: number;
}

const newBudget = (): ParseBudget => ({ depth: 0, remainingNameSourceUnits: MAX_EXPANDED_NAME_SOURCE_UNITS });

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
const foldedNameIndexes = new WeakMap<EvalCtx['definedNames'], FoldedNameIndex>();

function foldedNames(names: EvalCtx['definedNames']): Map<string, string> {
  let index = foldedNameIndexes.get(names);
  if (!index || index.size !== names.size) {
    const keys = new Map<string, string>();
    for (const key of names.keys()) keys.set(asciiFold(key), key);
    index = { size: names.size, keys };
    foldedNameIndexes.set(names, index);
  }
  return index.keys;
}

function lookupDefinedName(names: EvalCtx['definedNames'], spelling: string): { formula: string } | undefined {
  const key = foldedNames(names).get(asciiFold(spelling));
  return key === undefined ? undefined : names.get(key);
}

function parseFormula(
  formula: string,
  scope: Scope,
  nameDepth: number,
  budget: ParseBudget,
): FormulaNode {
  // The stored grammar is an expression; accept the conventional display '='
  // prefix too, without interpreting a second '=' as an empty operand.
  const source = formula.trim();
  const toks = tokenize(source.startsWith('=') ? source.slice(1) : source, scope);
  const p: Parser = { toks, pos: 0, budget, scope, nameDepth };
  const node = parseExpr(p);
  if (p.pos !== toks.length) throw new FormulaFailure('unsupported');
  return node;
}

/** Something a result depends on that differs from cell to cell or from pass
 * to pass: the value of a relative reference, the place of a relative range or
 * of a reference used as an area, the evaluated cell of `ROW()` and
 * `COLUMN()`, or the clock. `named`: it stands in a defined name, whose
 * relative references are anchored at A1. */
interface Input { n: FormulaNode; named: boolean; place: boolean | 'any' }

function dependsOn(n: FormulaNode, axis: 'row' | 'col'): boolean {
  switch (n.t) {
    case 'ref': return !n.ref[`${axis}Abs`];
    case 'range': return !n.a[`${axis}Abs`] || !n.b[`${axis}Abs`];
    default: return n.t === 'call' && n.name === (axis === 'row' ? 'ROW' : 'COLUMN');
  }
}

/** A text longer than this stands for itself by its cell. */
const MAX_KEY_TEXT = 255;

/** What an input is at the evaluated cell; a result is kept by all of them. */
function inputValue({ n, named, place }: Input, ctx: SheetCtx): unknown {
  if (n.t === 'call') return n.name === 'TODAY' || n.name === 'NOW' ? ctx.store[n.name] : n.name === 'ROW' ? ctx.row : ctx.col;
  const at = anchored(ctx, named);
  if (n.t === 'ref' && !place) {
    const value = resolveRef(n.ref, at);
    if (typeof value !== 'string' || value.length <= MAX_KEY_TEXT) return value;
  }
  const rect = referenceRect(n, at)!;
  return [rect.r1, rect.c1, rect.r2, rect.c2];
}

/** The estimate of a whole formula. */
interface Estimate {
  /** The rule's first and last cell. */
  corners: readonly [SheetCtx, SheetCtx];
  /** The units of the kept results, each computed once for the cells it is the
   *  same for. */
  units: number;
  /** The number of its cells, or of its rows or columns that hold them. */
  times(byRow: boolean, byCol: boolean): number;
  /** The units that the rule may take. */
  limit: number;
  /** Those taken already. */
  spent: number;
}

/** The most work a node can take for the data of the sheet: the largest size of
 * its value (`EvalArray.height` is what `rows` stand for), its texts, the units
 * computing it takes apart from kept results, and what it depends on. */
interface Cost extends Texts {
  rows: number; cols: number; height: number; units: number; inputs: Input[];
  /** For a reference: all cells it is while the rule moves, those its first
   *  column is, and how often. */
  swept?: { rect: CellRect; first: CellRect; times: number };
  /** For a reference whose size may change: the cells with a value of the sheet
   *  that has the most. */
  filled?: number;
  /** For a computed reference, or INDEX where an area is taken. */
  extents?: Extents;
}

const literal = (v: EvalScalar): Texts => {
  const text = typeof v === 'string' ? v : '';
  const { length } = text;
  return { chars: length, longest: length, special: Number(/[*?<>]/u.test(text)), wild: text.includes('?') ? length : 0, long: Number(length > 16_383) };
};
const NO_TEXT = literal(null);

/** The longest search text that may be compared at every position of another:
 *  one with a `?`, or too long for `indexOf` to take linear time. */
const slowest = ({ longest, wild }: Texts) => (longest > 250 ? longest : wild);
/** The units of an index of these texts: V8 tells strings of one length above
 *  its hashing limit apart only by comparing them with each other. */
const hashing = ({ long, longest }: Texts) => long * long * longest / 128;

/** Whether the index of a column cannot answer a criterion: a pattern or an
 *  order, and if the area has blanks also what matches them (`usableKey`). */
const readsAll = (v: EvalScalar, blanks: boolean) => (
  (typeof v === 'string' && /^[<>]|[*?]/u.test(v))
    || (blanks && (v === '' || v === '=')));

/** A part of the sheet: its cells, how many hold a value, their texts, and the
 *  most values and characters in one column of it. As criteria: how many
 *  `readsAll`, and how many different ones and values. */
interface Facts extends Texts {
  cells: number; filled: number; tallest: number; fullest: number; read: number; kinds: number; values: number;
}

function addTexts(all: Texts, { chars, longest, special, wild, long }: Texts): void {
  all.chars += chars;
  all.longest = Math.max(all.longest, longest);
  all.special += special;
  all.wild = Math.max(all.wild, wild);
  all.long += long;
}

const TEXT_BLOCK = 64;

/** Adds the texts among the entries `from` to `to` of a column, block by block:
 *  a sheet may have one rule per row, each with a longer range than the last. */
function addTextsOf(all: Texts, column: Column, from: number, to: number): void {
  const { values } = column;
  const blocks = column.texts ??= [];
  for (let i = from; i < to;) {
    if (i % TEXT_BLOCK || i + TEXT_BLOCK > to) {
      const v = values[i++]!;
      if (typeof v === 'string') addTexts(all, literal(v));
      continue;
    }
    let block = blocks[i / TEXT_BLOCK];
    if (!block) {
      block = blocks[i / TEXT_BLOCK] = { ...NO_TEXT };
      for (const v of values.slice(i, i + TEXT_BLOCK)) if (typeof v === 'string') addTexts(block, literal(v));
    }
    addTexts(all, block);
    i += TEXT_BLOCK;
  }
}

/** The rule's own sheet and the others its formulas name. */
const sheetsOf = ({ sheets = [] }: SheetCtx): (string | undefined)[] => [undefined, ...sheets.map(({ name }) => name)];
const lastRowOf = (ctx: SheetCtx): number => Math.max(...sheetsOf(ctx).map((sheet) => gridOf(ctx, sheet).lastRow));
const lastColOf = (ctx: SheetCtx): number => Math.max(...sheetsOf(ctx).map((sheet) => gridOf(ctx, sheet).lastCol));

const partOf = ({ r1, c1, r2, c2, sheet }: CellRect, ctx: SheetCtx): EvalArray => (
  new EvalArray(r2 - r1 + 1, c2 - c1 + 1, 0, undefined, { columns: gridOf(ctx, sheet).columns, top: r1, left: c1 }));

/** `criteria`: the arguments of `readsAll` if the values are criteria. */
function factsOf(rect: CellRect, ctx: SheetCtx, ...criteria: [] | [blanks: boolean]): Facts {
  const { facts } = ctx.store;
  const key = JSON.stringify([rect.r1, rect.c1, rect.r2, rect.c2, rect.sheet, ...criteria]);
  let all = facts.get(key);
  if (all) return all;
  const cells = Math.max(0, Math.min(rect.r2, gridOf(ctx, rect.sheet).lastRow + 1) - rect.r1 + 1) * (rect.c2 - rect.c1 + 1);
  facts.set(key, all = { ...NO_TEXT, cells, filled: 0, tallest: 0, fullest: 0, read: 0, kinds: 0, values: 0 });
  const [blanks] = criteria;
  const different = new Set<EvalScalar>();
  const add = (v: EvalScalar) => {
    const reads = Number(readsAll(v, blanks!));
    all.read += reads;
    if (literal(v).long) all.values++;
    else if (different.size === different.add(v).size) return;
    all.kinds += reads;
  };
  partOf(rect, ctx).eachColumn((column, _, from, to) => {
    const { chars } = all;
    all.filled += to - from;
    if (blanks === undefined) addTextsOf(all, column, from, to);
    else for (let i = from; i < to; i++) add(column.values[i]!);
    all.tallest = Math.max(all.tallest, to - from);
    all.fullest = Math.max(all.fullest, all.chars - chars);
  });
  if (blanks === undefined) return all;
  // The blanks are a value too.
  const { read } = all;
  add(null);
  if (all.read > read) all.read = read + cells - all.filled;
  all.values += different.size;
  return all;
}

/** The expression a defined name stands for. */
const unnamed = (n: FormulaNode): FormulaNode => (n.t === 'name' ? unnamed(n.body) : n);

function operandsOf(n: FormulaNode): FormulaNode[] {
  switch (n.t) {
    case 'bin': return [n.l, n.r];
    case 'chain': return [n.first, ...n.rest.map((part) => part.r)];
    case 'neg': case 'pos': case 'pct': return [n.e];
    case 'name': return [n.body];
    case 'call': return n.args;
    case 'span': return [n.l, n.r];
    default: return [];
  }
}

/** The last row with a value on the sheet of a reference, or if `n` is none, the rows
 * it keeps. */
function lastRowBehind(n: FormulaNode, cost: Cost, ctx: SheetCtx): number {
  switch (n.t) {
    case 'name': return lastRowBehind(n.body, cost, ctx);
    case 'ref': return gridOf(ctx, n.ref.sheet).lastRow;
    case 'range': return gridOf(ctx, n.a.sheet).lastRow;
    case 'span': return lastRowBehind(n.l, cost, ctx);
    case 'call': return n.name === 'INDIRECT' ? lastRowOf(ctx) : /^(INDEX|OFFSET)$/u.test(n.name) ? lastRowBehind(n.args[0]!, cost, ctx) : cost.rows;
    default: return cost.rows;
  }
}

/** What the parts of an expression cost together, and the largest of them. */
function together(parts: Cost[]): Cost {
  const all: Cost = { rows: 1, cols: 1, height: 1, chars: 0, longest: 0, special: 0, wild: 0, long: 0, units: 0, inputs: [] };
  for (const part of parts) {
    all.rows = Math.max(all.rows, part.rows);
    all.cols = Math.max(all.cols, part.cols);
    all.height = Math.max(all.height, part.height);
    all.chars += part.chars;
    all.longest += part.longest;
    all.special = Math.min(1, all.special + part.special);
    all.wild ||= part.wild;
    all.long += part.long;
    all.units += part.units;
    for (const input of part.inputs) all.inputs.push(input);
  }
  if (all.wild) all.wild = all.longest;
  return all;
}

const sizeOf = ({ rows, cols }: Cost) => rows * cols;
/** The units of `each` for every element, and of the texts in it. */
const scan = (elements: number, each: number, { chars }: Texts) => elements * (each + (chars ? 10 + chars / 4 : 0));

/** Estimates a reference or a range from all cells it is while the rule moves. */
function measureReference(n: FormulaNode, estimate: Estimate, named: boolean, cost: Cost): Cost {
  const [sheet] = estimate.corners;
  const [first, last] = estimate.corners.map((corner) => {
    const rect = referenceRect(n, anchored(corner, named))!;
    const { rows, cols, height } = sheetArea(rect, corner);
    cost.rows = Math.max(cost.rows, rows);
    cost.height = Math.max(cost.height, height);
    cost.cols = Math.max(cost.cols, cols);
    return rect;
  }) as [CellRect, CellRect];
  // One that starts beyond the edge of the sheet goes on from the opposite one.
  const rect = {
    ...first, r1: last.r1 < first.r1 ? 1 : first.r1, c1: last.c1 < first.c1 ? 1 : first.c1,
    r2: Math.max(first.r2, last.r2), c2: Math.max(first.c2, last.c2),
  };
  const rows = estimate.times(dependsOn(n, 'row'), false);
  const cols = estimate.times(false, dependsOn(n, 'col'));
  const { chars, longest, special, wild, long } = factsOf(rect, sheet);
  // While the range moves by as many rows as it has, it leaves a cell behind.
  const share = Math.min(rows, cost.rows) * Math.min(cols, cost.cols) / (rows * cols * sizeOf(cost));
  const swept = { rect, first: { ...rect, c2: last.c1 < first.c1 ? rect.c2 : last.c1 }, times: rows * cols };
  return { ...cost, chars: Math.min(chars * share, longest), longest, special: Math.min(1, special * share), wild, long, swept };
}

/** The units of a function that selects cells by criteria or looks one up, for
 * the `times` it is computed. `criteria`: the arguments that are tested on an
 * area. `places`: how many areas they are tested on, if equal criteria have one
 * result on each. */
function selection(
  { args, name }: FormulaNode & { t: 'call' }, parts: Cost[], criteria: number[], times: number, places: number, estimate: Estimate, named: boolean,
): number {
  const [sheet] = estimate.corners;
  const lookup = !/IFS?$/u.test(name);
  // The range of a criterion stands before it, and that of a lookup value behind.
  const areaOf = (c: number) => parts[c ? c - 1 : 1]!;
  /** Whether it is one area for all cells of the rule. */
  const same = (c: number) => {
    const extents = extentsOf(args[c ? c - 1 : 1]!, areaOf(c), estimate, named);
    return !!extents && [0, 1].every((axis) => {
      const [a, b] = extents.map((both) => both[axis]!) as [Extent, Extent];
      return a.fixed && a.from === b.from && a.to === b.to;
    });
  };
  /** Of a scan. A lookup reads one row, or the filled cells of the first column
   *  of its area and those 20 halvings of it meet; the others are unsupported
   *  for a larger area. */
  const all = criteria.reduce((sum, c) => {
    const { rows, cols, chars, swept } = areaOf(c);
    const line = lookup && swept ? factsOf(swept.first, sheet) : undefined;
    const size = lookup ? Math.max(Math.min(rows, line ? line.tallest + 20 : rows), cols) : Math.min(rows * cols, MAX_AREA_CELLS);
    const text = { ...areaOf(c), chars: Math.max(chars, line?.tallest ? line.fullest / line.tallest : 0) };
    // More cells are unsupported.
    if (!lookup && rows * cols > size && same(c)) return sum;
    return sum + scan(size, 8, text) + size * text.chars * Math.min(MAX_CRITERIA_TEXT, parts[c]!.wild) / 8;
  }, 0);
  // Only an exact match in a column uses its index.
  const extended = name.startsWith('X');
  const type = args[(name.endsWith('MATCH') ? 2 : 3) + Number(name === 'XLOOKUP')] ?? (extended ? EMPTY_ARGUMENT : undefined);
  const indexed = !lookup || (name !== 'HLOOKUP' && areaOf(0).rows > 1 && type?.t === 'lit' && !type.v
    && (!extended || absent(args[name === 'XMATCH' ? 3 : 5])));
  /** The part of a criterion's values that read all, and how many different
   *  ones and values it has. */
  const facts = criteria.map((c): [share: number, kinds: number, values: number] => {
    const { swept, filled: some } = areaOf(c);
    if ((!swept && some === undefined) || !indexed) return [1, Infinity, Infinity];
    const { cells, filled } = swept ? factsOf(swept.rect, sheet) : { cells: 0, filled: 0 };
    const blanks = !lookup && name !== 'COUNTIF' && filled < cells;
    const e = unnamed(args[c]!);
    const own = parts[c]!.swept;
    if (e.t === 'ref') {
      const { read, kinds, values } = factsOf(own!.rect, sheet, blanks);
      return [Math.min(1, read / own!.times), kinds, values];
    }
    const share = e.t === 'lit' ? Number(readsAll(e.v, blanks)) : blanks ? 1 : parts[c]!.special;
    return [share, share, 1];
  });
  // Only an index tests so many cells, and no cell of the rule can use one.
  // One that depends on the text of a cell leaves out that cell alone.
  if (!lookup && facts.every(([share], i) => {
    const e = unnamed(args[criteria[i]!]!);
    return share && (e.t === 'lit' || (share >= 1 && e.t !== 'ref' && !same(criteria[i]!)));
  }) && criteria.some((c) => sizeOf(areaOf(c)) > MAX_AREA_CELLS)) throw new FormulaFailure('unsupported');
  /** How many different criteria there are, or of those with a value of this kind. */
  const different = (kind?: number) => (
    facts.reduce((product, [, kinds, values], i) => product * (i === kind ? kinds : values), places));
  // The best of the criteria finds the elements for the others.
  return Math.min(...criteria.map((c, i) => {
    const { swept, rows, cols } = areaOf(c);
    const [share] = facts[i]!;
    // How many elements of a column one key of its index may select.
    let most = 0;
    if (share < 1 && name !== 'COUNTIF') {
      partOf(swept!.rect, sheet).eachColumn((column) => {
        most = Math.max(most, lookup ? 1 : 2 * columnIndex(column).largest);
      });
    }
    const scans = share && Math.min(times * share, different(i));
    return Math.min(times, different()) * (32 + 8 * criteria.length * Math.min(cols, swept ? cols : lastColOf(sheet)) * (1 + Math.min(rows, most))) + (scans && scans * all);
  }));
}

/** The place that relative references count from: in a defined name it is A1. */
const anchored = (ctx: SheetCtx, named: boolean): SheetCtx => (named ? { ...ctx, anchorRow: 1, anchorCol: 1 } : ctx);

const absent = (n: FormulaNode | undefined): boolean => !n || (n.t === 'lit' && n.v === null);

/** The rows or the columns that a reference takes at one cell of a rule: it lies
 * between two of them, has at most `size`, and if `fixed` always that many. */
interface Extent { from: number; to: number; size: number; fixed: boolean }
/** Of its rows and of its columns, at the first and the last cell of the rule. */
type Extents = [Extent, Extent][];
const SHEET = [MAX_WORKSHEET_ROW, MAX_WORKSHEET_COL] as const;
const somewhere = (axis: number, size: number = SHEET[axis]!, fixed = false): Extent => ({ from: 1, to: SHEET[axis]!, size, fixed });

function extentsOf(n: FormulaNode, cost: Cost, { corners }: Estimate, named: boolean): Extents | undefined {
  if (n.t === 'name') return extentsOf(n.body, cost, { corners } as Estimate, true);
  if (n.t !== 'ref' && n.t !== 'range') return cost.extents;
  return corners.map((ctx) => {
    const { r1, c1, r2, c2 } = referenceRect(n, anchored(ctx, named))!;
    return [{ from: r1, to: r2, size: r2 - r1 + 1, fixed: true }, { from: c1, to: c2, size: c2 - c1 + 1, fixed: true }];
  });
}

/** The text of an INDIRECT with `#` for what is not literal, and `?` for letters. An
 * address may have a `:` there only where the formula holds one. */
function patternOf(n: FormulaNode): string {
  if (n.t === 'lit') return String(n.v);
  const parts = operandsOf(n).map(patternOf);
  if ((n.t === 'chain' && n.rest[0]!.op === '&') || (n.t === 'call' && /^CONCAT/u.test(n.name))) return parts.join('');
  return parts.some((part) => part.includes(':')) ? ':' : n.t === 'call' && n.name === 'ADDRESS' ? '$' : n.t === 'call' && n.name === 'CHAR' ? '?' : '#';
}

/** Whether such a text may hold the name of a table, or one that is not built in. */
function reaches(pattern: string, { definedNames, tables = [] }: SheetCtx): boolean {
  const ends = asciiFold(pattern).replace(/^.*!/u, '').split(':').map((part) => part.split(/[#?]/u));
  return [...foldedNames(definedNames).keys(), ...tables.map(({ name }) => asciiFold(name ?? ''))].some((name) => (
    !/^_xlnm\./iu.test(name) && ends.some((part) => name.startsWith(part[0]!) && name.endsWith(part.at(-1)!))));
}

/** The rows and columns that such a text names. One without `:` is taken for a cell,
 * unless an area of any size may stand there. */
function textExtents(pattern: string, any: boolean, mayName: boolean): [Extent, Extent] {
  const m = /^(?:.*!)?\$?([A-Z]{1,3})\$?([\d#]*)(?::\$?([A-Z]{1,3})\$?([\d#]*))?$/iu.exec(pattern);
  const area = pattern.includes(':');
  const cell = !area && (!any || pattern === '$' || (m && !mayName));
  if (cell || !m || !area) return [0, 1].map((axis) => somewhere(axis, cell ? 1 : undefined, !!cell)) as [Extent, Extent];
  const [, a, top, b, bottom] = m as unknown as [string, string, string, string, string];
  const column = (letters: string) => tryParseCellRef(`${letters.toUpperCase()}1`)?.col ?? 1;
  const fixed = !(top + bottom).includes('#');
  return [
    somewhere(0, fixed && top && bottom ? Math.abs(Number(bottom) - Number(top)) + 1 : undefined, fixed),
    somewhere(1, Math.abs(column(a) - column(b)) + 1, true),
  ];
}

const NO_NAMES: SheetCtx['definedNames'] = new Map();

/** A number of OFFSET, or its error. A blank cell is 0 and no argument left out. */
const constant = (n: FormulaNode, ctx: SheetCtx): FormulaNode => {
  try {
    return { t: 'lit', v: singleCellValue(evaluate(n, ctx)) ?? 0 };
  } catch (error) {
    return { t: 'lit', v: errorOf(error) };
  }
};
/** The number that a literal stands for, if it does. */
const numberIn = (n: FormulaNode): number | undefined => {
  const v = n.t === 'lit' && numberOf(n.v);
  return typeof v === 'number' ? Math.trunc(v) : undefined;
};

/** Estimates OFFSET, INDIRECT or a span. One that is the same for all cells, as
 * the usual dynamic name `OFFSET($A$1,0,0,COUNTA($A:$A),1)` is, is computed here
 * and becomes a written reference: the cached values of a sheet do not change. */
function measureComputed(n: FormulaNode, estimate: Estimate, named: boolean, place: boolean | 'any'): Cost {
  const [corner] = estimate.corners;
  const name = n.t === 'call' ? n.name : '';
  const operands = operandsOf(n);
  const { units: before, spent } = estimate;
  const parts = operands.map((e, i) => measure(e, estimate, named, name ? name === 'OFFSET' && !i : true));
  const all = together(parts);
  const still = (i: number) => !parts[i]!.inputs.length && operands[i]!.t !== 'lit';
  const [, style] = operands;
  if (name === 'INDIRECT' && style && !(style.t === 'lit' && style.v)) {
    // The R1C1 notation may count from the evaluated cell.
    for (const axis of ['ROW', 'COLUMN']) all.inputs.push({ n: { t: 'call', name: axis, args: [] }, named, place: false });
  }
  // What is the same for all cells is computed here. It counts for the sheet also if
  // the rule is refused.
  if (!all.inputs.length || (name === 'OFFSET' && parts.some((_, i) => i && still(i)))) {
    estimate.units += all.units;
    if (estimate.units > estimate.limit) throw new FormulaFailure('unsupported');
    estimate.spent = spent + estimate.units - before;
  }
  if (!all.inputs.length) {
    Object.assign(n, writtenReference(n, anchored(corner, named)));
    return measure(n, estimate, named, place);
  }
  // It may be on any of the sheets.
  const sheets = sheetsOf(corner).map((sheet) => {
    const { lastRow, lastCol } = gridOf(corner, sheet);
    return { ...together([]), ...factsOf({ r1: 1, c1: 1, r2: lastRow, c2: lastCol, sheet }, corner) };
  });
  const { longest, special, wild, long } = together(sheets);
  // An area whose size may change is taken for as large as it can be, so that the
  // rule is decided on as a whole.
  const at = anchored(corner, named);
  if (name === 'OFFSET') parts.forEach((_, i) => { if (i && still(i)) operands[i] = constant(operands[i]!, at); });
  const pattern = name !== 'INDIRECT' ? '' : style && !(style.t === 'lit' && style.v) ? '#' : patternOf(operands[0]!);
  if (pattern) {
    // Each name is looked at.
    const looked = 2 * corner.definedNames.size;
    estimate.units += looked;
    estimate.spent += looked;
    if (estimate.units > estimate.limit) throw new FormulaFailure('unsupported');
    n.names = reaches(pattern, corner);
  }
  const [first, second] = parts.map((part, i) => extentsOf(operands[i]!, part, estimate, named));
  const extents = estimate.corners.map((_, k) => ([0, 1] as const).map((axis): Extent => {
    if (name === 'INDIRECT') return textExtents(pattern, place === 'any', n.names!)[axis];
    const a = first?.[k]![axis];
    const b = second?.[k]![axis];
    if (!a || (!name && !b)) throw new FormulaFailure('unsupported');
    if (name) {
      const move = numberIn(operands[1 + axis]!);
      const e = operands[3 + axis];
      const fixed = absent(e) ? a.fixed : e!.t === 'lit';
      const size = absent(e) ? a.size : fixed ? numberIn(e!) || 1 : SHEET[axis];
      // Only of a single row or column it is known where the rest lies.
      if (move === undefined || a.from !== a.to) return somewhere(axis, Math.abs(size), fixed);
      return { from: a.from + move + Math.min(0, size + 1), to: a.to + move + Math.max(0, size - 1), size: Math.abs(size), fixed };
    }
    const from = Math.min(a.from, b!.from);
    const to = Math.max(a.to, b!.to);
    return { from, to, size: to - from + 1, fixed: [a, b!].every((e) => e.fixed && e.to - e.from < e.size) };
  })) as Extents;
  const [[height, tall], [cols, wide]] = ([0, 1] as const).map((axis) => {
    const [a, b] = extents.map((both) => both[axis]) as [Extent, Extent];
    return [Math.min(SHEET[axis]!, Math.max(a.size, b.size)), a.fixed && b.fixed && a.size === b.size];
  }) as [[number, boolean], [number, boolean]];
  const grows = !tall || !wide;
  if (grows && place !== 'any') throw new FormulaFailure('unsupported');
  const rows = Math.max(keptRows(height, cols, lastRowOf(corner)), grows ? Math.min(height, Math.ceil(CLIPPED_AREA_CELLS / cols)) : 1);
  n.most = [height, cols];
  // The text of INDIRECT is parsed, with the names it uses: only where it may be one.
  const units = all.units + 500 + (name === 'INDIRECT' ? 64 * (Math.min(all.longest, MAX_KEY_TEXT) + (n.names ? MAX_KEY_TEXT : 0)) : all.longest);
  return { ...all, extents, rows, cols, height, units, ...(grows && { filled: Math.max(...sheets.map((sheet) => sheet.filled)) }), chars: longest, longest, special: Math.min(1, special), wild, long: Math.min(long, rows * cols) };
}

/** Refuses an OFFSET or INDIRECT that contains ROW() or COLUMN(), except where
 * Excel was seen to use its cells: with operators alone, and as an argument of SUM
 * or the area of COUNTIF. These functions return arrays, so it is an array of
 * references, which AND, OR and IF do not read. */
function refuseReferenceArrays(n: FormulaNode, at: 'rule' | 'area' | '' = 'rule'): void {
  const call = n.t === 'call' ? n.name : '';
  if (!at && /^(OFFSET|INDIRECT)$/u.test(call) && namesPlace(n)) throw new FormulaFailure('unsupported');
  operandsOf(n).forEach((e, i) => refuseReferenceArrays(e, call ? (call === 'SUM' || (call === 'COUNTIF' && !i) ? 'area' : '')
    : n.t === 'name' || (at === 'rule' && n.t !== 'span') ? at : ''));
}
const namesPlace = (n: FormulaNode): boolean => (n.t === 'call' && /^(ROW|COLUMN)$/u.test(n.name)) || operandsOf(n).some(namesPlace);

/** Estimates a node, and marks the calls whose results are kept: those that
 * read many cells for one value, which is the same wherever their inputs are.
 * `place`: the node stands where a function takes an area, `any`: of any size. */
function measure(n: FormulaNode, estimate: Estimate, named = false, place: boolean | 'any' = false): Cost {
  if (n.t === 'name') return measure(n.body, estimate, true, place);
  const cost = together([]);
  const { t } = n;
  if (t === 'lit') return { ...cost, ...literal(n.v) };
  if (t === 'span' || (t === 'call' && /^(OFFSET|INDIRECT)$/u.test(n.name))) return measureComputed(n, estimate, named, place);
  if (dependsOn(n, 'row') || dependsOn(n, 'col') || (t === 'call' && /^(TODAY|NOW)$/u.test(n.name))) cost.inputs.push({ n, named, place });
  if (t === 'ref' || t === 'range') return measureReference(n, estimate, named, cost);
  if (t !== 'call') {
    const parts = operandsOf(n).map((e) => measure(e, estimate, named));
    const all = together(parts);
    const elements = sizeOf(all);
    // An equality of an area of the sheet with one value is read off its index.
    const indexed = t === 'bin' && /^(=|<>)$/u.test(n.op) && [n.l, n.r].some((e, i) => (
      unnamed(e).t === 'range' && sizeOf(parts[i]!) === elements && sizeOf(parts[1 - i]!) === 1));
    if (elements > 1) {
      if (indexed) estimate.units += hashing(all);
      all.units += indexed ? scan(elements, 1 / 4, NO_TEXT) : scan(elements, 3 * parts.length + (t === 'pct' ? n.times / 4 : 0), all);
    }
    return t === 'chain' && n.rest[0]!.op === '&' ? all : { ...all, ...NO_TEXT };
  }
  const { name, args } = n;
  if (cost.inputs.length && !args.length) return cost;
  // The table marks every argument of the *IFS functions, but a criterion is a
  // value.
  const isArea = (i: number) => (/.IFS$/u.test(name) ? !i || (i % 2 === 1) !== (name === 'COUNTIFS')
    : name !== 'IFS' && (((FUNCTIONS.get(name)![2] ?? 0) >> i) & 1) === 1);
  // These read the filled cells of an area, or its index, and give one value.
  const any = /^(SUM|COUNT|COUNTA|AVERAGE|MIN|MAX|COUNTIF|ROWS|COLUMNS)$/u.test(name) && 'any';
  const parts = args.map((e, i) => measure(e, estimate, named, isArea(i) && (any || true)));
  const all = together(parts);
  const areas = together(parts.filter((_, i) => isArea(i)));
  const own = together(parts.filter((_, i) => !isArea(i)));
  // A text of an area, whichever it is, or the longest one there is.
  if (areas.longest) Object.assign(all, { chars: all.longest, special: Math.ceil(all.special) });
  // The longest text there may be, the same for the mean: these make texts that
  // are not part of their arguments.
  const made = name === 'SUBSTITUTE' ? Math.max(1, parts[2]!.longest) * all.longest
    : name === 'TEXT' ? all.longest + 330 : /^(CHAR|ADDRESS)$/u.test(name) ? 20 : 0;
  if (made) {
    all.longest = Math.min(MAX_TEXT, made);
    all.chars = name === 'SUBSTITUTE' ? Math.min(MAX_TEXT, all.chars * Math.max(1, parts[2]!.longest)) : all.longest;
    all.special = 1;
    if (all.wild || name === 'CHAR') all.wild = all.longest;
  }
  if (name === 'CONCAT') for (const k of ['chars', 'longest'] as const) all[k] = Math.min(MAX_TEXT, parts.reduce((sum, a) => sum + a[k] * sizeOf(a), 0));
  // These take the place of an area, not its cells.
  if (/^(ROWS?|COLUMNS?|INDEX)$/u.test(name)) {
    const whole = (i: number) => { const e = args[i]; return e ? e.t === 'lit' && !e.v : areas.rows > 1; };
    all.height = name === 'ROW' || (name === 'INDEX' && whole(1)) ? areas.height : 1;
    all.cols = name === 'COLUMN' || (name === 'INDEX' && whole(2)) ? areas.cols : 1;
    // The number of each row is another one, so none is left out. A part of an
    // area may keep more rows than the whole.
    all.rows = name !== 'INDEX' || all.height === 1 ? all.height
      : Math.max(areas.rows, keptRows(all.height, all.cols, lastRowOf(estimate.corners[0])));
    if (name === 'INDEX' && place) {
      all.extents = extentsOf(args[0]!, parts[0]!, estimate, named)?.map((both) => (
        both.map((e, axis) => (whole(axis + 1) ? e : { ...e, size: 1, fixed: true })) as [Extent, Extent]));
    }
    // The numbers are written out, whatever takes them. More are unsupported.
    if (/^(ROW|COLUMN)$/u.test(name) && sizeOf(all) > 1) {
      if (sizeOf(all) <= MAX_AREA_CELLS) all.units += scan(sizeOf(all), 1 / 4, NO_TEXT);
    }
    return all;
  }
  const by = (axis: 'row' | 'col') => all.inputs.some((input) => dependsOn(input.n, axis));
  const times = estimate.times(by('row'), by('col'));
  const elements = sizeOf(own);
  // ROUND spells its number out, and TEXT formats it.
  if (elements > 1) all.units += scan(elements, name === 'ROUND' ? 100 : name === 'TEXT' ? 500 : 8, own);
  if (/^(SEARCH|FIND)$/u.test(name) && slowest(parts[0]!)) {
    const [part, text] = parts as [Cost, Cost];
    // Two texts that change together may both be the longest in one cell.
    const paired = (part.inputs.length && text.inputs.length) || Math.min(sizeOf(part), sizeOf(text)) > 1;
    all.units += elements * Math.min(slowest(part) * text.chars, part.chars * (paired ? text.longest : text.chars)) / 8;
  }
  const read = parts.reduce((sum, a, i) => sum + (isArea(i) ? sizeOf(a) : 0), 0);
  if (read > 1) {
    const [sheet] = estimate.corners;
    if (/IFS?$|^(X?MATCH|.?LOOKUP)$/u.test(name)) {
      const criteria = args.flatMap((_, i) => (/IFS?$/u.test(name) ? isArea(i) : i) ? [] : [i]);
      // `sameRows` keeps those of the longest sheet.
      if (/IFS?$/u.test(name)) {
        for (const [i, a] of parts.entries()) {
          if (isArea(i) && a.rows < a.height) a.rows = Math.max(...parts.map((b, k) => (isArea(k) ? keptRows(a.height, a.cols, lastRowBehind(args[k]!, b, sheet)) : 0)));
        }
      }
      const moves = (axis: 'row' | 'col') => areas.inputs.some((input) => dependsOn(input.n, axis));
      estimate.units += hashing(all);
      const places = elements === 1 && criteria.every((c) => /^(lit|ref)$/u.test(unnamed(args[c]!).t)) ? estimate.times(moves('row'), moves('col')) : Infinity;
      all.units += selection(n, parts, criteria, elements * times, places, estimate, named) / times;
    } else {
      // The others read only the cells there are.
      all.units += elements * parts.reduce((sum, a, i) => sum + (!isArea(i) ? 0
        // The factors of SUMPRODUCT all keep the rows that one of them keeps.
        : /^(SUMPRODUCT|CONCAT)$/u.test(name) ? scan((name === 'SUMPRODUCT' ? areas.rows : a.rows) * a.cols, 4, a)
        : (/^(SUBTOTAL|(NETWORK|WORK)DAYS?)$/u.test(name) ? 24 : 6) * Math.min(a.rows * Math.min(a.cols, lastColOf(sheet)), a.swept ? factsOf(a.swept.rect, sheet).filled : a.filled ?? Infinity)
          // Finding them takes a look at each column.
          + ((a.swept || a.filled) && sizeOf(a) > 1 ? 4 * Math.min(a.cols, gridOf(sheet).columns.size) : 0)), 0);
    }
  }
  all.rows = own.rows;
  all.cols = own.cols;
  all.height = own.height;
  if (!/^(LEFT|RIGHT|MID|UPPER|LOWER|TRIM|IF|IFERROR|IFNA|IFS|CHOOSE|CONCAT|CONCATENATE|T|.?LOOKUP|SWITCH|PROPER|SUBSTITUTE|TEXT|CHAR|ADDRESS)$/u.test(name)) Object.assign(all, NO_TEXT);
  if ((all.units > 64 || read > 64) && sizeOf(all) === 1) {
    const { results } = estimate.corners[0].store;
    const call = JSON.stringify(n, (key, value) => (key === 'kept' ? undefined : value));
    let same = results.get(call);
    if (!same) results.set(call, same = new Map());
    n.kept = { inputs: all.inputs, results: same };
    estimate.units += all.units * times;
    all.units = 0;
  }
  return all;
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
  // Equal operators run left to right: A1=B1=C1 compares a logical with C1.
  const node = parseChain(p, ['<', '>', '<=', '>=', '=', '<>'], parseConcat);
  return node.t === 'chain' && node.rest.length === 1 && /[<=>]/u.test(node.rest[0]!.op)
    ? { t: 'bin', op: node.rest[0]!.op, l: node.first, r: node.rest[0]!.r } : node;
}

const rectOf = (a: Omit<CellRef, 'colAbs' | 'rowAbs'>, b: { row: number; col: number }): CellRect => ({
  sheet: a.sheet,
  r1: Math.min(a.row, b.row), c1: Math.min(a.col, b.col), r2: Math.max(a.row, b.row), c2: Math.max(a.col, b.col),
});

/** The absolute reference to an area. */
function written({ r1, c1, r2, c2, sheet }: CellRect): FormulaNode {
  const a: CellRef = { colAbs: true, col: c1, rowAbs: true, row: r1, sheet };
  return r1 === r2 && c1 === c2 ? { t: 'ref', ref: a } : { t: 'range', a, b: { ...a, col: c2, row: r2 } };
}

/** The range operator, which binds tighter than any other. */
function parseReference(p: Parser): FormulaNode {
  let node = parsePrimary(p);
  while (peek(p)?.kind === 'colon') {
    consume(p);
    node = { t: 'span', l: node, r: parsePrimary(p) };
  }
  return node;
}

function literalOf(t: Tok): EvalScalar {
  return t.kind === 'num' ? parseFloat(t.text) : t.kind === 'bool' ? t.text === 'TRUE' : t.kind === 'error' ? formulaError(t.text) : t.text;
}

/** The place of each folded name in a list of tables or columns. INDIRECT looks
 *  one up for every cell. */
const namePlaces = new WeakMap<object, Map<string, number>>();
function placeOf(list: readonly { name?: string }[], name: string): number {
  let places = namePlaces.get(list);
  if (!places) {
    places = new Map();
    for (let i = list.length; i--;) if (list[i]!.name !== undefined) places.set(foldText(list[i]!.name!), i);
    namePlaces.set(list, places);
  }
  return places.get(foldText(name)) ?? -1;
}

/** §18.17.6.2: the area of a table that `Table[...]` names: its data rows in one
 *  column, or with nothing, `#Data` or `#All` in all. Nested brackets, and `@`,
 *  which needs the cell of a formula, are unsupported. */
function structuredReference({ text, items }: Tok, { tables }: Scope): FormulaNode {
  const table = tables?.[placeOf(tables, text)];
  const name = items!.slice(1, -1).replace(/'([^])/gu, '$1');
  const column = table ? placeOf(table.columns, name) : -1;
  if (!table || (column < 0 && !/^(#All|#Data)?$/iu.test(items!.slice(1, -1)))) throw new FormulaFailure('unsupported');
  const { range, headerRowCount, totalsRowCount } = table;
  const all = column < 0 && /^#All$/iu.test(name);
  return written({
    r1: range.top + (all ? 0 : headerRowCount), r2: range.bottom - (all ? 0 : totalsRowCount),
    c1: column < 0 ? range.left : range.left + column, c2: column < 0 ? range.right : range.left + column,
  });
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

function applyBinary(op: string, a: EvalScalar, b: EvalScalar): EvalScalar {
  // Operands are coerced left to right, so the left operand's error wins.
  switch (op) {
    case '&': return toStr(a) + toStr(b);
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
      // Nearer numbers may be equal to Excel; see `applyCmp`.
      if (typeof a === 'number' && typeof b === 'number' && Math.abs(a - b) > 1e-14 * Math.abs(a)) return compareNumbers(op, a, b);
      return applyCmp(op, operand(a), operand(b));
  }
}

/** An operator on two values, element by element when either is an array. */
function binary(op: string, l: EvalValue, r: EvalValue): EvalValue {
  if (isMulti(l) !== isMulti(r) && (op === '=' || op === '<>')) {
    const [area, value] = (isMulti(l) ? [l, r] : [r, l]) as [EvalArray, EvalValue];
    const result = areaEquality(area, toScalar(value), op === '=');
    if (result) return result;
  }
  if (!isMulti(l) && !isMulti(r)) return applyBinary(op, toScalar(l), toScalar(r));
  // An error is passed on, not raised again, which takes far longer.
  const arithmetic = /[-+*/^]/u.test(op);
  return broadcast([l, r], ([a, b]) => {
    let x = a!;
    let y = b!;
    if (arithmetic && (typeof x === 'string' || typeof y === 'string')) { x = numberOf(x); y = numberOf(y); }
    return x instanceof FormulaErrorValue ? x : y instanceof FormulaErrorValue ? y : applyBinary(op, x, y);
  });
}

function power(base: number, exponent: number): EvalScalar {
  // §18.17.7.255: zero to a negative power is #DIV/0!; negative bases with
  // fractional exponents and unrepresentable results are #NUM!. The section
  // also gives #DIV/0! for 0^0, but Excel gives #NUM! (observed in a PDF export).
  if (base === 0 && exponent <= 0) return formulaError(exponent ? '#DIV/0!' : '#NUM!');
  return numericResult(Math.pow(base, exponent));
}

function parseUnary(p: Parser): FormulaNode {
  if (p.budget.depth >= MAX_FORMULA_PARSE_DEPTH) throw new FormulaFailure('unsupported');
  p.budget.depth++;
  try {
    const t = peek(p);
    if (t && t.kind === 'op' && t.text === '-') { consume(p); return { t: 'neg', e: parseUnary(p) }; }
    if (t && t.kind === 'op' && t.text === '+') { consume(p); return { t: 'pos', e: parseUnary(p) }; }
    return parseReference(p);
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
  // A spelling of a column that is not one, such as the name `Tax`, is not
  // followed by another.
  if ((t.kind === 'num' || (t.kind === 'name' && /^\$?([A-Z]{1,3}|\d+)$/iu.test(t.text))) && peek(p)?.kind === 'colon'
    && /^\$?([A-Z]{1,3}|\d+)$/iu.test(p.toks[p.pos + 1]?.text ?? '')) {
    consume(p);
    return wholeRange(t.text, consume(p)?.text, t.sheet);
  }
  if (/^(num|str|bool|error)$/u.test(t.kind)) return { t: 'lit', v: literalOf(t) };
  if (t.kind === 'lparen') {
    const v = parseExpr(p);
    const next = consume(p);
    if (!next || next.kind !== 'rparen') throw new FormulaFailure('invalid');
    return v;
  }
  if (t.kind === 'ref') {
    // Range: `A1:B5` — resolve as array of cell values.
    const right = p.toks[p.pos + 1];
    if (peek(p)?.kind === 'colon' && right?.ref) {
      // The end of a range on another sheet is there too.
      if (right.sheet !== undefined && right.sheet !== t.sheet) throw new FormulaFailure('unsupported');
      p.pos += 2;
      return { t: 'range', a: t.ref!, b: right.ref };
    }
    return { t: 'ref', ref: t.ref! };
  }
  // A name in the scope of another sheet is not known here.
  if (t.sheet !== undefined) throw new FormulaFailure('unsupported');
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
      if (args.includes(EMPTY_ARGUMENT) && FUNCTIONS.get(name)![2] === -1 && name !== 'INDEX') {
        throw new FormulaFailure('unsupported');
      }
      return { t: 'call', name, args };
    }
    // Library admission is whole-expression, independently of IF's lazy
    // value evaluation: an unsupported name/body cannot be hidden in the
    // branch not taken and then incorrectly suppress another CF rule.
    if (t.items !== undefined) {
      if (!p.nameDepth) throw new FormulaFailure('unsupported');
      return structuredReference(t, p.scope);
    }
    const dn = lookupDefinedName(p.scope.definedNames, t.text);
    if (!dn || p.nameDepth >= MAX_DEFINED_NAME_DEPTH) throw new FormulaFailure('unsupported');
    if (dn.formula.length > p.budget.remainingNameSourceUnits) throw new FormulaFailure('unsupported');
    p.budget.remainingNameSourceUnits -= dn.formula.length;
    return { t: 'name', body: parseFormula(dn.formula, p.scope, p.nameDepth + 1, p.budget) };
  }
  throw new FormulaFailure('invalid');
}

/** Excel errors are values at every expression boundary, including a compound
 * operator expression. ISNUMBER/COUNT must inspect them just as they inspect
 * a cached error cell. Only operand coercion raises them. */
function evaluate(n: FormulaNode, ctx: SheetCtx): EvalValue {
  if (n.kept) return keptResult(n, n.kept, ctx);
  try {
    return evaluateNode(n, ctx);
  } catch (error) {
    return errorOf(error);
  }
}

/** The result of a node for the current values of its inputs. */
function keptResult(n: FormulaNode, { inputs, results }: NonNullable<FormulaNode['kept']>, ctx: SheetCtx): EvalValue {
  const { store } = ctx;
  const key = JSON.stringify(inputs.map((input) => inputValue(input, ctx)));
  let result = results.get(key);
  if (result === undefined) {
    try {
      result = evaluateNode(n, ctx);
    } catch (error) {
      if (!(error instanceof FormulaFailure)) throw error;
      result = error.kind === 'error' ? errorOf(error) : error;
    }
    const held = heldUnits(key, result);
    if ((store.held += held) > MAX_HELD_UNITS) {
      let alone = 0;
      for (const all of store.results.values()) {
        // A result that is the same for all cells is the only one of its call.
        if (all.size > 1) all.clear();
        else for (const [kept, value] of all) alone += heldUnits(kept, value);
      }
      // As many as there are rules, they may fill the store too. Each eviction
      // frees half of it, so that not every new result needs one.
      if (alone > MAX_HELD_UNITS / 2) {
        for (const all of store.results.values()) all.clear();
        alone = 0;
      }
      store.held = alone + held;
    }
    results.set(key, result);
  }
  if (result instanceof FormulaFailure) throw result;
  return result;
}

function evaluateNode(n: FormulaNode, ctx: SheetCtx): EvalValue {
  switch (n.t) {
    case 'lit': return n.v;
    case 'span': return referenced(n, ctx);
    case 'ref': return resolveRef(n.ref, ctx);
    case 'range': return sheetArea(rangeRect(n.a, n.b, ctx), ctx);
    case 'neg': return unary(n.e, ctx, (v) => -v);
    case 'pos': return unary(n.e, ctx, (v) => v);
    case 'pct': return unary(n.e, ctx, (v) => { for (let i = 0; i < n.times; i++) v /= 100; return v; });
    case 'bin': return binary(n.op, evaluate(n.l, ctx), evaluate(n.r, ctx));
    case 'chain': {
      let acc = evaluate(n.first, ctx);
      for (const { op, r } of n.rest) acc = binary(op, acc, evaluate(r, ctx));
      return acc;
    }
    case 'call': return n.name === 'OFFSET' || n.name === 'INDIRECT' ? referenced(n, ctx) : callFunc(n.name, n.args, ctx);
    // Workbook-level defined names anchor at A1 for relative-ref shifts.
    case 'name': return evaluate(n.body, { ...ctx, anchorRow: 1, anchorCol: 1 });
  }
}

function unary(e: FormulaNode, ctx: SheetCtx, f: (v: number) => number): EvalValue {
  return broadcast([evaluate(e, ctx)], (v) => {
    const n = numberOf(v[0]!);
    return n instanceof FormulaErrorValue ? n : f(n);
  });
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
// A call looks its name up each time, in an object of this size more slowly.
const FUNCTIONS: ReadonlyMap<string, FormulaFunction> = new Map(Object.entries<FormulaFunction>({
  AND: [1, 255, -1], OR: [1, 255, -1], NOT: [1, 1], IF: [2, 3], IFERROR: [2, 2], IFS: [2, 254, -1],
  TRUE: [0, 0], FALSE: [0, 0],
  ISBLANK: [1, 1], ISNUMBER: [1, 1], ISTEXT: [1, 1], ISNONTEXT: [1, 1],
  ISERROR: [1, 1], ISERR: [1, 1], ISNA: [1, 1], ISLOGICAL: [1, 1],
  ROUNDDOWN: [2, 2], ROUNDUP: [2, 2], ROUND: [2, 2], INT: [1, 1], TRUNC: [1, 2],
  CEILING: [2, 2], FLOOR: [2, 2], MOD: [2, 2], POWER: [2, 2], SQRT: [1, 1],
  ABS: [1, 1], SIGN: [1, 1], EXP: [1, 1], LN: [1, 1], LOG10: [1, 1],
  COUNTA: [1, 255, -1], COUNTBLANK: [1, 1, -1],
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
  CHOOSE: [2, 255], XOR: [1, 255, -1], SWITCH: [3, 254], ISFORMULA: [1, 1, 1],
  OFFSET: [3, 5, 1], INDIRECT: [1, 2], SUBTOTAL: [2, 255, -2],
  ...LOOKUP_FUNCTIONS, ...STATISTICAL_FUNCTIONS, ...DATE_FUNCTIONS, ...MATH_FUNCTIONS, ...TEXT_FUNCTIONS,
}));

// Functions added after ECMA-376 are stored with the `_xlfn.` prefix
// ([MS-XLSX] 2.2.2 future functions); the unprefixed spelling stays accepted
// as before. Any other prefixed name is unsupported.
const FUTURE_FUNCTIONS = new Set([
  'IFNA', 'IFS', 'CONCAT', 'MAXIFS', 'MINIFS', 'ISOWEEKNUM', 'RANK.EQ', 'RANK.AVG', 'PERCENTILE.INC',
  'PERCENTILE.EXC', 'QUARTILE.INC', 'QUARTILE.EXC', 'STDEV.S', 'STDEV.P', 'VAR.S', 'VAR.P',
  'XOR', 'SWITCH', 'ISFORMULA', 'XLOOKUP', 'XMATCH', 'DAYS', 'CEILING.MATH', 'FLOOR.MATH',
]);

function functionName(spelling: string): string {
  const name = spelling.toUpperCase();
  if (!name.startsWith('_XLFN.')) return name;
  const bare = name.slice(6);
  return FUTURE_FUNCTIONS.has(bare) ? bare : name;
}

function checkArity(name: string, count: number): void {
  const arity = FUNCTIONS.get(name);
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

function resolveRef(ref: CellRef, ctx: SheetCtx): EvalScalar {
  const { row, col } = refCoord(ref, ctx);
  if (ref.sheet !== undefined) return sheetArea({ r1: row, c1: col, r2: row, c2: col, sheet: ref.sheet }, ctx).at(0);
  return cellValueToEval(ctx.cellIndex.get(`${row}:${col}`));
}

interface CellRect { r1: number; c1: number; r2: number; c2: number; sheet?: string }

const rangeRect = (a: CellRef, b: CellRef, ctx: EvalCtx): CellRect => (
  rectOf({ ...refCoord(a, ctx), sheet: a.sheet }, refCoord(b, ctx)));

/** The cached values of `rect`. */
function sheetArea({ r1, c1, r2, c2, sheet }: CellRect, ctx: SheetCtx): EvalArray {
  if (sheet !== undefined && !ctx.sheets!.find(({ name }) => name === sheet)!.ranges
    .some(({ top, left, bottom, right }) => top <= r1 && left <= c1 && bottom >= r2 && right >= c2)) throw new FormulaFailure('unsupported');
  const { columns, lastRow } = gridOf(ctx, sheet);
  const height = r2 - r1 + 1;
  const cols = c2 - c1 + 1;
  const rows = keptRows(height, cols, lastRow);
  return new EvalArray(rows, cols, height - rows, undefined, { columns, top: r1, left: c1 });
}

/** The cell rectangle a reference node denotes at `ctx`, or null for any
 *  other expression. A defined name's body anchors at A1, as in `evaluate`. */
function referenceRect(n: FormulaNode, ctx: SheetCtx): CellRect | null {
  switch (n.t) {
    case 'ref': return rangeRect(n.ref, n.ref, ctx);
    case 'range': return rangeRect(n.a, n.b, ctx);
    case 'name': return referenceRect(n.body, { ...ctx, anchorRow: 1, anchorCol: 1 });
    case 'span': return computedRect(n, ctx);
    case 'call': {
      if (n.name === 'OFFSET' || n.name === 'INDIRECT') return computedRect(n, ctx);
      // INDEX of a reference is itself a reference (§18.17.7.166).
      const area = n.name === 'INDEX' ? referenceRect(n.args[0]!, ctx) : null;
      if (!area) return null;
      const part = indexPart(area.r2 - area.r1 + 1, area.c2 - area.c1 + 1, n.args.map((node, i) => (i ? place(node, ctx) : null)));
      const r1 = area.r1 + part.r;
      const c1 = area.c1 + part.c;
      return { r1, c1, r2: r1 + part.rows - 1, c2: c1 + part.cols - 1, sheet: area.sheet };
    }
    default: return null;
  }
}

/** The value of a reference-valued node: an area, or that of a single cell. */
function referenced(n: FormulaNode, ctx: SheetCtx): EvalValue {
  const values = sheetArea(referenceRect(n, ctx)!, ctx);
  return values.length === 1 ? values.at(0) : values;
}

/** The reference that a computed one is, or its error. */
function writtenReference(n: FormulaNode, ctx: SheetCtx): FormulaNode {
  try {
    return written(computedRect(n, ctx));
  } catch (error) {
    return { t: 'lit', v: errorOf(error) };
  }
}

/** The area of OFFSET, INDIRECT or a span at `ctx`'s cell. */
function computedRect(n: FormulaNode, ctx: SheetCtx): CellRect {
  const [first, ...rest] = operandsOf(n);
  const scalar = (e: FormulaNode) => singleCellValue(evaluate(e, ctx));
  let rect: CellRect;
  if (n.t === 'call' && n.name === 'INDIRECT') {
    rect = textReference(toStr(scalar(first!)), !rest.length || toBool(scalar(rest[0]!)), n.names === false ? { ...ctx, definedNames: NO_NAMES } : ctx);
  } else {
    const base = referenceRect(first!, ctx);
    if (!base) throw new FormulaFailure('unsupported');
    if (n.t === 'span') {
      const other = referenceRect(rest[0]!, ctx);
      if (!other || other.sheet !== base.sheet) throw new FormulaFailure('unsupported');
      rect = {
        ...base,
        r1: Math.min(base.r1, other.r1), c1: Math.min(base.c1, other.c1),
        r2: Math.max(base.r2, other.r2), c2: Math.max(base.c2, other.c2),
      };
    } else {
      // §18.17.7.245 OFFSET: a height or width that is left out is that of the
      // reference; a negative one extends the other way.
      const numbers = rest.map((e, i) => (i > 1 && absent(e) ? undefined : Math.trunc(toNum(scalar(e)))));
      const side = (from: number, to: number, move: number, size = to - from + 1): [number, number] => {
        const start = from + move;
        return size < 0 ? [start + size + 1, start] : [start, size ? start + size - 1 : -1];
      };
      const [r1, r2] = side(base.r1, base.r2, numbers[0]!, numbers[2]);
      const [c1, c2] = side(base.c1, base.c2, numbers[1]!, numbers[3]);
      rect = onSheet({ ...base, r1, c1, r2, c2 });
    }
  }
  // More than the estimate counted with, by the text of an INDIRECT.
  if (n.most && (rect.r2 - rect.r1 >= n.most[0] || rect.c2 - rect.c1 >= n.most[1])) {
    throw new FormulaFailure('unsupported');
  }
  return rect;
}

/** #REF! for an area that is not on the sheet. */
function onSheet(rect: CellRect): CellRect {
  if (rect.r1 < 1 || rect.c1 < 1 || rect.r2 < rect.r1 || rect.c2 < rect.c1 || rect.r2 > MAX_WORKSHEET_ROW || rect.c2 > MAX_WORKSHEET_COL) {
    throw new FormulaFailure('error', '#REF!');
  }
  return rect;
}

/** The area that the text of INDIRECT names (§18.17.7.167): an address, whose
 * relative references are as good as absolute ones, a defined name or part of a
 * table. Any other text is #REF!, except a name that is not known here. Each new
 * text is parsed again, with the names it uses, so those have to be short. */
function textReference(text: string, a1: boolean, ctx: SheetCtx): CellRect {
  // [MS-OI29500] 2.1.974 limits the text.
  if (text.length > 255) throw new FormulaFailure('error', '#VALUE!');
  if (!a1) return r1c1Reference(text, ctx);
  let node: FormulaNode;
  try {
    // A formula is no address.
    node = text.trimStart().startsWith('=') ? EMPTY_ARGUMENT : parseFormula(text, ctx, 1, { ...newBudget(), remainingNameSourceUnits: MAX_KEY_TEXT });
  } catch (error) {
    // Nor is one beyond the edge of a sheet, such as A0.
    if (error instanceof FormulaFailure && (error.kind === 'invalid' || /^(\$?[a-z]{1,3}\$?\d+(:|$))+$/iu.test(text))) node = EMPTY_ARGUMENT;
    else throw error;
  }
  const e = unnamed(node);
  if (e.t !== 'ref' && e.t !== 'range') throw new FormulaFailure('error', '#REF!');
  if (e !== node && (dependsOn(e, 'row') || dependsOn(e, 'col'))) throw new FormulaFailure('unsupported');
  return e.t === 'ref' ? rectOf(e.ref, e.ref) : rectOf(e.a, e.b);
}

/** §18.17.5.2: one cell, as `R2C3` or with brackets relative to the evaluated
 *  one. Areas in this notation are unsupported. */
function r1c1Reference(text: string, { row, col }: EvalCtx): CellRect {
  const m = /^R(?:(\d+)|\[(-?\d+)\])?C(?:(\d+)|\[(-?\d+)\])?$/iu.exec(text);
  if (!m) throw new FormulaFailure('unsupported');
  const r = Number(m[1] ?? row + Number(m[2] ?? 0));
  const c = Number(m[3] ?? col + Number(m[4] ?? 0));
  return onSheet({ r1: r, c1: c, r2: r, c2: c });
}

/** A row or column number of INDEX. Only a written or empty one selects a whole
 *  row or column: how much a computed 0 reads cannot be told beforehand. */
function place(n: FormulaNode, ctx: SheetCtx): EvalValue {
  const value = evaluate(n, ctx);
  if (n.t !== 'lit' && Math.trunc(toNum(singleCellValue(value))) === 0) throw new FormulaFailure('unsupported');
  return value;
}

/** ROWS or COLUMNS. */
function extent(n: FormulaNode, ctx: SheetCtx, vertical: boolean): EvalScalar {
  if (n.t === 'name') return extent(n.body, { ...ctx, anchorRow: 1, anchorCol: 1 }, vertical);
  const rect = referenceRect(n, ctx);
  if (rect) return vertical ? rect.r2 - rect.r1 + 1 : rect.c2 - rect.c1 + 1;
  const value = evaluate(n, ctx);
  if (value instanceof FormulaErrorValue) return value;
  if (!(value instanceof EvalArray)) return 1;
  return vertical ? value.height : value.cols;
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
  return sheetArea({ ...target, r2, c2 }, ctx);
}

export function cellValueToEval(cell: Cell | undefined): EvalScalar {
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
      return broadcast([test, arg(1), argNodes.length > 2 ? arg(2) : false],
        ([t, a, b]) => (t instanceof FormulaErrorValue ? t : toBool(t!) ? a : b) ?? 0);
    }
    case 'CHOOSE': {
      const index = arg(0);
      const pick = (v: EvalValue): number => {
        const k = Math.trunc(toNum(v));
        if (k < 1 || k >= argNodes.length) throw new FormulaFailure('error', '#VALUE!');
        return k;
      };
      if (!isMulti(index)) return arg(pick(index));
      return broadcast([index, ...argNodes.slice(1).map((n) => evaluate(n, ctx))], (v) => v[pick(v[0]!)] ?? 0);
    }
    // §18.17.7.148: IFERROR reads an empty-cell argument as empty text,
    // rather than leaving an empty-cell value for ISBLANK to observe.
    case 'IFERROR':
    case 'IFNA': {
      const replaced = (v: EvalScalar) => v instanceof FormulaErrorValue && (name === 'IFERROR' || v.code === '#N/A');
      const v = arg(0);
      if (isMulti(v)) return broadcast([v, arg(1)], ([x, y]) => (replaced(x!) ? y : x) ?? '');
      const s = toScalar(v);
      const chosen = Number(replaced(s));
      const result = chosen ? arg(1) : s;
      // A blank that a lookup found is the value of VLOOKUP, not a cell.
      return result === null && refersTo(argNodes[chosen]!, null) ? '' : result;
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
      const numbers = new Array<number>(n);
      for (let i = 0; i < n; i++) numbers[i] = from + i;
      return evalArray(numbers, name === 'ROW' ? 1 : n);
    }
    case 'INDEX': {
      const rect = referenceRect({ t: 'call', name, args: argNodes }, ctx);
      if (!rect) break;
      const values = sheetArea(rect, ctx);
      return values.length === 1 ? values.at(0) : values;
    }
    case 'COUNTIFS':
    case 'SUMIFS':
    case 'AVERAGEIFS':
    case 'MAXIFS':
    case 'MINIFS':
      return ifsFunction(name, argNodes, ctx);
    case 'IFS': return ifs(argNodes, ctx);
    case 'AND':
    case 'OR':
    case 'XOR': {
      const values = logicalArguments(argNodes, ctx);
      return name === 'AND' ? values.every(Boolean) : name === 'OR' ? values.some(Boolean) : values.filter(Boolean).length % 2 === 1;
    }
    case 'SWITCH': {
      // Microsoft SWITCH: the result beside the first value equal to the
      // expression, else the last argument if it has no partner, else #N/A.
      // Measured in Excel: a blank is 0, and not empty text.
      const value = operand(singleCellValue(arg(0))) ?? 0;
      let i = 1;
      for (; i + 1 < argNodes.length; i += 2) if (applyCmp('=', value, operand(singleCellValue(arg(i))))) return arg(i + 1);
      return i < argNodes.length ? arg(i) : formulaError('#N/A');
    }
    case 'ISFORMULA': {
      const rect = referenceRect(argNodes[0]!, ctx);
      if (!rect || rect.r1 !== rect.r2 || rect.c1 !== rect.c2 || rect.sheet !== undefined) throw new FormulaFailure('unsupported');
      return !!ctx.cellIndex.get(`${rect.r1}:${rect.c1}`)?.formula;
    }
    case 'SUBTOTAL': return subtotal(argNodes, ctx);
  }
  // Direct target references of SUMIF and AVERAGEIF are resized.
  const args = argNodes.map((n, i) => (name === 'INDEX' && i ? place(n, ctx) : i === 2 && (name === 'SUMIF' || name === 'AVERAGEIF')
    && resizedTargetValues(argNodes[0]!, n, ctx)) || evaluate(n, ctx));
  const [, , areas = 0, run] = FUNCTIONS.get(name)!;
  const isArea = (i: number) => ((areas >> i) & 1) === 1;
  const call = (values: EvalValue[]) => (run
    ? run(values, ctx, (i) => values[i] instanceof EvalArray || refersTo(argNodes[i]!, values[i]!))
    : callBuiltin(name, values, ctx));
  if (!args.some((a, i) => isMulti(a) && !isArea(i))) return call(args);
  // How many arguments the function converts to numbers before anything else.
  const numbers = /^(ROUND.*|INT|TRUNC|CEILING|FLOOR|MOD|POWER|SQRT|ABS|SIGN|EXP|LN|LOG10|VALUE|DATE|YEAR|MONTH|DAY)$/u.test(name) ? 3 : Number(name === 'WEEKDAY');
  const raises = !run && !name.startsWith('IS');
  return broadcast(args.map((a, i) => (isArea(i) ? null : a)), (values) => {
    // As in `binary`, an error is passed on where the function would raise it:
    // for one of these numbers, and for the first argument of the others.
    for (let i = 0; raises && i < values.length && i < (numbers || 1); i++) {
      const v = numbers ? numberOf(values[i]!) : values[i]!;
      if (v instanceof FormulaErrorValue) return v;
      values[i] = v;
    }
    return toScalar(call(values.map((v, i) => (isArea(i) ? args[i]! : v))));
  });
}

/** Whether the value of a node is that of a reference, of which an aggregate
 * counts only the numbers. Measured in Excel: IFS passes on the reference it
 * selects, and IFERROR only its value. A text or a logical that may come from an
 * argument that is no reference, where others are, is unsupported. */
function refersTo(n: FormulaNode, value: EvalValue): boolean {
  const e = unnamed(n);
  if (e.t !== 'call') return /^(ref|range|span)$/u.test(e.t);
  const { name, args } = e;
  if (name === 'OFFSET' || name === 'INDIRECT') return true;
  if (name === 'INDEX') return refersTo(args[0]!, value);
  // The empty text that IFERROR makes of a blank cell is no text of a cell.
  const ifError = name === 'IFERROR' || name === 'IFNA';
  if (ifError ? value !== '' : !/^(IF|CHOOSE|IFS|SWITCH|XLOOKUP)$/u.test(name)) return false;
  const from = args.filter((_, i) => (name === 'XLOOKUP' ? i === 2 || i === 3 : name === 'IFS' ? i % 2
    : name === 'SWITCH' ? i && (i % 2 === 0 || i === args.length - 1) : i || ifError));
  const others = from.filter((arg) => !refersTo(arg, value));
  if (others.length === from.length) return false;
  // An IF without its third argument may be FALSE.
  const another = (arg: FormulaNode) => (arg.t === 'lit' ? arg.v !== value : /^(neg|pos|pct)$/u.test(arg.t)
    || (arg.t === 'chain' && /^[-+*/^]$/u.test(arg.rest[0]!.op)));
  if (value === null || (others.every(another) && !(value === false && name === 'IF' && args.length < 3))) return true;
  if (typeof value === 'number' || value instanceof FormulaErrorValue) return false;
  throw new FormulaFailure('unsupported');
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
      return (n >= 0 ? Math.floor(settled(n * p)) : Math.ceil(settled(n * p))) / p;
    }
    case 'ROUNDUP': {
      const n = toNum(args[0]); const d = toNum(args[1]);
      const p = Math.pow(10, d);
      return (n >= 0 ? Math.ceil(settled(n * p)) : Math.floor(settled(n * p))) / p;
    }
    case 'ROUND':      return roundHalfAwayFromZero(toNum(args[0]), toNum(args[1]));
    case 'INT':        return Math.floor(settled(toNum(args[0]))); // Measured in Excel: INT(0.3/0.1) is 3, and so it is rounded in the others.
    case 'TRUNC':      { const n = toNum(args[0]); const d = toNum(args[1] ?? 0); const p = Math.pow(10, d); return (n >= 0 ? Math.floor(settled(n * p)) : Math.ceil(settled(n * p))) / p; }
    case 'CEILING':    { const n = toNum(args[0]); const sig = toNum(args[1]); if (n > 0 && sig < 0) return formulaError('#NUM!'); return sig === 0 ? 0 : Math.ceil(settled(n / sig)) * sig; }
    // §18.17.7.41: as for FLOOR.
    case 'FLOOR': {
      const n = toNum(args[0]); const sig = toNum(args[1]);
      // Documented Excel FLOOR returns #NUM! for a positive number with
      // negative significance:
      // https://support.microsoft.com/en-us/excel/functions/floor-function
      // ECMA-376 §18.17.7.125 specifies mismatched-sign errors generally;
      // retain the existing modern-Excel negative-number/positive-significance
      // result and zero handling outside this bounded domain correction.
      if (n > 0 && sig < 0) return formulaError('#NUM!');
      return sig === 0 ? 0 : Math.floor(settled(n / sig)) * sig;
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
    // Microsoft COUNTA documentation counts empty text, including cached "";
    // an absent/empty cell is null, which remains excluded.
    case 'COUNTA':     return args.flatMap(a => filled(a)).filter(v => v != null).length;
    case 'COUNTBLANK': {
      const [v] = args;
      const size = v instanceof EvalArray ? v.height * v.cols : 1;
      return size - filled(v!).filter(x => x !== null && x !== '').length;
    }
    case 'COUNTIF':    return countIf(args[0]!, args[1]!);
    case 'SUMIF':
    case 'AVERAGEIF': {
      let [source, , target] = args;
      if (source instanceof EvalArray && target instanceof EvalArray) [source, target] = sameRows([source, target]);
      return (name === 'SUMIF' ? sumIf : averageIf)(source!, args[1]!, elementOf(target ?? source!));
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
      return search(needle, text, start);
    }
    case 'CONCATENATE':
    case 'CONCAT': {
      const parts = args.flatMap(a => flatten(a)).map(v => toStr(v));
      let length = 0;
      for (const part of parts) length += part.length;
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
      return (Math.trunc(extendedNumber(args[0])) % 2 === 0) === (name === 'ISEVEN');
    }
    case 'EOMONTH':
    case 'EDATE':      return shiftMonths(args[0], args[1], name === 'EOMONTH', ctx.date1904);
    case 'TODAY':
    case 'NOW':        return ctx.store[name];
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

const SUBTOTALS = ['AVERAGE', 'COUNT', 'COUNTA', 'MAX', 'MIN', 'PRODUCT', 'STDEV', 'STDEVP', 'SUM', 'VAR', 'VARP'];

/** SUBTOTAL (§18.17.7): an aggregate of references without the cells that hold
 * another one, and without hidden rows: those that a filter hides, and from 101 on
 * all, as measured in Excel. A hidden row in the range of a filter counts as hidden
 * by it. */
function subtotal([kind, ...nodes]: FormulaNode[], ctx: SheetCtx): EvalValue {
  const code = Math.trunc(toNum(singleCellValue(evaluate(kind!, ctx))));
  const aggregate = code < 112 ? SUBTOTALS[code % 100 - 1] : undefined;
  if (!aggregate) return formulaError('#VALUE!');
  const { hidden, filtered, nested } = ctx.store.subtotals ??= subtotalFacts(ctx);
  const left = code > 100 ? hidden : filtered;
  // Some sources do not tell which rows a filter hides.
  if (!left) throw new FormulaFailure('unsupported');
  const values: EvalScalar[] = [];
  for (const node of nodes) {
    const rect = referenceRect(node, ctx);
    // Which rows of another sheet are hidden is not known here.
    if (!rect || rect.sheet !== undefined) throw new FormulaFailure('unsupported');
    sheetArea(rect, ctx).eachColumn((column, c, from, to) => {
      for (let i = from; i < to; i++) {
        const row = column.rows[i]!;
        if (!left.has(row) && !nested.has(row * MAX_WORKSHEET_COL + rect.c1 + c - 1)) values.push(column.values[i]!);
      }
    });
  }
  const args = [evalArray(values, 1)];
  const run = FUNCTIONS.get(aggregate)![3];
  return run ? run(args, ctx, () => true) : callBuiltin(aggregate, args, ctx);
}

/** The hidden rows, those of them in the range of a filter, and the cells of
 *  SUBTOTAL and AGGREGATE formulas. */
interface SubtotalFacts { hidden: Set<number>; filtered: Set<number> | undefined; nested: Set<number> }

function subtotalFacts({ cellIndex, hiddenRows = [], filters }: SheetCtx): SubtotalFacts {
  const hidden = new Set(hiddenRows);
  const nested = new Set<number>();
  for (const { row, col, formula } of cellIndex.values()) {
    if (formula && /\b(SUBTOTAL|AGGREGATE)\(/iu.test(formula)) nested.add(row * MAX_WORKSHEET_COL + col - 1);
  }
  const filtered = !hidden.size ? hidden : filters && new Set([...hidden].filter((row) => filters.some(({ top, bottom }) => row > top && row <= bottom)));
  return { hidden, nested, filtered };
}

/** An IFS condition. Microsoft IFS: a logical_test that "resolves to a value
 * other than TRUE or FALSE" is #VALUE!. Text is #VALUE!, except the spellings
 * TRUE/FALSE, which other logical arguments accept (see textLogical), so they
 * are unsettled. A number is unsettled too: the sentence reads it as
 * #VALUE!, while §18.17.2.2 tests numbers as logicals. An empty cell and an
 * array condition are not documented. */
function ifsCondition(v: EvalValue): boolean | FormulaErrorValue {
  if (v instanceof EvalArray) throw new FormulaFailure('unsupported');
  if (v instanceof FormulaErrorValue || typeof v === 'boolean') return v;
  if (typeof v === 'string') {
    if (isLogicalSpelling(v)) throw new FormulaFailure('unsupported');
    return formulaError('#VALUE!');
  }
  throw new FormulaFailure('unsupported');
}

/** The first Excel error among the elements of a value. */
function firstError(v: EvalValue): EvalScalar | undefined {
  return filled(v, true).find((x) => x instanceof FormulaErrorValue);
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
    if (!deciding && firstError(values[i]!)) throw new FormulaFailure('unsupported');
  }
  // A selected range keeps its first error, as the previous evaluator's
  // error propagation did, rather than an array whose first cell a caller
  // would read.
  return firstError(result) ?? result;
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
    const reference = value instanceof EvalArray || referenceRect(argNodes[i]!, ctx) !== null;
    for (const v of filled(value, true)) {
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
function search(needle: string, text: string, start: number): EvalScalar {
  const hay = foldText(text);
  const pattern = compilePattern(needle);
  const from = Math.max(0, Math.trunc(start - 1));
  if (typeof pattern === 'string') {
    const idx = hay.indexOf(pattern, from);
    return idx < 0 ? formulaError('#VALUE!') : idx + 1;
  }
  // A start greater than the text length is #VALUE! (Microsoft's SEARCH
  // page); whether a fractional start there is #VALUE! or truncates into
  // range is not established.
  if (from >= hay.length) {
    if (Number.isInteger(start)) return formulaError('#VALUE!');
    throw new FormulaFailure('unsupported');
  }
  const at = findPattern(pattern, hay, from);
  return at < 0 ? formulaError('#VALUE!') : at + 1;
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
// (any sequence); in a criterion with either, `~` before `?`, `*` or `~` makes it
// literal. Microsoft COUNTIF: "Excel ignores blank and text values" for a numeric
// criterion, and the function "returns incorrect results ... to match strings
// longer than 255 characters", so a criterion longer than that is unsupported, as
// are a stray `~` in a pattern and the order of an operand that is a number only
// in some locale. No cell of the range makes a criterion unsupported: one such
// cell would take the format from the whole range. The pairings of criteria and
// cells below were measured in control workbooks in Excel for Windows, except
// errors, which keep the results of the previous evaluator. One of them is not
// implemented: Excel takes ß and ss for equal here, though not in MATCH.

/** A whole-cell predicate. */
interface Criterion {
  (v: EvalScalar): boolean;
  /** What the criterion is an equality with; set only where the index of a
   *  column can answer it. */
  key?: Key;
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

/** A number criterion with comparison `op`. Only `=` takes a text that spells a
 * number as that number: `<>` leaves out the equal number cells, and an order
 * ignores every text. */
function numberCriterion(op: string, n: number): Criterion {
  return Object.assign((v: EvalScalar) => {
    const number = typeof v === 'string' && op === '=' ? criterionNumber(v) : v;
    return typeof number === 'number' ? compareNumbers(op, number, n) : op === '<>';
  }, op === '=' ? { key: n } : {});
}

/** A logical criterion with `=`/`<>`/no operator, also written as text. It is
 *  about logical cells only, not about texts such as `TRUE`. */
function logicalCriterion(equal: boolean, logical: boolean): Criterion {
  return Object.assign((v: EvalScalar) => (v === logical) === equal, equal ? { key: logical } : {});
}

/** A text criterion with `=`/`<>`/no operator: wildcard text equality. It also
 *  matches the error it spells. */
function textEqualityCriterion(equal: boolean, operand: string): Criterion {
  const pattern = /[*?]/u.test(operand) ? compilePattern(operand) : foldText(operand);
  const folded = asciiFold(operand);
  return Object.assign((v: EvalScalar) => (typeof v === 'string' ? textOperandMatch(pattern, v)
    // Compare lengths first: a cached error string can be long.
    : v instanceof FormulaErrorValue && v.code.length === operand.length && asciiFold(v.code) === folded) === equal,
  equal && typeof pattern === 'string' ? { key: pattern } : {});
}

/** A criterion without an operand. `""` matches a blank cell and one that holds
 * empty text, such as the result of a formula; `"="` matches only the blank
 * cell, and `"<>"` every other one, empty text included. */
function emptyOperandCriterion(op: string | undefined): Criterion {
  if (op === '<>') return (v) => v !== null;
  return Object.assign((v: EvalScalar) => v === null || (v === '' && !op), { key: '' });
}

/** A text criterion with an ordered operator: case-insensitive order of text
 * cells (see textOrder). It ignores every other cell, as an order of numbers
 * ignores texts. */
function textOrderCriterion(op: string, operand: string): Criterion {
  return (v) => typeof v === 'string' && compareNumbers(op, textOrder(v, operand), 0);
}

/** Compiles a criterion argument. A reference to an empty cell is read as 0
 * (ECMA-376 §18.17.7.20/21/56, Microsoft COUNTIFS and AVERAGEIFS), here for
 * every function. */
function compileCriterion(criteria: EvalValue): Criterion {
  // A multi-cell criterion needs array evaluation.
  const raw = singleCellValue(criteria);
  // An error-valued criterion is not modeled.
  if (raw instanceof FormulaErrorValue) throw new FormulaFailure('unsupported');
  if (typeof raw === 'number' || raw === null) return numberCriterion('=', raw ?? 0);
  if (typeof raw === 'boolean') return logicalCriterion(true, raw);
  if (raw.length > MAX_CRITERIA_TEXT) throw new FormulaFailure('unsupported');
  const m = /^(<=|>=|<>|<|>|=)?([\s\S]*)$/u.exec(raw)!;
  const op = m[1] ?? '=';
  const operand = m[2]!;
  const equality = op === '=' || op === '<>';
  // An order without an operand matches nothing.
  if (operand === '') return equality ? emptyOperandCriterion(m[1]) : () => false;
  const n = criterionNumber(operand);
  if (n !== null) return numberCriterion(op, n);
  if (equality) return isLogicalSpelling(operand) ? logicalCriterion(op === '=', textLogical(operand)) : textEqualityCriterion(op === '=', operand);
  if (isNumberLikeText(operand)) throw new FormulaFailure('unsupported');
  return textOrderCriterion(op, operand);
}

/** The key of a criterion, unless blanks of the area, which no index lists,
 *  match it. */
const usableKey = ({ key }: Criterion, area: EvalArray): Key | undefined => (key === '' && countBlanks(area) ? undefined : key);

/** The positions of the elements that satisfy `pred`. */
function selected(source: EvalValue, pred: Criterion): number[] {
  if (source instanceof EvalArray && source.sheet && usableKey(pred, source) !== undefined) {
    return candidates(source, pred.key!).filter((i) => pred(source.at(i)));
  }
  return flatten(source, true).flatMap((v, i) => (pred(v) ? [i] : []));
}

/** The elements of a value by position. */
function elementOf(v: EvalValue): (i: number) => EvalScalar | undefined {
  if (v instanceof EvalArray && v.sheet) return (i) => (i < v.length ? v.at(i) : undefined);
  const values = flatten(v, true);
  return (i) => values[i];
}

/** COUNTIF, with the rows a whole-column area leaves out counted as its last
 *  one. */
function countIf(source: EvalValue, criteria: EvalValue): number {
  const pred = compileCriterion(criteria);
  const area = source instanceof EvalArray ? source : evalArray([source], 1);
  if (pred.key !== undefined && area.sheet) return countCandidates(area, pred.key, pred) + (pred.key === '' ? countBlanks(area) : 0);
  const positions = selected(area, pred);
  let n = positions.length;
  for (let i = n - 1; area.more && i >= 0 && positions[i]! >= area.length - area.cols; i--) n += area.more;
  return n;
}

function sumIf(source: EvalValue, criteria: EvalValue, target: (i: number) => EvalScalar | undefined): number {
  let sum = 0;
  for (const i of selected(source, compileCriterion(criteria))) {
    const t = target(i);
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
// computed target is counted instead of treated as a blank. A matched text or
// logical target is ignored: Microsoft documents #DIV/0! for text-only cells.
// A matched error is unsupported. Microsoft also documents that logical cells of
// the range are ignored, but Excel for Windows matches them as COUNTIF does.
function averageIf(source: EvalValue, criteria: EvalValue, target: (i: number) => EvalScalar | undefined): EvalScalar {
  let sum = 0;
  let count = 0;
  for (const i of selected(source, compileCriterion(criteria))) {
    const t = target(i);
    if (t === null || typeof t === 'string' || typeof t === 'boolean') continue;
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
 *   is #DIV/0!. A matched text is ignored as in AVERAGEIF; a matched logical
 *   or error target is unsupported.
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
  let shape: CellRect | null = null;
  const sameShape = (a: CellRect, b: CellRect) => a.r2 - a.r1 === b.r2 - b.r1 && a.c2 - a.c1 === b.c2 - b.c1;
  for (let i = first; i < argNodes.length; i += 2) {
    const rect = ifsRect(argNodes[i]!, ctx);
    if (!shape) shape = rect;
    else if (!sameShape(rect, shape)) return shapeError();
    const match = compileCriterion(evaluate(argNodes[i + 1]!, ctx));
    criteria.push({ values: sheetArea(rect, ctx), match });
  }
  const rect = first ? ifsRect(argNodes[0]!, ctx) : null;
  if (rect && !sameShape(rect, shape!)) return shapeError();
  const areas = sameRows([...criteria.map(({ values }) => values), ...(rect ? [sheetArea(rect, ctx)] : [])]);
  return selectIfs(name, criteria.map(({ match }, i) => ({ values: areas[i]!, match })), areas[criteria.length] ?? null);
}

interface IfsCriterion { values: EvalArray; match: Criterion }

/** The areas of one height with the same rows kept: of sheets with data of different
 * lengths, those of the longest. */
function sameRows<T extends EvalArray[]>(areas: T): T {
  if (areas.every(({ more }) => more === areas[0]!.more)) return areas;
  if (areas.some(({ height }) => height !== areas[0]!.height)) throw new FormulaFailure('unsupported');
  const rows = Math.max(...areas.map((area) => area.rows));
  return areas.map((area) => area.keeping(rows)) as T;
}

/** The result of an *IFS function over the elements its criteria select. */
function selectIfs(name: string, criteria: IfsCriterion[], target: EvalArray | null): EvalScalar {
  const { length, cols, more } = criteria[0]!.values;
  let count = 0;
  let sum = 0;
  let extreme: number | null = null;
  let blank = false;
  // An element one criterion rejects is not selected, whatever the others
  // are, so the elements an index offers for one of them are enough.
  let fewest = Infinity;
  let find: (() => number[]) | undefined;
  for (const { values, match } of criteria) {
    const key = usableKey(match, values);
    const count = key === undefined ? Infinity : countCandidates(values, key, () => true);
    if (count < fewest) {
      fewest = count;
      find = () => candidates(values, key!);
    }
  }
  const found = find?.();
  const n = found?.length ?? length;
  // A scan reads every element, so it writes the areas out first.
  const at = criteria.map(({ values }) => (found ? (i: number) => values.at(i) : ((all) => (i: number) => all[i]!)(values.values)));
  const matches = (i: number) => criteria.every(({ match }, k) => match(at[k]!(i)));
  for (let j = 0; j < n; j++) {
    const i = found ? found[j]! : j;
    if (!matches(i)) continue;
    // The last row also stands for the blank ones a whole column leaves out.
    if (!target) { count += i < length - cols ? 1 : 1 + more; continue; }
    const t = target.at(i);
    if (typeof t === 'number') {
      count++;
      sum += t;
      extreme = extreme === null ? t : name === 'MINIFS' ? Math.min(extreme, t) : Math.max(extreme, t);
    } else if (t === null) {
      blank = true;
    } else if (!((name === 'SUMIFS' || name === 'AVERAGEIFS') && typeof t === 'string')) {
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
  // Excel's day 0 of the 1900 system, which a blank cell is, is January 0, 1900.
  if (!date1904 && serial >= 0 && serial < 1) return { y: 1900, m: 1, d: 0 };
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
