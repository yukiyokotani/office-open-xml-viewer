import type { Cell, DefinedName } from './types.js';

// ────────────────────────────────────────────────────────────────
// Conditional-formatting formula evaluator, Stage 1 of #1547.
//
// Cell values are never recalculated: every reference reads the workbook's
// cached value. This module evaluates the formula of a `cfRule` (ECMA-376
// §18.3.1.10) against those values.
//
// Unsupported and invalid formulas neither format nor stop lower rules.
//
//   Grammar: constants (§18.17.2.1), every operator of §18.17.2.2 a CF formula
//     may contain, with its precedence (unary minus, %, ^, * /, + -, &,
//     comparisons; left-associative), A1 references with $ anchors, areas,
//     whole columns and rows (§18.17.2.3.1), worksheet-qualified references
//     to the CF's own sheet, defined names (§18.17.2.5), error constants, and
//     the `_xlfn.` future-function prefix. [MS-XLSB] 2.5.98.6 forbids union,
//     intersection, array constants and structured references in a CF
//     formula, so they are `invalid`, as is a formula that is only an area.
//     R1C1 is a runtime-only style (§18.17.2.3.2) and never stored.
//   Values: number, text, logical, error and the empty cell, with the
//     coercions below. Error values propagate left to right (§18.17.2.2).
//   Functions: see FUNCTIONS and the compatibility policy below.
//
// Outside Stage 1 (typed `unsupported`): references to other sheets or
// workbooks, a multi-cell range where Excel needs a single value (CF array
// evaluation vs implicit intersection is not documented), ranges larger than
// MAX_RANGE_CELLS, every function not in FUNCTIONS, locale-dependent text to
// number conversion, and text equality that depends on undocumented collation.
//
// Relative references shift by the evaluated cell's offset from the anchor:
// the top-left cell of the rule's first sqref area for a CF formula, and A1
// for a defined name's body.
// ────────────────────────────────────────────────────────────────

const MAX_ROW = 1_048_576;
const MAX_COL = 16_384;

export interface EvalCtx {
  row: number;
  col: number;
  anchorRow: number;
  anchorCol: number;
  cellIndex: ReadonlyMap<string, Cell>;
  /** In-scope names keyed by spelling; see `lookupDefinedName`. */
  definedNames: ReadonlyMap<string, DefinedName>;
  /** Recursion guard for nested defined-name resolution. */
  depth: number;
  /** The worksheet the formula belongs to. A sheet-qualified reference
   *  resolves only when it names this sheet. */
  sheetName?: string;
  /** Workbook date system (§18.17.4.1). Defaults to the 1900 system. */
  date1904?: boolean;
  /** The instant TODAY()/NOW() read, in epoch milliseconds. Library policy:
   *  CF is evaluated live, as Excel does, so the caller passes one snapshot
   *  per evaluation pass; the default is the time of the call. TODAY()/NOW()
   *  use the viewing host's local calendar and clock (§18.17.4.1: serial
   *  date-times are local). */
  now?: number;
}

/** Why a formula is outside the evaluator's established domain. */
export type FormulaUnsupportedReason =
  /** A function outside Stage 1 (the name is in `detail`). */
  | 'function'
  /** A reference to another sheet or workbook, a qualified name, or a
   *  relative reference shifted past the worksheet grid. */
  | 'reference'
  /** A range larger than MAX_RANGE_CELLS. */
  | 'rangeSize'
  /** A multi-cell range where Excel needs one value. */
  | 'arrayContext'
  /** Text Excel may convert to a number through locale formats. */
  | 'textToNumber'
  /** "TRUE"/"FALSE" text where a logical value is needed. */
  | 'textToLogical'
  /** A number whose text form needs Excel's General-format exponent rules. */
  | 'numberToText'
  /** A text comparison or match whose collation/folding is not established. */
  | 'textComparison'
  /** A numeric result that depends on Excel's 15-digit comparison/rounding
   *  tolerance. */
  | 'numericTolerance'
  /** A function input whose Excel result is not documented (the function is
   *  in `detail`). */
  | 'argument'
  /** A grammar form Stage 1 does not model (an omitted argument outside IF). */
  | 'syntax'
  /** A cell value that reached the evaluator unresolved. */
  | 'cellValue'
  /** Library resource bounds (nesting depth, defined-name expansion). */
  | 'resource';

export type FormulaScalar = number | boolean | string | null;

/** The result of evaluating a CF formula. `value` is a number, text, logical
 *  or `null` for an empty cell; `error` is an Excel error value (a CF formula
 *  applies only when TRUE); `invalid` is a formula outside the grammar or a
 *  function's arity; `unsupported` is outside Stage 1. */
export type FormulaEvaluation =
  | { kind: 'value'; value: FormulaScalar }
  | { kind: 'error'; code: string }
  | { kind: 'invalid' }
  | { kind: 'unsupported'; reason: FormulaUnsupportedReason; detail?: string };

/** An ECMA-376 §18.17.3 error value. */
class FormulaErrorValue {
  constructor(readonly code: string) {}
}

type Scalar = FormulaScalar | FormulaErrorValue;
type Plain = FormulaScalar;

/** An evaluated reference: a rectangle on the formula's own sheet. */
interface Area {
  readonly t: 'area';
  readonly range: boolean;
  readonly r1: number;
  readonly c1: number;
  readonly r2: number;
  readonly c2: number;
}

type Value = Scalar | Area;

/** Raised to leave the evaluator with a non-value result. */
class Refusal {
  constructor(
    readonly kind: 'unsupported' | 'invalid',
    readonly reason?: FormulaUnsupportedReason,
    readonly detail?: string,
  ) {}
}

/** Raised by a coercion that produces an Excel error value; `evaluate`
 *  turns it back into a value at the enclosing expression boundary. */
class ErrorSignal {
  constructor(readonly code: string) {}
}

function unsupported(reason: FormulaUnsupportedReason, detail?: string): never {
  throw new Refusal('unsupported', reason, detail);
}
function invalid(): never {
  throw new Refusal('invalid');
}
function fail(code: string): never {
  throw new ErrorSignal(code);
}

const isArea = (v: Value): v is Area => typeof v === 'object' && v !== null && !(v instanceof FormulaErrorValue);

// ── Public entry points ─────────────────────────────────────────────────────

export function evaluateFormula(formula: string, ctx: EvalCtx): FormulaEvaluation {
  try {
    const node = parseCached(formula, ctx.definedNames, ctx.depth);
    const value = evaluate(node, ctx);
    const scalar = isArea(value) ? areaScalar(value, ctx) : value;
    if (scalar instanceof FormulaErrorValue) return { kind: 'error', code: scalar.code };
    return { kind: 'value', value: scalar };
  } catch (error) {
    if (error instanceof Refusal) {
      return error.kind === 'invalid'
        ? { kind: 'invalid' }
        : error.detail === undefined
          ? { kind: 'unsupported', reason: error.reason! }
          : { kind: 'unsupported', reason: error.reason!, detail: error.detail };
    }
    throw error;
  }
}

/** Whether a CF rule's formula result applies its format: TRUE or a nonzero
 *  number ([MS-XLSB] 2.4.23: "When the formula returns a nonzero value…").
 *  `undetermined` is a result whose truth value Excel does not document
 *  (text), which, like an unsupported formula, neither formats nor stops. */
export function cfFormulaOutcome(result: FormulaEvaluation): 'match' | 'noMatch' | 'undetermined' {
  if (result.kind === 'unsupported' || result.kind === 'invalid') return 'undetermined';
  if (result.kind === 'error') return 'noMatch';
  const v = result.value;
  if (typeof v === 'boolean') return v ? 'match' : 'noMatch';
  if (typeof v === 'number') return v !== 0 ? 'match' : 'noMatch';
  // An empty cell reads as 0 in a numeric/logical context.
  if (v === null) return 'noMatch';
  return 'undetermined';
}

/** The CF match of an already computed evaluation. */
export function formulaEvaluationToBool(result: FormulaEvaluation): boolean {
  return cfFormulaOutcome(result) === 'match';
}

// ── Lexer ───────────────────────────────────────────────────────────────────

interface CellRef { row: number; col: number; rowAbs: boolean; colAbs: boolean }

type Tok =
  | { k: 'num'; v: number }
  | { k: 'str'; v: string }
  | { k: 'bool'; v: boolean }
  | { k: 'err'; v: string }
  | { k: 'op'; v: string }
  | { k: '(' } | { k: ')' } | { k: ',' }
  /** A cell, area, whole-column or whole-row reference, optionally qualified. */
  | { k: 'ref'; sheet?: string; a: CellRef; b?: CellRef }
  | { k: 'name'; v: string; sheet?: string }
  | { k: 'func'; v: string };

const ERROR_LITERAL = /^#(?:NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|GETTING_DATA)/u;
const NUMBER_LITERAL = /^(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?/u;
// §18.17.2.5 names and §18.17.2.4 function names. Excel also accepts
// non-ASCII letters in names, so letters are Unicode letters here.
const IDENT = /^[\p{L}_\\][\p{L}\p{N}_.\\?]*/u;
const CELL = /^(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})$/u;
const COLUMN_RANGE = /^(\$?)([A-Za-z]{1,3})[ \t\r\n]*:[ \t\r\n]*(\$?)([A-Za-z]{1,3})(?![\p{L}\p{N}_.(])/u;
const ROW_RANGE = /^(\$?)(\d{1,7})[ \t\r\n]*:[ \t\r\n]*(\$?)(\d{1,7})(?![\p{L}\p{N}_.(:])/u;
const CELL_AT = /^(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})(?![\p{L}\p{N}_.(])/u;

function columnNumber(letters: string): number {
  let col = 0;
  for (const ch of letters.toUpperCase()) col = col * 26 + (ch.charCodeAt(0) - 64);
  return col;
}

/** A spelling inside the worksheet grid is a cell, never a name
 *  (§18.17.5.1); outside it the spelling may be a name. */
function parseCell(text: string): CellRef | null {
  const m = CELL.exec(text);
  if (!m) return null;
  const col = columnNumber(m[2]);
  const row = Number(m[4]);
  if (row < 1 || row > MAX_ROW || col > MAX_COL) return null;
  return { col, row, colAbs: m[1] === '$', rowAbs: m[3] === '$' };
}

/** Reads `A1`, `A1:B2`, `A:B` or `1:2` at `s[i]`, or returns null. */
function readReference(s: string, i: number): { a: CellRef; b?: CellRef; end: number } | null {
  const rest = s.slice(i);
  const colRange = COLUMN_RANGE.exec(rest);
  if (colRange) {
    const c1 = columnNumber(colRange[2]);
    const c2 = columnNumber(colRange[4]);
    if (c1 <= MAX_COL && c2 <= MAX_COL) {
      return {
        a: { col: c1, row: 1, colAbs: colRange[1] === '$', rowAbs: true },
        b: { col: c2, row: MAX_ROW, colAbs: colRange[3] === '$', rowAbs: true },
        end: i + colRange[0].length,
      };
    }
  }
  const rowRange = ROW_RANGE.exec(rest);
  if (rowRange) {
    const r1 = Number(rowRange[2]);
    const r2 = Number(rowRange[4]);
    if (r1 >= 1 && r2 >= 1 && r1 <= MAX_ROW && r2 <= MAX_ROW) {
      return {
        a: { col: 1, row: r1, colAbs: true, rowAbs: rowRange[1] === '$' },
        b: { col: MAX_COL, row: r2, colAbs: true, rowAbs: rowRange[3] === '$' },
        end: i + rowRange[0].length,
      };
    }
  }
  const first = CELL_AT.exec(rest);
  if (!first) return null;
  const a = parseCell(first[0]);
  if (!a) return null;
  const end = i + first[0].length;
  const colon = /^[ \t\r\n]*:[ \t\r\n]*/u.exec(s.slice(end));
  if (colon) {
    const next = end + colon[0].length;
    const second = CELL_AT.exec(s.slice(next));
    const b = second ? parseCell(second[0]) : null;
    if (b) return { a, b, end: next + second![0].length };
  }
  return { a, end };
}

function tokenize(s: string): Tok[] {
  const toks: Tok[] = [];
  let i = 0;
  while (i < s.length) {
    const c = s[i]!;
    if (c === ' ' || c === '\t' || c === '\n' || c === '\r') { i++; continue; }
    if (c === '(' || c === ')' || c === ',') { toks.push({ k: c } as Tok); i++; continue; }
    if (c === '"') {
      let j = i + 1;
      let buf = '';
      for (;;) {
        if (j >= s.length) invalid();
        if (s[j] === '"') {
          if (s[j + 1] === '"') { buf += '"'; j += 2; continue; }
          break;
        }
        buf += s[j];
        j++;
      }
      toks.push({ k: 'str', v: buf });
      i = j + 1;
      continue;
    }
    if (c === '#') {
      const m = ERROR_LITERAL.exec(s.slice(i));
      if (!m) invalid();
      toks.push({ k: 'err', v: m![0] });
      i += m![0].length;
      continue;
    }
    // [MS-XLSB] 2.5.98.6: a CF formula holds no array constant (PtgArray),
    // structured reference (PtgList) or external reference.
    if (c === '{' || c === '[') invalid();
    if (c === '<' || c === '>') {
      const two = s.slice(i, i + 2);
      if (two === '<=' || two === '>=' || two === '<>') { toks.push({ k: 'op', v: two }); i += 2; continue; }
      toks.push({ k: 'op', v: c }); i++; continue;
    }
    if ('=+-*/^&%'.includes(c)) { toks.push({ k: 'op', v: c }); i++; continue; }
    // Sheet-qualified reference or name: 'Sheet name'!… or Sheet!…
    if (c === "'") {
      let j = i + 1;
      let sheet = '';
      for (;;) {
        if (j >= s.length) invalid();
        if (s[j] === "'") {
          if (s[j + 1] === "'") { sheet += "'"; j += 2; continue; }
          break;
        }
        sheet += s[j];
        j++;
      }
      if (s[j + 1] !== '!') invalid();
      i = qualified(s, j + 2, sheet, toks);
      continue;
    }
    if (c === '$' || (c >= '0' && c <= '9')) {
      const ref = readReference(s, i);
      if (ref) {
        toks.push({ k: 'ref', a: ref.a, b: ref.b });
        i = ref.end;
        continue;
      }
    }
    if ((c >= '0' && c <= '9') || (c === '.' && /[0-9]/u.test(s[i + 1] ?? ''))) {
      const m = NUMBER_LITERAL.exec(s.slice(i));
      const v = m ? Number(excelDigits(m[0])) : NaN;
      if (!m || !Number.isFinite(v)) invalid();
      toks.push({ k: 'num', v });
      i += m![0].length;
      continue;
    }
    const ident = IDENT.exec(s.slice(i));
    if (ident) {
      const text = ident[0];
      const after = i + text.length;
      if (s[after] === '!') {
        i = qualified(s, after + 1, text, toks);
        continue;
      }
      if (s[after] === '(') {
        toks.push({ k: 'func', v: text });
        i = after;
        continue;
      }
      const ref = readReference(s, i);
      if (ref) {
        toks.push({ k: 'ref', a: ref.a, b: ref.b });
        i = ref.end;
        continue;
      }
      const up = text.toUpperCase();
      if (up === 'TRUE' || up === 'FALSE') toks.push({ k: 'bool', v: up === 'TRUE' });
      else toks.push({ k: 'name', v: text });
      i = after;
      continue;
    }
    invalid();
  }
  return toks;
}

/** The reference or name after `sheet!`. A 3-D span (`Sheet1:Sheet3!`)
 *  arrives as a qualifier containing ':' and stays unresolvable. */
function qualified(s: string, i: number, sheet: string, toks: Tok[]): number {
  const ref = readReference(s, i);
  if (ref) {
    toks.push({ k: 'ref', sheet, a: ref.a, b: ref.b });
    return ref.end;
  }
  const ident = IDENT.exec(s.slice(i));
  if (!ident) invalid();
  toks.push({ k: 'name', v: ident![0], sheet });
  return i + ident![0].length;
}

// ── Parser ──────────────────────────────────────────────────────────────────

type Node =
  | { t: 'lit'; v: Scalar }
  | { t: 'ref'; sheet?: string; a: CellRef; b?: CellRef }
  | { t: 'neg'; e: Node }
  /** Unary plus: the operand's single value, type kept (`SUM(+B1,2)` gets
   *  B1's logical as a direct argument). */
  | { t: 'plus'; e: Node }
  /** `n` postfix percent signs, kept as one node so a long run is evaluated
   *  iteratively. */
  | { t: 'pct'; e: Node; n: number }
  /** A left-associative run of one precedence level, kept flat so that long
   *  chains are evaluated iteratively. */
  | { t: 'chain'; first: Node; rest: { op: string; r: Node }[] }
  | { t: 'call'; fn: FunctionDef; name: string; args: Node[] }
  /** An omitted argument (`IF(A1,,1)`). */
  | { t: 'missing' }
  /** A defined name; its body anchors relative references at A1. */
  | { t: 'name'; body: Node };

// Stage 1 keeps the previous evaluator’s worst-case cost for repeated range reads
// and text scans. A render-wide budget is Stage 2 of #1547.
const MAX_DEFINED_NAME_DEPTH = 8;
// Library admission policy, not an Excel grammar limit: bound recursive
// descent before an untrusted formula can exhaust the JS call stack. The
// budget covers grouping, unary operators and defined-name expansion, and so
// also the depth of the tree that `evaluate` walks.
const MAX_FORMULA_PARSE_DEPTH = 128;
// Library resource policy: retain at most 64 Ki UTF-16 source units from
// expanded defined-name bodies per formula. A depth guard alone does not bound
// a branching name graph's exponentially duplicated tree.
const MAX_EXPANDED_NAME_SOURCE_UNITS = 64 * 1024;

interface Parser {
  toks: Tok[];
  pos: number;
  /** Current recursion depth, its peak, and the name source units left. */
  budget: { depth: number; peak: number; nameUnits: number };
  names: ReadonlyMap<string, DefinedName>;
  nameDepth: number;
}

// One parse per (formula, name map, depth): the renderer evaluates the same
// rule for every cell of its range.
const parseCaches = new WeakMap<ReadonlyMap<string, DefinedName>, Map<string, Node | Refusal>>();
const MAX_CACHED_FORMULAS = 4096;
// Library resource policy: the retained trees of one cache are bounded by
// their source units (formula plus expanded names); past the bound the cache
// starts over. Formula length limits cache admission only: the previous
// evaluator also evaluated expressions longer than Excel's 8,192 characters.
const MAX_CACHED_UNITS = 1 << 18;
const cacheUnits = new WeakMap<Map<string, Node | Refusal>, number>();

function parseCached(formula: string, names: ReadonlyMap<string, DefinedName>, depth: number): Node {
  let cache = parseCaches.get(names);
  if (!cache) {
    cache = new Map();
    parseCaches.set(names, cache);
  }
  const key = depth === 0 ? formula : `${depth}\u0000${formula}`;
  let entry = cache.get(key);
  if (entry === undefined) {
    const budget = freshBudget();
    try {
      entry = parseFormula(formula, names, depth, budget);
    } catch (error) {
      if (!(error instanceof Refusal)) throw error;
      entry = error;
    }
    const units = formula.length + MAX_EXPANDED_NAME_SOURCE_UNITS - budget.nameUnits;
    if (units > MAX_CACHED_UNITS) {
      if (entry instanceof Refusal) throw entry;
      return entry;
    }
    const total = (cacheUnits.get(cache) ?? 0) + units;
    if (cache.size >= MAX_CACHED_FORMULAS || total > MAX_CACHED_UNITS) {
      cache.clear();
      cacheUnits.set(cache, units);
    } else {
      cacheUnits.set(cache, total);
    }
    cache.set(key, entry);
  }
  if (entry instanceof Refusal) throw entry;
  return entry;
}

function parseFormula(
  formula: string,
  names: ReadonlyMap<string, DefinedName>,
  nameDepth: number,
  budget: Parser['budget'],
): Node {
  // The stored grammar is an expression; accept the display '=' prefix too.
  const source = formula.trim();
  const toks = tokenize(source.startsWith('=') ? source.slice(1) : source);
  if (toks.length === 0) invalid();
  const p: Parser = { toks, pos: 0, budget, names, nameDepth };
  const node = parseExpr(p);
  // Adjacent operands (the space intersection operator) or a stray token.
  if (p.pos !== toks.length) invalid();
  // [MS-XLSB] 2.5.98.6: an area is never the whole CF formula. A defined
  // name's body is not a CF formula and may be one.
  if (nameDepth === 0 && node.t === 'ref' && node.b) invalid();
  return node;
}

function enter(p: Parser): void {
  if (p.budget.depth >= MAX_FORMULA_PARSE_DEPTH) unsupported('resource');
  p.budget.depth++;
  if (p.budget.depth > p.budget.peak) p.budget.peak = p.budget.depth;
}

const freshBudget = (): Parser['budget'] => ({ depth: 0, peak: 0, nameUnits: MAX_EXPANDED_NAME_SOURCE_UNITS });

/** A defined name's body, parsed once per name and nesting depth and shared
 *  by every formula that uses it, so retained trees do not duplicate it.
 *  `units` and `peak` are what an inline parse would charge to a formula's
 *  budget: the nested names' source units and the body's recursion depth. */
interface NameBody { node: Node; units: number; peak: number }
const nameBodies = new WeakMap<DefinedName, Map<number, NameBody | Refusal>>();

function nameBody(dn: DefinedName, p: Parser): Node {
  if (dn.formula.length > p.budget.nameUnits) unsupported('resource');
  let byDepth = nameBodies.get(dn);
  if (!byDepth) {
    byDepth = new Map();
    nameBodies.set(dn, byDepth);
  }
  let entry = byDepth.get(p.nameDepth);
  if (entry === undefined) {
    const budget = freshBudget();
    try {
      const node = parseFormula(dn.formula, p.names, p.nameDepth + 1, budget);
      entry = { node, units: MAX_EXPANDED_NAME_SOURCE_UNITS - budget.nameUnits, peak: budget.peak };
    } catch (error) {
      if (!(error instanceof Refusal)) throw error;
      entry = error;
    }
    byDepth.set(p.nameDepth, entry);
  }
  if (entry instanceof Refusal) throw entry;
  if (dn.formula.length + entry.units > p.budget.nameUnits) unsupported('resource');
  if (p.budget.depth + entry.peak > MAX_FORMULA_PARSE_DEPTH) unsupported('resource');
  p.budget.nameUnits -= dn.formula.length + entry.units;
  return entry.node;
}

function parseExpr(p: Parser): Node {
  enter(p);
  try {
    return parseLevel(p, 0);
  } finally {
    p.budget.depth--;
  }
}

// §18.17.2.2 binary precedence, lowest first. Each level is left-associative.
const LEVELS: readonly (readonly string[])[] = [
  ['=', '<>', '<', '<=', '>', '>='],
  ['&'],
  ['+', '-'],
  ['*', '/'],
  ['^'],
];

function parseLevel(p: Parser, level: number): Node {
  if (level === LEVELS.length) return parsePostfix(p);
  const ops = LEVELS[level]!;
  const first = parseLevel(p, level + 1);
  const rest: { op: string; r: Node }[] = [];
  for (;;) {
    const t = p.toks[p.pos];
    if (!t || t.k !== 'op' || !ops.includes(t.v)) break;
    p.pos++;
    rest.push({ op: t.v, r: parseLevel(p, level + 1) });
  }
  return rest.length ? { t: 'chain', first, rest } : first;
}

// Unary minus binds tighter than %, which binds tighter than ^ (§18.17.2.2):
// -2^2 is 4 and 2^-1 is 0.5.
function parsePostfix(p: Parser): Node {
  let node = parseUnary(p);
  while (p.toks[p.pos]?.k === 'op' && (p.toks[p.pos] as { v: string }).v === '%') {
    p.pos++;
    node = node.t === 'pct' ? { t: 'pct', e: node.e, n: node.n + 1 } : { t: 'pct', e: node, n: 1 };
  }
  return node;
}

function parseUnary(p: Parser): Node {
  enter(p);
  try {
    const t = p.toks[p.pos];
    if (t?.k === 'op' && (t.v === '-' || t.v === '+')) {
      p.pos++;
      const e = parseUnary(p);
      // Unary plus is the identity (Excel keeps it); only minus converts.
      return t.v === '-' ? { t: 'neg', e } : { t: 'plus', e };
    }
    return parsePrimary(p);
  } finally {
    p.budget.depth--;
  }
}

function parsePrimary(p: Parser): Node {
  const t = p.toks[p.pos++];
  if (!t) return invalid();
  switch (t.k) {
    case 'num': return { t: 'lit', v: t.v };
    case 'str': return { t: 'lit', v: t.v };
    case 'bool': return { t: 'lit', v: t.v };
    case 'err': return { t: 'lit', v: new FormulaErrorValue(t.v) };
    case 'ref': return { t: 'ref', sheet: t.sheet, a: t.a, b: t.b };
    case '(': {
      const e = parseExpr(p);
      if (p.toks[p.pos++]?.k !== ')') invalid();
      return e;
    }
    case 'func': return parseCall(p, t.v);
    case 'name': {
      // A qualified name (`Sheet1!Name`, `Book!Name`) selects another scope.
      if (t.sheet !== undefined) return unsupported('reference');
      const dn = lookupDefinedName(p.names, t.v);
      // §18.17.3: a name that is not defined is #NAME?.
      if (!dn) return { t: 'lit', v: new FormulaErrorValue('#NAME?') };
      if (p.nameDepth >= MAX_DEFINED_NAME_DEPTH) unsupported('resource');
      return { t: 'name', body: nameBody(dn, p) };
    }
    default: return invalid();
  }
}

function parseCall(p: Parser, spelling: string): Node {
  p.pos++; // '('
  const args: Node[] = [];
  if (p.toks[p.pos]?.k === ')') {
    p.pos++;
  } else {
    for (;;) {
      const t = p.toks[p.pos];
      args.push(t?.k === ',' || t?.k === ')' ? { t: 'missing' } : parseExpr(p));
      const sep = p.toks[p.pos++];
      if (sep?.k === ')') break;
      if (sep?.k !== ',') invalid();
    }
  }
  const name = functionName(spelling);
  const fn = name === null ? undefined : FUNCTIONS.get(name);
  // Whole-expression admission: an unimplemented function is refused even
  // in an IF branch that is not taken.
  if (!fn) return unsupported('function', spelling.toUpperCase());
  if (args.length < fn.min || args.length > fn.max) invalid();
  if (name === 'IFS' && args.length % 2 !== 0) invalid();
  if (!fn.missing && args.some(a => a.t === 'missing')) unsupported('syntax', name!);
  return { t: 'call', fn, name: name!, args };
}

/** Excel stores functions added after ECMA-376 with the `_xlfn.` prefix. The
 *  earlier evaluator also accepts bare IFS and CONCAT. */
function functionName(spelling: string): string | null {
  const up = spelling.toUpperCase();
  if (up.startsWith('_XLFN.')) {
    const base = up.slice(6);
    return FUTURE_FUNCTIONS.has(base) ? base : null;
  }
  return up === 'IFNA' ? null : up;
}

// §18.17.2.5: defined names are case-insensitive. The caller keys its map by
// the stored spelling, so resolve through folded keys. A later case variant
// wins, as an exact duplicate already does in the caller's map. Folding is
// ASCII-only: Unicode case equivalence of names is not established.
interface FoldedNameIndex { size: number; keys: Map<string, string> }
const foldedNameIndexes = new WeakMap<ReadonlyMap<string, DefinedName>, FoldedNameIndex>();

function asciiFold(text: string): string {
  return text.replace(/[A-Z]+/gu, (letters) => letters.toLowerCase());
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

// ── Evaluation ──────────────────────────────────────────────────────────────

function evaluate(n: Node, ctx: EvalCtx, preserveReference = false): Value {
  try {
    return evaluateNode(n, ctx, preserveReference);
  } catch (error) {
    // Excel errors are values at every expression boundary, so IFERROR and
    // the IS functions can inspect an error produced inside their argument.
    if (error instanceof ErrorSignal) return new FormulaErrorValue(error.code);
    throw error;
  }
}

function evaluateNode(n: Node, ctx: EvalCtx, preserveReference: boolean): Value {
  switch (n.t) {
    case 'lit': return n.v;
    case 'ref': return resolveRef(n, ctx);
    case 'plus': return scalarOrError(evaluate(n.e, ctx), ctx);
    case 'neg': return numericResult(-toNumber(scalar(evaluate(n.e, ctx), ctx)));
    case 'pct': {
      let x = toNumber(scalar(evaluate(n.e, ctx), ctx));
      for (let i = 0; i < n.n && x !== 0; i++) x = numericResult(x / 100);
      return x;
    }
    case 'chain': {
      let acc = evaluate(n.first, ctx);
      for (const { op, r } of n.rest) acc = binary(op, acc, evaluate(r, ctx), ctx);
      return acc;
    }
    case 'call': return n.fn.call(n.args, ctx, n.name, preserveReference);
    case 'missing': return unsupported('syntax');
    case 'name': return evaluate(n.body, { ...ctx, anchorRow: 1, anchorCol: 1 }, preserveReference);
  }
}

function sameSheet(sheet: string | undefined, ctx: EvalCtx): boolean {
  if (sheet === undefined) return true;
  return ctx.sheetName !== undefined && sheet.toLowerCase() === ctx.sheetName.toLowerCase();
}

function shift(ref: CellRef, ctx: EvalCtx): { row: number; col: number } {
  const row = ref.rowAbs ? ref.row : ref.row + (ctx.row - ctx.anchorRow);
  const col = ref.colAbs ? ref.col : ref.col + (ctx.col - ctx.anchorCol);
  // Excel's wrap-around of a relative reference shifted past the grid edge is
  // not documented.
  if (row < 1 || row > MAX_ROW || col < 1 || col > MAX_COL) unsupported('reference');
  return { row, col };
}

function resolveRef(n: Extract<Node, { t: 'ref' }>, ctx: EvalCtx): Area {
  if (!sameSheet(n.sheet, ctx)) unsupported('reference');
  const a = shift(n.a, ctx);
  const b = n.b ? shift(n.b, ctx) : a;
  return {
    t: 'area', range: n.b !== undefined,
    r1: Math.min(a.row, b.row), c1: Math.min(a.col, b.col),
    r2: Math.max(a.row, b.row), c2: Math.max(a.col, b.col),
  };
}

// Library resource policy, not an Excel limit: bound the per-cell work of a
// range. A larger range is unsupported rather than truncated, because a
// partial range silently changes aggregate results.
const MAX_RANGE_CELLS = 4096;

function cellScalar(cell: Cell | undefined): Scalar {
  // An empty or absent cell is the empty value, not 0: `$C5=0` must not
  // match an empty cell through a placeholder.
  if (!cell) return null;
  const v = cell.value;
  switch (v.type) {
    case 'number': return v.number;
    case 'bool': return v.bool;
    case 'text': return v.text;
    case 'error': return new FormulaErrorValue(v.error);
    case 'empty': return null;
    default: return unsupported('cellValue');
  }
}

function areaCells(a: Area, ctx: EvalCtx, unresolvedAsBlank = false): Scalar[] {
  const size = (a.r2 - a.r1 + 1) * (a.c2 - a.c1 + 1);
  if (size > MAX_RANGE_CELLS) unsupported('rangeSize');
  const out: Scalar[] = [];
  for (let r = a.r1; r <= a.r2; r++) {
    for (let c = a.c1; c <= a.c2; c++) {
      const cell = ctx.cellIndex.get(`${r}:${c}`);
      out.push(unresolvedAsBlank && cell?.value.type === 'shared' ? null : cellScalar(cell));
    }
  }
  return out;
}

function areaScalar(a: Area, ctx: EvalCtx): Scalar {
  // Excel's choice between implicit intersection and CF array evaluation
  // for a multi-cell range in a single-value position is not documented
  // (§18.17.2.4 leaves it unspecified).
  if (a.r1 !== a.r2 || a.c1 !== a.c2) unsupported('arrayContext');
  return cellScalar(ctx.cellIndex.get(`${a.r1}:${a.c1}`));
}

/** A single value, propagating an error value. */
function scalar(v: Value, ctx: EvalCtx): Plain {
  const s = isArea(v) ? areaScalar(v, ctx) : v;
  if (s instanceof FormulaErrorValue) fail(s.code);
  return s as Plain;
}

/** A single value with an error value kept as a value. */
function scalarOrError(v: Value, ctx: EvalCtx): Scalar {
  return isArea(v) ? areaScalar(v, ctx) : v;
}

// §18.17.3: a numeric result outside the representable range is #NUM!.
// Excel has no subnormal numbers (its smallest positive number is
// 2.2251E-308, Microsoft "Floating-point arithmetic may give inaccurate
// results in Excel"), so a result below that is zero.
const MIN_NORMAL = 2.2250738585072014e-308;
function numericResult(n: number): number {
  if (!Number.isFinite(n)) fail('#NUM!');
  return Math.abs(n) < MIN_NORMAL ? 0 : n;
}

// ── Coercions ───────────────────────────────────────────────────────────────

const PLAIN_NUMBER = /^ *[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)? *$/u;

/** Text to number (§18.17.2.6 leaves the rules to the implementation; Excel
 * reads number, currency, percent, date and time spellings of the host
 * locale). Determined here: the locale-independent §18.17.2.1 numeric
 * spelling converts; text without a decimal digit cannot be any number
 * spelling and is #VALUE!. Other text (e.g. "50%", "1,000", "2024/1/1") is
 * unsupported. */
function textToNumber(s: string): number {
  if (PLAIN_NUMBER.test(s)) return plainNumber(s) ?? fail('#VALUE!');
  if (!numericLooking(s)) fail('#VALUE!');
  return unsupported('textToNumber');
}

// Excel accepts typed or converted numbers from 2.2251E-308 to
// 9.99999999999999E+307 in magnitude (Microsoft "Excel specifications and
// limits"); other numeric text does not convert.
const MAX_ENTERED = 9.99999999999999e307;

/** The value of a PLAIN_NUMBER spelling, or null outside Excel's range. */
function plainNumber(s: string): number | null {
  const spelling = s.trim();
  const n = Number(excelDigits(spelling));
  const a = Math.abs(n);
  if (a > MAX_ENTERED) return null;
  if (a >= MIN_NORMAL) return n;
  if (!/[1-9]/u.test(spelling.split(/[eE]/u)[0]!)) {
    // Observed: "0E309", "0E9999" and "0E-9999" are rejected.
    const exponent = Number(/[eE]([+-]?\d+)/u.exec(spelling)?.[1] ?? 0);
    if (exponent > 308 || exponent <= -320) return null;
    return exponent < -308 ? unsupported('textToNumber') : 0;
  }
  // Below the smallest normal number Excel reads "1E-309" as 0 and rejects
  // "1E-320" and "1E-999" (observed); between them it is not established.
  if (a >= 1e-309) return 0;
  if (a <= 1e-320) return null;
  return unsupported('textToNumber');
}

/** A numeric spelling with digits after the 15th significant one replaced by
 *  zeros: Excel keeps 15 significant digits of a number it reads
 *  ("12345678901234567" is 12345678901234500). */
function excelDigits(spelling: string): string {
  const m = /^([+-]?)(\d*)(?:\.(\d*))?((?:[eE][+-]?\d+)?)$/u.exec(spelling);
  if (!m) return spelling;
  const [, sign, int = '', frac = '', exp] = m;
  const digits = int + frac;
  const first = digits.search(/[1-9]/u);
  if (first < 0 || digits.length - first <= 15) return spelling;
  const kept = digits.slice(0, first + 15) + '0'.repeat(digits.length - first - 15);
  return `${sign}${kept.slice(0, int.length) || '0'}.${kept.slice(int.length)}${exp}`;
}

/** Number operand for arithmetic and number-typed arguments. A logical is
 *  1/0 and the empty cell is 0. */
function toNumber(s: Plain): number {
  // An input keeps its value (EXP's subnormal result reaches SIGN intact);
  // arithmetic results are normalised by numericResult.
  if (typeof s === 'number') return Number.isFinite(s) ? s : fail('#NUM!');
  if (typeof s === 'boolean') return s ? 1 : 0;
  if (s === null) return 0;
  return textToNumber(s);
}

/** Logical operand (§18.17.2.2: 0 is FALSE, any other number TRUE). */
function toLogical(s: Plain): boolean {
  if (typeof s === 'boolean') return s;
  if (typeof s === 'number') return s !== 0;
  if (s === null) return false;
  // Observed: IF("TRUE",…) takes the TRUE branch.
  const up = s.toUpperCase();
  if (up === 'TRUE' || up === 'FALSE') return up === 'TRUE';
  return fail('#VALUE!');
}

function toText(s: Plain): string {
  if (typeof s === 'string') return s;
  if (s === null) return '';
  if (typeof s === 'boolean') return s ? 'TRUE' : 'FALSE';
  return numberToText(s);
}

/** Excel converts a number to text with at most 15 significant digits
 * (0.1+0.2 → "0.3"). The plain decimal spelling is used for magnitudes
 * from 0.0001 to 1E16 (observed: LEN(0.0001) is 6, LEN(1E16) is 17), inclusive.
 * Outside that span retain the earlier evaluator’s number spelling. */
function numberToText(n: number): string {
  if (n === 0) return '0';
  const abs = Math.abs(n);
  if (abs < 0.0001 || abs > 1e16) return String(n);
  return String(Number(n.toPrecision(15)));
}

// Excel keeps text up to 32,767 characters; a longer result is not
// established for every producer.
const MAX_TEXT = 32_767;

// ── Text comparison ─────────────────────────────────────────────────────────

// Strict folding rejects exactly the code points whose uppercase or lowercase
// changes UTF-16 length, or whose uppercase then lowercase differs from
// lowercase. Final ς explicitly folds to σ. This class lets the native
// engine validate even a long identical prefix without constructing its key.
const NO_STRICT_FOLD = /[\u00b5\u00df\u0130-\u0131\u0149\u017f\u01f0\u0345\u0390\u03b0\u03d0-\u03d1\u03d5-\u03d6\u03f0-\u03f1\u03f5\u0587\u1c80-\u1c88\u1e96-\u1e9b\u1f50\u1f52\u1f54\u1f56\u1f80-\u1faf\u1fb2-\u1fb4\u1fb6-\u1fb7\u1fbc\u1fbe\u1fc2-\u1fc4\u1fc6-\u1fc7\u1fcc\u1fd2-\u1fd3\u1fd6-\u1fd7\u1fe2-\u1fe4\u1fe6-\u1fe7\u1ff2-\u1ff4\u1ff6-\u1ff7\u1ffc\ufb00-\ufb06\ufb13-\ufb17]/u;

function strictFold(s: string): string | null {
  if (NO_STRICT_FOLD.test(s)) return null;
  // Whole-string lowercase can introduce final ς contextually.
  return s.toLowerCase().replace(/ς/gu, 'σ');
}

const HIRAGANA = /[\u3041-\u3096]/gu;

/** The loosest folding Excel's comparisons might apply: compatibility
 *  (width) normalisation, case and kana type. */
function looseFold(s: string): string {
  // Also drop diacritics, hyphens and apostrophes and expand ß/æ/œ, which
  // linguistic comparisons may ignore or expand. Looser folding only turns
  // a claimed answer into `unsupported`, never into a different answer.
  return s.normalize('NFKD').replace(/[\p{M}'\-]/gu, '').toLowerCase().replace(/ς/gu, 'σ')
    .replace(/ß/gu, 'ss').replace(/æ/gu, 'ae').replace(/œ/gu, 'oe')
    .replace(HIRAGANA, (ch) => String.fromCharCode(ch.charCodeAt(0) + 0x60));
}

function asciiLowerCode(code: number): number {
  return code >= 65 && code <= 90 ? code + 32 : code;
}

function asciiOrder(a: string, b: string): number {
  const end = Math.min(a.length, b.length);
  for (let i = 0; i < end; i++) {
    const diff = asciiLowerCode(a.charCodeAt(i)) - asciiLowerCode(b.charCodeAt(i));
    if (diff !== 0) return diff;
  }
  return a.length - b.length;
}

/** Test character properties in native blocks. Repeated blocks share their
 *  result within this prefix, without retaining workbook text between cells. */
function prefixContains(prefix: string, chars: RegExp): boolean {
  let previous = '';
  for (let start = 0; start < prefix.length;) {
    let end = Math.min(start + 1024, prefix.length);
    if (prefix.codePointAt(end - 1)! > 0xffff) end++;
    const block = prefix.slice(start, end);
    if (block !== previous && chars.test(block)) return true;
    previous = block;
    start = end;
  }
  return false;
}

function equalUnderCaseFold(a: string, b: string, prefix = 0): boolean {
  if (a === b) return true;
  // Every accepted mapping preserves the original character's UTF-16 length.
  if (a.length !== b.length) return false;
  // Grow the native fold in blocks so an early mismatch costs only the
  // text examined so far. Strict mappings preserve code-point boundaries.
  let start = prefix;
  let size = 1;
  while (start < a.length) {
    let end = Math.min(start + size, a.length);
    const splitLeft = a.codePointAt(end - 1)! > 0xffff;
    if (splitLeft !== (b.codePointAt(end - 1)! > 0xffff)) return false;
    if (splitLeft) end++;
    const key = strictFold(a.slice(start, end));
    if (key === null || key !== strictFold(b.slice(start, end))) return false;
    start = end;
    size *= 2;
  }
  // Identical prefix characters can still lack a strict mapping (ß).
  return !prefixContains(a.slice(0, prefix), NO_STRICT_FOLD);
}

// NFKD can reorder combining marks across input characters, but all such
// marks are removed. Lowercasing's contextual final sigma also folds to σ.
function* looseCharacters(s: string): Generator<string | null> {
  for (const ch of s) {
    // Removing a mark between lone surrogates can form a cased astral
    // character before whole-string lowercasing. Defer that suffix.
    if (ch.length === 1 && /[\uD800-\uDFFF]/u.test(ch)) {
      yield null;
      return;
    }
    yield* looseFold(ch);
  }
}

function equalUnderLooseFold(a: string, b: string): boolean {
  const left = looseCharacters(a);
  const right = looseCharacters(b);
  for (;;) {
    const x = left.next();
    const y = right.next();
    if (x.value === null || y.value === null) return looseFold(a) === looseFold(b);
    if (x.value !== y.value) return false;
    if (x.done) return true;
  }
}

/** Case-insensitive text equality (Excel's `=` ignores case). Determined
 *  when the strings are identical, equal under one-to-one case folding, or
 *  unequal even under width/kana/case folding; otherwise unsupported. */
function textEquals(a: string, b: string): boolean {
  if (a === b) return true;
  let prefix = 0;
  const end = Math.min(a.length, b.length);
  if (end && a.charCodeAt(0) === b.charCodeAt(0)) {
    let high = end;
    while (prefix < high) {
      const mid = Math.ceil((prefix + high) / 2);
      if (a.slice(prefix, mid) === b.slice(prefix, mid)) prefix = mid;
      else high = mid - 1;
    }
  }
  // A lone surrogate in the common prefix (including a split pair at its
  // end) may combine with the suffix after ignored characters are removed.
  if (prefixContains(a.slice(0, prefix), /[\uD800-\uDFFF]/u)) prefix = 0;
  if (equalUnderCaseFold(a, b, prefix)) return true;
  if (equalUnderLooseFold(a.slice(prefix), b.slice(prefix))) return unsupported('textComparison');
  return false;
}

const COLLATION_SAFE = /^[A-Za-z0-9]*$/u;

/** Text order. Only ASCII letters and digits have an established order
 *  (digits before letters, case ignored); Excel's collation of punctuation,
 *  spaces and other scripts is not documented. */
function textOrder(left: string | null, right: string | null): number {
  const a = left ?? '';
  const b = right ?? '';
  if (a === b) return 0;
  if (COLLATION_SAFE.test(a) && COLLATION_SAFE.test(b)) return asciiOrder(a, b);
  if (equalUnderCaseFold(a, b)) return 0;
  // Preserve the earlier evaluator's ordering outside the verified domain.
  const x = left === null ? 0 : parseFloat(a);
  const y = right === null ? 0 : parseFloat(b);
  if (!Number.isNaN(x) && !Number.isNaN(y)) return x === y ? 0 : x < y ? -1 : 1;
  return a < b ? -1 : 1;
}

/** 15-significant-digit form used to detect results that depend on Excel's
 *  comparison tolerance. */
function round15(n: number): number {
  return Number(n.toPrecision(15));
}

/** A comparison operator on numbers. When the numbers differ but agree to
 *  15 significant digits, Excel may treat them as equal; the result stands
 *  only if both readings give it. */
function numberOp(op: string, a: number, b: number): boolean {
  const raw = a === b ? 0 : a < b ? -1 : 1;
  const result = orderSatisfies(op, raw);
  if (raw !== 0 && round15(a) === round15(b) && orderSatisfies(op, 0) !== result) unsupported('numericTolerance');
  return result;
}

function orderSatisfies(op: string, order: number): boolean {
  switch (op) {
    case '=': return order === 0;
    case '<>': return order !== 0;
    case '<': return order < 0;
    case '<=': return order <= 0;
    case '>': return order > 0;
    default: return order >= 0;
  }
}

const typeRank = (v: Exclude<Plain, null>): number => typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : 2;

/** Comparison operators. An empty cell takes the other operand's type (0,
 *  "" or FALSE); otherwise numbers sort before text, text before logicals,
 *  and FALSE before TRUE. */
function compare(op: string, a: Plain, b: Plain): boolean {
  if (op !== '=' && op !== '<>' && (a === null || typeof a === 'string') && (b === null || typeof b === 'string')) {
    return orderSatisfies(op, textOrder(a, b));
  }
  if (a === null && b === null) return op === '=' || op === '<=' || op === '>=';
  if (a === null) a = typeof b === 'number' ? 0 : typeof b === 'string' ? '' : false;
  if (b === null) b = typeof a === 'number' ? 0 : typeof a === 'string' ? '' : false;
  const ra = typeRank(a);
  const rb = typeRank(b);
  let order: number;
  if (ra !== rb) {
    order = ra < rb ? -1 : 1;
  } else if (typeof a === 'number') {
    return numberOp(op, a, b as number);
  } else if (typeof a === 'boolean') {
    order = a === b ? 0 : a ? 1 : -1;
  } else {
    const eq = textEquals(a, b as string);
    return op === '=' ? eq : !eq;
  }
  switch (op) {
    case '=': return order === 0;
    case '<>': return order !== 0;
    case '<': return order < 0;
    case '<=': return order <= 0;
    case '>': return order > 0;
    default: return order >= 0;
  }
}

// ── Operators ───────────────────────────────────────────────────────────────

function binary(op: string, left: Value, right: Value, ctx: EvalCtx): Value {
  // Operands are converted left to right, so the left operand's error wins,
  // including one its conversion raises (observed: "x"+NA() is #VALUE!).
  const a = scalar(left, ctx);
  if (op === '+' || op === '-' || op === '*' || op === '/' || op === '^') toNumber(a);
  const b = scalar(right, ctx);
  switch (op) {
    case '&': {
      const text = toText(a) + toText(b);
      if (text.length > MAX_TEXT) unsupported('argument', '&');
      return text;
    }
    case '+': return numericResult(toNumber(a) + toNumber(b));
    case '-': return numericResult(toNumber(a) - toNumber(b));
    case '*': return numericResult(toNumber(a) * toNumber(b));
    case '/': {
      const n = toNumber(a);
      const d = toNumber(b);
      return d === 0 ? fail('#DIV/0!') : numericResult(n / d);
    }
    case '^': return power(toNumber(a), toNumber(b));
    default: return compare(op, a, b);
  }
}

/** §18.17.7.255 POWER, also the `^` operator: zero to a negative power is
 *  #DIV/0!; a negative base with a fractional exponent and an unrepresentable
 *  result are #NUM!. §18.17.7.255 makes 0^0 #DIV/0! too, but [MS-OI29500]
 *  records that Excel returns #NUM! for it. */
function power(base: number, exponent: number): number {
  if (base === 0 && exponent === 0) fail('#NUM!');
  if (base === 0 && exponent < 0) fail('#DIV/0!');
  return numericResult(Math.pow(base, exponent));
}

// ── Functions ───────────────────────────────────────────────────────────────

interface FunctionDef {
  min: number;
  max: number;
  /** Whether an omitted argument (`IF(A1,,1)`) has specified semantics. */
  missing?: boolean;
  call(args: Node[], ctx: EvalCtx, name: string, preserveReference: boolean): Value;
}

// §18.17.7 truncates a fractional argument toward zero where it says so
// (DATE, EDATE, EOMONTH, ISEVEN, ISODD, WEEKDAY); Excel also truncates the
// positions and counts of LEFT, RIGHT, MID and FIND.
const integer = (n: number): number => Math.trunc(n) || 0;

/** A num_digits argument: truncated (observed); |digits| of 2^31 or more
 *  gives results Excel does not document (ROUND(1.25,2147483648) is 0). */
function digitsArg(n: number, name: string): number {
  if (Math.abs(n) >= 2 ** 31) unsupported('argument', name);
  return integer(n);
}

/** EXP: Excel keeps EXP(-710) (about 4.5E-309) and flushes EXP(-744) to 0
 *  (observed); a subnormal result between them is not established. */
function expResult(x: number): number {
  const r = Math.exp(x);
  if (!Number.isFinite(r)) fail('#NUM!');
  if (r >= MIN_NORMAL || x >= -710) return r;
  if (x <= -744) return 0;
  return unsupported('numericTolerance');
}

/** A character count: negative (even -0.5) is #VALUE!, a fraction truncates. */
function count(n: number, name: string): number {
  if (n < 0) fail('#VALUE!');
  // Observed: MID("abc",1,2147483648) is #VALUE!, 2147483647 is accepted;
  // LEFT and RIGHT take any larger count as the whole text.
  if (n >= 2 ** 31 && name === 'MID') fail('#VALUE!');
  return integer(n);
}

/** A whole-number argument read as Excel's INT for negative fractions, which
 *  is not documented outside DATE: such a value is unsupported. */
function intArg(n: number, name: string): number {
  if (n < 0 && !Number.isInteger(n)) unsupported('argument', name);
  return integer(n);
}

/** A count, position or digit argument for which §18.17.7 does not say how
 *  a fraction is applied: a fraction is unsupported. */
function whole(n: number, name: string): number {
  if (!Number.isInteger(n)) unsupported('argument', name);
  return n === 0 ? 0 : n;
}

const arg = (args: Node[], i: number, ctx: EvalCtx): Value => evaluate(args[i]!, ctx);
const sArg = (args: Node[], i: number, ctx: EvalCtx): Plain => scalar(arg(args, i, ctx), ctx);
const nArg = (args: Node[], i: number, ctx: EvalCtx): number => toNumber(sArg(args, i, ctx));
const tArg = (args: Node[], i: number, ctx: EvalCtx): string => toText(sArg(args, i, ctx));

function fn(min: number, max: number, call: FunctionDef['call'], missing = false): FunctionDef {
  return { min, max, call, missing };
}

/** A function of numbers with no argument laziness. */
function numeric(count: number, body: (...xs: number[]) => number, optional = 0): FunctionDef {
  return fn(count - optional, count, (args, ctx) => {
    const xs: number[] = [];
    for (let i = 0; i < args.length; i++) xs.push(nArg(args, i, ctx));
    return body(...xs);
  });
}

/** Numbers of an aggregate's arguments. A reference contributes only its
 *  number cells; a value written directly in the list is converted
 *  (§18.17.7.306 SUM, 18 AVERAGE, 212 MIN, 210 MAX). */
function aggregateNumbers(args: Node[], ctx: EvalCtx): number[] {
  const numbers: number[] = [];
  for (const node of args) {
    const v = evaluate(node, ctx);
    if (isArea(v)) {
      for (const cell of areaCells(v, ctx)) {
        if (cell instanceof FormulaErrorValue) fail(cell.code);
        if (typeof cell === 'number') numbers.push(cell);
      }
    } else {
      if (v instanceof FormulaErrorValue) fail(v.code);
      numbers.push(toNumber(v));
    }
  }
  return numbers;
}

function sum(numbers: number[]): number {
  let total = 0;
  for (const n of numbers) total += n;
  return numericResult(total);
}

/** §18.17.7.9 AND / §18.17.7.246 OR: a reference contributes its logical
 *  and number cells (text and empty cells are ignored); a direct argument
 *  is converted, except text that is no logical, which is ignored too
 *  (observed); no logical value at all is #VALUE!. */
function logicalValues(args: Node[], ctx: EvalCtx): boolean[] {
  const out: boolean[] = [];
  for (const node of args) {
    const v = evaluate(node, ctx);
    if (isArea(v)) {
      for (const cell of areaCells(v, ctx)) {
        if (cell instanceof FormulaErrorValue) fail(cell.code);
        if (typeof cell === 'boolean') out.push(cell);
        else if (typeof cell === 'number') out.push(cell !== 0);
      }
    } else {
      if (v instanceof FormulaErrorValue) fail(v.code);
      if (typeof v !== 'string' || /^(true|false)$/iu.test(v)) out.push(toLogical(v));
    }
  }
  // Direct text that is no logical is ignored (observed: AND(TRUE,"bogus")
  // is TRUE, OR(0,"") is FALSE); with no logical value left it is #VALUE!.
  if (out.length === 0) fail('#VALUE!');
  return out;
}

// ── Rounding ────────────────────────────────────────────────────────────────

type RoundMode = 'half' | 'up' | 'down';

/** Unsigned coefficient digits and power of ten of a finite double's shortest
 * round-trip decimal spelling. */
function decimalParts(x: number): { digits: string; exponent: number } {
  if (!Number.isFinite(x)) fail('#NUM!');
  const [mantissa, exponent] = Math.abs(x).toExponential().split('e');
  const digits = mantissa.replace('.', '');
  return { digits, exponent: Number(exponent) - digits.length + 1 };
}

/** Decimal rounding of x's shortest round-trip spelling (§18.17.7.278-280,
 * 332). Rounding the decimal digits directly keeps a written tie (1.005) a
 * tie, which a binary product loses. */
function decimalRound(x: number, digits: number, mode: RoundMode): number {
  if (x === 0) return 0;
  const d = Math.max(-400, Math.min(400, digits));
  const { digits: decimalDigits, exponent } = decimalParts(x);
  const retainedPlaces = decimalDigits.length + exponent + d;
  // Nothing to discard: x itself (observed: ROUND(EXP(-710),315)>0).
  if (retainedPlaces >= decimalDigits.length) return x;
  const discarded = retainedPlaces < 0 ? decimalDigits : decimalDigits.slice(retainedPlaces);
  const retained = retainedPlaces <= 0 ? 0n : BigInt(decimalDigits.slice(0, retainedPlaces));
  let bump = false;
  if (mode === 'half') bump = retainedPlaces >= 0 && discarded[0]! >= '5';
  else if (mode === 'up') bump = /[1-9]/u.test(discarded);
  const value = Number(`${retained + (bump ? 1n : 0n)}e${-d}`);
  const result = Math.sign(x) * value;
  // A rounded result below the smallest normal number: Excel flushed one
  // (ROUNDDOWN(2.22507385850721E-308,309) is 0) and kept another
  // (ROUND(EXP(-710),315)>0), so it is not established.
  if (result !== 0 && Math.abs(result) < MIN_NORMAL) unsupported('numericTolerance');
  return numericResult(result);
}

/** Excel may apply its 15-significant-digit precision before rounding. A
 *  result that differs within 15 significant digits depending on that
 *  choice is unsupported. */
function stableRound(x: number, digits: number, mode: RoundMode): number {
  const exact = decimalRound(x, digits, mode);
  const coarseInput = round15(x);
  // At the finite-double limit the 15-digit approximation can overflow
  // even when the actual rounded result is representable (§18.17.3).
  if (!Number.isFinite(coarseInput)) return exact;
  const coarse = decimalRound(coarseInput, digits, mode);
  if (round15(exact) !== round15(coarse)) unsupported('numericTolerance');
  return exact;
}

/** floor/ceil of x / y, refusing a result that Excel's 15-digit precision
 *  could change. */
function stableFloorQuotient(x: number, y: number, kind: 'floor' | 'ceil'): number {
  const q = x / y;
  const f = kind === 'floor' ? Math.floor : Math.ceil;
  const exact = f(q);
  if (f(round15(q)) !== exact) unsupported('numericTolerance');
  return exact;
}

// ── Dates (§18.17.4.1, Excel's 1900 date system with its leap-year rule) ────

const MAX_SERIAL_1900 = 2_958_465;
const MAX_SERIAL_1904 = 2_957_003;
const DAY_MS = 86_400_000;
const EPOCH_1899_12_31 = Date.UTC(1899, 11, 31);
const EPOCH_1899_12_30 = Date.UTC(1899, 11, 30);
const EPOCH_1904 = Date.UTC(1904, 0, 1);

/** Serial of the first day of (year, month 1-12). In the 1900 system Excel
 *  counts a 29 February 1900 (serial 60), so days before March 1900 count
 *  from 31 December 1899 and later days from 30 December 1899. */
function monthStartSerial(year: number, month: number, date1904: boolean): number {
  // setUTCFullYear, unlike Date.UTC, does not map years 0-99 to 1900-1999.
  const t = new Date(0);
  t.setUTCFullYear(year, month - 1, 1);
  t.setUTCHours(0, 0, 0, 0);
  const ms = t.getTime();
  if (date1904) return Math.round((ms - EPOCH_1904) / DAY_MS);
  const before = year < 1900 || (year === 1900 && month < 3);
  return Math.round((ms - (before ? EPOCH_1899_12_31 : EPOCH_1899_12_30)) / DAY_MS);
}

function maxSerial(ctx: EvalCtx): number {
  return ctx.date1904 ? MAX_SERIAL_1904 : MAX_SERIAL_1900;
}

/** Whole-day serial of a date-valued argument; out of range is #NUM!. */
function serialDay(n: number, ctx: EvalCtx): number {
  if (n < 0 || n >= maxSerial(ctx) + 1) fail('#NUM!');
  return Math.floor(n);
}

/** Calendar date of a whole-day serial. 1900 system: serial 0 is the
 *  "0 January 1900" Excel displays and serial 60 is 29 February 1900. */
function serialToYmd(serial: number, ctx: EvalCtx): { y: number; m: number; d: number } {
  if (!ctx.date1904) {
    if (serial === 0) return { y: 1900, m: 1, d: 0 };
    if (serial === 60) return { y: 1900, m: 2, d: 29 };
  }
  const epoch = ctx.date1904 ? EPOCH_1904 : serial < 60 ? EPOCH_1899_12_31 : EPOCH_1899_12_30;
  const t = new Date(epoch + serial * DAY_MS);
  return { y: t.getUTCFullYear(), m: t.getUTCMonth() + 1, d: t.getUTCDate() };
}

/** §18.17.7.74 DATE. */
function dateSerial(year: number, month: number, day: number, ctx: EvalCtx): number {
  // Excel applies INT (floor), observed for negative fractions:
  // DATE(2024,-0.5,1) is 1 November 2023.
  let y = Math.floor(year);
  const m = Math.floor(month);
  const d = Math.floor(day);
  if (y < 0 || y > 9999) fail('#NUM!');
  // The 1900-system rule in §18.17.7.74 says 0-99, but its own examples
  // (DATE(1899,1,1) = 693598) and the Microsoft DATE documentation add 1900
  // to every year 0-1899 in both systems.
  if (y <= 1899) y += 1900;
  const total = y * 12 + (m - 1);
  const yy = Math.floor(total / 12);
  const mm = total - yy * 12 + 1;
  if (yy < 0 || yy > 9999) fail('#NUM!');
  const serial = monthStartSerial(yy, mm, ctx.date1904 === true) + d - 1;
  if (serial < 0 || serial > maxSerial(ctx)) fail('#NUM!');
  return serial;
}

/** EDATE/EOMONTH. Before March 1900 the 1900 system's month arithmetic around
 *  its 29 February is not documented. */
function shiftMonths(startArg: Plain, monthsArg: Plain, ctx: EvalCtx, endOfMonth: boolean, name: string): number {
  // These Analysis ToolPak functions' handling of a logical argument is not
  // documented.
  if (typeof startArg === 'boolean' || typeof monthsArg === 'boolean') unsupported('argument', name);
  const start = serialDay(toNumber(startArg), ctx);
  const months = intArg(toNumber(monthsArg), name);
  if (!ctx.date1904 && start < 61) unsupported('argument', name);
  const { y, m, d } = serialToYmd(start, ctx);
  const total = y * 12 + (m - 1) + months;
  const ty = Math.floor(total / 12);
  const tm = total - ty * 12 + 1;
  if (ty < (ctx.date1904 ? 1904 : 1900) || ty > 9999) fail('#NUM!');
  if (!ctx.date1904 && ty === 1900 && tm <= 2) unsupported('argument', name);
  const first = monthStartSerial(ty, tm, ctx.date1904 === true);
  const next = tm === 12 ? monthStartSerial(ty + 1, 1, ctx.date1904 === true) : monthStartSerial(ty, tm + 1, ctx.date1904 === true);
  const length = next - first;
  const serial = endOfMonth ? first + length - 1 : first + Math.min(d, length) - 1;
  if (serial < 0 || serial > maxSerial(ctx)) fail('#NUM!');
  return serial;
}

/** The local calendar day and time of the evaluation clock. */
function nowParts(ctx: EvalCtx): { y: number; m: number; d: number; fraction: number } {
  const t = new Date(ctx.now ?? Date.now());
  const seconds = t.getHours() * 3600 + t.getMinutes() * 60 + t.getSeconds() + t.getMilliseconds() / 1000;
  return { y: t.getFullYear(), m: t.getMonth() + 1, d: t.getDate(), fraction: seconds / 86_400 };
}

// WEEKDAY return types (§18.17.7.344): the weekday (0 = Sunday) numbered 1.
const WEEK_START: ReadonlyMap<number, { first: number; base: number }> = new Map([
  [1, { first: 0, base: 1 }], [2, { first: 1, base: 1 }], [3, { first: 1, base: 0 }],
  [11, { first: 1, base: 1 }], [12, { first: 2, base: 1 }], [13, { first: 3, base: 1 }],
  [14, { first: 4, base: 1 }], [15, { first: 5, base: 1 }], [16, { first: 6, base: 1 }],
  [17, { first: 0, base: 1 }],
]);

/** Words a locale-aware number, date or time spelling may contain: month and
 *  weekday names, AM/PM, CJK date and time units and Japanese era names. */
const NUMBER_WORDS = new Set([
  'jan', 'january', 'feb', 'february', 'mar', 'march', 'apr', 'april', 'may', 'jun', 'june',
  'jul', 'july', 'aug', 'august', 'sep', 'sept', 'september', 'oct', 'october', 'nov', 'november',
  'dec', 'december', 'mon', 'monday', 'tue', 'tuesday', 'wed', 'wednesday', 'thu', 'thursday',
  'fri', 'friday', 'sat', 'saturday', 'sun', 'sunday', 'am', 'pm',
  '年', '月', '日', '時', '分', '秒', '午前', '午後', '明治', '大正', '昭和', '平成', '令和',
]);

/** Single letters such a spelling may contain: the exponent E, AM/PM
 *  initials and the Japanese era initials M, T, S, H, R. */
const NUMBER_LETTERS = new Set(['e', 'a', 'p', 'm', 't', 's', 'h', 'r']);

/** Whether Excel's locale-aware parsing might read text as a number, date,
 *  time, percent or currency: it has a decimal digit and no wildcard, and each run of letters
 *  is a NUMBER_LETTERS letter or a NUMBER_WORDS entry. Text such as "SKU123" is plain text. */
function numericLooking(s: string): boolean {
  if (!/[0-9\uFF10-\uFF19]/u.test(s) || /[*?]/u.test(s)) return false;
  for (const [run] of s.matchAll(/\p{L}+/gu)) {
    const word = run.toLowerCase();
    if (!NUMBER_WORDS.has(word) && !([...run].length === 1 && NUMBER_LETTERS.has(word))) return false;
  }
  return true;
}

function areaArg(args: Node[], i: number, ctx: EvalCtx, name: string): Area {
  const v = arg(args, i, ctx);
  if (v instanceof FormulaErrorValue) fail(v.code);
  if (!isArea(v)) return unsupported('argument', name);
  return v;
}

/** sum-range/average-range: the cells start at its top-left cell and take
 *  the criteria range's dimensions (§18.17.7.307, 20). */
function resized(target: Area, like: Area): Area {
  const r2 = target.r1 + (like.r2 - like.r1);
  const c2 = target.c1 + (like.c2 - like.c1);
  if (r2 > MAX_ROW || c2 > MAX_COL) unsupported('reference');
  return { t: 'area', range: true, r1: target.r1, c1: target.c1, r2, c2 };
}

// These functions keep the earlier evaluator's semantics, including its case,
// wildcard and coercion heuristics. Aligning them with Excel and bounding their
// worst case across a render are Stage 2 of #1547.
function directReference(n: Node): boolean {
  return n.t === 'name' ? directReference(n.body) : n.t === 'ref';
}

function legacyCells(value: Value, ctx: EvalCtx): Scalar[] {
  return isArea(value) ? areaCells(value, ctx, true) : [value];
}

function legacyScalar(value: Value, ctx: EvalCtx): Scalar {
  if (!isArea(value)) return value;
  const first = legacyCells(value, ctx)[0];
  return value.range ? first ?? 0 : first;
}

function conditionalAggregate(args: Node[], ctx: EvalCtx, name: string): number {
  const range = evaluate(args[0], ctx, true);
  const source = legacyCells(range, ctx);
  const criteria = legacyScalar(evaluate(args[1], ctx, true), ctx);
  if (name === 'COUNTIF') return countIf(source, criteria);
  let target: Scalar[] | null = null;
  if (args.length > 2) {
    const value = evaluate(args[2], ctx, true);
    const resize = directReference(args[0]) && directReference(args[2]);
    target = legacyCells(resize && isArea(value) && isArea(range) ? resized(value, range) : value, ctx);
  }
  return name === 'SUMIF' ? sumIf(source, criteria, target) : averageIf(source, criteria, target);
}

function countIf(source: Scalar[], criteria: Scalar): number {
  const pred = makeCriteriaPredicate(criteria);
  let n = 0;
  for (const v of source) if (pred(v)) n++;
  return n;
}

function sumIf(source: Scalar[], criteria: Scalar, sumRange: Scalar[] | null): number {
  const pred = makeCriteriaPredicate(criteria);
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
// computed expressions retain prior index pairing.
// Unresolved, kept as before without Excel evidence: an index past a shorter
// computed target is counted instead of treated as a blank. A matched text,
// boolean or error target adds nothing to the SUMIF-style numerator but counts.
function averageIf(source: Scalar[], criteria: Scalar, averageRange: Scalar[] | null): number {
  const pred = makeCriteriaPredicate(criteria);
  const target = averageRange ?? source;
  let sum = 0;
  let count = 0;
  for (let i = 0; i < source.length; i++) {
    if (pred(source[i])) {
      const t = target[i];
      if (t === null) continue;
      if (typeof t === 'number') sum += t;
      count++;
    }
  }
  return count === 0 ? fail('#DIV/0!') : sum / count;
}

/** Build a predicate matching Excel's COUNTIF/SUMIF criteria syntax:
 *  a bare value (exact match) or a string like ">5", "<>foo", "=100". */
function makeCriteriaPredicate(raw: Scalar): (v: Scalar) => boolean {
  // An error-valued criterion is not modeled.
  if (raw instanceof FormulaErrorValue) unsupported('argument');
  if (typeof raw !== 'string') {
    const rn = typeof raw === 'number' ? raw : null;
    return (v) => {
      if (rn !== null && typeof v === 'number') return v === rn;
      return v === raw;
    };
  }
  const m = raw.match(/^(<=|>=|<>|<|>|=)(.*)$/);
  const op = m ? m[1] : '=';
  const rhsStr = m ? m[2] : raw;
  const rhsNum = rhsStr.trim() === '' ? NaN : parseFloat(rhsStr);
  const rhsIsNum = !isNaN(rhsNum) && /^-?\d+(\.\d+)?$/.test(rhsStr.trim());
  // areaCells charges each range cell. Legacy criteria admit the full range
  // regardless of text lengths, including when every comparison scans to the end.
  return (v) => {
    if (rhsIsNum && typeof v === 'number') {
      switch (op) {
        case '<':  return v <  rhsNum;
        case '>':  return v >  rhsNum;
        case '<=': return v <= rhsNum;
        case '>=': return v >= rhsNum;
        case '<>': return v !== rhsNum;
        default:   return v === rhsNum;
      }
    }
    // Microsoft COUNTIF documents case-insensitive text criteria. Correct its
    // ASCII equality domain. SUMIF/AVERAGEIF inherit this shared predicate as
    // library policy; their wiring tests are not separate Excel authority.
    // Non-ASCII case folding and relational collation remain unresolved.
    if (typeof v === 'string' && (op === '=' || op === '<>')) {
      const equal = v.length === rhsStr.length && (v === rhsStr || asciiOrder(v, rhsStr) === 0);
      return op === '=' ? equal : !equal;
    }
    const sv = v == null ? '' : typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE')
      : v instanceof FormulaErrorValue ? v.code : String(v);
    switch (op) {
      case '<>': return sv !== rhsStr;
      case '<':  return sv <  rhsStr;
      case '>':  return sv >  rhsStr;
      case '<=': return sv <= rhsStr;
      case '>=': return sv >= rhsStr;
      default:   return sv === rhsStr;
    }
  };
}

function search(args: Node[], ctx: EvalCtx): number {
  const values = args.map(n => legacyScalar(evaluate(n, ctx, true), ctx));
  const operand = (s: Scalar): Plain => s instanceof FormulaErrorValue ? fail(s.code) : s;
  const text = (s: Plain): string => typeof s === 'boolean' ? (s ? 'TRUE' : 'FALSE') : String(s ?? '');
  const needle = text(operand(values[0]));
  const hay = text(operand(values[1]));
  const position = operand(values[2] ?? 1);
  if (typeof position === 'string' && !PLAIN_NUMBER.test(position)) fail('#VALUE!');
  const start = Number(position);
  if (!Number.isFinite(start)) fail(typeof position === 'string' ? '#VALUE!' : '#NUM!');
  if (start < 1 || (hay.length > 0 && Number.isInteger(start) && start > hay.length)) fail('#VALUE!');
  const idx = hay.toLowerCase().indexOf(needle.toLowerCase(), start - 1);
  return idx < 0 ? fail('#VALUE!') : idx + 1;
}

function findText(needle: string, hay: string, startArg: number): number {
  const start = integer(startArg);
  if (start < 1) fail('#VALUE!');
  if (needle === '' && start <= hay.length + 1) return start;
  if (start > hay.length) fail('#VALUE!');
  const idx = hay.indexOf(needle, start - 1);
  return idx < 0 ? fail('#VALUE!') : idx + 1;
}

/** UPPER/LOWER for characters with a one-to-one case mapping; a mapping that
 *  changes length (ß → SS) depends on the host locale. */
function changeCase(s: string, upper: boolean): string {
  // The whole string, so context-dependent mappings (final sigma) apply.
  const out = upper ? s.toUpperCase() : s.toLowerCase();
  if (out.length !== s.length) unsupported('textComparison');
  return out;
}

// ── The Stage-1 function table ──────────────────────────────────────────────

/** Functions Excel stores with the `_xlfn.` prefix. */
const FUTURE_FUNCTIONS: ReadonlySet<string> = new Set(['IFNA', 'IFS', 'CONCAT']);

const ifFunction: FunctionDef = fn(2, 3, (args, ctx, _name, preserveReference) => {
  // §18.17.7.147: only the selected branch is evaluated; an omitted value is
  // 0, and an absent value-if-false is FALSE.
  const pick = toLogical(sArg(args, 0, ctx)) ? 1 : 2;
  if (pick >= args.length) return false;
  if (args[pick]!.t === 'missing') return 0;
  return evaluate(args[pick], ctx, preserveReference);
}, true);

const isFunction = (test: (v: Scalar) => boolean): FunctionDef =>
  fn(1, 1, (args, ctx) => test(scalarOrError(arg(args, 0, ctx), ctx)));

const FUNCTIONS: ReadonlyMap<string, FunctionDef> = new Map<string, FunctionDef>([
  // ── Logical ──
  ['IF', ifFunction],
  ['AND', fn(1, 255, (args, ctx) => logicalValues(args, ctx).every(Boolean))],
  ['OR', fn(1, 255, (args, ctx) => logicalValues(args, ctx).some(Boolean))],
  ['NOT', fn(1, 1, (args, ctx) => !toLogical(sArg(args, 0, ctx)))],
  ['TRUE', fn(0, 0, () => true)],
  ['FALSE', fn(0, 0, () => false)],
  ['IFERROR', fn(2, 2, (args, ctx, _name, preserveReference) => {
    // §18.17.7.148 says an empty-cell argument is an empty string, but Excel
    // passes the empty value on (observed: ISBLANK(IFERROR(A1,2)) is TRUE and
    // SUM(IFERROR(A1,0),3) is 3 for an empty A1).
    const input = evaluate(args[0], ctx, preserveReference);
    const v = preserveReference ? legacyScalar(input, ctx) : scalarOrError(input, ctx);
    if (!(v instanceof FormulaErrorValue)) return preserveReference ? v ?? '' : v;
    const fallback = evaluate(args[1], ctx, preserveReference);
    if (!preserveReference) return scalarOrError(fallback, ctx);
    // The legacy evaluator passed ranges through but converted a blank scalar
    // from either IFERROR branch to empty text.
    if (isArea(fallback) && !fallback.range) return legacyScalar(fallback, ctx) ?? '';
    return fallback ?? '';
  })],
  ['IFNA', fn(2, 2, (args, ctx) => {
    // Microsoft IFNA documentation: as IFERROR, for #N/A only.
    const v = scalarOrError(arg(args, 0, ctx), ctx);
    return v instanceof FormulaErrorValue && v.code === '#N/A' ? scalarOrError(arg(args, 1, ctx), ctx) : v;
  })],
  ['IFS', fn(2, 254, (args, ctx) => {
    const values = args.map(n => {
      const value = evaluate(n, ctx, true);
      const cells = legacyCells(value, ctx);
      return { value, cells };
    });
    for (const { cells } of values) {
      for (const cell of cells) if (cell instanceof FormulaErrorValue) fail(cell.code);
    }
    for (let i = 0; i < values.length; i += 2) {
      const condition = values[i].cells[0];
      const matches = typeof condition === 'string'
        ? condition.length > 0 && condition.toUpperCase() !== 'FALSE'
        : Boolean(condition);
      if (matches) {
        const { value, cells } = values[i + 1];
        return isArea(value) && value.range ? value : cells[0];
      }
    }
    return fail('#N/A');
  })],
  // ── Information ──
  ['ISBLANK', fn(1, 1, (args, ctx) => {
    // An empty cell, or the empty value IFERROR/IFNA pass on.
    return scalarOrError(arg(args, 0, ctx), ctx) === null;
  })],
  ['ISNUMBER', isFunction(v => typeof v === 'number')],
  ['ISTEXT', isFunction(v => typeof v === 'string')],
  ['ISNONTEXT', isFunction(v => typeof v !== 'string')],
  ['ISLOGICAL', isFunction(v => typeof v === 'boolean')],
  ['ISERROR', isFunction(v => v instanceof FormulaErrorValue)],
  ['ISERR', isFunction(v => v instanceof FormulaErrorValue && v.code !== '#N/A')],
  ['ISNA', isFunction(v => v instanceof FormulaErrorValue && v.code === '#N/A')],
  ['ISEVEN', fn(1, 1, (args, ctx, name) => parity(sArg(args, 0, ctx), name) === 0)],
  ['ISODD', fn(1, 1, (args, ctx, name) => parity(sArg(args, 0, ctx), name) === 1)],
  ['NA', fn(0, 0, () => new FormulaErrorValue('#N/A'))],
  ['N', fn(1, 1, (args, ctx) => {
    // §18.17.7.223: number, logical as 1/0, error, anything else 0.
    const v = scalarOrError(arg(args, 0, ctx), ctx);
    if (v instanceof FormulaErrorValue) return v;
    return typeof v === 'number' ? v : typeof v === 'boolean' ? (v ? 1 : 0) : 0;
  })],
  ['T', fn(1, 1, (args, ctx) => {
    const v = scalarOrError(arg(args, 0, ctx), ctx);
    if (v instanceof FormulaErrorValue) return v;
    return typeof v === 'string' ? v : '';
  })],
  // ── Text ──
  // Character positions count UTF-16 code units, as Compatibility Version 1
  // (the default) does. Version 2 counts a surrogate pair as one character
  // (Microsoft "Compatibility Versions"); the parser does not read that
  // setting yet.
  ['LEN', fn(1, 1, (args, ctx, name) => tArg(args, 0, ctx).length)],
  ['LEFT', fn(1, 2, (args, ctx, name) => {
    const s = tArg(args, 0, ctx);
    const n = args.length > 1 ? count(nArg(args, 1, ctx), name) : 1;
    return s.slice(0, n);
  })],
  ['RIGHT', fn(1, 2, (args, ctx, name) => {
    const s = tArg(args, 0, ctx);
    const n = args.length > 1 ? count(nArg(args, 1, ctx), name) : 1;
    return n >= s.length ? s : s.slice(s.length - n);
  })],
  ['MID', fn(3, 3, (args, ctx, name) => {
    const s = tArg(args, 0, ctx);
    const start = integer(nArg(args, 1, ctx));
    const n = count(nArg(args, 2, ctx), name);
    if (start < 1) fail('#VALUE!');
    return s.slice(start - 1, start - 1 + n);
  })],
  ['UPPER', fn(1, 1, (args, ctx) => changeCase(tArg(args, 0, ctx), true))],
  ['LOWER', fn(1, 1, (args, ctx) => changeCase(tArg(args, 0, ctx), false))],
  ['TRIM', fn(1, 1, (args, ctx) => {
    // §18.17.7.329: only U+0020 is trimmed and collapsed.
    const s = tArg(args, 0, ctx).replace(/ +/gu, ' ');
    return s.slice(s.startsWith(' ') ? 1 : 0, s.endsWith(' ') ? s.length - 1 : s.length);
  })],
  ['EXACT', fn(2, 2, (args, ctx) => tArg(args, 0, ctx) === tArg(args, 1, ctx))],
  ['FIND', fn(2, 3, (args, ctx) => findText(tArg(args, 0, ctx), tArg(args, 1, ctx),
    args.length > 2 ? nArg(args, 2, ctx) : 1))],
  ['SEARCH', fn(2, 3, search)],
  ['CONCATENATE', fn(1, 255, (args, ctx) => {
    let out = '';
    for (let i = 0; i < args.length; i++) out += tArg(args, i, ctx);
    if (out.length > MAX_TEXT) unsupported('argument', 'CONCATENATE');
    return out;
  })],
  ['CONCAT', fn(1, 253, (args, ctx) => {
    // Microsoft CONCAT documentation: ranges contribute every cell; a result
    // over 32,767 characters is #VALUE!.
    // Whether an error after the limit is reached wins over #VALUE! is not
    // documented.
    let out = '';
    let over = false;
    for (const node of args) {
      const v = evaluate(node, ctx);
      const values = isArea(v) ? areaCells(v, ctx) : [v];
      for (const cell of values) {
        if (cell instanceof FormulaErrorValue) return over ? unsupported('argument', 'CONCAT') : fail(cell.code);
        if (over) continue;
        out += toText(cell);
        if (out.length > MAX_TEXT) { over = true; out = ''; }
      }
    }
    return over ? fail('#VALUE!') : out;
  })],
  ['VALUE', fn(1, 1, (args, ctx) => {
    const v = sArg(args, 0, ctx);
    if (typeof v === 'boolean') return fail('#VALUE!');
    return toNumber(v);
  })],
  // ── Math ──
  ['ABS', numeric(1, x => Math.abs(x))],
  ['SIGN', numeric(1, x => (x > 0 ? 1 : x < 0 ? -1 : 0))],
  ['INT', numeric(1, x => {
    const exact = Math.floor(x);
    if (Math.floor(round15(x)) !== exact) unsupported('numericTolerance');
    return exact === 0 ? 0 : exact;
  })],
  ['TRUNC', numeric(2, (x, d = 0) => stableRound(x, digitsArg(d, 'TRUNC'), 'down'), 1)],
  ['ROUND', numeric(2, (x, d) => stableRound(x, digitsArg(d!, 'ROUND'), 'half'))],
  ['ROUNDUP', numeric(2, (x, d) => stableRound(x, digitsArg(d!, 'ROUNDUP'), 'up'))],
  ['ROUNDDOWN', numeric(2, (x, d) => stableRound(x, digitsArg(d!, 'ROUNDDOWN'), 'down'))],
  ['MOD', numeric(2, (x, y) => {
    // Microsoft MOD documentation: a zero divisor is #DIV/0!; the result has
    // the divisor's sign (§18.17.7.218).
    if (y === 0) fail('#DIV/0!');
    if (Number.isSafeInteger(x) && Number.isSafeInteger(y!)) {
      const r = x % y!;
      return r !== 0 && Math.sign(r) !== Math.sign(y!) ? r + y! : r === 0 ? 0 : r;
    }
    if (Math.abs(x / y!) >= 2 ** 27) unsupported('argument', 'MOD');
    // The documented n - d*INT(n/d) and the exact remainder can differ when
    // n/d rounds to an integer (MOD(1,0.1)); Excel's choice there is not
    // documented.
    const formula = numericResult(x - y! * stableFloorQuotient(x, y!, 'floor'));
    let exact = x % y!;
    if (exact !== 0 && Math.sign(exact) !== Math.sign(y!)) exact += y!;
    if (round15(numericResult(exact)) !== round15(formula)) unsupported('numericTolerance');
    return formula;
  })],
  ['POWER', numeric(2, (x, y) => power(x, y!))],
  ['SQRT', numeric(1, x => (x < 0 ? fail('#NUM!') : Math.sqrt(x)))],
  // Observed: EXP(-710)>0 is TRUE in Excel, so EXP keeps a subnormal result
  // that arithmetic flushes.
  ['EXP', numeric(1, x => expResult(x))],
  ['LN', numeric(1, x => (x <= 0 ? fail('#NUM!') : Math.log(x)))],
  ['LOG10', numeric(1, x => (x <= 0 ? fail('#NUM!') : Math.log10(x)))],
  ['CEILING', numeric(2, (x, sig) => {
    // Microsoft CEILING documentation: a zero significance is 0; a positive
    // number with a negative significance is #NUM!; otherwise x moves to the
    // multiple of significance in the direction of significance's ceiling.
    if (sig === 0 || x === 0) return 0;
    if (x > 0 && sig! < 0) fail('#NUM!');
    return roundToMultiple(x, sig!, 'ceil');
  })],
  ['FLOOR', numeric(2, (x, sig) => {
    // Microsoft FLOOR documentation: a positive number with a negative
    // significance is #NUM!. A zero significance is not documented.
    if (x === 0) return 0;
    if (sig === 0) unsupported('argument', 'FLOOR');
    if (x > 0 && sig! < 0) fail('#NUM!');
    return roundToMultiple(x, sig!, 'floor');
  })],
  // ── Aggregation ──
  ['SUM', fn(1, 255, (args, ctx) => sum(aggregateNumbers(args, ctx)))],
  ['AVERAGE', fn(1, 255, (args, ctx) => {
    const ns = aggregateNumbers(args, ctx);
    return ns.length === 0 ? fail('#DIV/0!') : numericResult(sum(ns) / ns.length);
  })],
  ['MIN', fn(1, 255, (args, ctx) => {
    const ns = aggregateNumbers(args, ctx);
    let m = Infinity;
    for (const n of ns) if (n < m) m = n;
    return ns.length ? m : 0;
  })],
  ['MAX', fn(1, 255, (args, ctx) => {
    const ns = aggregateNumbers(args, ctx);
    let m = -Infinity;
    for (const n of ns) if (n > m) m = n;
    return ns.length ? m : 0;
  })],
  ['COUNT', fn(1, 255, (args, ctx) => {
    // §18.17.7.52: direct numbers, logicals and numeric text count; in a
    // reference only number cells count; errors are not counted.
    let count = 0;
    for (const node of args) {
      const v = evaluate(node, ctx);
      if (isArea(v)) {
        for (const cell of areaCells(v, ctx)) if (typeof cell === 'number') count++;
      } else if (typeof v === 'number' || typeof v === 'boolean') {
        count++;
      } else if (typeof v === 'string') {
        if (PLAIN_NUMBER.test(v)) {
          if (plainNumber(v) !== null) count++;
        } else if (numericLooking(v)) {
          unsupported('textToNumber');
        }
      }
    }
    return count;
  })],
  ['COUNTA', fn(1, 255, (args, ctx) => {
    // §18.17.7.53: every direct argument counts; in a reference every
    // non-empty cell counts (cached empty text included).
    let count = 0;
    for (const node of args) {
      const v = evaluate(node, ctx);
      if (isArea(v)) {
        for (const cell of areaCells(v, ctx)) if (cell !== null) count++;
      } else {
        count++;
      }
    }
    return count;
  })],
  ['COUNTBLANK', fn(1, 1, (args, ctx, name) => {
    // §18.17.7.54: empty cells and cells holding empty text.
    const area = areaArg(args, 0, ctx, name);
    let count = 0;
    for (const cell of areaCells(area, ctx)) if (cell === null || cell === '') count++;
    return count;
  })],
  ['COUNTIF', fn(2, 2, conditionalAggregate)],
  ['SUMIF', fn(2, 3, conditionalAggregate)],
  ['AVERAGEIF', fn(2, 3, conditionalAggregate)],
  // ── Date ──
  ['TODAY', fn(0, 0, (_args, ctx) => {
    const { y, m, d } = nowParts(ctx);
    return dateSerial(y, m, d, ctx);
  })],
  ['NOW', fn(0, 0, (_args, ctx) => {
    const { y, m, d, fraction } = nowParts(ctx);
    return dateSerial(y, m, d, ctx) + fraction;
  })],
  ['DATE', fn(3, 3, (args, ctx) => dateSerial(nArg(args, 0, ctx), nArg(args, 1, ctx), nArg(args, 2, ctx), ctx))],
  ['YEAR', fn(1, 1, (args, ctx) => serialToYmd(serialDay(nArg(args, 0, ctx), ctx), ctx).y)],
  ['MONTH', fn(1, 1, (args, ctx) => serialToYmd(serialDay(nArg(args, 0, ctx), ctx), ctx).m)],
  ['DAY', fn(1, 1, (args, ctx) => serialToYmd(serialDay(nArg(args, 0, ctx), ctx), ctx).d)],
  ['WEEKDAY', fn(1, 2, (args, ctx) => {
    const serial = serialDay(nArg(args, 0, ctx), ctx);
    const type = args.length > 1 ? intArg(nArg(args, 1, ctx), 'WEEKDAY') : 1;
    const start = WEEK_START.get(type);
    if (!start) return fail('#NUM!');
    // Excel numbers weekdays arithmetically from the serial: in the 1900
    // system serial 1 (1 January 1900) is a Sunday, consistent with its
    // 29 February 1900; in the 1904 system serial 0 is a Friday.
    const dow = ((serial + (ctx.date1904 ? 5 : 6)) % 7 + 7) % 7;
    return ((dow - start.first + 7) % 7) + start.base;
  })],
  ['EDATE', fn(2, 2, (args, ctx, name) => shiftMonths(sArg(args, 0, ctx), sArg(args, 1, ctx), ctx, false, name))],
  ['EOMONTH', fn(2, 2, (args, ctx, name) => shiftMonths(sArg(args, 0, ctx), sArg(args, 1, ctx), ctx, true, name))],
  // ── Reference ──
  ['ROW', fn(0, 1, (args, ctx) => position(args, ctx, 'row'))],
  ['COLUMN', fn(0, 1, (args, ctx) => position(args, ctx, 'col'))],
  ['ROWS', fn(1, 1, (args, ctx) => {
    const v = arg(args, 0, ctx);
    if (v instanceof FormulaErrorValue) return v;
    return isArea(v) ? v.r2 - v.r1 + 1 : 1;
  })],
  ['COLUMNS', fn(1, 1, (args, ctx) => {
    const v = arg(args, 0, ctx);
    if (v instanceof FormulaErrorValue) return v;
    return isArea(v) ? v.c2 - v.c1 + 1 : 1;
  })],
]);

function roundToMultiple(x: number, sig: number, kind: 'ceil' | 'floor'): number {
  // Compare the decimal coefficients at a common scale. The binary remainder
  // loses decimal multiples such as 1E16 / 0.1, even when x is already exact.
  const value = decimalParts(x);
  const step = decimalParts(sig);
  const shift = value.exponent - step.exponent;
  const dividend = BigInt(value.digits) * 10n ** BigInt(Math.max(0, shift));
  const divisor = BigInt(step.digits) * 10n ** BigInt(Math.max(0, -shift));
  if (dividend % divisor === 0n) return x;
  const q = x / sig;
  if (Math.abs(q) >= 2 ** 53) unsupported('numericTolerance');
  return numericResult(stableFloorQuotient(x, sig, kind) * sig);
}

/** §18.17.7.177/183: the value truncated to an integer; 0 even, 1 odd. */
function parity(v: Plain, name: string): number {
  // These Analysis ToolPak functions' handling of logical and text
  // arguments is not documented.
  if (typeof v === 'boolean' || typeof v === 'string') return unsupported('argument', name);
  const n = intArg(toNumber(v), name);
  return Math.abs(n % 2);
}

/** §18.17.7.281 ROW / 42 COLUMN. A range spanning several rows (columns)
 *  returns an array, whose single value in a CF formula is not documented. */
function position(args: Node[], ctx: EvalCtx, axis: 'row' | 'col'): Value {
  if (args.length === 0) return axis === 'row' ? ctx.row : ctx.col;
  const node = args[0]!;
  const v = evaluate(node, ctx);
  if (v instanceof FormulaErrorValue) return v;
  // §18.17.7.281: the argument is a reference.
  if (!isArea(v)) return unsupported('argument', axis === 'row' ? 'ROW' : 'COLUMN');
  if (axis === 'row' ? v.r1 !== v.r2 : v.c1 !== v.c2) unsupported('arrayContext');
  return axis === 'row' ? v.r1 : v.c1;
}
