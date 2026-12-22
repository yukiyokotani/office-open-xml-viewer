import type { Worksheet, Cell, WorksheetCellRange, CfStop, CfValue, Dxf, CfRule, CellFill, Border, DefinedName } from './types.js';
import { formatSectionLocales } from '@silurus/ooxml-core';
import { DXF_FONT_TOGGLES, dxfFontToggle } from './dxf-font.js';
import { decodeCfLiteral } from './cf-operand.js';
import {
  beginFormulaPass, cellValueToEval, compileRuleFormula, createFormulaWorkBudget, evaluateRule, FORMULA_WORK_UNITS,
  type FormulaEvaluation, formulaEvaluationToBool, type FormulaWorkBudget, type RuleFormula, type SheetCtx, sheetContext,
} from './formula.js';
import { applyCmp, FormulaErrorValue, FormulaFailure, type PlainScalar, UNMETERED } from './formula-values.js';
import { buildCellCoordinateIndex } from './renderer-coordinate-index.js';
import { getWorksheetPolicy } from './worksheet-policy-context.js';

// ────────────────────────────────────────────────────────────────
// Conditional formatting
// ────────────────────────────────────────────────────────────────
export interface CompiledCfRule {
  rule: CfRule;
  sqref: WorksheetCellRange[];
  /** The rule's block, when only the block's first matching format applies
   *  (`ConditionalFormat.firstMatch`). */
  firstMatchBlock?: number;
  scaleMin?: number;
  scaleMax?: number;
  scaleStops?: number[];
  barMin?: number;
  barMax?: number;
  top10Threshold?: number;
  top10IsTop?: boolean;
  avgValue?: number;
  avgIsAbove?: boolean;
  /** Population standard deviation of the sampled range, when the
   *  aboveAverage rule carries a `stdDev` attribute (ECMA-376 §18.3.1.10). */
  avgStdDev?: number;
  iconThresholds?: number[];
  cellIsOperands?: CellIsOperand[];
  /** Threshold admission (#1547): a cfvo the library cannot resolve without
   *  guessing. Such a scale rule is skipped (no paint, no stop). */
  thresholdUnsupported?: boolean;
  /** The formulas evaluated for each cell: the condition of an `expression`
   *  or scale rule, or the formula operands of `cellIs`. */
  formulas?: RuleFormula[];
  /** Neither a paint nor a sweep evaluates the rule, or only no sweep; see
   *  `admitRules`. */
  refused?: 'paint' | 'sweep';
  /** What the rule's evaluations in the current pass may spend beyond their own
   *  allowance; see `evaluateRule`. */
  extra: FormulaWorkBudget;
}

export interface CfContext {
  compiled: CompiledCfRule[];
  worksheet: Worksheet;
  cellIndex: ReadonlyMap<string, Cell>;
  definedNames: Map<string, DefinedName>;
  /** Absent on a sheet without rules. */
  sheet?: SheetCtx;
  /** See `textRules`. */
  textRules?: { dxfs: Dxf[]; entries: CompiledCfRule[] };
}

/** Starts a render pass or a sweep over the sheet: a viewport paint, the
 *  automatic row heights or a text search. */
export function beginCfPass(cfCtx: CfContext): void {
  if (!cfCtx.sheet) return;
  // Each rule has its own share, so none can use up another's.
  const share = FORMULA_WORK_UNITS / cfCtx.compiled.length;
  for (const entry of cfCtx.compiled) entry.extra.remaining = share;
  beginFormulaPass(cfCtx.sheet);
}

/** Library resource policy, not an Excel limit (#1547): the units (see
 * `FormulaWorkBudget`, some ten nanoseconds each) one rule, and all rules, may
 * need to paint a viewport, or to visit every cell once. A rule above it takes
 * no part in any paint, or in any sweep. 2^26 is a two-column equality over
 * 200,000 rows for each painted row, or over 8,000 rows for each painted cell.
 * A sweep, which runs once for a loaded sheet or a search, may cost twice that:
 * the same comparison for each of 5,000 rows.
 * The rules that need least are admitted first, so an expensive one never
 * takes the place of a simple one. */
const MAX_RULE_UNITS = 2 ** 26;
const MAX_SWEEP_UNITS = 2 ** 27;
const MAX_SHEET_UNITS = 2 ** 28;

function admitRules(entries: CompiledCfRule[]): void {
  for (const pass of ['sweep', 'paint'] as const) {
    const units = ({ formulas = [] }: CompiledCfRule) => formulas.reduce((sum, f) => sum + f[pass], 0);
    let left = MAX_SHEET_UNITS;
    for (const entry of entries.filter(units).sort((a, b) => units(a) - units(b))) {
      const need = units(entry);
      if (need > Math.min(pass === 'sweep' ? MAX_SWEEP_UNITS : MAX_RULE_UNITS, left)) entry.refused = pass;
      else left -= need;
    }
  }
}

/** The rules that can change a cell's text or its measured size: those that
 * set a number format or a font toggle, and before the last of them the ones
 * that stop lower rules. A sweep over the whole sheet evaluates no others. */
export function textRules(cfCtx: CfContext, dxfs: Dxf[]): CompiledCfRule[] {
  if (cfCtx.textRules?.dxfs === dxfs) return cfCtx.textRules.entries;
  const entries: CompiledCfRule[] = [];
  for (const entry of [...cfCtx.compiled].reverse()) {
    if (entry.refused) continue;
    const { rule } = entry;
    const dxf = 'dxfId' in rule && rule.dxfId != null ? dxfs[rule.dxfId] : undefined;
    if ((dxf && (dxf.numFmt || DXF_FONT_TOGGLES.some((key) => dxfFontToggle(dxf, key) !== undefined)))
      || (entries.length && (rule.stopIfTrue || entry.firstMatchBlock !== undefined))) entries.push(entry);
  }
  entries.reverse();
  cfCtx.textRules = { dxfs, entries };
  return entries;
}

export interface CfResult {
  fill?: CellFill;
  fontColor?: string;
  /** Font toggles from the matched rules' dxfs: `false` is an explicit off
   *  that overrides the cell's formatting, `undefined` leaves it. CF is the
   *  top formatting layer, so a renderer takes a defined value over the
   *  cell/table/PivotTable toggle. Observed in Excel's PDF export: cell-style
   *  bold/italic/underline/strike and a built-in table-style header's bold
   *  print off under an explicit-off rule and stay under a rule whose font
   *  omits them. The PivotTable-style case follows the same layering and
   *  was not separately exported. */
  fontBold?: boolean;
  fontItalic?: boolean;
  fontUnderline?: boolean;
  fontStrike?: boolean;
  /** Number format override from a matched CF dxf. Higher-priority rules win
   *  (first match through the rule list). Falls back to the cell's own style
   *  numFmt if unset. */
  numFmt?: { numFmtId: number; formatCode: string | null; sectionDivisors?: number[] };
  dataBar?: { color: string; ratio: number; gradient: boolean };
  iconSet?: { name: string; index: number };
  /** Per-edge borders from matched CF rules (merged on top of the cell's base
   *  border). Mostly used by `expression` rules whose dxf only sets borders,
   *  e.g. highlighting today's column in a Gantt chart. */
  border?: Border;
}

function rangeContains(ranges: WorksheetCellRange[], row: number, col: number): boolean {
  for (const r of ranges) {
    if (row >= r.top && row <= r.bottom && col >= r.left && col <= r.right) return true;
  }
  return false;
}

function cellNumericValue(cell: Cell | undefined): number | null {
  if (!cell) return null;
  if (cell.value.type === 'number') return cell.value.number;
  return null;
}

function collectNumericValuesInRanges(worksheet: Worksheet, ranges: WorksheetCellRange[]): number[] {
  const out: number[] = [];
  for (const row of worksheet.rows) {
    for (const c of row.cells) {
      if (c.value.type !== 'number') continue;
      if (rangeContains(ranges, c.row, c.col)) out.push(c.value.number);
    }
  }
  return out;
}

/** The single value of a formula result; undefined for a failure or an array. */
function resultValue(result: FormulaEvaluation): unknown {
  return result.kind === 'value' && !Array.isArray(result.value) ? result.value : undefined;
}

/** The number a threshold's formula text yields, or undefined. */
type EvaluateThreshold = (formula: string) => number | undefined;

/**
 * The numeric parameter of a non-min/max cfvo (ECMA-376 §18.3.1.11 `val`,
 * which [MS-OI29500] restricts to a conditional-formatting formula, or the
 * x14 `xm:f` text): null when a formula has no numeric result or a `formula`
 * cfvo no text, so no threshold is invented, and undefined for an absent value
 * of another kind, which keeps the library's existing default.
 */
function cfvoParameter(cfv: CfValue | CfStop, evaluate: EvaluateThreshold): number | undefined | null {
  const text = cfv.value;
  if (text == null || text.trim() === '') {
    return cfv.kind === 'formula' ? null : undefined;
  }
  const literal = decodeCfLiteral(text);
  return typeof literal === 'number' ? literal : evaluate(text) ?? null;
}

function resolveCfvoValue(cfv: CfValue | CfStop, samples: number[], evaluate: EvaluateThreshold): number | null {
  // A full-column CF range can exceed the JS argument stack. Scan in place;
  // this keeps the same extrema without spreading the whole range.
  let minv = samples.length ? Infinity : 0;
  let maxv = samples.length ? -Infinity : 0;
  for (const sample of samples) {
    if (sample < minv) minv = sample;
    if (sample > maxv) maxv = sample;
  }
  if (cfv.kind === 'min') return minv;
  if (cfv.kind === 'max') return maxv;
  // Unsupported x14 autoMin/autoMax need a zero clamp, not the standard
  // extrema; unknown types must not acquire the former default numeric 0.
  if (!['num', 'formula', 'percent', 'percentile'].includes(cfv.kind)) return null;
  const n = cfvoParameter(cfv, evaluate);
  if (n === null) return n;
  switch (cfv.kind) {
    case 'percent': {
      const p = n ?? 50;
      return minv + (maxv - minv) * (p / 100);
    }
    case 'percentile': {
      if (!samples.length) return 0;
      const sorted = [...samples].sort((a, b) => a - b);
      const p = (n ?? 50) / 100;
      const idx = Math.max(0, Math.min(sorted.length - 1, Math.round(p * (sorted.length - 1))));
      return sorted[idx];
    }
    // `num` and `formula`: the value, or the existing 0 default if absent.
    default: return n ?? 0;
  }
}

/** Admit every threshold of a rule, or flag the rule and return undefined. */
function admitThresholds(entry: CompiledCfRule, values: (number | null)[]): number[] | undefined {
  if (!values.includes(null)) return values as number[];
  entry.thresholdUnsupported = true;
  return undefined;
}

export function compileCf(
  worksheet: Worksheet,
  cellIndex: ReadonlyMap<string, Cell> = createCellIndex(worksheet),
): CfContext {
  const compiled: CompiledCfRule[] = [];
  const definedNames = new Map<string, DefinedName>();
  for (const dn of worksheet.definedNames ?? []) {
    definedNames.set(dn.name, dn);
  }
  const context: CfContext = { compiled, worksheet, cellIndex, definedNames };
  const blocks = worksheet.conditionalFormats ?? [];
  if (!blocks.length) return context;
  const sheet = context.sheet = sheetContext({
    row: 1, col: 1, anchorRow: 1, anchorCol: 1, depth: 0,
    cellIndex, definedNames, date1904: worksheet.date1904, sheetName: worksheet.name,
  });
  for (const [block, cf] of blocks.entries()) {
    // New provenance-only blocks must not trigger cached-cell scans. Only
    // existing statistical/scale rules need range samples; reuse their work.
    const needsSamples = cf.rules.some(rule => rule.type !== 'expression' && rule.type !== 'cellIs' && rule.type !== 'other' && !(rule.type === 'dataBar' && rule.extThresholdFormula));
    const samples = needsSamples ? collectNumericValuesInRanges(worksheet, cf.sqref) : [];
    const threshold = (cfv: CfValue | CfStop) => resolveCfvoValue(cfv, samples, (formula) => {
      // Excel admits no relative reference in a threshold, so the anchor
      // cell stands for every cell of the rule.
      const { top, left } = cf.sqref[0] ?? { top: 1, left: 1 };
      const compiledFormula = compileRuleFormula(formula, sheet, [{ top, left, bottom: top, right: left }]);
      if (compiledFormula.paint > MAX_RULE_UNITS) return undefined;
      const value = resultValue(evaluateRule(compiledFormula, sheet, top, left, createFormulaWorkBudget()));
      // A blank cell is 0 (observed in a PDF export).
      return value === null ? 0 : typeof value === 'number' && Number.isFinite(value) ? value : undefined;
    });
    for (const rule of cf.rules) {
      const entry: CompiledCfRule = { rule, sqref: cf.sqref, extra: createFormulaWorkBudget() };
      const compile = (formula: string) => compileRuleFormula(formula, sheet, cf.sqref);
      const condition = rule.type === 'expression' ? rule.formula : 'activeFormula' in rule ? rule.activeFormula : undefined;
      if (condition != null) entry.formulas = [compile(condition)];
      if (cf.firstMatch && rule.type !== 'colorScale' && rule.type !== 'dataBar' && rule.type !== 'iconSet') {
        entry.firstMatchBlock = block;
      }
      if (rule.type === 'colorScale') {
        entry.scaleStops = admitThresholds(entry, rule.stops.map(threshold));
      } else if (rule.type === 'dataBar') {
        if (rule.extThresholdFormula) {
          // This marker represents a refused x14 threshold, including a
          // formula whose body is deliberately not retained. Do not treat
          // that omitted body as a malformed standard formula or evaluate it.
          entry.thresholdUnsupported = true;
        } else {
          const bounds = admitThresholds(entry, [
            threshold(rule.min),
            threshold(rule.max),
          ]);
          if (bounds) {
            entry.barMin = bounds[0];
            entry.barMax = bounds[1];
          }
        }
      } else if (rule.type === 'top10') {
        const sorted = [...samples].sort((a, b) => a - b);
        const n = sorted.length;
        if (n > 0) {
          const rank = Math.min(rule.rank, n);
          if (rule.percent) {
            const p = rule.top ? (1 - rank / 100) : (rank / 100);
            const idx = Math.max(0, Math.min(n - 1, Math.round(p * (n - 1))));
            entry.top10Threshold = sorted[idx];
          } else {
            entry.top10Threshold = rule.top ? sorted[Math.max(0, n - rank)] : sorted[Math.min(n - 1, rank - 1)];
          }
          entry.top10IsTop = rule.top;
        }
      } else if (rule.type === 'aboveAverage') {
        if (samples.length > 0) {
          const mean = samples.reduce((a, b) => a + b, 0) / samples.length;
          entry.avgValue = mean;
          entry.avgIsAbove = rule.aboveAverage;
          if (rule.stdDev && rule.stdDev > 0) {
            // ECMA-376 §18.3.1.10: Excel uses the population standard
            // deviation (divide by N, not N-1) for stdDev bands.
            const variance =
              samples.reduce((a, b) => a + (b - mean) * (b - mean), 0) / samples.length;
            entry.avgStdDev = Math.sqrt(variance);
          }
        }
      } else if (rule.type === 'iconSet') {
        entry.iconThresholds = admitThresholds(entry, rule.cfvos.map(threshold));
      } else if (rule.type === 'cellIs') {
        entry.cellIsOperands = rule.formulas.map((f) => cellIsOperand(f, compile));
        entry.formulas = entry.cellIsOperands.flatMap((operand) => ('formula' in operand ? [operand.formula] : []));
      }
      compiled.push(entry);
    }
  }
  admitRules(compiled);
  // Excel evaluates CF rules in ascending priority (lowest number = highest
  // priority first). For each property (fill/fontColor/border/…) the first
  // matching rule wins, and `stopIfTrue` on a matching rule skips all later
  // rules for that cell (evaluateCf). Match that here by
  // iterating asc and only setting properties that are still unset.
  compiled.sort((a, b) => {
    const pa = (a.rule as { priority: number }).priority ?? 0;
    const pb = (b.rule as { priority: number }).priority ?? 0;
    return pa - pb;
  });
  return context;
}

function createCellIndex(worksheet: Worksheet): Map<string, Cell> {
  return buildCellCoordinateIndex(worksheet.rows, {
    resource: 'worksheet-cell-index',
    operation: 'index-worksheet-cells',
    limit: getWorksheetPolicy(worksheet).maxCoordinateIndexEntries,
  });
}

/** ECMA-376 §18.18.15 ST_ConditionalFormattingOperator. */
const CELL_IS_OPERATORS: ReadonlySet<string> = new Set([
  'lessThan', 'lessThanOrEqual', 'equal', 'notEqual', 'greaterThanOrEqual',
  'greaterThan', 'between', 'notBetween', 'containsText', 'notContains',
  'beginsWith', 'endsWith',
]);

/** Compares as the operators of a formula do (see `applyCmp`): a blank cell or
 * operand reads as 0 or empty text, and numbers precede text and text the
 * logicals. The bounds of a range may be in either order. All of this was
 * observed in a PDF export. */
function cellIsMatch(value: PlainScalar, operator: string, args: PlainScalar[]): boolean {
  const is = (op: string, i = 0) => applyCmp(op, value, args[i]!, UNMETERED);
  const between = () => (is('>=') && is('<=', 1)) || (is('>=', 1) && is('<='));
  try {
    switch (operator) {
      case 'greaterThan': return is('>');
      case 'greaterThanOrEqual': return is('>=');
      case 'lessThan': return is('<');
      case 'lessThanOrEqual': return is('<=');
      case 'equal': return is('=');
      case 'notEqual': return is('<>');
      case 'between': return between();
      case 'notBetween': return !between();
      default: return false;
    }
  } catch (error) {
    // Texts whose order is not established.
    if (error instanceof FormulaFailure) return false;
    throw error;
  }
}

/** One `cellIs` operand ([MS-XLSX] 2.6.27: a formula, number or cell
 *  reference). A literal is decoded once per rule, a formula evaluated per
 *  cell. */
type CellIsOperand = { literal: number | string } | { formula: RuleFormula };

function cellIsOperand(f: string, compile: (formula: string) => RuleFormula): CellIsOperand {
  const literal = decodeCfLiteral(f);
  return literal !== undefined ? { literal } : { formula: compile(f) };
}

/** The operators that compare one text with another; undefined for the rest. */
function cellIsTextMatch(text: string, operator: string, args: string[]): boolean | undefined {
  const a = args[0] ?? '';
  const b = args[1] ?? '';
  const ci = (s: string) => s.toLowerCase();
  switch (operator) {
    case 'equal':         return ci(text) === ci(a);
    case 'notEqual':      return ci(text) !== ci(a);
    case 'containsText':  return ci(text).includes(ci(a));
    case 'notContains':   return !ci(text).includes(ci(a));
    case 'beginsWith':    return ci(text).startsWith(ci(a));
    case 'endsWith':      return ci(text).endsWith(ci(a));
    case 'between':       return ci(text) >= ci(a) && ci(text) <= ci(b);
    case 'notBetween':    return ci(text) <  ci(a) || ci(text) >  ci(b);
    default: return undefined;
  }
}

function interpolateHex(a: string, b: string, t: number): string {
  const pa = a.replace('#', '');
  const pb = b.replace('#', '');
  const ar = parseInt(pa.slice(0, 2), 16), ag = parseInt(pa.slice(2, 4), 16), ab = parseInt(pa.slice(4, 6), 16);
  const br = parseInt(pb.slice(0, 2), 16), bg = parseInt(pb.slice(2, 4), 16), bb = parseInt(pb.slice(4, 6), 16);
  const r = Math.round(ar + (br - ar) * t);
  const g = Math.round(ag + (bg - ag) * t);
  const bl = Math.round(ab + (bb - ab) * t);
  return `#${r.toString(16).padStart(2, '0').toUpperCase()}${g.toString(16).padStart(2, '0').toUpperCase()}${bl.toString(16).padStart(2, '0').toUpperCase()}`;
}

function colorScaleAt(num: number, stops: CfStop[], stopValues: number[]): string {
  if (!stops.length) return '#FFFFFF';
  if (num <= stopValues[0]) return stops[0].color;
  if (num >= stopValues[stopValues.length - 1]) return stops[stops.length - 1].color;
  for (let i = 1; i < stopValues.length; i++) {
    if (num <= stopValues[i]) {
      const lo = stopValues[i - 1];
      const hi = stopValues[i];
      const t = hi === lo ? 0 : (num - lo) / (hi - lo);
      return interpolateHex(stops[i - 1].color, stops[i].color, t);
    }
  }
  return stops[stops.length - 1].color;
}

/** A conditional format's solid `<patternFill>` paints its `bgColor`, unlike a
 *  cell fill, which paints `fgColor` (§18.8.32). A Windows Excel PDF of a
 *  control workbook, one expression rule per row with a dxf solid fill, shows:
 *  - the bgColor whatever the fgColor is: `indexed="64"`, `rgb="00000000"`,
 *    `auto="1"`, or another real colour;
 *  - black for a bgColor of `rgb="00000000"` or `indexed="64"`;
 *  - no fill when the solid fill has no bgColor;
 *  - the same bgColor when patternType is omitted.
 *  A solid fill that carries a bgColor therefore paints it. One without a
 *  bgColor keeps its fgColor as before: Excel shows no fill for that XLSX
 *  form, but another model source emits the same model for a differential
 *  pattern whose background is unspecified, which is unmeasured. Other patterns keep their
 *  foreground and background colours. */
function conditionalSolidFill(fill: CellFill): CellFill {
  return fill.patternType === 'solid' && !fill.gradient && fill.bgColor && fill.bgColor !== fill.fgColor
    ? { ...fill, fgColor: fill.bgColor }
    : fill;
}

function applyDxfToResult(result: CfResult, dxf: Dxf | null | undefined): void {
  if (!dxf) return;
  // First-match-wins (higher priority) for each property. See compileCf.
  // Per ECMA-376 §18.3.1.11, a `<dxf>` is a *differential* format: any child
  // element it contains is an override of the base cell format. So the mere
  // presence of `dxf.fill` means "replace the base fill with this", whatever
  // its patternType / color — including `patternType="none"` (explicit clear)
  // and gradient fills. The paint-site guard (`patternType !== 'none' &&
  // fgColor`) handles whether the result actually paints a color or leaves
  // the cell transparent, so this override stays spec-faithful without
  // second-guessing the fill's shape here.
  if (dxf.fill && !result.fill) result.fill = conditionalSolidFill(dxf.fill);
  if (dxf.font?.color && result.fontColor == null) result.fontColor = dxf.font.color;
  // A font toggle is tri-state: an explicit off (`<b val="0"/>`) is a
  // property the rule sets, so it both claims the property against
  // lower-priority rules and turns off bold the cell formatting turns on;
  // an omitted element leaves both alone (§18.8.14-15, §18.8.2).
  result.fontBold ??= dxfFontToggle(dxf, 'bold');
  result.fontItalic ??= dxfFontToggle(dxf, 'italic');
  result.fontUnderline ??= dxfFontToggle(dxf, 'underline');
  result.fontStrike ??= dxfFontToggle(dxf, 'strike');
  if (dxf.numFmt && result.numFmt == null) {
    const sectionLocales = formatSectionLocales(dxf.numFmt);
    result.numFmt = {
      numFmtId: dxf.numFmt.numFmtId,
      formatCode: dxf.numFmt.formatCode || null,
      ...(dxf.numFmt.sectionDivisors?.length ? { sectionDivisors: dxf.numFmt.sectionDivisors } : {}),
      ...(sectionLocales?.length ? { __sectionLocales: sectionLocales } : {}),
    };
  }
  if (dxf.border) {
    // Merge per-edge — higher-priority edges stay; lower-priority edges fill
    // in unset ones. dxf `border` typically sets only the edges the rule
    // cares about (e.g. left+right for a "today" column marker).
    const existing = result.border ?? {} as Border;
    const merged: Border = {
      left:         existing.left         ?? dxf.border.left,
      right:        existing.right        ?? dxf.border.right,
      top:          existing.top          ?? dxf.border.top,
      bottom:       existing.bottom       ?? dxf.border.bottom,
      diagonalUp:   existing.diagonalUp   ?? dxf.border.diagonalUp,
      diagonalDown: existing.diagonalDown ?? dxf.border.diagonalDown,
    };
    result.border = merged;
  }
}

/**
 * The activity condition of a colorScale / dataBar / iconSet rule: its
 * optional formula ([MS-XLSX] 2.6.27 CT_CfRule: "When the formula returns
 * zero, conditional formatting is not displayed. When the formula returns a
 * nonzero value, or is not present, conditional formatting is displayed").
 * Excel reads the SpreadsheetML `<formula>` of these types the same way (see
 * `CfRule`). Relative references anchor at the top-left of the rule's range,
 * as for `expression`.
 *
 * A condition that cannot be evaluated, or whose result is an error, a blank
 * or text, is inactive: the rule neither formats the cell nor stops lower
 * rules.
 * A rule whose thresholds were refused is left out in the same way.
 */
function admitScaleRule(
  entry: CompiledCfRule,
  row: number,
  col: number,
  cfCtx: CfContext,
): boolean {
  if (entry.thresholdUnsupported) return false;
  const formula = entry.formulas?.[0];
  return !formula || formulaEvaluationToBool(evaluateRule(formula, cfCtx.sheet!, row, col, entry.extra));
}

/** Evaluate every rule covering one cell in priority order; a sweep that only
 *  needs the text and its font passes `textRules`. */
export function evaluateCf(
  cell: Cell | undefined,
  row: number,
  col: number,
  cfCtx: CfContext,
  dxfs: Dxf[],
  entries = cfCtx.compiled,
): CfResult {
  const result: CfResult = {};
  if (!entries.length) return result;
  /** First-match blocks whose format for this cell is decided. */
  let decided: Set<number> | undefined;
  for (const entry of entries) {
    if (entry.refused === 'paint' || !rangeContains(entry.sqref, row, col)) continue;
    if (entry.firstMatchBlock !== undefined && decided?.has(entry.firstMatchBlock)) continue;
    const rule = entry.rule;
    const numVal = cellNumericValue(cell);

    // Each evaluated rule decides whether it matched this cell; a matched
    // rule applies its formatting and then honours `stopIfTrue` (§18.3.1.10:
    // "no rules with lower priority shall be applied over this rule, when
    // this rule evaluates to true"). The stop is per cell and does not
    // depend on whether the matched rule and the skipped ones touch the same
    // properties, so a lower-priority rule's explicit font-toggle off cannot
    // erase formatting beneath a stopping rule that sets only a colour.
    let matched = false;
    if (rule.type === 'expression') {
      // A valid FALSE / 0 and an Excel error value are normal no-matches; an
      // unsupported or invalid formula is also no match and no stop.
      const evaluation = evaluateRule(entry.formulas![0]!, cfCtx.sheet!, row, col, entry.extra);
      matched = formulaEvaluationToBool(evaluation);
      if (matched) applyDxfToResult(result, rule.dxfId != null ? dxfs[rule.dxfId] : null);
    } else if (rule.type === 'cellIs') {
      const cellIsOperands = entry.cellIsOperands ?? [];
      // §18.3.1.10: between/notBetween take two formulas, every other
      // operator one; the operator is ST_ConditionalFormattingOperator
      // (§18.18.15). An unknown operator or a missing operand is a
      // structurally invalid rule: no match, no stop.
      const arity = rule.operator === 'between' || rule.operator === 'notBetween' ? 2 : 1;
      if (!CELL_IS_OPERATORS.has(rule.operator) || cellIsOperands.length < arity) {
        // no match
      } else {
        // An error, or an operand that cannot be evaluated, is no match.
        const operands = cellIsOperands.map(operand => ('literal' in operand
          ? operand.literal
          : resultValue(evaluateRule(operand.formula, cfCtx.sheet!, row, col, entry.extra))));
        const value = cellValueToEval(cell);
        if (!(value instanceof FormulaErrorValue) && !operands.includes(undefined)) {
          matched = (typeof value === 'string' && operands.every(a => typeof a === 'string')
            ? cellIsTextMatch(value, rule.operator, operands as string[]) : undefined)
            ?? cellIsMatch(value, rule.operator, operands as PlainScalar[]);
        }
      }
      if (matched) applyDxfToResult(result, rule.dxfId != null ? dxfs[rule.dxfId] : null);
    } else if (rule.type === 'top10') {
      if (numVal == null || entry.top10Threshold == null) continue;
      matched = entry.top10IsTop ? numVal >= entry.top10Threshold : numVal <= entry.top10Threshold;
      if (matched) applyDxfToResult(result, rule.dxfId != null ? dxfs[rule.dxfId] : null);
    } else if (rule.type === 'aboveAverage') {
      if (numVal == null || entry.avgValue == null) continue;
      // ECMA-376 §18.3.1.10: with `stdDev=N` the threshold is mean ± N·σ
      // (population σ); otherwise it is the plain mean. `equalAverage`
      // includes cells exactly at the threshold in the highlighted set.
      const band = entry.avgStdDev != null ? entry.avgStdDev * (rule.stdDev ?? 1) : 0;
      const threshold = entry.avgIsAbove ? entry.avgValue + band : entry.avgValue - band;
      const eq = rule.equalAverage === true;
      matched = entry.avgIsAbove
        ? (eq ? numVal >= threshold : numVal > threshold)
        : (eq ? numVal <= threshold : numVal < threshold);
      if (matched) applyDxfToResult(result, rule.dxfId != null ? dxfs[rule.dxfId] : null);
    } else if (rule.type === 'iconSet') {
      // A scale rule "evaluates to true" for every numeric cell it formats
      // while its activity condition holds and its thresholds are admitted
      // (admitScaleRule).
      if (numVal == null || (!entry.thresholdUnsupported && !entry.iconThresholds?.length)) continue;
      if (!admitScaleRule(entry, row, col, cfCtx)) continue;
      const thresholds = entry.iconThresholds;
      if (!thresholds?.length) continue;
      matched = true;
      const n = thresholds.length;
      let iconIdx = 0;
      for (let i = 1; i < n; i++) {
        if (numVal >= thresholds[i]) iconIdx = i;
      }
      if (rule.reverse) iconIdx = n - 1 - iconIdx;
      // Custom iconSets (Excel 2010+ x14 extension) override per-threshold icons.
      if (rule.customIcons && rule.customIcons[iconIdx]) {
        const ci = rule.customIcons[iconIdx];
        if (ci.iconSet !== 'NoIcons') {
          result.iconSet = { name: ci.iconSet, index: ci.iconId };
        }
      } else {
        result.iconSet = { name: rule.iconSet, index: iconIdx };
      }
    } else if (rule.type === 'colorScale') {
      if (numVal == null || (!entry.thresholdUnsupported && !entry.scaleStops)) continue;
      if (!admitScaleRule(entry, row, col, cfCtx)) continue;
      const scaleStops = entry.scaleStops;
      if (!scaleStops) continue;
      matched = true;
      if (!result.fill) {
        const color = colorScaleAt(numVal, rule.stops, scaleStops);
        result.fill = { patternType: 'solid', fgColor: color, bgColor: color };
      }
    } else if (rule.type === 'dataBar') {
      if (numVal == null
        || (!entry.thresholdUnsupported && (entry.barMin == null || entry.barMax == null))) continue;
      if (!admitScaleRule(entry, row, col, cfCtx)) continue;
      const barMin = entry.barMin;
      const barMax = entry.barMax;
      if (barMin == null || barMax == null) continue;
      matched = true;
      if (!result.dataBar) {
        const range = barMax - barMin;
        const ratio = range === 0 ? 0 : Math.max(0, Math.min(1, (numVal - barMin) / range));
        result.dataBar = { color: rule.color, ratio, gradient: rule.gradient };
      }
    }
    // `other` kinds (duplicateValues, uniqueValues, …) are not
    // evaluated yet: an unevaluated rule never matches, so it neither
    // formats the cell nor stops the rules after it.
    //
    // The stop applies to colorScale / dataBar / iconSet too. Excel's rule
    // editor does not offer the flag for them and Office's binary storage
    // requires it to be 0 ([MS-XLSB] 2.4.23 BrtBeginCFRule `fStopTrue`,
    // [MS-XLS] 2.4.43 CF12), but ECMA-376 places no type restriction on it,
    // and Excel for Mac's PDF export of a control workbook honours a set
    // flag in SpreadsheetML: a colorScale, dataBar or iconSet rule with
    // stopIfTrue="1" kept a lower-priority bold+underline `expression` rule
    // off every numeric cell it formatted, and the same rules without the
    // flag let it apply. Non-numeric cells in a scale range were not tested.
    if (matched && entry.firstMatchBlock !== undefined) (decided ??= new Set()).add(entry.firstMatchBlock);
    if (matched && rule.stopIfTrue) break;
  }
  return result;
}


// ────────────────────────────────────────────────────────────────
// Shared state for a single renderViewport call
// ────────────────────────────────────────────────────────────────
