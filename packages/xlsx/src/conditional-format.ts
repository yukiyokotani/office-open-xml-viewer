import type { Worksheet, Cell, WorksheetCellRange, CfStop, CfValue, Dxf, CfRule, CellFill, Border, DefinedName } from './types.js';
import { formatSectionLocales, hexRgb } from '@silurus/ooxml-core';
import { DXF_FONT_TOGGLES, dxfFontToggle } from './dxf-font.js';
import { decodeCfLiteral } from './cf-operand.js';
import {
  beginFormulaPass, cellValueToEval, compileRuleFormula, evaluateRule, type FormulaEvaluation, formulaEvaluationToBool, type RuleFormula,
  type SheetCtx, sheetContext,
} from './formula.js';
import { formulaSheetsOf } from './formula-cells.js';
import { applyCmp, EvalArray, type EvalCtx, FormulaErrorValue, FormulaFailure, type PlainScalar } from './formula-values.js';
import { buildCellCoordinateIndex } from './renderer-coordinate-index.js';
import { getWorksheetPolicy } from './worksheet-policy-context.js';

// ────────────────────────────────────────────────────────────────
// Conditional formatting
// ────────────────────────────────────────────────────────────────
/** `showValue="0"` of a data bar or icon set (ECMA-376 §18.3.1.28, §18.3.1.49),
 *  which the parser sends beside the public rule: the bar or the icon stands
 *  alone in the cell. */
interface HiddenValueRule {
  hideValue?: boolean;
}
/** `minLength` and `maxLength` of a data bar (ECMA-376 §18.3.1.28), sent in the
 *  same way: the percentages of the cell width that its bars run between. */
interface BarLengthsRule {
  lengths?: [number, number];
}
/** The axis of a data bar, which only a rule of Excel 2010 has (the x14
 *  `dataBar`), and what its negative bars look like. Sent in the same way. */
interface BarAxisRule {
  axis?: {
    position?: 'middle' | 'none'; color?: string; direction?: 'leftToRight' | 'rightToLeft';
    negativeColor?: string; border?: string; negativeBorder?: string;
  };
}
/** The differential format that an x14 rule holds itself ([MS-XLSX] 2.6.27). Sent
 *  in the same way. */
interface OwnFormatRule {
  dxf?: Dxf;
}
/** What formulas need of a worksheet beside its public model and the areas of other
 *  sheets (`formulaSheetsOf`): the ranges of the filters with a condition. Sent in
 *  the same way, as are the names of its tables. */
interface FormulaSources {
  activeFilters?: WorksheetCellRange[];
}
/** The bar of a cell, in fractions of the width there is for bars. */
export interface CellDataBar {
  color: string;
  gradient: boolean;
  start: number;
  ratio: number;
  /** The bar runs from its right end. */
  leftward?: boolean;
  border?: string;
  axis?: number;
  axisColor?: string;
}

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
  /** Painted, but too costly to evaluate for every cell: `textRules` leaves it
   *  out. */
  paintOnly?: boolean;
}

export interface CfContext {
  compiled: CompiledCfRule[];
  worksheet: Worksheet;
  cellIndex: ReadonlyMap<string, Cell>;
  definedNames: Map<string, DefinedName>;
  /** Absent on a sheet without rules. */
  sheet?: SheetCtx;
  /** What was read of each of its `formulaSheetsOf` when it was compiled. */
  formulaCells?: (readonly Cell[] | undefined)[];
}

/** Starts a render pass or a sweep over the sheet: a viewport paint, the
 *  automatic row heights or a text search. */
export function beginCfPass(cfCtx: CfContext): void {
  if (cfCtx.sheet) beginFormulaPass(cfCtx.sheet);
}

/** Whether cells of other sheets have been read or given up since the rules were
 *  compiled, so that they have to be compiled again. */
export const formulaCellsChanged = ({ worksheet, formulaCells }: CfContext): boolean => (
  formulaSheetsOf(worksheet).some(({ source }, i) => source?.cells !== formulaCells?.[i]));

const formatOf = (rule: CfRule, dxfs: Dxf[]): Dxf | undefined => (
  'dxfId' in rule && rule.dxfId != null ? dxfs[rule.dxfId] : (rule as OwnFormatRule).dxf);

function* hiddenRows(worksheet: Worksheet): Iterable<number> {
  for (const { index, hidden } of worksheet.rows) if (hidden) yield index;
}

/** Whether a rule can change a cell's text or its measured size: it hides the
 *  value, or sets a number format or a font toggle. */
function changesText(rule: CfRule, dxfs: Dxf[]): boolean {
  if ((rule as HiddenValueRule).hideValue) return true;
  const dxf = formatOf(rule, dxfs);
  return !!dxf && (!!dxf.numFmt || DXF_FONT_TOGGLES.some((key) => dxfFontToggle(dxf, key) !== undefined));
}

/** Whether any rule of the sheet changes texts or their size. */
export const hasTextRules = ({ conditionalFormats = [] }: Worksheet, dxfs: Dxf[] = []): boolean => (
  conditionalFormats.some(({ rules }) => rules.some((rule) => changesText(rule, dxfs))));

/** The rules a pass over the whole sheet needs for the texts and their size:
 *  those that change them, and before the last of these the ones that stop
 *  lower rules, unless they are too costly there (`paintOnly`). */
export function textRules({ compiled }: CfContext, dxfs: Dxf[]): CompiledCfRule[] {
  const changing = compiled.map((entry) => changesText(entry.rule, dxfs));
  const last = changing.lastIndexOf(true);
  return compiled.filter((entry, i) => i <= last && !entry.paintOnly && (changing[i] || entry.rule.stopIfTrue || entry.firstMatchBlock !== undefined));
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
  dataBar?: CellDataBar;
  iconSet?: { name: string; index: number };
  /** A data bar or icon set of `showValue="0"` replaces the value. */
  hideValue?: boolean;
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
  return result.kind === 'value' && !(result.value instanceof EvalArray) ? result.value : undefined;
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

/** The value of a cfvo for the samples of its range, or null. Its formula is
 *  evaluated here, before there are any. */
function resolveCfvo(cfv: CfValue | CfStop, evaluate: EvaluateThreshold): (samples: number[]) => number | null {
  const extreme = cfv.kind === 'min' || cfv.kind === 'max';
  // The automatic bounds of an x14 bar: the extremes of the cells and 0.
  if (cfv.kind === 'autoMin') return (samples) => Math.min(0, cfvoValue('min', undefined, samples));
  if (cfv.kind === 'autoMax') return (samples) => Math.max(0, cfvoValue('max', undefined, samples));
  // Unknown types must not acquire the former default numeric 0.
  if (!extreme && !['num', 'formula', 'percent', 'percentile'].includes(cfv.kind)) return () => null;
  const n = extreme ? undefined : cfvoParameter(cfv, evaluate);
  return n === null ? () => null : (samples) => cfvoValue(cfv.kind, n, samples);
}

function cfvoValue(kind: string, n: number | undefined, samples: number[]): number {
  // A full-column CF range can exceed the JS argument stack. Scan in place;
  // this keeps the same extrema without spreading the whole range.
  let minv = samples.length ? Infinity : 0;
  let maxv = samples.length ? -Infinity : 0;
  for (const sample of samples) {
    if (sample < minv) minv = sample;
    if (sample > maxv) maxv = sample;
  }
  switch (kind) {
    case 'min': return minv;
    case 'max': return maxv;
    case 'percent': {
      const p = n ?? 50;
      return minv + (maxv - minv) * (p / 100);
    }
    case 'percentile': {
      if (!samples.length) return 0;
      // Interpolated between ranks as PERCENTILE (§18.17.7.248) defines it:
      // in the demo workbook's three-colour scales Windows Excel puts the
      // middle colour between the fifth and sixth of ten values. A rank that
      // is whole but for rounding error is that value itself, which an icon
      // set compares with `>=`.
      const sorted = [...samples].sort((a, b) => a - b);
      const rank = Math.max(0, Math.min(1, (n ?? 50) / 100)) * (sorted.length - 1);
      const whole = Math.round(rank);
      if (Math.abs(rank - whole) < 1e-9) return sorted[whole];
      const below = Math.floor(rank);
      return sorted[below] + (sorted[below + 1] - sorted[below]) * (rank - below);
    }
    // `num` and `formula`: the value, or the existing 0 default if absent.
    default: return n ?? 0;
  }
}

/**
 * The bar of a value between the bounds of its rule. With an axis (Windows
 * Excel's PDFs of rules of each kind): where the bounds enclose zero, a value
 * cut to them runs left from it if it is negative, else right; without zero
 * between them the bars run from the side nearer to it. Each side of the axis takes half of the shortest
 * length, and what the longest leaves free is shared by both ends of the cell.
 */
function cellDataBar(
  rule: Extract<CfRule, { type: 'dataBar' }> & BarLengthsRule & BarAxisRule, value: number, min: number, max: number,
  rtl: boolean,
): CellDataBar {
  const { lengths: [shortest, longest] = [0, 100], axis } = rule;
  const length = (part: number) => (shortest + (longest - shortest) * part) / 100;
  const half = shortest / 200;
  const [low, high] = axis && min > max ? [max, min] : [min, max];
  const range = high - low;
  const inside = Math.max(low, Math.min(high, value));
  const bar: CellDataBar = { color: rule.color, gradient: rule.gradient, start: 0, ratio: 0 };
  if (axis) {
    if (value < 0) bar.color = axis.negativeColor ?? rule.color;
    bar.border = (value < 0 && axis.negativeBorder) || axis.border;
  }
  let zero = 0;
  if (axis && axis.position !== 'none' && (axis.position === 'middle' || (low <= 0 && high >= 0))) {
    // Bounds that are both zero put the axis in the middle too.
    const middle = axis.position === 'middle' || range === 0;
    const full = middle ? 2 * Math.max(Math.abs(low), Math.abs(high)) : range;
    zero = middle ? 0.5 : low === 0 ? 0 : (100 - longest) / 200 + half + (longest - shortest) / 100 * (-low / range);
    bar.ratio = half + (longest - shortest) / 100 * (full ? Math.abs(inside) / full : value ? 0.5 : 0);
    bar.leftward = (full ? inside : value) < 0;
  } else {
    bar.leftward = !!axis && axis.position !== 'none' && high < 0;
    if (bar.leftward) zero = longest / 100;
    // Between equal bounds of an axis rule a value takes half the length.
    const part = range !== 0 ? (min > max ? Math.max(0, Math.min(1, (value - min) / (max - min))) : (inside - low) / range)
      : value < low ? 0 : value > low ? 1 : 0.5;
    bar.ratio = range === 0 && !axis ? 0 : length(bar.leftward ? 1 - part : part);
  }
  bar.start = bar.leftward ? zero - bar.ratio : zero;
  if (axis?.color && zero > 0 && zero < 1) {
    bar.axis = zero;
    bar.axisColor = axis.color;
  }
  if (axis?.direction ? axis.direction === 'rightToLeft' : rtl) {
    bar.start = 1 - bar.start - bar.ratio;
    bar.leftward = !bar.leftward;
    if (bar.axis !== undefined) bar.axis = 1 - bar.axis;
  }
  return bar;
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
  dxfs: Dxf[] = [],
): CfContext {
  const compiled: CompiledCfRule[] = [];
  const definedNames = new Map<string, DefinedName>();
  for (const dn of worksheet.definedNames ?? []) {
    definedNames.set(dn.name, dn);
  }
  const context: CfContext = { compiled, worksheet, cellIndex, definedNames };
  const blocks = worksheet.conditionalFormats ?? [];
  if (!blocks.length) return context;
  const { activeFilters } = worksheet as Worksheet & FormulaSources;
  const formulaSheets = formulaSheetsOf(worksheet);
  context.formulaCells = formulaSheets.map(({ source }) => source?.cells);
  const sheet = context.sheet = sheetContext({
    cellIndex, definedNames, date1904: worksheet.date1904, sheetName: worksheet.name, tables: worksheet.tables as EvalCtx['tables'],
    sheets: formulaSheets.flatMap(({ name, ranges, source }) => (source?.cells ? { name, ranges, cells: source.cells, areas: JSON.stringify(ranges) } : [])), hiddenRows: hiddenRows(worksheet), filters: activeFilters,
  });
  const rules = blocks.flatMap((cf, block) => {
    const threshold = (cfv: CfValue | CfStop) => resolveCfvo(cfv, (formula) => {
      // Excel admits no relative reference in a threshold, so the anchor
      // cell stands for every cell of the rule.
      const { top, left } = cf.sqref[0] ?? { top: 1, left: 1 };
      const compiledFormula = compileRuleFormula(formula, sheet, [{ top, left, bottom: top, right: left }], true);
      const value = resultValue(evaluateRule(compiledFormula, sheet, top, left));
      // A blank cell is 0 (observed in a PDF export).
      return value === null ? 0 : typeof value === 'number' && Number.isFinite(value) ? value : undefined;
    });
    return cf.rules.map((rule) => ({ rule, cf, block, threshold }));
  });
  // Excel evaluates CF rules in ascending priority (lowest number = highest
  // priority first). For each property (fill/fontColor/border/…) the first
  // matching rule wins, and `stopIfTrue` on a matching rule skips all later
  // rules for that cell (evaluateCf). Match that here by
  // iterating asc and only setting properties that are still unset. The
  // formulas are compiled in this order too, which decides what they may cost.
  rules.sort((a, b) => (a.rule.priority ?? 0) - (b.rule.priority ?? 0));
  const last = rules.map(({ rule }) => changesText(rule, dxfs)).lastIndexOf(true);
  // The last rule that changes the size of a text: a hidden value changes none.
  const lastSized = rules.map(({ rule }) => !(rule as HiddenValueRule).hideValue && changesText(rule, dxfs)).lastIndexOf(true);
  // What the scale and statistical rules of each block compute from the numbers
  // of its range. That is done last, for one block at a time: together the
  // samples of overlapping ranges can be many times the cells of the sheet.
  const statistics = blocks.map((): ((samples: number[]) => void)[] => []);
  for (const [i, { rule, cf, block, threshold }] of rules.entries()) {
    const entry: CompiledCfRule = { rule, sqref: cf.sqref };
    const fromSamples = (compute: (samples: number[]) => void) => { statistics[block]!.push(compute); };
    const thresholds = (cfvos: (CfValue | CfStop)[], set: (values: number[] | undefined) => void) => {
      const values = cfvos.map(threshold);
      fromSamples((samples) => set(admitThresholds(entry, values.map((value) => value(samples)))));
    };
    // Whether `textRules` names the rule.
    const everywhere = i <= last && (rule.stopIfTrue || !!cf.firstMatch || changesText(rule, dxfs));
    const compile = (formula: string) => {
      const whole = compileRuleFormula(formula, sheet, cf.sqref, everywhere);
      // The row heights need no rule after `lastSized`, only a search does:
      // one too costly for that still paints the cells in view.
      if (!everywhere || i <= lastSized || !(whole.node instanceof FormulaFailure)) return whole;
      const painted = compileRuleFormula(formula, sheet, cf.sqref, false);
      if (!(painted.node instanceof FormulaFailure)) entry.paintOnly = true;
      return painted;
    };
    const condition = rule.type === 'expression' ? rule.formula : 'activeFormula' in rule ? rule.activeFormula : undefined;
    if (condition != null) entry.formulas = [compile(condition)];
    if (cf.firstMatch && rule.type !== 'colorScale' && rule.type !== 'dataBar' && rule.type !== 'iconSet') {
      entry.firstMatchBlock = block;
    }
    if (rule.type === 'colorScale') {
      thresholds(rule.stops, (stops) => { entry.scaleStops = stops; });
    } else if (rule.type === 'dataBar') {
      if (rule.extThresholdFormula) {
        // This marker represents a refused x14 threshold, including a
        // formula whose body is deliberately not retained. Do not treat
        // that omitted body as a malformed standard formula or evaluate it.
        entry.thresholdUnsupported = true;
      } else {
        thresholds([rule.min, rule.max], (bounds) => {
          if (!bounds) return;
          entry.barMin = bounds[0];
          entry.barMax = bounds[1];
        });
      }
    } else if (rule.type === 'top10') {
      fromSamples((samples) => {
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
      });
    } else if (rule.type === 'aboveAverage') {
      fromSamples((samples) => {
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
      });
    } else if (rule.type === 'iconSet') {
      thresholds(rule.cfvos, (values) => { entry.iconThresholds = values; });
    } else if (rule.type === 'cellIs') {
      entry.cellIsOperands = rule.formulas.map((f) => cellIsOperand(f, compile));
      entry.formulas = entry.cellIsOperands.flatMap((operand) => ('formula' in operand ? [operand.formula] : []));
    }
    compiled.push(entry);
  }
  for (const [block, computes] of statistics.entries()) {
    if (!computes.length) continue;
    const samples = collectNumericValuesInRanges(worksheet, blocks[block]!.sqref);
    for (const compute of computes) compute(samples);
  }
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
  const is = (op: string, i = 0) => applyCmp(op, value, args[i]!);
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

export function interpolateHex(a: string, b: string, t: number): string {
  const [ar, ag, ab] = hexRgb(a.replace('#', ''));
  const [br, bg, bb] = hexRgb(b.replace('#', ''));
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
  return !formula || formulaEvaluationToBool(evaluateRule(formula, cfCtx.sheet!, row, col));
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
    if (!rangeContains(entry.sqref, row, col)) continue;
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
      const evaluation = evaluateRule(entry.formulas![0]!, cfCtx.sheet!, row, col);
      matched = formulaEvaluationToBool(evaluation);
      if (matched) applyDxfToResult(result, formatOf(rule, dxfs));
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
          : resultValue(evaluateRule(operand.formula, cfCtx.sheet!, row, col))));
        const value = cellValueToEval(cell);
        if (!(value instanceof FormulaErrorValue) && !operands.includes(undefined)) {
          matched = (typeof value === 'string' && operands.every(a => typeof a === 'string')
            ? cellIsTextMatch(value, rule.operator, operands as string[]) : undefined)
            ?? cellIsMatch(value, rule.operator, operands as PlainScalar[]);
        }
      }
      if (matched) applyDxfToResult(result, formatOf(rule, dxfs));
    } else if (rule.type === 'top10') {
      if (numVal == null || entry.top10Threshold == null) continue;
      matched = entry.top10IsTop ? numVal >= entry.top10Threshold : numVal <= entry.top10Threshold;
      if (matched) applyDxfToResult(result, formatOf(rule, dxfs));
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
      if (matched) applyDxfToResult(result, formatOf(rule, dxfs));
    } else if (rule.type === 'iconSet') {
      // A scale rule "evaluates to true" for every numeric cell it formats
      // while its activity condition holds and its thresholds are admitted
      // (admitScaleRule).
      if (numVal == null || (!entry.thresholdUnsupported && !entry.iconThresholds?.length)) continue;
      if (!admitScaleRule(entry, row, col, cfCtx)) continue;
      const thresholds = entry.iconThresholds;
      if (!thresholds?.length) continue;
      matched = true;
      result.hideValue ||= (rule as HiddenValueRule).hideValue;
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
      result.hideValue ||= (rule as HiddenValueRule).hideValue;
      if (!result.dataBar) {
        result.dataBar = cellDataBar(rule, numVal, barMin, barMax, cfCtx.worksheet.rightToLeft === true);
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
