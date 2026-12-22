import { beginFormulaPass, compileRuleFormula, evaluateRule, type SheetCtx, sheetContext } from './formula.js';
import { EvalArray, type EvalCtx, type EvalScalar, type FormulaEvaluation, type FormulaWorkBudget } from './formula-values.js';

// Test support: one formula at one cell, as a rule of its own.

type SingleCtx = Omit<EvalCtx, 'budget'> & { depth?: number; budget?: FormulaWorkBudget };

export const createFormulaWorkBudget = (units = 2 ** 29): FormulaWorkBudget => ({ remaining: units });

const sheets = new WeakMap<object, SheetCtx>();

function evaluateSingle(formula: string, ctx: SingleCtx): FormulaEvaluation {
  let sheet = sheets.get(ctx);
  if (!sheet) sheets.set(ctx, sheet = sheetContext(ctx));
  beginFormulaPass(sheet);
  const { row, col, anchorRow, anchorCol } = ctx;
  const rule = compileRuleFormula(formula, sheet, [{ top: anchorRow, left: anchorCol, bottom: anchorRow, right: anchorCol }], true);
  if (ctx.budget) rule.most = ctx.budget.remaining;
  const result = evaluateRule(rule, sheet, row, col);
  if (ctx.budget) ctx.budget.remaining = sheet.budget.remaining;
  if (result.kind !== 'value' || !(result.value instanceof EvalArray)) return result;
  const { values, cols, more } = result.value;
  return { kind: 'value', value: Object.assign([...values], { cols, more }) as never };
}

/** The result of `formula`; an array is a list of its elements. */
export function evaluateFormula(formula: string, ctx: SingleCtx): FormulaEvaluation {
  const result = evaluateSingle(formula, ctx);
  return result.kind === 'value' ? result : { kind: result.kind };
}

/** The same with the code of an Excel error. */
evaluateFormula.withErrorCode = (formula: string, ctx: SingleCtx) => {
  const result = evaluateSingle(formula, ctx);
  return result.kind === 'value' ? { kind: 'value', value: result.value as EvalScalar } as const
    : result.code === undefined ? { kind: result.kind } as const : { kind: result.kind, code: result.code } as const;
};
