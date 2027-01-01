import type { ChartLabelText } from './chart-number-format.js';

/**
 * Facts about a category list a renderer derived from the model (ChartEx
 * histogram bin labels, Pareto-reordered labels) that a per-list flag cannot
 * express. They are kept beside the list, keyed by its identity, and never in
 * the label strings or the model: a list from the public model has no entry
 * and is painted exactly as before.
 */
interface DerivedCategoryFacts {
  /** Per-label `categoriesNumeric`, for a list assembled from sources of
   * different provenance. */
  readonly numeric?: readonly (boolean | undefined)[];
  /** Per-label positions of generated group separators
   * ({@link ChartLabelText.heldBreaks}), for labels the renderer formatted. */
  readonly heldBreaks?: readonly (readonly number[])[];
}

const derivedFacts = new WeakMap<readonly string[], DerivedCategoryFacts>();

export function recordDerivedCategoryFacts(list: readonly string[], facts: DerivedCategoryFacts): void {
  derivedFacts.set(list, facts);
}

/** A copy of `list` with labels appended, keeping the facts of the original
 * labels (the appended ones have none). */
export function extendDerivedCategories(list: readonly string[], ...appended: string[]): string[] {
  const extended = [...list, ...appended];
  const facts = derivedFacts.get(list);
  if (facts) derivedFacts.set(extended, facts);
  return extended;
}

/** Provenance of label `index` of `list`: its own record where the list was
 * assembled from several sources, else the list's flag. */
export function categoryNumericAt(
  list: readonly string[],
  listNumeric: boolean | undefined,
  index: number,
): boolean | undefined {
  const perLabel = derivedFacts.get(list)?.numeric;
  return perLabel ? perLabel[index] : listNumeric;
}

/** `label` (the painted form of `list[index]`) with the generated-separator
 * positions recorded for that label, when it is painted as the list holds it. */
export function withDerivedHeldBreaks(
  list: readonly string[],
  index: number,
  label: ChartLabelText,
): ChartLabelText {
  const heldBreaks = derivedFacts.get(list)?.heldBreaks?.[index];
  return heldBreaks && heldBreaks.length > 0 && label.text === list[index]
    ? { text: label.text, heldBreaks }
    : label;
}
