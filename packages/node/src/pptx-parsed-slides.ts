import type { TableRowHeightRule } from '@silurus/ooxml-pptx';
/** Slides this package decoded from a PPTX package. A parsed slide already
 * carries its whole master text chain, so text the chain leaves uncoloured
 * renders black (the browser presentation and render worker do the same),
 * while a caller-built slide keeps the public `defaultTextColor` fallback.
 * Its table cells are laid out as one text column and a tab that reaches
 * its stop with no room after it stays alone on its line, as PowerPoint
 * does, while a caller-built or model-source slide keeps the authored
 * columns and the earlier tab partition.
 * Identity, not a model field, so the public Slide shape does not change. */
const parsedSlides = new WeakSet<object>();

export function markParsedPptxSlide(slide: object): void {
  parsedSlides.add(slide);
}

export function isParsedPptxSlide(slide: object): boolean {
  return parsedSlides.has(slide);
}

/** Set the row sizing of every table a slide paints (TableElement.rowHeightRule),
 * as data, so a copy of the model (structuredClone, JSON) keeps it and a
 * provider that omits the field gets it. The session applies the rule of the
 * source option that claimed the input; it replaces whatever rule the
 * provider's table carried, an explicit `contentGrows` included, as the
 * browser renderer's source rule does (TableRowHeightRule). The renderer paints a slide's
 * elements and, in place of a failed equation branch, that element's own
 * fallback elements; it never descends into a fallback's fallback, so those
 * two levels are the ones set, without recursion. */
export function applyTableRowHeightRule(
  slide: { elements: readonly object[] },
  rule: TableRowHeightRule,
): void {
  type Element = { type?: string; rowHeightRule?: TableRowHeightRule; mathFallback?: { elements: readonly object[] } };
  const apply = (element: Element): void => {
    if (element.type === 'table') element.rowHeightRule = rule;
  };
  for (const element of slide.elements as readonly Element[]) {
    apply(element);
    for (const fallback of (element.mathFallback?.elements ?? []) as readonly Element[]) apply(fallback);
  }
}
