import type { LayoutSourceStore } from './layout-source-store.js';
import { mathResourceKey } from './resources.js';
import type { DeepReadonly, DocumentLayout, MathLayoutResource } from './types.js';

/**
 * The source of the final view (ECMA-376 §17.13.5: tracked changes applied).
 *
 * Almost always it is the markup view's source: a deleted run is omitted by
 * its revision kind while it is laid out (`revision-visibility.ts`). A deleted
 * paragraph mark or table row changes the blocks themselves, so the parser
 * then sends a second model (`final_view.rs`) and this module pairs its store
 * with the markup view's. The markup store stays the document's own: resource
 * preparation, the public model and the revision list read it, because it holds
 * everything the final view shows. The one exception is the face of a run that
 * joins another paragraph (document-content.ts recordFinalViewUsages). The paginator
 * takes a view's store and records it with the layout; what leaves the layout
 * names its locations in the markup view's model (authored-locations.ts).
 */
const finalViewSources = new WeakMap<LayoutSourceStore, LayoutSourceStore>();
const markupViewSources = new WeakMap<LayoutSourceStore, LayoutSourceStore>();

export function attachFinalViewSource(markup: LayoutSourceStore, final: LayoutSourceStore): void {
  finalViewSources.set(markup, final);
  markupViewSources.set(final, markup);
}

/** The final view's own store, where it has one. */
export function finalViewSourceOf(source: LayoutSourceStore): LayoutSourceStore | undefined {
  return finalViewSources.get(source);
}

/** The document's store, where `source` is its final view's own. */
export function markupViewSourceOf(source: LayoutSourceStore): LayoutSourceStore | undefined {
  return markupViewSources.get(source);
}

const finalViewLayouts = new WeakMap<object, LayoutSourceStore>();

/** Record that `layout`, whole or a published prefix, was laid out from the
 * final view's own store. */
export function markFinalViewLayout(layout: object, final: LayoutSourceStore): void {
  finalViewLayouts.set(layout, final);
}

/** The final view's own store, where `layout` was laid out from one. The
 * layout answers, not the caller's view option, so its locations cannot be
 * resolved against the blocks of the other view. */
export function finalViewSourceOfLayout(
  layout: DocumentLayout | DeepReadonly<DocumentLayout>,
): LayoutSourceStore | undefined {
  return finalViewLayouts.get(layout);
}

/** The store whose body counts the note references. Word numbers a note whose
 * reference is deleted along with the others in both views (Word for Windows
 * PDF exports: the first reference kept after a deleted one prints 2), so
 * the references of removed rows and paragraphs count too. */
export function noteNumberingSource(source: LayoutSourceStore): LayoutSourceStore {
  return markupViewSources.get(source) ?? source;
}

/** The equations prepared for the markup view, under the source keys of the
 * final view. Its equations are the markup view's in the same order, less the
 * ones removed with their block. */
export function finalViewMathResources(
  markup: LayoutSourceStore,
  final: LayoutSourceStore,
  records: readonly MathLayoutResource[],
  drawables: ReadonlyMap<string, CanvasImageSource> | undefined,
): { mathResources: MathLayoutResource[]; mathDrawables: Map<string, CanvasImageSource> } {
  type Occurrence = LayoutSourceStore['mathOccurrences'][number];
  const key = ({ source, display }: Occurrence) => mathResourceKey(source, display ? 'display' : 'inline');
  const same = (left: Occurrence, right: Occurrence) => left.display === right.display
    && JSON.stringify(left.nodes) === JSON.stringify(right.nodes);
  const recordsByKey = new Map(records.map((record) => [record.resourceKey, record]));
  const mathResources: MathLayoutResource[] = [];
  const mathDrawables = new Map<string, CanvasImageSource>();
  let next = 0;
  for (const occurrence of final.mathOccurrences) {
    let at = next;
    while (at < markup.mathOccurrences.length && !same(markup.mathOccurrences[at]!, occurrence)) at += 1;
    const prepared = markup.mathOccurrences[at];
    const record = prepared && recordsByKey.get(key(prepared));
    // Without a prepared counterpart it is skipped, as without a math engine.
    if (!record) continue;
    next = at + 1;
    const resourceKey = key(occurrence);
    mathResources.push({ ...record, resourceKey });
    const drawable = drawables?.get(record.resourceKey);
    if (drawable) mathDrawables.set(resourceKey, drawable);
  }
  return { mathResources, mathDrawables };
}
