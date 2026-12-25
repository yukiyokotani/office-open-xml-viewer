import type { LayoutSourceStore } from './layout-source-store.js';
import { brokenMathResourceKey } from './math-drawings.js';
import { mathFallbackText } from './math-fallback-text.js';
import { mathResourceKey } from './resources.js';
import type { DeepReadonly, DocumentLayout, MathLayoutResource, SourceRef } from './types.js';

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

/** `[run, offset, place]`: from this UTF-16 offset of this run of a final
 * view's paragraph on, its runs are those of `place`, a paragraph's path and
 * run in the markup view's story, one for one. Without a place they are in no
 * other view. */
export type FinalViewRunPlace = readonly [
  run: number, offset: number, place: readonly [path: readonly number[], run: number] | null,
];

/** What stands elsewhere in the markup view, as the parser sends it beside
 * the final view (`origins.rs` FinalViewPlaces). A paragraph that is not
 * listed is at the same path there. */
export interface FinalViewPlaces {
  /** Body index of a section break in the final view and in the markup view. */
  readonly sections: readonly (readonly [final: number, markup: number])[];
  readonly stories: readonly Readonly<{
    story: SourceRef['story'];
    storyInstance: string;
    /** `own`: the paragraph that has its mark. */
    paragraphs: readonly (readonly [
      path: readonly number[], own: readonly number[] | null, runs: readonly FinalViewRunPlace[],
    ])[];
  }>[];
  /** Runs of the shapes that notes, named `<kind>:<id>`, give up to the body
   * (`origins.rs` note_shapes). */
  readonly noteShapes?: readonly (readonly [note: string, final: number, markup: number | null])[];
}

interface PlacedFinalView extends FinalViewPlaces {
  /** Body index in the markup view of each block that is the same there. */
  readonly blocks: ReadonlyMap<number, number>;
}

const finalViewPlaces = new WeakMap<LayoutSourceStore, PlacedFinalView>();

export function attachFinalViewSource(
  markup: LayoutSourceStore,
  final: LayoutSourceStore,
  places: PlacedFinalView,
): void {
  finalViewSources.set(markup, final);
  markupViewSources.set(final, markup);
  finalViewPlaces.set(final, places);
}

/** Where the blocks of a final view's own store stand in the markup view. */
export function finalViewPlacesOf(final: LayoutSourceStore): PlacedFinalView | undefined {
  return finalViewPlaces.get(final);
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
  // An equation alone in its paragraph is displayed in one view only when the
  // paragraph joins another in the final view; it keeps its drawing.
  const same = (left: Occurrence, right: Occurrence) => (left.display === right.display
    ? JSON.stringify(left.nodes) === JSON.stringify(right.nodes)
    : mathFallbackText(left.nodes) === mathFallbackText(right.nodes));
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
    const broken = record.broken && { ...record.broken, resourceKey: brokenMathResourceKey(resourceKey) };
    mathResources.push({ ...record, resourceKey, ...(broken ? { broken } : {}) });
    for (const [from, to] of [[record, resourceKey], [record.broken, broken?.resourceKey]] as const) {
      const drawable = from && drawables?.get(from.resourceKey);
      if (drawable && to) mathDrawables.set(to, drawable);
    }
  }
  return { mathResources, mathDrawables };
}
