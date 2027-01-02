import { textQuoteResolver, type MarkBox, type MarkStatus, type MatchRunSlice } from '@silurus/ooxml-core';
import type { LocatedPlace } from '@silurus/ooxml-core/internal/find-controller';
import type { LayoutSourceStore } from './layout/layout-source-store.js';
import type { LayoutRenderSelectionInput } from './layout/options.js';
import type { ReviewProjectionIndex } from './layout/text-index.js';
import type { DocumentLayout, LayoutServices, SourceRef } from './layout/types.js';
import type { PlaceLayoutAccess } from './place-layout-access.js';
import type { DocxPlace, DocxTextRunInfo } from './types.js';

/** One authored paragraph. */
interface Container {
  readonly source: SourceRef;
  /** Its blocks by source key: the parser splits a paragraph at a page or
   *  column break, and a header that several sections show is in each of them.
   *  The value is where the block comes in the text: section, then piece. */
  readonly pieces: Map<string, number>;
}

interface Containers {
  readonly byKey: Map<string, Container>;
  readonly byId: Map<string, Container[]>;
}

/** Above the number of pieces of a paragraph, below a section's step. */
const SECTION = 1e6;

/** Whether it is in a header or footer, which is whole on each page that shows
 * it, or in a text box there. */
const inPageMargin = ({ story, storyInstance }: SourceRef): boolean =>
  /^(header|footer)/.test(`${story === 'textbox' ? '' : story}${storyInstance}`);

const CONTAINERS = new WeakMap<LayoutSourceStore, Containers>();

/** The paragraphs of the document as written. */
function containersOf(source: LayoutSourceStore, { sourceKey }: PlaceLayoutAccess): Containers {
  const cached = CONTAINERS.get(source);
  if (cached) return cached;
  const byKey: Containers['byKey'] = new Map();
  const byId: Containers['byId'] = new Map();
  const open = new Map<string, Container>();
  const repeated = new Map<string, Container>();
  for (const ref of source.blocks.sources) {
    const block = source.blocks.find(ref);
    const siblings = sourceKey({ ...ref, path: ref.path.slice(0, -1) });
    if (block?.type !== 'paragraph') {
      if (block) open.delete(siblings);
      continue;
    }
    const key = sourceKey(ref);
    let container = block.continuesParagraph === true ? open.get(siblings) : undefined;
    if (container) {
      container.pieces.set(key, [...container.pieces.values()].at(-1)! + 1);
    } else {
      const id = block.paragraphId;
      // A section without a header of its own shows that of the section before
      // (§17.10.1), and the model has it in both. The same id, place and
      // content are the same paragraph.
      const signature = id !== undefined && inPageMargin(ref)
        ? JSON.stringify([ref, id, block.runs], (name, value: unknown) =>
          // Drawings are numbered through the sections, and text in them names its own.
          name === 'anchorOccurrenceId' || name === 'occurrenceId' ? undefined
            : name === 'storyInstance' ? String(value).replace(/section:\d+:/, '') : value)
        : undefined;
      container = signature === undefined ? undefined : repeated.get(signature);
      if (container) {
        container.pieces.set(key, (Math.floor([...container.pieces.values()].at(-1)! / SECTION) + 1) * SECTION);
      } else {
        container = { source: ref, pieces: new Map([[key, 0]]) };
        if (signature !== undefined) repeated.set(signature, container);
        if (id !== undefined) {
          const known = byId.get(id);
          if (known) known.push(container);
          else byId.set(id, [container]);
        }
      }
    }
    open.set(siblings, container);
    byKey.set(key, container);
  }
  const containers = { byKey, byId };
  CONTAINERS.set(source, containers);
  return containers;
}

interface Fragment {
  readonly unit: number;
  readonly runIndex: number;
  readonly text: string;
  readonly order: number;
  readonly start: number;
  readonly end: number;
}

const INDEXES = new WeakMap<DocumentLayout, ReviewProjectionIndex>();

/** Which pages hold which paragraphs, and which paragraphs are laid out to
 * their end; without the geometry of their text. */
function indexOf(layout: DocumentLayout, { reviewProjectionIndexForDocument }: PlaceLayoutAccess): ReviewProjectionIndex {
  let index = INDEXES.get(layout);
  if (!index) INDEXES.set(layout, index = reviewProjectionIndexForDocument(layout));
  return index;
}

/** The text of `containers` in reading order, once for each time it is shown:
 * a header on every page, a repeated table row where its table goes on. Runs
 * are listed from left to right; their ranges in the paragraph give the order
 * of the text. */
function shownTexts(
  layout: DocumentLayout, pageCount: number, containers: ReadonlySet<Container>, access: PlaceLayoutAccess,
): Map<Container, Fragment[][]> {
  const { sourceKey, textRunGeometryForPage } = access;
  const wanted = new Map<string, readonly [Container, number]>();
  const result = new Map<Container, Fragment[][]>();
  for (const container of containers) {
    for (const [key, order] of container.pieces) wanted.set(key, [container, order]);
    result.set(container, []);
  }
  const { sourcePages } = indexOf(layout, access);
  const pages = new Set([...wanted.keys()].flatMap((key) => sourcePages.get(key) ?? []));
  for (const unit of [...pages].filter((page) => page < pageCount).sort((left, right) => left - right)) {
    const onPage = new Map<Container, Fragment[][]>();
    textRunGeometryForPage(layout, unit, 'line-content').forEach((geometry, runIndex) => {
      if (!('placement' in geometry) || !geometry.source) return;
      const [container, order] = wanted.get(sourceKey(geometry.source)) ?? [];
      const { placement } = geometry;
      // List labels belong to no run; Word generates the numbers of notes.
      if (!container || placement.sourceRunIndex === undefined || placement.noteReference) return;
      const fragment = {
        unit, runIndex, text: placement.optionalHyphenGlyph ? '' : placement.text, order: order!,
        start: placement.range.start, end: placement.range.end,
      };
      const known = onPage.get(container);
      // Text that is there already is shown again: the row in the next column.
      if (!known) onPage.set(container, [[fragment]]);
      else if (known.at(-1)!.some((other) => other.order === order && other.start < fragment.end && fragment.start < other.end)) {
        known.push([fragment]);
      } else known.at(-1)!.push(fragment);
    });
    for (const [container, showings] of onPage) for (const fragments of showings) {
      fragments.sort((left, right) => left.order - right.order || left.start - right.start);
      const texts = result.get(container)!;
      const before = texts.at(-1)?.at(-1);
      const first = fragments[0];
      const goesOn = before !== undefined && Math.floor(first.order / SECTION) === Math.floor(before.order / SECTION)
        && (first.order > before.order || (first.order === before.order && first.start >= before.end));
      if (goesOn) texts.at(-1)!.push(...fragments);
      else texts.push(fragments);
    }
  }
  return result;
}

export interface LocateDocxPlacesInput {
  readonly places: readonly DocxPlace[];
  /** The pages that the asking document has; the layout can be ahead of it. */
  readonly pageCount: number;
  readonly complete: boolean;
}

/** Find `places` in the layout variant that `view` selects. Main mode and the
 * render worker share it, so both answer alike. */
export function locateDocxPlaces(
  services: LayoutServices, view: LayoutRenderSelectionInput, input: LocateDocxPlacesInput, access: PlaceLayoutAccess,
): LocatedPlace[] {
  const { layoutSourceStoreOf, layoutVariantStoreOf, layoutOptionsForRender, sourceKey } = access;
  const store = layoutSourceStoreOf(services);
  const variants = layoutVariantStoreOf(services);
  if (!store || !variants) throw new Error('Document layout services are not initialized');
  const layout = variants.layoutFor(layoutOptionsForRender(view)) as DocumentLayout;
  const pageCount = Math.min(input.pageCount, layout.pages.length);
  const { byKey, byId } = containersOf(store, access);
  const named = (place: DocxPlace): Container[] => {
    if (place.source) {
      const container = byKey.get(sourceKey(place.source));
      return container ? [container] : [];
    }
    const known = byId.get(place.paragraphId) ?? [];
    const { story } = place;
    if (!story) return known;
    const prefix = sourceKey({ ...story, path: [] });
    return known.filter(({ pieces }) => [...pieces.keys()].some((key) => key.startsWith(prefix)));
  };
  const candidates = input.places.map((place) => {
    try {
      return named(place);
    } catch {
      // An entry that an application stored can be anything: null, a source
      // without a path, half a surrogate pair. It names nothing.
      return [];
    }
  });
  const texts = shownTexts(layout, pageCount, new Set(candidates.flat()), access);
  // One per paragraph, for all of its quotes.
  const resolvers = new Map([...texts].map(([container, shown]) => [
    container, (shown.length > 0 ? shown : [[]]).map((fragments) => ({
      fragments, resolve: textQuoteResolver(fragments, access.containerText),
    })),
  ] as const));

  const pageRuns = new Map<number, DocxTextRunInfo[]>();
  const runsOf = (unit: number): DocxTextRunInfo[] => {
    let runs = pageRuns.get(unit);
    if (!runs) pageRuns.set(unit, runs = access.textRunsForPage(layout, unit, { scale: 1 }));
    return runs;
  };
  /** What find paints for the slices, as boxes on the page. */
  const boxesOf = ({ unit, slices }: LocatedPlace['units'][number]): MarkBox[] => {
    const { widthPt, heightPt } = layout.pages[unit].geometry;
    const placed = access.joinRunRects(slices.map(({ runIndex, start, end }) => {
      const run = runsOf(unit)[runIndex];
      return { run, rects: access.runOverlayRects(run, start, end) };
    }));
    return placed.flatMap((box) => {
      const points = access.visiblePieces(box, box.clips).flat();
      const share = (values: number[], whole: number) => values.map((value) => Math.min(1, Math.max(0, value / whole)));
      const xs = share(points.map(({ x }) => x), widthPt);
      const ys = share(points.map(({ y }) => y), heightPt);
      const x = Math.min(...xs);
      const y = Math.min(...ys);
      const width = Math.max(...xs) - x;
      const height = Math.max(...ys) - y;
      return width > 0 && height > 0 ? [{ index: unit, x, y, width, height }] : [];
    });
  };

  const index = indexOf(layout, access);
  /** Whether all of these paragraphs are laid out to the end that `ended` tells. */
  const laidOut = (containers: readonly Container[], ended: ReadonlySet<string>): boolean => containers.every(({ pieces }) =>
    [...pieces.keys()].every((key) => ended.has(key) && (index.sourcePages.get(key)?.at(-1) ?? 0) < pageCount));
  return input.places.map((place, at) => {
    const containers = candidates[at];
    const settled = input.complete || containers.length === 0 || (place.quote == null && containers.length > 1)
      || (containers.every(({ source }) => source.story === 'body') && laidOut(containers, index.completedSourceKeys));
    const without = (status: MarkStatus): LocatedPlace => ({ status, settled, units: [] });
    if (containers.length === 0) return without('not-found');
    if (place.quote == null && containers.length > 1) return without('ambiguous');

    const qualified = containers.flatMap((container) => {
      const resolved = resolvers.get(container)!.map(({ fragments, resolve }) => ({
        fragments, slices: resolve(place.quote),
      })).filter(({ slices }) => slices !== 'not-found');
      return resolved.length > 0 ? [resolved] : [];
    });
    if (qualified.length === 0) return without('not-found');
    if (qualified.length > 1) return without('ambiguous');
    const units = new Map<number, MatchRunSlice[]>();
    let found = false;
    for (const { fragments, slices } of qualified[0]) {
      if (typeof slices === 'string') continue;
      found = true;
      for (const slice of slices) {
        const fragment = fragments[slice.runIndex];
        if (!access.runTextVisible(runsOf(fragment.unit)[fragment.runIndex], slice.start, slice.end)) continue;
        const own = { ...slice, runIndex: fragment.runIndex };
        const known = units.get(fragment.unit);
        if (known) known.push(own);
        else units.set(fragment.unit, [own]);
      }
    }
    if (!found) return without('ambiguous');
    if (units.size === 0) return without('not-drawn');
    // Another paragraph with the id, or the rest of this one, can have the
    // quote as well.
    if (!settled && place.quote != null
      && (containers.length > 1 || (place.quote.occurrence == null && !inPageMargin(containers[0].source)))
      && !laidOut(containers, index.endedSourceKeys)) {
      return { status: 'shown', settled, units: [] };
    }
    const marked = [...units].map(([unit, slices]) => ({ unit, slices }));
    return { status: 'shown', settled, units: marked, ...(settled ? { boxes: marked.flatMap(boxesOf) } : {}) };
  });
}
