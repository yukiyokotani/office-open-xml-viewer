import { textQuoteResolver, type MarkStatus, type MatchRunSlice, type TextQuote } from '@silurus/ooxml-core';
import { containerKey, textContainersOf, type PlacedRun, type PptxTextContainer } from './places.js';
import type { PptxPlace, Slide } from './types.js';

/** One element of a slide that a place can name. */
export interface PptxPlacedElement {
  readonly shapeId: string;
  readonly elementIndex: number;
  /** Of a table, the number of cells in each row. */
  readonly cells?: readonly number[];
}

/** The slide's own elements with one of these ids. Like other lookups of the
 * model it runs where the slide is, in the render worker or on this thread. */
export function findPptxPlacedElements(slide: Slide, shapeIds: readonly string[]): PptxPlacedElement[] {
  const wanted = new Set(shapeIds);
  return slide.elements.flatMap((element, elementIndex): PptxPlacedElement[] => {
    if (element.id === undefined || !wanted.has(element.id)
      || (slide.elementSources?.[elementIndex]?.origin ?? 'slide') !== 'slide') return [];
    return [{
      shapeId: element.id, elementIndex,
      ...(element.type === 'table' ? { cells: element.rows.map(({ cells }) => cells.length) } : {}),
    }];
  });
}

const within = (index: number, count: number | undefined): boolean =>
  Number.isInteger(index) && index >= 0 && index < (count ?? 0);

const RESOLVERS = new WeakMap<PptxTextContainer, ReturnType<typeof textQuoteResolver>>();

function resolveIn(container: PptxTextContainer, quote: TextQuote | undefined): MatchRunSlice[] | 'not-found' | 'ambiguous' {
  let resolve = RESOLVERS.get(container);
  if (!resolve) RESOLVERS.set(container, resolve = textQuoteResolver(container.texts()));
  const slices = resolve(quote);
  return typeof slices === 'string' ? slices
    : slices.map((slice) => ({ ...slice, runIndex: container.runs[slice.runIndex] }));
}

/** Look a place up among the `elements` and the `runs` of its slide. */
export function resolvePptxPlace(
  place: PptxPlace, elements: readonly PptxPlacedElement[], runs: readonly PlacedRun[],
): { status: MarkStatus; slices: MatchRunSlice[] } {
  const { shapeId, quote } = place;
  const cell = place.cell ?? undefined;
  const without = (status: MarkStatus) => ({ status, slices: [] });
  const named = elements.filter((element) => element.shapeId === shapeId && (cell
    ? within(cell.column, element.cells?.[cell.row]) : !element.cells));
  if (named.length === 0) return without('not-found');
  if (!quote && named.length > 1) return without('ambiguous');
  const { byKey } = textContainersOf(runs);
  const found = named
    .map(({ elementIndex }) => {
      const container = byKey.get(containerKey(elementIndex, cell));
      return container ? resolveIn(container, quote ?? undefined) : quote ? 'not-found' : [];
    })
    .filter((slices) => slices !== 'not-found');
  if (found.length === 0) return without('not-found');
  const [slices] = found;
  if (found.length > 1 || slices === 'ambiguous') return without('ambiguous');
  return slices.length === 0 ? without('not-drawn') : { status: 'shown', slices };
}
