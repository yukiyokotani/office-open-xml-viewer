import { containerText, textQuoteWriter, type MatchRunSlice, type TextQuote, type textQuoteResolver } from '@silurus/ooxml-core';
import type { InternalTextRunInfo } from './render/context.js';
import type { PptxPlace } from './types.js';

/** What a rendered run tells about the text it belongs to. */
export type PlacedRun = Pick<InternalTextRunInfo,
  'text' | 'elementIndex' | 'origin' | 'shapeId' | 'tableCell' | '__order'>;

type Cell = PptxPlace['cell'];

/** The text of one shape or table cell on a rendered slide. */
export interface PptxTextContainer {
  readonly shapeId: string;
  readonly cell?: Cell;
  /** Indices of its runs in reading order. */
  readonly runs: number[];
  /** A reader of its quotes, for which `make` is `textQuoteResolver`. */
  resolver(make: typeof textQuoteResolver): ReturnType<typeof textQuoteResolver>;
  /** The text of `slices` of the slide's runs, one quote for each part that is
   * without a gap in reading order. */
  quotes(slices: readonly MatchRunSlice[]): TextQuote[];
}

export interface PptxTextContainers {
  /** That of an element, or of one cell of it. */
  at(elementIndex: number, cell: Cell): PptxTextContainer | undefined;
  /** By run index; text that has no place is in none. */
  readonly byRun: readonly (PptxTextContainer | undefined)[];
}

const keyOf = (elementIndex: number, cell: Cell): string =>
  cell ? `${elementIndex}/${cell.row}/${cell.column}` : `${elementIndex}`;

const CONTAINERS = new WeakMap<readonly PlacedRun[], PptxTextContainers>();

/** The texts of a slide with these `runs` that a place can name: those of the
 * slide's own elements that have an id. */
export function textContainersOf(runs: readonly PlacedRun[]): PptxTextContainers {
  const cached = CONTAINERS.get(runs);
  if (cached) return cached;
  const byKey = new Map<string, PptxTextContainer>();
  const byRun = runs.map(({ elementIndex, origin, shapeId, tableCell }, runIndex) => {
    if (elementIndex === undefined || origin !== 'slide' || shapeId === undefined) return undefined;
    const key = keyOf(elementIndex, tableCell);
    let container = byKey.get(key);
    if (!container) byKey.set(key, container = containerOf(runs, shapeId, tableCell));
    container.runs.push(runIndex);
    return container;
  });
  const containers: PptxTextContainers = { at: (elementIndex, cell) => byKey.get(keyOf(elementIndex, cell)), byRun };
  CONTAINERS.set(runs, containers);
  return containers;
}

function containerOf(slideRuns: readonly PlacedRun[], shapeId: string, cell: Cell): PptxTextContainer {
  const runs: number[] = [];
  // Its text is complete when it is first asked for.
  let texts: readonly PlacedRun[] | undefined;
  const ordered = (): readonly PlacedRun[] => {
    if (!texts) {
      toReadingOrder(runs, slideRuns);
      texts = runs.map((runIndex) => slideRuns[runIndex]);
    }
    return texts;
  };
  let resolve: ReturnType<typeof textQuoteResolver> | undefined;
  let write: ReturnType<typeof textQuoteWriter> | undefined;
  return {
    shapeId, ...(cell ? { cell } : {}), runs,
    resolver: (make) => resolve ??= make(ordered(), containerText),
    quotes: (slices) => {
      const all = ordered();
      const quote = write ??= textQuoteWriter(all);
      const parts: MatchRunSlice[][] = [];
      let last: MatchRunSlice | undefined;
      for (const slice of slices.map((each) => ({ ...each, runIndex: runs.indexOf(each.runIndex) }))
        .sort((left, right) => left.runIndex - right.runIndex)) {
        const from = last?.runIndex ?? 0;
        const gap = last && all.slice(from, slice.runIndex + 1).map(({ text }, at) =>
          text.slice(at === 0 ? last!.end : 0, from + at === slice.runIndex ? slice.start : undefined)).join('');
        // Quotes leave tabs and breaks out.
        if (gap === undefined || /[^\t\n\v\r]/.test(gap)) parts.push([]);
        parts.at(-1)!.push(slice);
        last = slice;
      }
      return parts.flatMap((part) => quote(part) ?? []);
    },
  };
}

/** Lines with a right-to-left part are listed from left to right. */
function toReadingOrder(runs: number[], slideRuns: readonly PlacedRun[]): void {
  const order = (at: number) => slideRuns[runs[at]]?.__order;
  for (let from = 0; from < runs.length; from++) {
    let to = from;
    while (order(to) !== undefined) to++;
    if (to === from) continue;
    runs.splice(from, to - from, ...runs.slice(from, to)
      .sort((left, right) => slideRuns[left].__order! - slideRuns[right].__order!));
    from = to;
  }
}

/** `slices` of one slide's runs as places: one, unless the order of reading has
 * other text between them. */
export function pptxPlacesOf(
  slideIndex: number, slideId: number | undefined, container: PptxTextContainer, slices: readonly MatchRunSlice[],
): PptxPlace[] {
  return container.quotes(slices).map((quote) => ({
    ...(slideId === undefined ? { slideIndex } : { slideId }),
    shapeId: container.shapeId,
    ...(container.cell ? { cell: { ...container.cell } } : {}),
    quote,
  }));
}
