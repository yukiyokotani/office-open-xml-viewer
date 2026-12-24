import { finalViewSourceOfLayout, markFinalViewLayout, markupViewSourceOf } from './final-view-source.js';
import type { LayoutSourceStore, LayoutStoryBlock } from './layout-source-store.js';
import { sourceKey } from './source-key.js';
import type { ReviewProjectionIndex } from './text-index.js';
import type { DeepReadonly, DocumentLayout, SourceRef } from './types.js';

/**
 * Where the content of a final view stands in the document as written.
 *
 * A final view with blocks of its own (final-view-source.ts) numbers its
 * paragraphs and runs anew. Its paths address its store and are private to
 * layout: every location that leaves it (text runs, the outline, comment and
 * revision anchors, elements, diagnostics) names the markup view's model, the
 * one `DocxDocument.document` returns and both views share. This module is the
 * one place that translates.
 *
 * The two models hold the same content in the same order. A deleted paragraph
 * mark moves runs to the next paragraph, a deleted row takes its deletions
 * away, and of a deletion only a placeholder may be left. Beside a page or
 * column break that only one view has, the parser also drops blank runs in
 * one view and not in the other. So what shows something and is no deletion
 * is in both views, one for one, and nothing else moves it: it pairs up
 * first, in order, and the rest between it.
 *
 * The parser cannot send the places: the document's blocks have left it
 * before it meets the deletion that makes a second model necessary.
 */

/** A run of a story, the end of a paragraph (its runs' number) or a section
 * break. */
interface Item {
  readonly content: string;
  /** Whether both views have it if the final view has. The parser drops the
   * others where nothing is drawn before or after a break
   * (`visit_para_on_page_breaks`), and joined paragraphs have one end. */
  readonly inBoth: boolean;
  readonly source: SourceRef;
  /** sourceKey(source), made once for the runs of a paragraph. */
  readonly key: string;
  readonly index: number;
}

/** From run `from` on, the runs of a final view's paragraph are runs of
 * `source`, there `offset` places later. */
interface Stretch {
  readonly from: number;
  readonly source: SourceRef;
  readonly key: string;
  readonly offset: number;
  readonly paragraphId?: string;
}

type Stretches = ReadonlyMap<string, readonly Stretch[]>;
type Root = Pick<SourceRef, 'story' | 'storyInstance'>;

const SECTION_BREAK = -1;
const PARAGRAPH_END = 'end\u0000';
const rootKey = ({ story, storyInstance }: Root) => `${story}\u0000${storyInstance}`;

/** The items of one story in document order, without its deletions. */
function storyItems(store: LayoutSourceStore, root: Root): Item[] {
  const items: Item[] = [];
  let paragraphId = '';
  const visit = (blocks: readonly LayoutStoryBlock[], prefix: readonly number[]): void => blocks.forEach((block, at) => {
    const source: SourceRef = { ...root, path: [...prefix, at] };
    if (block.type === 'paragraph') {
      const key = sourceKey(source);
      const runs = [...block.runs, ...(block.carriedAnchorRuns ?? [])];
      runs.forEach((run, index) => {
        const kind = 'revision' in run ? run.revision?.kind : undefined;
        if (kind === 'deletion' || kind === 'moveFrom') return;
        const inBoth = run.type === 'text' ? /\S/.test(run.text) : !['break', 'math', 'ptab'].includes(run.type);
        items.push({ content: `${run.type}\u0000${run.type === 'text' ? run.text : ''}`, inBoth, source, key, index });
      });
      paragraphId = block.paragraphId ?? '';
      items.push({ content: `${PARAGRAPH_END}${paragraphId}`, inBoth: paragraphId !== '', source, key, index: runs.length });
    } else if (block.type === 'table') {
      block.rows.forEach((row, rowIndex) => row.cells.forEach((cell, cellIndex) => {
        visit(cell.content as readonly LayoutStoryBlock[], [...source.path, rowIndex, cellIndex]);
      }));
    } else if (block.type === 'sectionBreak') {
      // Its paragraph tells it from the break of a section deleted as a whole.
      items.push({ content: `section\u0000${paragraphId}`, inBoth: true, source, key: '', index: SECTION_BREAK });
    }
  });
  visit(store.blocks.storyRoot({ ...root, path: [] }), []);
  return items;
}

/** The item of `written` that each of `shown` is or, of a run or an end that
 * the document has not, the nearest one. */
function pairItems(shown: readonly Item[], written: readonly Item[]): (Item | undefined)[] {
  const pairs: (number | undefined)[] = new Array(shown.length);
  /** Pair the items of one name in order, each between the pairs around it;
   * where `written` has more of them, the last ones. */
  const pairBy = (nameOf: (item: Item) => string | undefined): void => {
    const places = new Map<string, number[]>();
    written.forEach((item, at) => {
      const name = nameOf(item);
      const known = name === undefined ? undefined : places.get(name);
      if (known) known.push(at);
      else if (name !== undefined) places.set(name, [at]);
    });
    let last = -1;
    const after = shown.map((_, at) => {
      const before = last;
      last = pairs[at] ?? last;
      return before;
    });
    for (let at = shown.length - 1, before = written.length; at >= 0; at -= 1) {
      const name = pairs[at] === undefined ? nameOf(shown[at]!) : undefined;
      const known = name === undefined ? undefined : places.get(name);
      while (known?.length && known.at(-1)! >= before) known.pop();
      if (known?.length && known.at(-1)! > after[at]!) pairs[at] = known.pop();
      before = pairs[at] ?? before;
    }
  };
  const isEnd = ({ content }: Item) => content.startsWith(PARAGRAPH_END);
  pairBy(({ content, inBoth }) => (inBoth ? content : undefined));
  pairBy((item) => (isEnd(item) ? undefined : item.content));
  // Joined paragraphs, and one kept for a deletion that stood alone, can end
  // without the id of a paragraph of the document.
  pairBy((item) => (isEnd(item) ? PARAGRAPH_END : undefined));
  // What is still left takes the place of the next run of its paragraph, of
  // the one before, or of what is next in the story.
  const forward = [...shown.keys()].filter((at) => shown[at]!.index !== SECTION_BREAK);
  const backward = [...forward].reverse();
  const takeNearest = (order: readonly number[], inParagraph: boolean): void => order.forEach((at, step) => {
    const near = order[step - 1];
    if (pairs[at] !== undefined || near === undefined) return;
    if (inParagraph && (shown[near]!.key !== shown[at]!.key || isEnd(shown[near]!))) return;
    pairs[at] = pairs[near];
  });
  for (const inParagraph of [true, false]) {
    takeNearest(backward, inParagraph);
    takeNearest(forward, inParagraph);
  }
  return pairs.map((place) => (place === undefined ? undefined : written[place]));
}

function pairedStretches(final: LayoutSourceStore, written: LayoutSourceStore): Stretches {
  const result = new Map<string, Stretch[]>();
  const roots = (store: LayoutSourceStore) =>
    new Map(store.blocks.sources.map(({ story, storyInstance }) => [rootKey({ story, storyInstance }), { story, storyInstance }]));
  const [shownRoots, writtenRoots] = [roots(final), roots(written)];
  const pairStory = (shownRoot: Root, writtenRoot: Root): void => {
    if (!shownRoots.has(rootKey(shownRoot)) || !writtenRoots.has(rootKey(writtenRoot))) return;
    const shown = storyItems(final, shownRoot);
    pairItems(shown, storyItems(written, writtenRoot)).forEach((place, at) => {
      if (!place) return;
      const { content, source, key, index } = shown[at]!;
      if (index === SECTION_BREAK) {
        // A section's own headers and footers are named by its break.
        for (const story of ['header', 'footer'] as const) {
          for (const kind of ['default', 'first', 'even']) {
            pairStory({ story, storyInstance: `section:${source.path[0]}:${kind}` },
              { story, storyInstance: `section:${place.source.path[0]}:${kind}` });
          }
        }
        return;
      }
      const own = result.get(key);
      // The end of a paragraph locates only a paragraph without runs.
      if (content.startsWith(PARAGRAPH_END) && own) return;
      const offset = place.index - index;
      const last = own?.at(-1);
      if (last?.key !== place.key || last.offset !== offset) {
        const block = written.blocks.resolve(place.source);
        const paragraphId = block.type === 'paragraph' ? block.paragraphId : undefined;
        const stretch: Stretch = Object.freeze({
          from: own ? index : 0, key: place.key, offset,
          source: Object.freeze({ ...place.source, path: Object.freeze([...place.source.path]) }),
          ...(paragraphId !== undefined ? { paragraphId } : {}),
        });
        if (own) own.push(stretch);
        else result.set(key, [stretch]);
      }
      const box = (of: Item): Root => ({
        story: 'textbox', storyInstance: `${of.source.story}:${of.source.storyInstance}:${of.source.path.join('.')}.${of.index}`,
      });
      if (content.startsWith('shape')) pairStory(box(shown[at]!), box(place));
    });
  };
  for (const root of shownRoots.values()) {
    // The others are paired through the shape or the section that owns them.
    if (root.story !== 'textbox' && !root.storyInstance.startsWith('section:')) pairStory(root, root);
  }
  return result;
}

/** What a location in a final view is in the document as written. */
export interface AuthoredLocation {
  readonly source: SourceRef;
  /** Set where a run was asked for. */
  readonly runIndex?: number;
  readonly paragraphId?: string;
}

/** The locations of one final view. */
export interface AuthoredLocations {
  /** Of run `runIndex` of a paragraph; without a run, of the last paragraph
   * whose content it has. */
  locate(source: SourceRef, runIndex?: number): AuthoredLocation;
  /** Of a block, or of a run where the path goes on to its index (the path of
   * a block is `[block]` or `[..., row, cell, block]`). */
  locatePath(source: SourceRef): SourceRef;
  /** The index that places review anchors, by the document's locations. */
  locateReview(index: ReviewProjectionIndex): ReviewProjectionIndex;
}

function locationsOf(stretches: Stretches, written: LayoutSourceStore): AuthoredLocations {
  const stretchOf = (key: string, runIndex = Infinity): Stretch | undefined => {
    const own = stretches.get(key);
    let at = (own?.length ?? 0) - 1;
    while (at > 0 && own![at]!.from > runIndex) at -= 1;
    return own?.[at];
  };
  const locate: AuthoredLocations['locate'] = (source, runIndex) => {
    const stretch = stretchOf(sourceKey(source), runIndex);
    return {
      source: stretch?.source ?? source,
      ...(runIndex !== undefined ? { runIndex: runIndex + (stretch?.offset ?? 0) } : {}),
      ...(stretch?.paragraphId !== undefined ? { paragraphId: stretch.paragraphId } : {}),
    };
  };
  /** The paragraphs of the document that have ended with the `completed` ones
   * of the final view. One that shows nothing there ends with the next of its
   * story that does, or at the story's end with the last. */
  const endedParagraphs = (completed: ReadonlySet<string>): ReadonlySet<string> => {
    const ended = new Map<string, boolean>();
    for (const [key, own] of stretches) {
      for (const stretch of own) ended.set(stretch.key, completed.has(key) && ended.get(stretch.key) !== false);
    }
    const result = new Set<string>();
    const { sources } = written.blocks;
    let story: string | undefined;
    let next: boolean | undefined;
    let last: string[] = [];
    for (let at = sources.length - 1; at >= 0; at -= 1) {
      const key = sourceKey(sources[at]!);
      if (rootKey(sources[at]!) !== story) [story, next, last] = [rootKey(sources[at]!), undefined, []];
      const own = ended.get(key);
      if (next === undefined && own) for (const later of last) result.add(later);
      next = own ?? next;
      if (next) result.add(key);
      else if (next === undefined) last.push(key);
    }
    return result;
  };
  /** `of`, by paragraph and run, with each run at its place. */
  const relocated = <Value>(
    of: ReadonlyMap<string, Iterable<readonly [number, Value]>>,
  ): Map<string, Map<number, Value>> => {
    const result = new Map<string, Map<number, Value>>();
    for (const [key, runs] of of) for (const [runIndex, value] of runs) {
      const stretch = stretchOf(key, runIndex);
      const place = stretch?.key ?? key;
      if (!result.has(place)) result.set(place, new Map());
      result.get(place)!.set(runIndex + (stretch?.offset ?? 0), value);
    }
    return result;
  };
  const relocatedRuns = (of: ReadonlyMap<string, ReadonlySet<number>>) => new Map([
    ...relocated(new Map([...of].map(([key, runs]) => [key, runs.entries()]))),
  ].map(([key, runs]) => [key, new Set(runs.keys())]));
  return {
    locate,
    locatePath(source) {
      const block = source.path.length % 3 === 1;
      const { source: place, runIndex } = block ? locate(source)
        : locate({ ...source, path: source.path.slice(0, -1) }, source.path.at(-1));
      return block ? place : { ...place, path: Object.freeze([...place.path, runIndex!]) };
    },
    locateReview(index) {
      const pages = new Map<string, Set<number>>();
      for (const [key, own] of index.sourcePages) {
        for (const { key: place } of stretches.get(key) ?? [{ key }]) {
          pages.set(place, new Set([...(pages.get(place) ?? []), ...own]));
        }
      }
      return Object.freeze({
        renderedRunIndex: relocatedRuns(index.renderedRunIndex),
        textRunIndex: relocatedRuns(index.textRunIndex),
        completedSourceKeys: endedParagraphs(index.completedSourceKeys),
        sourcePages: new Map([...pages].map(([key, own]) => [key, [...own].sort((left, right) => left - right)])),
        splitRuns: relocated(index.splitRuns),
      });
    },
  };
}

const locationsByFinalView = new WeakMap<LayoutSourceStore, AuthoredLocations>();

/** The locations of the final view store `final`; undefined for a store of the
 * document's own blocks, whose paths are the document's. */
export function authoredLocationsOf(final: LayoutSourceStore | undefined): AuthoredLocations | undefined {
  const written = final && markupViewSourceOf(final);
  if (!written) return undefined;
  const known = locationsByFinalView.get(final);
  if (known) return known;
  const locations = locationsOf(pairedStretches(final, written), written);
  locationsByFinalView.set(final, locations);
  return locations;
}

/** As above, for the view that `layout` was laid out from. */
export function authoredLocationsOfLayout(
  layout: DocumentLayout | DeepReadonly<DocumentLayout>,
): AuthoredLocations | undefined {
  return authoredLocationsOf(finalViewSourceOfLayout(layout));
}

/** `layout` as a layout of the final view store `final`. Its diagnostics name
 * the document as written, and the parser's, which are about the whole
 * document, come first as in the markup view. */
export function finalViewLayout(layout: DocumentLayout, final: LayoutSourceStore): DocumentLayout {
  const parsed = markupViewSourceOf(final)!.bodyLayoutInput.parserDiagnostics ?? [];
  const located = layout.diagnostics.length + parsed.length === 0 ? layout : Object.freeze({
    ...layout,
    diagnostics: Object.freeze([...parsed, ...layout.diagnostics.map((diagnostic) => (diagnostic.source
      ? Object.freeze({ ...diagnostic, source: authoredLocationsOf(final)!.locatePath(diagnostic.source) })
      : diagnostic))]),
  });
  markFinalViewLayout(located, final);
  return located;
}
