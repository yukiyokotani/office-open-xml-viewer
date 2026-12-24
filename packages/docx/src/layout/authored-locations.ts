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
 * mark moves runs to the next paragraph, a deleted row takes its runs away,
 * and of a deletion only a placeholder may be left; so the runs that are no
 * deletion pair up in order, from the end of each story, past the runs of the
 * removed rows.
 */

/** A run of a story, the end of a paragraph (its runs' number) or a section
 * break. */
interface Item {
  readonly content: string;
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
const PARAGRAPH_END = '\u0000end';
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
        items.push({ content: `${run.type}\u0000${run.type === 'text' ? run.text : ''}`, source, key, index });
      });
      paragraphId = block.paragraphId ?? '';
      items.push({ content: `${PARAGRAPH_END}${paragraphId}`, source, key, index: runs.length });
    } else if (block.type === 'table') {
      block.rows.forEach((row, rowIndex) => row.cells.forEach((cell, cellIndex) => {
        visit(cell.content as readonly LayoutStoryBlock[], [...source.path, rowIndex, cellIndex]);
      }));
    } else if (block.type === 'sectionBreak') {
      // Its paragraph tells it from the break of a section deleted as a whole.
      items.push({ content: `section\u0000${paragraphId}`, source, key: '', index: SECTION_BREAK });
    }
  });
  visit(store.blocks.storyRoot({ ...root, path: [] }), []);
  return items;
}

/** The item of `written` that each of `shown` is, or undefined. */
function pairItems(shown: readonly Item[], written: readonly Item[]): (Item | undefined)[] {
  const places = new Map<string, number[]>();
  const ends: number[] = [];
  const breaks: number[] = [];
  const alike = ({ content, index }: Item) => (index === SECTION_BREAK ? breaks
    : content.startsWith(PARAGRAPH_END) ? ends : undefined);
  written.forEach((item, index) => {
    const { content } = item;
    alike(item)?.push(index);
    const known = places.get(content);
    if (known) known.push(index);
    else places.set(content, [index]);
  });
  const pairs: (number | undefined)[] = new Array(shown.length);
  for (let index = shown.length - 1, before = written.length; index >= 0; index -= 1) {
    const { content } = shown[index]!;
    if (content === PARAGRAPH_END) continue;
    const known = places.get(content);
    while (known?.length && known.at(-1)! >= before) known.pop();
    const place = known?.pop();
    if (place !== undefined) pairs[index] = before = place;
  }
  // The final view has other paragraphs than the document (joined ones, and
  // one kept for a deletion that stood alone), so the end of a paragraph
  // without an id pairs nothing else: it takes the last one before the pair
  // that follows it. So does what else has no pair of its own id.
  for (let index = shown.length - 1, before = written.length; index >= 0; index -= 1) {
    const left = pairs[index] === undefined ? alike(shown[index]!) : undefined;
    if (left) {
      while (left.length > 0 && left.at(-1)! >= before) left.pop();
      pairs[index] = left.at(-1);
    }
    before = pairs[index] ?? before;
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
