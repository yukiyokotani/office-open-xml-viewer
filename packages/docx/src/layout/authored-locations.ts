import {
  finalViewPlacesOf,
  finalViewSourceOfLayout,
  markFinalViewLayout,
  markupViewSourceOf,
  type FinalViewRunPlace,
} from './final-view-source.js';
import type { LayoutSourceStore } from './layout-source-store.js';
import { sourceKey, sourceOfKey } from './source-key.js';
import type { DeepReadonly, DocumentLayout, LayoutDiagnostic, SourceRef } from './types.js';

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
 * The parser made both models from one source, so it knows where each
 * paragraph, run and section break was authored and sends the places that
 * differ (`origins.rs`). Nothing here compares content. What the parser names
 * no place for is in no other view, and the answer is that it has none. So is
 * the answer for a source that names no block: a lookup here never throws, as
 * a location only describes a layout that is already made.
 */

/** What a location in a final view is in the document as written. */
export interface AuthoredLocation {
  readonly source: SourceRef;
  /** The run, where one was asked for and the document has it. */
  readonly runIndex?: number;
  readonly paragraphId?: string;
}

/** The part of a run from UTF-16 offset `from` up to `to` (exclusive), which
 * is run `runIndex` of the paragraph `key` in the document. */
export interface AuthoredRunPart {
  readonly key: string;
  readonly runIndex: number;
  readonly from: number;
  readonly to: number;
}

/** The locations of one final view. */
export interface AuthoredLocations {
  /** Of run `runIndex` of a paragraph, at `offset` of its text; without a run,
   * of the last paragraph whose content it has, else of the paragraph whose
   * mark ends it. A run that the document has not is located as the paragraph
   * that holds it. `undefined` where the document has neither. */
  locate(source: SourceRef, runIndex?: number, offset?: number): AuthoredLocation | undefined;
  /** Of a block, of a row, or of a run where the path of a paragraph goes on
   * to its index (the path of a block is `[block]` or `[..., row, cell,
   * block]`). */
  locatePath(source: SourceRef): SourceRef | undefined;
  /** The authored runs that run `runIndex` of the paragraph `key` is made of,
   * in order: several where the parser joined their text. */
  partsOf(key: string, runIndex: number): readonly AuthoredRunPart[];
  /** The paragraphs of the document that have ended with the `completed` ones
   * of the final view. One that shows nothing there ends with the next of its
   * story that does, or at the story's end with the last. */
  endedParagraphs(completed: ReadonlySet<string>): ReadonlySet<string>;
}

type Story = Pick<SourceRef, 'story' | 'storyInstance'>;
const storyKey = ({ story, storyInstance }: Story) => `${story}:${storyInstance}`;

/** Length of the path of the block that `source` is or is in. */
const blockDepth = ({ path }: SourceRef) => path.length - ((path.length + 2) % 3);

interface ParagraphPlace {
  /** The paragraph that has its mark. */
  readonly own?: readonly number[];
  readonly runs: readonly FinalViewRunPlace[];
}

/** Index of the last of `runs` that starts at or before `offset` of `run`. */
function placeIndex(runs: readonly FinalViewRunPlace[], run: number, offset: number): number {
  let [low, high] = [0, runs.length];
  while (low < high) {
    const middle = (low + high) >> 1;
    const [from, at] = runs[middle]!;
    if (from < run || (from === run && at <= offset)) low = middle + 1;
    else high = middle;
  }
  return low - 1;
}

function locationsOf(final: LayoutSourceStore, written: LayoutSourceStore): AuthoredLocations {
  const { sections, stories, blocks } = finalViewPlacesOf(final)!;
  const sectionPlaces = new Map(sections);
  /** Only paragraphs at another place; the others keep their path. */
  const paragraphs = new Map<string, ParagraphPlace>();
  const renumberedStories = new Set<string>();
  for (const { paragraphs: own, ...story } of stories) {
    renumberedStories.add(storyKey(story));
    for (const [path, mark, runs] of own) {
      paragraphs.set(sourceKey({ ...story, path }), { ...(mark ? { own: mark } : {}), runs });
    }
  }
  const keptPlace = (paragraph: SourceRef): ParagraphPlace => {
    const [first, ...inner] = paragraph.path;
    const path = paragraph.story === 'body' ? [blocks.get(first!) ?? first!, ...inner] : paragraph.path;
    return { own: path, runs: [[0, 0, [path, 0]]] };
  };
  const placeOf = (paragraph: SourceRef) => paragraphs.get(sourceKey(paragraph)) ?? keptPlace(paragraph);

  const authoredStories = new Map<string, Story | undefined>();
  /** A section's headers and footers follow its break, the story of a text
   * box follows the box. */
  const authoredStory = ({ story, storyInstance }: Story): Story | undefined => {
    if (story === 'textbox') {
      const [first, last] = [storyInstance.indexOf(':'), storyInstance.lastIndexOf(':')];
      const path = storyInstance.slice(last + 1).split('.').map(Number);
      const host = placeInStore({
        story: storyInstance.slice(0, first) as SourceRef['story'],
        storyInstance: storyInstance.slice(first + 1, last),
        path: path.slice(0, -1),
      }, path.at(-1));
      return host?.runIndex === undefined ? undefined
        : { story, storyInstance: `${storyKey(host.source)}:${host.source.path.join('.')}.${host.runIndex}` };
    }
    const section = /^section:(\d+):(.*)$/.exec(storyInstance);
    if (!section || (story !== 'header' && story !== 'footer')) return { story, storyInstance };
    const index = Number(section[1]);
    return { story, storyInstance: `section:${sectionPlaces.get(index) ?? blocks.get(index) ?? index}:${section[2]}` };
  };
  const storyOf = (source: Story): Story | undefined => {
    const key = storyKey(source);
    if (!authoredStories.has(key)) authoredStories.set(key, authoredStory(source));
    return authoredStories.get(key);
  };
  /** As `locate`, with the run numbered as in the document's store. */
  const placeInStore = (
    source: SourceRef, runIndex?: number, offset = 0,
  ): { source: SourceRef; runIndex?: number } | undefined => {
    const story = storyOf(source);
    if (!story) return undefined;
    const { own, runs } = placeOf(source);
    const at = (path: readonly number[]): SourceRef => Object.freeze({ ...story, path: Object.freeze([...path]) });
    if (runIndex !== undefined) {
      const [from, , place] = runs[placeIndex(runs, runIndex, offset)] ?? [];
      if (place) return { source: at(place[0]), runIndex: place[1] + runIndex - from! };
    }
    let last = runs.length - 1;
    while (last >= 0 && !runs[last]![2]) last -= 1;
    const path = runs[last]?.[2]?.[0] ?? own;
    return path && { source: at(path) };
  };
  /** The store numbers the drawings that cannot be shown with the other runs
   * of a paragraph; the public model has no such runs (parser-model.ts). */
  const publicRunIndices = new Map<string, readonly (number | undefined)[] | undefined>();
  const publicRunIndex = (paragraph: SourceRef, runIndex: number): number | undefined => {
    const key = sourceKey(paragraph);
    if (!publicRunIndices.has(key)) {
      const block = written.blocks.find(paragraph);
      const runs = block?.type === 'paragraph' ? block.runs : [];
      let next = 0;
      publicRunIndices.set(key, runs.some(({ type }) => type === 'unavailableDrawing')
        ? runs.map(({ type }) => (type === 'unavailableDrawing' ? undefined : next++)) : undefined);
    }
    const known = publicRunIndices.get(key);
    return known ? known[runIndex] : runIndex;
  };
  const locate: AuthoredLocations['locate'] = (at, run, offset) => {
    const place = placeInStore(at, run, offset);
    if (!place) return undefined;
    const { source } = place;
    const block = written.blocks.find(source);
    const paragraphId = block?.type === 'paragraph' ? block.paragraphId : undefined;
    const runIndex = place.runIndex === undefined ? undefined : publicRunIndex(source, place.runIndex);
    return {
      source,
      ...(runIndex !== undefined ? { runIndex } : {}),
      ...(paragraphId !== undefined ? { paragraphId } : {}),
    };
  };
  /** Of the block or row `source` of a table: that of its first paragraph
   * that the document has. */
  const locateInTable = (source: SourceRef): SourceRef | undefined => {
    const depth = source.path.length;
    const visit = (path: readonly number[]): SourceRef | undefined => {
      const block = final.blocks.find({ ...source, path });
      if (block?.type !== 'table') return locate({ ...source, path })?.source;
      for (const [row, { cells }] of block.rows.entries()) {
        if (path.length < depth && row !== source.path[path.length]) continue;
        for (const [cell, { content }] of cells.entries()) for (const index of content.keys()) {
          const place = visit([...path, row, cell, index]);
          if (place) return place;
        }
      }
      return undefined;
    };
    const place = visit(source.path.slice(0, blockDepth(source)));
    return place && Object.freeze({ ...place, path: Object.freeze(place.path.slice(0, depth)) });
  };
  /** Each paragraph of the document that shows content in the final view, by
   * the final view's paragraphs that hold it. */
  let holders: Map<string, string[]> | undefined;
  const holdersOf = (): Map<string, string[]> => {
    if (holders) return holders;
    holders = new Map();
    for (const source of final.blocks.sources) {
      if (final.blocks.find(source)?.type !== 'paragraph') continue;
      const story = storyOf(source);
      if (!story) continue;
      const { own, runs } = placeOf(source);
      const keys = new Set([...runs.map(([, , place]) => place?.[0]), own]
        .flatMap((path) => (path ? [sourceKey({ ...story, path })] : [])));
      for (const key of keys) {
        const known = holders.get(key);
        if (known) known.push(sourceKey(source));
        else holders.set(key, [sourceKey(source)]);
      }
    }
    return holders;
  };
  const knownParts = new Map<string, readonly AuthoredRunPart[]>();
  const partsOf: AuthoredLocations['partsOf'] = (key, runIndex) => {
    const source = sourceOfKey(key);
    const story = storyOf(source);
    if (!story) return [];
    const { runs } = placeOf(source);
    const parts: AuthoredRunPart[] = [];
    for (let at = placeIndex(runs, runIndex, Infinity), to = Infinity; at >= 0; at -= 1) {
      const [run, offset, place] = runs[at]!;
      const from = run === runIndex ? offset : 0;
      const paragraph = place && { ...story, path: place[0] };
      const authored = paragraph ? publicRunIndex(paragraph, place[1] + runIndex - run) : undefined;
      if (paragraph && authored !== undefined) {
        parts.push({ key: sourceKey(paragraph), runIndex: authored, from, to });
      }
      if (from === 0) break;
      to = from;
    }
    return parts.reverse();
  };
  return {
    locate,
    locatePath(source) {
      const depth = blockDepth(source);
      const paragraph = { ...source, path: source.path.slice(0, depth) };
      const block = final.blocks.find(paragraph);
      if (!block) {
        // Content of a text box that is no block (a bookmark between its
        // paragraphs): its path counts the box's elements.
        const story = renumberedStories.has(storyKey(source)) ? undefined : storyOf(source);
        return story && Object.freeze({ ...story, path: source.path });
      }
      if (block.type === 'table') return locateInTable(source);
      if (depth === source.path.length) return locate(source)?.source;
      const place = locate(paragraph, source.path[depth]);
      return place?.runIndex === undefined ? place?.source
        : { ...place.source, path: Object.freeze([...place.source.path, place.runIndex]) };
    },
    partsOf(key, runIndex) {
      // Asked for by every fragment of the run.
      const run = `${key} ${runIndex}`;
      const known = knownParts.get(run) ?? partsOf(key, runIndex);
      knownParts.set(run, known);
      return known;
    },
    endedParagraphs(completed) {
      const known = holdersOf();
      const result = new Set<string>();
      const { sources } = written.blocks;
      let story: string | undefined;
      let next: boolean | undefined;
      let last: string[] = [];
      for (let at = sources.length - 1; at >= 0; at -= 1) {
        const key = sourceKey(sources[at]!);
        if (storyKey(sources[at]!) !== story) [story, next, last] = [storyKey(sources[at]!), undefined, []];
        const own = known.get(key)?.every((holder) => completed.has(holder));
        if (next === undefined && own) for (const later of last) result.add(later);
        next = own ?? next;
        if (next) result.add(key);
        else if (next === undefined) last.push(key);
      }
      return result;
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
  const locations = locationsOf(final, written);
  locationsByFinalView.set(final, locations);
  return locations;
}

/** As above, for the view that `layout` was laid out from. */
export function authoredLocationsOfLayout(
  layout: DocumentLayout | DeepReadonly<DocumentLayout>,
): AuthoredLocations | undefined {
  return authoredLocationsOf(finalViewSourceOfLayout(layout));
}

function locatedDiagnostic(
  { source: _own, ...diagnostic }: LayoutDiagnostic,
  source: SourceRef | undefined,
): LayoutDiagnostic {
  return Object.freeze({ ...diagnostic, ...(source ? { source } : {}) });
}

/** `layout` as a layout of the final view store `final`. Its diagnostics name
 * the document as written, and the parser's, which are about the whole
 * document, come first as in the markup view. */
export function finalViewLayout(layout: DocumentLayout, final: LayoutSourceStore): DocumentLayout {
  const parsed = markupViewSourceOf(final)!.bodyLayoutInput.parserDiagnostics ?? [];
  const located = layout.diagnostics.length + parsed.length === 0 ? layout : Object.freeze({
    ...layout,
    diagnostics: Object.freeze([...parsed, ...layout.diagnostics.map((diagnostic) => (diagnostic.source
      ? locatedDiagnostic(diagnostic, authoredLocationsOf(final)!.locatePath(diagnostic.source))
      : diagnostic))]),
  });
  markFinalViewLayout(located, final);
  return located;
}
