import { firstPagesOfSources } from './layout/text-index.js';
import { sourceKey } from './layout/source-key.js';
import { authoredLocationsOf } from './layout/authored-locations.js';
import { finalViewSourceOfLayout } from './layout/final-view-source.js';
import type { LayoutSourceStore, LayoutStoryBlock } from './layout/layout-source-store.js';
import type { DeepReadonly, DocumentLayout, LayoutServices, SourceRef } from './layout/types.js';
import { layoutOptionsForRender, type LayoutRenderSelectionInput } from './layout/options.js';
import { layoutSourceStoreOf, layoutVariantStoreOf } from './layout/runtime-state.js';
import type { DocxOutlineEntry } from './types.js';

type OutlineHeading = {
  level: number;
  text: string;
  paragraphId?: string;
  source: SourceRef;
  /** It follows another heading on its line, so `source` is that one's. */
  runsOn?: true;
  /** Every paragraph piece of the heading's source paragraph, for its page. */
  pieces: readonly SourceRef[];
};

/** One paragraph of a line with style separators (parser: HeadingPart). */
type HeadingPart = Readonly<{ end: number; level?: number; paragraphId?: string }>;

/** Headings depend only on the sealed source; pages on the layout. Both are
 * immutable per document / per publication, so each is computed once. */
const HEADINGS_BY_SOURCE = new WeakMap<LayoutSourceStore, readonly OutlineHeading[]>();
const OUTLINE_BY_LAYOUT = new WeakMap<object, readonly DocxOutlineEntry[]>();

/** Final-state plain text of a heading paragraph, the same reading
 * `noteText` uses: text runs (not the note-reference marker) and the cached
 * result of fields. §17.13.5 deletions and move sources are not part of the
 * final document. */
function paragraphText(runs: Extract<LayoutStoryBlock, { type: 'paragraph' }>['runs']): string {
  let text = '';
  for (const run of runs) {
    const kind = 'revision' in run ? run.revision?.kind : undefined;
    if (kind === 'deletion' || kind === 'moveFrom') continue;
    if (run.type === 'text') {
      // The label of an OpenDocument list is a run of its paragraph; a Word
      // list's is not. Neither belongs to the heading's text.
      if (!('noteRef' in run && run.noteRef) && !('listLabel' in run && run.listLabel)) text += run.text;
    } else if (run.type === 'field') {
      text += run.fallbackText;
    } else if (run.type === 'break' || run.type === 'ptab') {
      text += ' ';
    }
  }
  return text.replace(/\s+/g, ' ').trim();
}

function collectHeadings(source: LayoutSourceStore): readonly OutlineHeading[] {
  const cached = HEADINGS_BY_SOURCE.get(source);
  if (cached) return cached;
  const headings: OutlineHeading[] = [];
  // Same paths as layout-source-model-adapter's traversal: a body block by
  // its index, a cell block by [...tablePath, row, cell, index].
  const visit = (blocks: readonly LayoutStoryBlock[], prefix: readonly number[]): void => {
    // The parser splits an authored paragraph at a page or column break
    // (§17.3.3.1) into paragraph pieces around body-level breaks, and marks
    // every piece after the first `continuesParagraph`. The pieces of one
    // source paragraph are one heading: its level and id are the first
    // piece's (every piece carries the same), its text joins theirs.
    let open: { level: number | undefined; paragraphId?: string; runsOn?: true; texts: string[]; pieces: SourceRef[] } | undefined;
    const close = (): void => {
      if (!open) return;
      const { level, paragraphId, runsOn, texts, pieces } = open;
      open = undefined;
      if (level === undefined || level < 0 || level > 8) return;
      const text = texts.join(' ').replace(/\s+/g, ' ').trim();
      if (text === '') return;
      headings.push({
        level: level + 1,
        text,
        ...(paragraphId !== undefined ? { paragraphId } : {}),
        ...(runsOn ? { runsOn } : {}),
        source: pieces[0]!,
        pieces,
      });
    };
    blocks.forEach((block, index) => {
      const path = [...prefix, index];
      if (block.type === 'paragraph') {
        const piece = Object.freeze({ story: 'body', storyInstance: 'body', path: Object.freeze(path) }) as SourceRef;
        // The paragraphs of a line with style separators (§17.3.2.36) are
        // each a heading or none. What follows a page break inside such a
        // line is left out.
        const { __headingParts: parts } = block as { __headingParts?: readonly HeadingPart[] };
        if (block.continuesParagraph === true && (open || parts)) {
          if (open && !parts) {
            open.texts.push(paragraphText(block.runs));
            open.pieces.push(piece);
          }
          return;
        }
        close();
        const headings = parts ?? [{ end: undefined, level: block.outlineLevel, paragraphId: block.paragraphId }];
        headings.forEach(({ end, level, paragraphId }, at) => {
          close();
          open = {
            level,
            ...(paragraphId !== undefined ? { paragraphId } : {}),
            ...(at > 0 ? { runsOn: true } : {}),
            texts: [paragraphText(block.runs.slice(at > 0 ? parts![at - 1]!.end : 0, end))],
            pieces: [piece],
          };
        });
      } else if (block.type === 'table') {
        close();
        block.rows.forEach((row, rowIndex) => row.cells.forEach((cell, cellIndex) => {
          visit(cell.content as readonly LayoutStoryBlock[], [...path, rowIndex, cellIndex]);
        }));
      }
      // Body-level page and column breaks sit between the pieces of a split
      // paragraph and leave it open.
    });
    close();
  };
  visit(source.blocks.body, []);
  const frozen = Object.freeze(headings);
  HEADINGS_BY_SOURCE.set(source, frozen);
  return frozen;
}

/** The body heading outline of `source`, with each heading's first page in
 * `layout`. Shared by main mode and the render worker so both answer alike. */
export function documentOutline(
  source: LayoutSourceStore,
  layout: DocumentLayout | DeepReadonly<DocumentLayout>,
): readonly DocxOutlineEntry[] {
  const cached = OUTLINE_BY_LAYOUT.get(layout);
  if (cached) return cached;
  const headings = collectHeadings(source);
  const keys = headings.map((heading) => heading.pieces.map(sourceKey));
  const pages = headings.length === 0
    ? new Map<string, number>()
    : firstPagesOfSources(layout as DocumentLayout, new Set(keys.flat()));
  const locations = authoredLocationsOf(source);
  const outline = Object.freeze(headings.map((heading, index) => {
    // The page the heading begins on: the first page holding any of its pieces.
    let pageIndex: number | undefined;
    for (const key of keys[index]!) {
      const page = pages.get(key);
      if (page !== undefined && (pageIndex === undefined || page < pageIndex)) pageIndex = page;
    }
    const { source: place, paragraphId: located } = locations?.locate(heading.pieces[0]!) ?? heading;
    const paragraphId = heading.runsOn ? heading.paragraphId : located;
    return Object.freeze({
      level: heading.level,
      text: heading.text,
      ...(paragraphId !== undefined ? { paragraphId } : {}),
      source: place,
      ...(pageIndex !== undefined ? { pageIndex } : {}),
    }) as DocxOutlineEntry;
  }));
  OUTLINE_BY_LAYOUT.set(layout, outline);
  return outline;
}

/** The outline of the layout variant `input` selects, the same keyed variant
 * paint and `textRunsForSelectedPage` select. */
export function documentOutlineForView(
  services: LayoutServices,
  input: LayoutRenderSelectionInput,
): readonly DocxOutlineEntry[] {
  const source = layoutSourceStoreOf(services);
  const store = layoutVariantStoreOf(services);
  if (!source || !store) throw new Error('Document layout services are not initialized');
  const layout = store.layoutFor(layoutOptionsForRender(input));
  return documentOutline(finalViewSourceOfLayout(layout) ?? source, layout);
}
