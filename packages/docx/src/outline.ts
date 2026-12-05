import { firstPagesOfSources } from './layout/text-index.js';
import { sourceKey } from './layout/source-key.js';
import type { LayoutSourceStore, LayoutStoryBlock } from './layout/layout-source-store.js';
import type { DeepReadonly, DocumentLayout, LayoutServices, SourceRef } from './layout/types.js';
import { layoutOptionsForRender, type LayoutRenderSelectionInput } from './layout/options.js';
import { layoutSourceStoreOf, layoutVariantStoreOf } from './layout/runtime-state.js';
import type { DocxOutlineEntry } from './types.js';

type OutlineHeading = { level: number; text: string; paragraphId?: string; source: SourceRef };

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
      if (!('noteRef' in run && run.noteRef)) text += run.text;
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
  // The block of the last heading piece, so later pieces of the same split
  // paragraph join it.
  let lastPiece: { blocks: readonly LayoutStoryBlock[]; index: number } | undefined;
  // Same paths as layout-source-model-adapter's traversal: a body block by
  // its index, a cell block by [...tablePath, row, cell, index].
  const visit = (blocks: readonly LayoutStoryBlock[], prefix: readonly number[]): void => {
    blocks.forEach((block, index) => {
      const path = [...prefix, index];
      if (block.type === 'paragraph') {
        const level = block.outlineLevel;
        if (level === undefined || level < 0 || level > 8) return;
        const text = paragraphText(block.runs);
        if (text === '') return;
        // The parser splits a paragraph at a mid-paragraph page break
        // (§17.3.3.1) into pieces around a `pageBreak` block marked
        // `sameParagraphAsPrevious`; each piece keeps the paragraph's outline
        // level and w14:paraId, and together they are one heading.
        const previous = headings[headings.length - 1];
        const between = blocks[index - 1];
        if (
          previous !== undefined
          && lastPiece?.blocks === blocks
          && lastPiece.index === index - 2
          && between?.type === 'pageBreak'
          && between.sameParagraphAsPrevious === true
          && block.paragraphId !== undefined
          && previous.paragraphId === block.paragraphId
        ) {
          previous.text = `${previous.text} ${text}`;
          lastPiece = { blocks, index };
          return;
        }
        lastPiece = { blocks, index };
        headings.push({
          level: level + 1,
          text,
          ...(block.paragraphId !== undefined ? { paragraphId: block.paragraphId } : {}),
          source: Object.freeze({ story: 'body', storyInstance: 'body', path: Object.freeze(path) }),
        });
      } else if (block.type === 'table') {
        block.rows.forEach((row, rowIndex) => row.cells.forEach((cell, cellIndex) => {
          visit(cell.content as readonly LayoutStoryBlock[], [...path, rowIndex, cellIndex]);
        }));
      }
    });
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
  const keys = headings.map((heading) => sourceKey(heading.source));
  const pages = headings.length === 0
    ? new Map<string, number>()
    : firstPagesOfSources(layout as DocumentLayout, new Set(keys));
  const outline = Object.freeze(headings.map((heading, index) => {
    const pageIndex = pages.get(keys[index]!);
    return Object.freeze({
      ...heading,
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
  return documentOutline(source, store.layoutFor(layoutOptionsForRender(input)));
}
