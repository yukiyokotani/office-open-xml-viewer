import { recordFinalViewUsages } from './document-content.js';
import { buildDocxCompatProfile } from './layout/compat-profile.js';
import { attachFinalViewSource, type FinalViewPlaces, type FinalViewRunPlace } from './layout/final-view-source.js';
import type { DocParagraph, DocRun, DocxDocumentModel, HeadersFooters } from './types.js';
import { docxRenderedFontFamilies } from './document-content.js';
import { docxScriptCjkLanguage } from './font-plan.js';
import { resolveDocumentLayoutSettings } from './layout-context.js';
import { getDefaultFontSize } from './line-layout.js';
import { docDefaultFontSizePt } from './layout/measurement-environment.js';
import {
  normalizeInternalDocumentModel,
  normalizeOwnedInternalDocumentModel,
  paragraphsOfMarkupOnly,
  noteShapeHostRuns,
  documentTypographySettingsInput,
  paragraphAcquisitionInput,
  reservedNoteSeparatorParagraphAcquisitionInput,
  selectedNoteSeparatorParagraphAcquisitionInput,
  tableSourceAcquisitionInput,
  documentPageBackgroundStory,
  documentPageObjects,
  producerDocumentSettings,
  runsProjectWithoutSource,
  type InternalDocParagraph,
  type InternalShapeRun,
  type RetainedParagraphInput,
  type NormalizedDocumentInput,
} from './parser-model.js';
import type { BodyAcquisitionInputProjections } from './layout/acquisition-input-projections.js';
import { pageObjectStorySource } from './layout/body-layout-input.js';
import type { ParagraphLayoutSource } from './layout/text.js';
import { pageBackgroundStorySource } from './layout/page-background.js';
import type {
  BodyLayoutInput,
  ReservedNoteSeparatorRolesInput,
  SelectedNoteContinuationNoticeInput,
  SelectedNoteSeparatorDefinitionsInput,
} from './layout/body-layout-input.js';
import { normalizeReservedNoteSeparators } from './layout/reserved-note-separators.js';
import {
  normalizeSelectedNoteSeparators,
  selectedContinuationNoticeSource,
  selectedNoteSeparatorSource,
} from './layout/selected-note-separators.js';
import {
  sealLayoutSourceStore,
  type LayoutSourceStore,
  type LayoutParagraphAcquisitionFact,
  type LayoutParagraphBlock,
  type LayoutStoryBlock,
  type LayoutStoryNote,
  type LayoutTableBlock,
  type LayoutTableAcquisitionFact,
} from './layout/layout-source-store.js';
import { paginatedFlowHasPaginationDependentFields } from './layout/pagination-fields.js';
import { hasReferenceField } from './layout/reference-fields.js';
import { deepFreezePlainData } from './layout/plain-data.js';
import { projectDocumentSnapshotResources } from './layout/production-paint-resources.js';
import { sourceKey } from './layout/source-key.js';
import type { BodyElement, DocNote } from './types.js';
import type { SourceRef } from './layout/types.js';
import { documentRenderCapabilities, type DocumentRenderCapabilities } from './vertical-render-capability.js';
import {
  paragraphFactsNameRunLanguage,
  runNamesLanguage,
  shapeInputNamesLanguage,
  shapeInputsNameRunLanguage,
} from './run-language-capability.js';
import { defaultSectionGeometry } from './layout/context.js';

/** The public compatibility model and the sealed layout source are separate
 * ownership graphs that must not alias, so mutating the public model does not
 * reach the sealed source. Caller-owned input is canonicalized block by block
 * (each table is cloned on its own) rather than by one whole-document clone;
 * exclusively owned input is consumed in place. */
export interface LayoutSourceModelAdapter {
  /** Stable public compatibility model, intentionally outside the source graph. */
  readonly document: DocxDocumentModel;
  readonly source: LayoutSourceStore;
}

/** The final view as the parser sends it (`final_view.rs`): its document
 * without blocks, and its blocks in order, either its own or `count` blocks of
 * the markup view from `start` on. */
export interface FinalViewModel {
  readonly document: DocxDocumentModel;
  readonly blocks: readonly FinalViewBlocks[];
  /** Absent where every paragraph is at the same path in the markup view. */
  readonly places?: FinalViewPlaces;
}

export type FinalViewBlocks =
  | { readonly body: BodyElement[] }
  | { readonly start: number; readonly count: number };

/** A block of the markup view for a second store to consume. Runs that no
 * consumer changes stay shared; the rest is detached. */
function detachedBlock(element: BodyElement): BodyElement {
  if (element.type === 'paragraph') {
    return runsProjectWithoutSource(element.runs) ? { ...element } : structuredClone(element);
  }
  if (element.type !== 'table') return structuredClone(element);
  const table = structuredClone({
    ...element,
    rows: element.rows.map((row) => ({
      ...row, cells: row.cells.map((cell) => ({ ...cell, content: [] as typeof cell.content })),
    })),
  });
  table.rows.forEach((row, rowIndex) => row.cells.forEach((cell, cellIndex) => {
    const content = element.rows[rowIndex]!.cells[cellIndex]!.content as BodyElement[];
    cell.content = content.map(detachedBlock) as typeof cell.content;
  }));
  return table;
}

interface OwnedFinalView {
  readonly document: DocxDocumentModel;
  /** Index in the markup view's body of each block taken from there. */
  readonly markupIndices: ReadonlyMap<number, number>;
  readonly places: FinalViewPlaces;
  /** Lengths of the two bodies as sent. */
  readonly hostIndices: readonly [final: number, markup: number];
}

/** The places with those of the paragraph that layout appends to each body
 * for the shapes of the notes it references (parser-model.ts). */
function withNoteShapePlaces(
  { sections, stories, noteShapes = [] }: FinalViewPlaces,
  final: DocxDocumentModel,
  markup: DocxDocumentModel,
): FinalViewPlaces {
  const hosted = noteShapeHostRuns(final);
  if (hosted.length === 0) return { sections, stories };
  const [finalHost, markupHost] = [final.body.length, markup.body.length];
  const markupRuns = new Map(noteShapeHostRuns(markup).map(({ note, first }) => [note, first]));
  const moved = new Map(noteShapes.map(([note, run, place]) => [`${note} ${run}`, place]));
  const firstRuns = new Map(hosted.map(({ note, first }) => [note, first]));
  const runs = hosted.flatMap(({ note, first, count }) => Array.from({ length: count }, (_, run): FinalViewRunPlace => {
    const place = moved.has(`${note} ${run}`) ? moved.get(`${note} ${run}`)! : run;
    const start = markupRuns.get(note);
    return [first + run, 0, place === null || start === undefined ? null : [[markupHost], start + place]];
  }));
  return {
    sections,
    stories: [
      { story: 'body', storyInstance: 'body', paragraphs: [[[finalHost], [markupHost], runs]] },
      // A box among the shapes is named after its note until its host is known.
      ...stories.map((story) => ({
        ...story,
        storyInstance: story.storyInstance.replace(/noteShapes:(\w+:[^:]*):\.(\d+)/, (_, note: string, run: string) =>
          `body:body:${finalHost}.${(firstRuns.get(note) ?? 0) + Number(run)}`),
      })),
    ],
  };
}

/** Give the final view its body. `markup` is still as parsed. */
function ownedFinalView(finalView: FinalViewModel, markup: DocxDocumentModel): OwnedFinalView {
  const markupBody = markup.body;
  const body: BodyElement[] = [];
  const markupIndices = new Map<number, number>();
  for (const blocks of finalView.blocks) {
    if ('body' in blocks) {
      for (const element of blocks.body) body.push(element);
      continue;
    }
    for (let index = blocks.start; index < blocks.start + blocks.count; index += 1) {
      markupIndices.set(body.length, index);
      body.push(detachedBlock(markupBody[index]!));
    }
  }
  const document = { ...finalView.document, body };
  return {
    document,
    markupIndices,
    hostIndices: [body.length, markupBody.length],
    places: withNoteShapePlaces(finalView.places ?? { sections: [], stories: [] }, document, markup),
  };
}

/** Record which blocks of the graph that becomes the markup view's store the
 * final view does not share. */
function recordMarkupOnly({ body }: DocxDocumentModel, final: OwnedFinalView | undefined): void {
  if (!final) return;
  const shared = new Set(final.markupIndices.values());
  body.forEach((element, index) => { if (!shared.has(index)) paragraphsOfMarkupOnly.add(element); });
}

/** Pair the store of the final view with the markup view's. */
function attachOwnedFinalView(
  markup: LayoutSourceStore,
  { document, markupIndices, places, hostIndices }: OwnedFinalView,
): void {
  const retainedInput: RetainedParagraphInput = ({ story, storyInstance, path }) => {
    const index = story === 'body' ? markupIndices.get(path[0]!) : undefined;
    if (index === undefined) return undefined;
    const block = markup.blocks.resolve({ story, storyInstance, path: [index, ...path.slice(1)] });
    return block.type === 'paragraph' ? block as unknown as ReturnType<RetainedParagraphInput> : undefined;
  };
  attachFinalViewSource(markup, sealedOwnedModel(document, retainedInput), {
    ...places,
    blocks: new Map([...markupIndices, hostIndices]),
  });
}

const adapters = new WeakMap<object, LayoutSourceModelAdapter>();

function compatibleDocumentModel(input: DocxDocumentModel): DocxDocumentModel {
  const defaults = defaultSectionGeometry();
  const authored = input.section ?? {} as DocxDocumentModel['section'];
  const finiteOrDefault = (value: number | undefined, fallback: number): number => (
    Number.isFinite(value) ? value as number : fallback
  );
  const parts = (value: HeadersFooters | undefined): HeadersFooters => ({
    default: value?.default ?? null,
    first: value?.first ?? null,
    even: value?.even ?? null,
  });
  return {
    ...input,
    body: input.body ?? [],
    section: {
      ...defaults,
      ...authored,
      pageWidth: finiteOrDefault(authored.pageWidth, defaults.pageWidth),
      pageHeight: finiteOrDefault(authored.pageHeight, defaults.pageHeight),
      marginTop: finiteOrDefault(authored.marginTop, defaults.marginTop),
      marginRight: finiteOrDefault(authored.marginRight, defaults.marginRight),
      marginBottom: finiteOrDefault(authored.marginBottom, defaults.marginBottom),
      marginLeft: finiteOrDefault(authored.marginLeft, defaults.marginLeft),
      headerDistance: finiteOrDefault(authored.headerDistance, defaults.headerDistance),
      footerDistance: finiteOrDefault(authored.footerDistance, defaults.footerDistance),
    },
    headers: parts(input.headers),
    footers: parts(input.footers),
  };
}

function forEachPart(
  parts: HeadersFooters | undefined,
  story: 'header' | 'footer',
  instancePrefix: string | null,
  visit: (body: BodyElement[], source: SourceRef) => void,
): void {
  if (!parts) return;
  for (const kind of ['default', 'first', 'even'] as const) {
    const part = parts[kind];
    if (!part) continue;
    visit(part.body, {
      story,
      storyInstance: instancePrefix === null ? kind : `${instancePrefix}:${kind}`,
      path: [],
    });
  }
}

/** A producer's page-object stories (header-class page stories). */
function forEachPageObject(
  document: DocxDocumentModel,
  visit: (body: BodyElement[], source: SourceRef) => void,
): void {
  documentPageObjects(document).forEach((object, ordinal) => {
    visit(object.body, { ...pageObjectStorySource(ordinal), path: [] });
  });
  // The §17.2.1 background drawing story is another header-class page story.
  const background = documentPageBackgroundStory(document);
  if (background.length > 0) visit(background, { ...pageBackgroundStorySource(), path: [] });
}

function traverseParagraphSources(
  document: DocxDocumentModel,
  projections: BodyAcquisitionInputProjections,
  retain: (
    paragraph: DocParagraph,
    source: SourceRef,
    input: ReturnType<BodyAcquisitionInputProjections['paragraphAcquisitionInput']>,
  ) => BodyElement | void,
  retainTable: (table: Extract<BodyElement, { type: 'table' }>, source: SourceRef) => void = () => {},
  retainStory: (body: BodyElement[], source: SourceRef) => void = () => {},
): void {
  const visitBody = (body: BodyElement[], root: SourceRef, prefix: number[] = []): void => {
    body.forEach((element, elementIndex) => {
      const path = [...prefix, elementIndex];
      if (element.type === 'paragraph') {
        const paragraphSource: SourceRef = { ...root, path };
        const retained = projections.paragraphAcquisitionInput(element, paragraphSource);
        const replacement = retain(element, paragraphSource, retained);
        if (replacement) body[elementIndex] = replacement;

        // Authored acquisition indices include unavailable drawings omitted from
        // the public run union. Advance public identity only for retained runs so
        // text-box story identities remain aligned with parser acquisition.
        let publicRunIndex = 0;
        const visitTextBox = (publicRun: DocRun | undefined, authoredRunIndex: number): void => {
          if (publicRun?.type !== 'shape') return;
          const content = (publicRun as InternalShapeRun).textBoxContent;
          if (!content) return;
          const textBoxRoot: SourceRef = {
            story: 'textbox',
            storyInstance: `${root.story}:${root.storyInstance}:${path.join('.')}.${authoredRunIndex}`,
            path: [],
          };
          retainStory(content as BodyElement[], textBoxRoot);
          visitBody(content as BodyElement[], textBoxRoot);
        };
        retained.runs.forEach((run, authoredRunIndex) => {
          if (run.type === 'unavailableDrawing') return;
          const publicRun = element.runs[publicRunIndex++] as DocRun | undefined;
          if (run.type === 'shape') visitTextBox(publicRun, authoredRunIndex);
        });
        // Note shapes the paragraph carries, numbered after its runs.
        (element as InternalDocParagraph).__carriedAnchorRuns?.forEach((run, index) => {
          visitTextBox(run, retained.runs.length + index);
        });
      } else if (element.type === 'table') {
        retainTable(element, { ...root, path });
        element.rows.forEach((row, rowIndex) => row.cells.forEach((cell, cellIndex) => {
          visitBody(cell.content as BodyElement[], root, [...path, rowIndex, cellIndex]);
        }));
      } else if (element.type === 'sectionBreak') {
        forEachPart(element.headers, 'header', `section:${elementIndex}`, visitBody);
        forEachPart(element.footers, 'footer', `section:${elementIndex}`, visitBody);
      }
    });
  };
  visitBody(document.body, { story: 'body', storyInstance: 'body', path: [] });
  forEachPart(document.headers, 'header', null, visitBody);
  forEachPart(document.footers, 'footer', null, visitBody);
  forEachPageObject(document, visitBody);
  for (const note of document.footnotes ?? []) {
    visitBody(note.content, { story: 'footnote', storyInstance: note.id, path: [] });
  }
  for (const note of document.endnotes ?? []) {
    visitBody(note.content, { story: 'endnote', storyInstance: note.id, path: [] });
  }
}

function storyEntries(document: DocxDocumentModel): { source: SourceRef; body: BodyElement[] }[] {
  const entries: { source: SourceRef; body: BodyElement[] }[] = [];
  const add = (body: BodyElement[], source: SourceRef): void => { entries.push({ source, body }); };
  forEachPart(document.headers, 'header', null, add);
  forEachPart(document.footers, 'footer', null, add);
  forEachPageObject(document, add);
  document.body.forEach((element, elementIndex) => {
    if (element.type !== 'sectionBreak') return;
    forEachPart(element.headers, 'header', `section:${elementIndex}`, add);
    forEachPart(element.footers, 'footer', `section:${elementIndex}`, add);
  });
  return entries;
}

function storyBodies(document: DocxDocumentModel): BodyElement[][] {
  return storyEntries(document).map(({ body }) => body);
}

function frozenNotes(notes: DocNote[] | undefined): readonly DocNote[] {
  return notes ?? Object.freeze([]);
}

function canonicalLayoutBody(
  body: readonly BodyElement[],
  root: SourceRef,
  paragraphInputs: ReadonlyMap<string, ReturnType<BodyAcquisitionInputProjections['paragraphAcquisitionInput']>>,
  prefix: number[] = [],
): LayoutStoryBlock[] {
  const canonicalParts = (
    parts: HeadersFooters | undefined,
    story: 'header' | 'footer',
    instancePrefix: string,
  ): HeadersFooters | undefined => {
    if (!parts) return parts;
    return Object.fromEntries((['default', 'first', 'even'] as const).map((kind) => {
      const part = parts[kind];
      return [kind, !part ? null : {
        ...structuredClone(Object.fromEntries(
          Object.entries(part).filter(([key]) => key !== 'body'),
        )),
        body: canonicalLayoutBody(part.body, {
          story, storyInstance: `${instancePrefix}:${kind}`, path: [],
        }, paragraphInputs),
      }];
    })) as unknown as HeadersFooters;
  };
  return body.map((element, elementIndex): LayoutStoryBlock => {
    const path = [...prefix, elementIndex];
    if (element.type === 'paragraph') {
      const retained = paragraphInputs.get(sourceKey({ ...root, path }));
      if (!retained) throw new Error(`Missing canonical paragraph source: ${sourceKey({ ...root, path })}`);
      return retained as LayoutParagraphBlock;
    }
    if (element.type === 'table') {
      // Detach one bounded logical table at a time. This replaces the former
      // whole-document structuredClone while preserving the store's strict
      // non-aliasing contract with the mutable compatibility model.
      const detached = structuredClone(element);
      const { __tableLayout: _tableLayout, ...table } = detached as typeof detached & { __tableLayout?: unknown };
      return {
      ...table,
      rows: detached.rows.map((row, rowIndex) => {
        const { __tableRowLayout: _rowLayout, ...retainedRow } = row as typeof row & { __tableRowLayout?: unknown };
        return {
        ...retainedRow,
        cells: row.cells.map((cell, cellIndex) => {
          const { __tableCellLayout: _cellLayout, ...retainedCell } = cell as typeof cell & { __tableCellLayout?: unknown };
          return {
          ...retainedCell,
          content: canonicalLayoutBody(
            cell.content as BodyElement[], root, paragraphInputs,
            [...path, rowIndex, cellIndex],
          ),
        };
        }),
      };
      }),
    } as unknown as LayoutTableBlock;
    }
    if (element.type === 'pageBreak') {
      const { __pageBreakBefore: _pageBreakBefore, ...pageBreak } = element as typeof element & {
        __pageBreakBefore?: unknown;
      };
      return structuredClone(pageBreak) as unknown as LayoutStoryBlock;
    }
    if (element.type !== 'sectionBreak') return structuredClone(element);
    const {
      __sectionPlacement: _sectionPlacement,
      headers: _headers,
      footers: _footers,
      ...sectionBreak
    } = element as typeof element & { __sectionPlacement?: unknown };
    return {
      ...structuredClone(sectionBreak),
      headers: canonicalParts(element.headers, 'header', `section:${elementIndex}`),
      footers: canonicalParts(element.footers, 'footer', `section:${elementIndex}`),
    } as unknown as LayoutStoryBlock;
  });
}

function canonicalSection(
  section: DocxDocumentModel['section'],
): DocxDocumentModel['section'] {
  const { __sectionPlacement: _sectionPlacement, ...retained } = section as typeof section & {
    __sectionPlacement?: unknown;
  };
  return structuredClone(retained);
}

function canonicalOwnedSection(
  section: DocxDocumentModel['section'],
): DocxDocumentModel['section'] {
  const retained = section as typeof section & {
    __sectionPlacement?: unknown;
  };
  delete retained.__sectionPlacement;
  return retained;
}

function canonicalFinalParts(
  parts: HeadersFooters,
  story: 'header' | 'footer',
  paragraphInputs: ReadonlyMap<string, ReturnType<BodyAcquisitionInputProjections['paragraphAcquisitionInput']>>,
): HeadersFooters {
  return Object.fromEntries((['default', 'first', 'even'] as const).map((kind) => {
    const part = parts[kind];
    return [kind, !part ? null : {
      ...structuredClone(Object.fromEntries(
        Object.entries(part).filter(([key]) => key !== 'body'),
      )),
      body: canonicalLayoutBody(part.body, { story, storyInstance: kind, path: [] }, paragraphInputs),
    }];
  })) as unknown as HeadersFooters;
}

/** Canonicalize a builder-owned body by replacing one logical block at a time.
 * Unlike `canonicalLayoutBody`, this path does not need to detach from the
 * mutable compatibility model: the stream builder already established a
 * separate ownership graph while each bounded wire unit was live. */
function canonicalOwnedLayoutBody(
  body: readonly BodyElement[],
  root: SourceRef,
  paragraphInputs: ReadonlyMap<string, ReturnType<BodyAcquisitionInputProjections['paragraphAcquisitionInput']>>,
  prefix: number[] = [],
): LayoutStoryBlock[] {
  const canonicalParts = (
    parts: HeadersFooters | undefined,
    story: 'header' | 'footer',
    instancePrefix: string,
  ): HeadersFooters | undefined => {
    if (!parts) return parts;
    for (const kind of ['default', 'first', 'even'] as const) {
      const part = parts[kind];
      if (!part) continue;
      part.body = canonicalOwnedLayoutBody(part.body, {
        story, storyInstance: `${instancePrefix}:${kind}`, path: [],
      }, paragraphInputs) as BodyElement[];
    }
    return parts;
  };
  // The stream builder owns this array exclusively. Reuse it as the canonical
  // repository and replace each slot immediately, so the previous node becomes
  // collectible before the next logical block is converted. A table can still
  // require one table-sized transient while its nested arrays are projected,
  // but there is no third document-sized body graph or body-index array.
  const retainedBody = body as Array<BodyElement | LayoutStoryBlock>;
  for (let elementIndex = 0; elementIndex < retainedBody.length; elementIndex += 1) {
    const element = retainedBody[elementIndex] as BodyElement;
    const path = [...prefix, elementIndex];
    if (element.type === 'paragraph') {
      const retained = paragraphInputs.get(sourceKey({ ...root, path }));
      if (!retained) throw new Error(`Missing canonical paragraph source: ${sourceKey({ ...root, path })}`);
      retainedBody[elementIndex] = retained as LayoutParagraphBlock;
      continue;
    }
    if (element.type === 'table') {
      const table = element as typeof element & {
        __tableLayout?: unknown;
      };
      delete table.__tableLayout;
      table.rows.forEach((row, rowIndex) => {
        const retainedRow = row as typeof row & {
            __tableRowLayout?: unknown;
        };
        delete retainedRow.__tableRowLayout;
        retainedRow.cells.forEach((cell, cellIndex) => {
          const retainedCell = cell as typeof cell & {
                __tableCellLayout?: unknown;
          };
          delete retainedCell.__tableCellLayout;
          retainedCell.content = canonicalOwnedLayoutBody(
            retainedCell.content as BodyElement[], root, paragraphInputs,
            [...path, rowIndex, cellIndex],
          ) as typeof retainedCell.content;
        });
      });
      retainedBody[elementIndex] = table;
      continue;
    }
    if (element.type === 'pageBreak') {
      delete (element as typeof element & { __pageBreakBefore?: unknown }).__pageBreakBefore;
      continue;
    }
    if (element.type !== 'sectionBreak') continue;
    const sectionBreak = element as typeof element & { __sectionPlacement?: unknown };
    delete sectionBreak.__sectionPlacement;
    sectionBreak.headers = canonicalParts(
      sectionBreak.headers, 'header', `section:${elementIndex}`,
    );
    sectionBreak.footers = canonicalParts(
      sectionBreak.footers, 'footer', `section:${elementIndex}`,
    );
  }
  return retainedBody as LayoutStoryBlock[];
}

function canonicalOwnedFinalParts(
  parts: HeadersFooters,
  story: 'header' | 'footer',
  paragraphInputs: ReadonlyMap<string, ReturnType<BodyAcquisitionInputProjections['paragraphAcquisitionInput']>>,
): HeadersFooters {
  for (const kind of ['default', 'first', 'even'] as const) {
    const part = parts[kind];
    if (!part) continue;
    part.body = canonicalOwnedLayoutBody(
      part.body, { story, storyInstance: kind, path: [] }, paragraphInputs,
    ) as BodyElement[];
  }
  return parts;
}

/** The sealed layout input keeps canonical separator definitions only; the
 * raw parser-boundary wire (reserved stories, DOCX story paragraphs) never
 * reaches layout. */
function withCanonicalNoteSeparators(
  input: BodyLayoutInput,
  roles: ReservedNoteSeparatorRolesInput | undefined,
  stories: SelectedNoteSeparatorDefinitionsInput | undefined,
  endnoteStories: SelectedNoteSeparatorDefinitionsInput | undefined,
  continuationNotice: SelectedNoteContinuationNoticeInput | undefined,
): BodyLayoutInput {
  const settings = input.noteLayoutSettings;
  if (settings?.reservedSeparators === undefined && settings?.footnoteSeparatorParagraphs === undefined
    && settings?.endnoteSeparatorParagraphs === undefined
    && settings?.footnoteContinuationNoticeParagraphs === undefined) return input;
  const { reservedSeparators: _reservedWire, footnoteSeparatorParagraphs: _storyWire,
    endnoteSeparatorParagraphs: _endnoteWire, footnoteContinuationNoticeParagraphs: _noticeWire,
    ...retained } = settings;
  return {
    ...input,
    noteLayoutSettings: {
      ...retained,
      ...(roles ? { reservedSeparatorRoles: roles } : {}),
      ...(stories ? { footnoteSeparatorStories: stories } : {}),
      ...(endnoteStories ? { endnoteSeparatorStories: endnoteStories } : {}),
      ...(continuationNotice ? { footnoteContinuationNotice: continuationNotice } : {}),
    },
  };
}

/**
 * Adapt a caller-owned compatibility model. It snapshots parser facts once,
 * captures identity-only sidecars by SourceRef, and seals a model-free store.
 */
export function layoutSourceModelAdapter(input: DocxDocumentModel): LayoutSourceModelAdapter {
  const cached = adapters.get(input);
  if (cached) return cached;

  const normalized = normalizeInternalDocumentModel(compatibleDocumentModel(input));
  return buildLayoutSourceModelAdapter(normalized, normalized, false, input);
}

/** Build the compatibility model and immutable source from disjoint graphs.
 * Both inputs must be exclusively owned by the caller: `publicInput` is
 * normalized in place and becomes the returned compatibility model, while
 * `ownedLayoutInput` is consumed into the sealed source and must not be used
 * afterwards. */
export function layoutSourceModelAdapterFromOwnedModel(
  publicInput: DocxDocumentModel,
  ownedLayoutInput: DocxDocumentModel,
  /** The two graphs' {@link documentRenderCapabilities}, where the caller
   * already walked one of them for its own admission (the render worker):
   * the graphs carry the same parser facts, so they are not walked again. */
  capabilities?: DocumentRenderCapabilities,
  /** The final view, where it has blocks of its own; consumed as
   * `ownedLayoutInput` is. */
  finalView?: FinalViewModel,
): LayoutSourceModelAdapter {
  const cached = adapters.get(publicInput);
  if (cached) return cached;
  const ownedFinal = finalView && ownedFinalView(finalView, publicInput);
  recordMarkupOnly(ownedLayoutInput, ownedFinal);
  const normalizedPublic = normalizeOwnedInternalDocumentModel(compatibleDocumentModel(publicInput));
  const normalizedPrivate = normalizeOwnedInternalDocumentModel(compatibleDocumentModel(ownedLayoutInput));
  const adapter = buildLayoutSourceModelAdapter(normalizedPublic, normalizedPrivate, true, publicInput, capabilities);
  if (ownedFinal) {
    recordFinalViewUsages(adapter.document, ownedFinal.document, ownedFinal.markupIndices);
    attachOwnedFinalView(adapter.source, ownedFinal);
  }
  return adapter;
}

/** Consume one exclusively-owned parser graph directly into the immutable
 * layout store. This is the Node render-session sink: unlike the compatibility
 * adapter it never constructs or retains a second public document graph. */
export function layoutSourceStoreFromOwnedModel(
  ownedLayoutInput: DocxDocumentModel,
  finalView?: FinalViewModel,
): LayoutSourceStore {
  const ownedFinal = finalView && ownedFinalView(finalView, ownedLayoutInput);
  recordMarkupOnly(ownedLayoutInput, ownedFinal);
  const source = sealedOwnedModel(ownedLayoutInput);
  if (ownedFinal) attachOwnedFinalView(source, ownedFinal);
  return source;
}

function sealedOwnedModel(
  ownedLayoutInput: DocxDocumentModel,
  retainedInput?: RetainedParagraphInput,
): LayoutSourceStore {
  const normalized = normalizeOwnedInternalDocumentModel(
    compatibleDocumentModel(ownedLayoutInput),
    retainedInput,
  );
  const { source } = buildLayoutSourceModelAdapter(
    normalized,
    normalized,
    true,
    ownedLayoutInput,
  );
  return source;
}

function buildLayoutSourceModelAdapter(
  publicInput: NormalizedDocumentInput,
  privateInput: NormalizedDocumentInput,
  ownsPrivateGraph: boolean,
  cacheKey: DocxDocumentModel,
  capabilities?: DocumentRenderCapabilities,
): LayoutSourceModelAdapter {
  const privateDocument = privateInput.document;
  const privateProjections = privateInput.bodyModelGateway.acquisitionInputs;
  const bodyLayoutInput = privateInput.bodyLayoutInput;

  // Resolve document-wide facts before destructively consuming the private
  // graph. These projections retain only compact manifests; paragraph source
  // records themselves are acquired and installed in one traversal below.
  const documentLayoutSettings = resolveDocumentLayoutSettings(
    privateDocument,
    documentTypographySettingsInput(privateDocument),
  );
  // Inline pictures of the selected separator stories are painted from the
  // same source-keyed registry as every other story's.
  const separatorSettings = bodyLayoutInput.noteLayoutSettings;
  const separatorResourceParagraphs = (['footnote', 'endnote'] as const).flatMap((kind) => {
    const paragraphs = kind === 'footnote'
      ? separatorSettings?.footnoteSeparatorParagraphs : separatorSettings?.endnoteSeparatorParagraphs;
    return (['separator', 'continuationSeparator'] as const).flatMap((role) => {
      const story = paragraphs?.[role];
      const mark = kind === 'footnote'
        ? role === 'separator' ? separatorSettings?.footnoteSeparator : separatorSettings?.footnoteContinuationSeparator
        : role === 'separator' ? separatorSettings?.endnoteSeparator : separatorSettings?.endnoteContinuationSeparator;
      if (!story || (mark !== 'short' && mark !== 'full' && mark !== 'none')) return [];
      return story.map((paragraph, index) => {
        const source = selectedNoteSeparatorSource(role, [index], kind);
        return {
          source,
          runs: selectedNoteSeparatorParagraphAcquisitionInput(paragraph, source, mark).runs as unknown as readonly DocRun[],
        };
      });
    });
  });
  separatorResourceParagraphs.push(...(separatorSettings?.footnoteContinuationNoticeParagraphs ?? [])
    .map((paragraph, index) => ({
      source: selectedContinuationNoticeSource([index]),
      runs: (paragraph.runs ?? []) as readonly DocRun[],
    })));
  const resources = projectDocumentSnapshotResources(
    privateDocument,
    privateProjections,
    privateInput.mathOccurrences,
    (paragraph) => {
    const numbering = paragraph.numbering;
    if (!numbering) throw new Error('Picture-bullet metadata requires numbering');
    const marker = privateProjections.numberingMarkerShapeInput(
      numbering,
      getDefaultFontSize(paragraph),
    );
    return {
      widthPt: numbering.picBulletWidthPt ?? marker.fontSizePt,
      heightPt: numbering.picBulletHeightPt ?? marker.fontSizePt,
    };
  }, bodyLayoutInput.pageBackground, separatorResourceParagraphs);
  const footnotes = frozenNotes(privateDocument.footnotes);
  const endnotes = frozenNotes(privateDocument.endnotes);
  // Selected separator stories paint on every page with notes: a PAGE or
  // NUMPAGES field in them depends on pagination like any other story's.
  const separatorStories = [
    bodyLayoutInput.noteLayoutSettings?.footnoteSeparatorParagraphs,
    bodyLayoutInput.noteLayoutSettings?.endnoteSeparatorParagraphs,
    // The footnote continuation notice, a story of the same shape.
    bodyLayoutInput.noteLayoutSettings?.footnoteContinuationNoticeParagraphs === undefined ? undefined
      : { separator: bodyLayoutInput.noteLayoutSettings.footnoteContinuationNoticeParagraphs },
  ].flatMap((paragraphs) => paragraphs === undefined ? []
    : [paragraphs.separator, paragraphs.continuationSeparator].flatMap((story) =>
      // Story paragraphs are bare paragraph records (no block tag).
      story === undefined ? [] : [story.map((paragraph) => ({ ...paragraph, type: 'paragraph' }) as unknown as BodyElement)]));
  const hasPaginationFields = paginatedFlowHasPaginationDependentFields(
    privateDocument.body,
    footnotes,
    [...storyBodies(privateDocument), ...endnotes.map((note) => note.content), ...separatorStories],
    [privateDocument.section.pageNumType, ...privateDocument.body.map((element) => (
      element.type === 'sectionBreak' ? element.pageNumType : null))].some((numbers) => numbers?.start != null || numbers?.fmt != null),
  );
  // One model walk yields both facts (vertical-render-capability.ts). It
  // stops at a vertical section, as the vertical-only walk did before
  // languages; the language fact of such a document is then collected from
  // the paragraphs acquired below, each run classified in the iteration over
  // its runs this adapter makes anyway (paragraphFactsNameRunLanguage,
  // runNamesLanguage), rather than by walking on through its text.
  const walked = capabilities ?? documentRenderCapabilities(privateDocument, { stopOnVerticalLayout: true });
  const { requiresDomVerticalGlyphLayout } = walked;
  let carriesRunLanguage: boolean | undefined = walked.carriesRunLanguage;
  const collectRunLanguage = carriesRunLanguage === undefined;
  if (collectRunLanguage) carriesRunLanguage = false;
  const fatalParse = privateDocument.parseError === undefined ? null : {
    message: privateDocument.parseError,
    pageSize: {
      widthPt: privateDocument.section.pageWidth,
      heightPt: privateDocument.section.pageHeight,
    },
  };
  const fonts = {
    familyClasses: { ...(privateDocument.fontFamilyClasses ?? {}) },
    familyPitches: { ...(privateDocument.fontFamilyPitches ?? {}) },
    familyPanoses: { ...((privateDocument as { fontFamilyPanoses?: Record<string, string> }).fontFamilyPanoses ?? {}) },
    familyCodePages: { ...(privateDocument.fontFamilyCodePages ?? {}) },
    ...(privateDocument.fontFamilyAltNames && Object.keys(privateDocument.fontFamilyAltNames).length > 0
      ? { familyAltNames: Object.fromEntries(Object.entries(privateDocument.fontFamilyAltNames)
        .map(([family, names]) => [family, [...names]])) }
      : {}),
    majorFamily: privateDocument.majorFont ?? null,
    minorFamily: privateDocument.minorFont ?? null,
    embeddedFonts: [...(privateDocument.embeddedFonts ?? [])],
    renderedFamilies: docxRenderedFontFamilies(privateDocument),
    scriptCjkLanguage: docxScriptCjkLanguage(privateDocument),
    defaultBodyFontSizePt: docDefaultFontSizePt(privateDocument),
    ...(producerDocumentSettings(privateDocument).__plainFontLineBoxes === true ? { plainLineBoxes: true } : {}),
    ...(producerDocumentSettings(privateDocument).__libreOfficeLineBoxes === true ? { libreOfficeLineBoxes: true } : {}),
    ...(producerDocumentSettings(privateDocument).__libreOfficeMsWordGridMetrics === true ? { libreOfficeMsWordGridMetrics: true } : {}),
    ...(producerDocumentSettings(privateDocument).__libreOfficeNoExternalLeading === true
      || buildDocxCompatProfile(producerDocumentSettings(privateDocument)).leavesOutLineGap ? { noExternalLeading: true } : {}),
  };

  // Acquire while parser sidecars are still attached. On the builder-owned
  // path each completed paragraph replaces its parser-shaped node immediately;
  // the index map references those same final nodes instead of retaining a
  // third document-sized paragraph graph until terminal sealing.
  const paragraphInputs = new Map<string, ReturnType<BodyAcquisitionInputProjections['paragraphAcquisitionInput']>>();
  const paragraphFacts: LayoutParagraphAcquisitionFact[] = [];
  const tableFacts: LayoutTableAcquisitionFact[] = [];
  const textBoxStories: { source: SourceRef; body: BodyElement[] }[] = [];
  const referenceParagraphs: SourceRef[] = [];
  const bookmarkParagraphs: { source: SourceRef; names: string[] }[] = [];
  const styleReferences = (privateDocument as import('./parser-model.js').InternalDocxDocumentModel).__styleReferences;
  traverseParagraphSources(privateDocument, privateProjections, (paragraph, source, retained) => {
    const key = sourceKey(source);
    if (paragraphInputs.has(key)) throw new Error(`Duplicate paragraph source: ${key}`);
    paragraphInputs.set(key, retained);
    if (hasReferenceField(retained)) {
      referenceParagraphs.push(deepFreezePlainData({ ...source, path: [...source.path] }));
    }
    const { __bookmarksBefore: before = [], bookmarks = [] } = paragraph as InternalDocParagraph;
    if (source.story === 'body' && before.length + bookmarks.length > 0) {
      // Those of a hidden paragraph before a break stand on the page before it.
      const next = privateDocument.body[source.path[0]! + 1]?.type;
      bookmarkParagraphs.push({ source, names: [...before, ...next === 'pageBreak' || next === 'columnBreak' ? [] : bookmarks] });
    }
    if (collectRunLanguage && !carriesRunLanguage) {
      // (Classified only where the mark or numbering level holds language fields.)
      const markFacts = (paragraph as { paragraphMarkFontFacts?: Readonly<Record<string, unknown>> | null })
        .paragraphMarkFontFacts;
      const levelFacts = (paragraph.numbering as { fontFacts?: Readonly<Record<string, unknown>> | null } | null)
        ?.fontFacts;
      if ((markFacts != null && (markFacts.lang !== undefined || markFacts.langEastAsia !== undefined
          || markFacts.langBidi !== undefined || markFacts.langScriptClass !== undefined))
        || (levelFacts != null && (levelFacts.lang !== undefined || levelFacts.langEastAsia !== undefined
          || levelFacts.langBidi !== undefined || levelFacts.langScriptClass !== undefined))) {
        carriesRunLanguage = paragraphFactsNameRunLanguage(paragraph);
      }
    }
    let publicRunIndex = 0;
    // One mapping callback per paragraph. The language fact, where it is still
    // open, is read from each public run as this one iteration reaches it (no
    // pass of its own).
    const publicAnchorBridges = retained.runs.map((run, authoredRunIndex) => {
      if (run.type === 'unavailableDrawing') {
        // The placeholder is not a public run (the model walk does not reach
        // its sidecar); its hosting run's language rides its retained shape
        // input. Read here, in this same pass, so every realm agrees.
        const input = run.inlineObjectShapeInput;
        if (!carriesRunLanguage && input !== undefined
          && (input.language !== undefined || input.eastAsiaLanguage != null
            || input.complexScriptLanguage !== undefined || input.canvasEastAsiaLanguage !== undefined
            || input.scriptClassLanguage !== undefined)) {
          carriesRunLanguage = shapeInputNamesLanguage(input);
        }
        return null;
      }
      const publicRun = paragraph.runs[publicRunIndex++];
      if (collectRunLanguage && !carriesRunLanguage && publicRun !== undefined) {
        // Classify only a run that carries a language field at all.
        const fields = publicRun as Readonly<Record<string, unknown>>;
        if (fields.lang !== undefined || fields.langEastAsia !== undefined || fields.langBidi !== undefined
          || fields.langScriptClass !== undefined || fields.ruby != null
          // A run without an inline host makes no host call.
          || (fields.__inlineObjectFontFacts != null && hostFactsCarryLanguageField(fields.__inlineObjectFontFacts))) {
          carriesRunLanguage = runNamesLanguage(publicRun);
        }
      }
      return publicRun
        ? privateInput.bodyModelGateway.publicAnchorBridge(publicRun, source, authoredRunIndex)
        : null;
    });
    paragraphFacts.push(Object.freeze({
      source: deepFreezePlainData({ ...source, path: [...source.path] }),
      publicAnchorBridges: Object.freeze(publicAnchorBridges),
      numberingMarkerFallbackFontSizePt: paragraph.numbering
        ? getDefaultFontSize(paragraph)
        : null,
    }));
    return ownsPrivateGraph ? retained as BodyElement : undefined;
  }, (table, source) => {
    tableFacts.push(Object.freeze({
      source: deepFreezePlainData({ ...source, path: [...source.path] }),
      input: tableSourceAcquisitionInput(table),
    }));
  }, (body, source) => { textBoxStories.push({ body, source }); });
  // Reserved separator stories: validate and normalize the raw
  // wire once, then register their paragraphs in the same canonical registry
  // and fact list as every other paragraph. They join no note list.
  const reservedSeparators = normalizeReservedNoteSeparators(
    bodyLayoutInput.noteLayoutSettings?.reservedSeparators,
    reservedNoteSeparatorParagraphAcquisitionInput,
  );
  // Ordinary DOCX formatted footnote separator stories: their own selected
  // roots, registered the same way. A reserved-story producer never emits them.
  const settings = bodyLayoutInput.noteLayoutSettings;
  if (reservedSeparators?.roles.footnote && settings?.footnoteSeparatorParagraphs !== undefined) {
    throw new Error('Native and DOCX footnote separator stories cannot both be retained');
  }
  const selectedSeparators = normalizeSelectedNoteSeparators(
    settings?.footnoteSeparatorParagraphs,
    {
      separator: settings?.footnoteSeparator,
      continuationSeparator: settings?.footnoteContinuationSeparator,
    },
    selectedNoteSeparatorParagraphAcquisitionInput,
  );
  if (reservedSeparators?.roles.endnote && settings?.endnoteSeparatorParagraphs !== undefined) {
    throw new Error('Native and DOCX endnote separator stories cannot both be retained');
  }
  const selectedEndnoteSeparators = normalizeSelectedNoteSeparators(
    settings?.endnoteSeparatorParagraphs,
    { separator: settings?.endnoteSeparator, continuationSeparator: settings?.endnoteContinuationSeparator },
    selectedNoteSeparatorParagraphAcquisitionInput,
    'endnote',
  );
  // The ordinary DOCX footnote continuation notice (§17.18.33): its
  // paragraphs as authored, under their own selected root. A producer's
  // reserved notice and this one are never both retained.
  const noticeParagraphs = settings?.footnoteContinuationNoticeParagraphs;
  if (reservedSeparators?.roles.footnote && noticeParagraphs !== undefined) {
    throw new Error('Native and DOCX footnote continuation notices cannot both be retained');
  }
  const continuationNotice: SelectedNoteContinuationNoticeInput | undefined = noticeParagraphs?.length
    ? Object.freeze({
        role: 'continuationNotice' as const,
        root: selectedContinuationNoticeSource(),
        paragraph: Object.freeze({ source: selectedContinuationNoticeSource([0]), hidden: false as const }),
        paragraphCount: noticeParagraphs.length,
      })
    : undefined;
  const reservedNoteStories = [
    ...(reservedSeparators?.stories ?? []),
    ...(selectedSeparators?.stories ?? []),
    ...(selectedEndnoteSeparators?.stories ?? []),
    ...(continuationNotice ? [Object.freeze({
      source: continuationNotice.root,
      body: Object.freeze(noticeParagraphs!.map((paragraph, index) => paragraphAcquisitionInput(
        { ...(paragraph as DocParagraph), type: 'paragraph' } as ParagraphLayoutSource,
        selectedContinuationNoticeSource([index]),
      ))),
    })] : []),
  ].map(({ source, body }) => {
    body.forEach((retained, index) => {
      const paragraphSource: SourceRef = { ...source, path: [index] };
      const key = sourceKey(paragraphSource);
      if (paragraphInputs.has(key)) throw new Error(`Duplicate paragraph source: ${key}`);
      paragraphInputs.set(key, retained);
      if (collectRunLanguage && !carriesRunLanguage) {
        // (Each classifier is entered only where its facts hold language fields.)
        const mark = retained.paragraphMarkShapeInput as Readonly<Record<string, unknown>> | undefined;
        const marker = retained.numberingMarkerShapeInput as Readonly<Record<string, unknown>> | undefined;
        const markFacts = (retained as { paragraphMarkFontFacts?: Readonly<Record<string, unknown>> | null })
          .paragraphMarkFontFacts;
        const levelFacts = (retained.numbering as { fontFacts?: Readonly<Record<string, unknown>> | null } | null)
          ?.fontFacts;
        if ((markFacts != null && (markFacts.lang !== undefined || markFacts.langEastAsia !== undefined
            || markFacts.langBidi !== undefined || markFacts.langScriptClass !== undefined))
          || (levelFacts != null && (levelFacts.lang !== undefined || levelFacts.langEastAsia !== undefined
            || levelFacts.langBidi !== undefined || levelFacts.langScriptClass !== undefined))) {
          carriesRunLanguage = paragraphFactsNameRunLanguage(retained);
        }
        if (!carriesRunLanguage
          && ((mark != null && (mark.language !== undefined || mark.eastAsiaLanguage != null
              || mark.complexScriptLanguage !== undefined || mark.canvasEastAsiaLanguage !== undefined
              || mark.scriptClassLanguage !== undefined))
            || (marker != null && (marker.language !== undefined || marker.eastAsiaLanguage != null
              || marker.complexScriptLanguage !== undefined || marker.canvasEastAsiaLanguage !== undefined
              || marker.scriptClassLanguage !== undefined)))) {
          carriesRunLanguage = shapeInputsNameRunLanguage(retained);
        }
      }
      paragraphFacts.push(Object.freeze({
        source: deepFreezePlainData(paragraphSource),
        // (The language fact, where still open, read as each run is reached.)
        publicAnchorBridges: Object.freeze(!carriesRunLanguage
          ? retained.runs.map((run) => {
            if (!carriesRunLanguage) {
              const fields = run as Readonly<Record<string, unknown>>;
              const input = (run as { inlineObjectShapeInput?: Readonly<Record<string, unknown>> })
                .inlineObjectShapeInput;
              if (run.type === 'unavailableDrawing' && input !== undefined
                && (input.language !== undefined || input.eastAsiaLanguage != null
                  || input.complexScriptLanguage !== undefined || input.canvasEastAsiaLanguage !== undefined
                  || input.scriptClassLanguage !== undefined)) {
                carriesRunLanguage = shapeInputNamesLanguage(input);
              }
              if (fields.lang !== undefined || fields.langEastAsia !== undefined || fields.langBidi !== undefined
                || fields.langScriptClass !== undefined || fields.ruby != null
          // A run without an inline host makes no host call.
          || (fields.__inlineObjectFontFacts != null && hostFactsCarryLanguageField(fields.__inlineObjectFontFacts))) {
                carriesRunLanguage = runNamesLanguage(run);
              }
            }
            return null;
          })
          : retained.runs.map(() => null)),
        numberingMarkerFallbackFontSizePt: null,
      }));
    });
    return { source, body: body as unknown as readonly LayoutStoryBlock[] };
  });
  const canonicalizeBody = ownsPrivateGraph ? canonicalOwnedLayoutBody : canonicalLayoutBody;
  const canonicalizeFinalParts = ownsPrivateGraph ? canonicalOwnedFinalParts : canonicalFinalParts;
  const canonicalDocument = {
    ...privateDocument,
    body: canonicalizeBody(
      privateDocument.body,
      { story: 'body', storyInstance: 'body', path: [] },
      paragraphInputs,
    ),
    headers: canonicalizeFinalParts(privateDocument.headers, 'header', paragraphInputs),
    footers: canonicalizeFinalParts(privateDocument.footers, 'footer', paragraphInputs),
    ...(documentPageObjects(privateDocument).length === 0 ? {} : {
      __pageObjects: documentPageObjects(privateDocument).map((object, ordinal) => ({
        page: object.page,
        body: canonicalizeBody(object.body, { ...pageObjectStorySource(ordinal), path: [] },
          paragraphInputs),
      })),
    }),
    ...(documentPageBackgroundStory(privateDocument).length === 0 ? {} : {
      __pageBackground: {
        ...(privateDocument as unknown as { __pageBackground: Record<string, unknown> }).__pageBackground,
        body: canonicalizeBody(documentPageBackgroundStory(privateDocument),
          { ...pageBackgroundStorySource(), path: [] }, paragraphInputs),
      },
    }),
    footnotes: footnotes.map(({ content, ...note }) => ({
      ...structuredClone(note),
      content: canonicalizeBody(content, {
        story: 'footnote', storyInstance: note.id, path: [],
      }, paragraphInputs),
    })),
    endnotes: endnotes.map(({ content, ...note }) => ({
      ...structuredClone(note),
      content: canonicalizeBody(content, {
        story: 'endnote', storyInstance: note.id, path: [],
      }, paragraphInputs),
    })),
  } as unknown as DocxDocumentModel;
  const canonicalTextBoxStories = textBoxStories.map(({ source, body }) => ({
    source,
    body: canonicalizeBody(body, source, paragraphInputs),
  }));

  deepFreezePlainData(paragraphInputs as unknown as object);
  // Project the body input before sealing the store. The source store must own
  // only the resulting plain snapshot; retaining a lazy closure here would keep
  // the complete private parser model reachable for the store lifetime.
  const { establishedKinsoku, ...documentSettingsWithoutEstablished } = documentLayoutSettings;
  const source = sealLayoutSourceStore({
    bodyLayoutInput: withCanonicalNoteSeparators(
      bodyLayoutInput, reservedSeparators?.roles, selectedSeparators?.definitions,
      selectedEndnoteSeparators?.definitions, continuationNotice,
    ),
    blockRepository: {
      body: canonicalDocument.body as unknown as readonly LayoutStoryBlock[],
      stories: [
        ...storyEntries(canonicalDocument).map(({ source, body }) => ({
          source,
          body: body as unknown as readonly LayoutStoryBlock[],
        })),
        ...canonicalTextBoxStories,
      ],
      footnotes: (canonicalDocument.footnotes ?? []) as unknown as readonly LayoutStoryNote[],
      endnotes: (canonicalDocument.endnotes ?? []) as unknown as readonly LayoutStoryNote[],
      reservedNoteStories,
    },
    section: ownsPrivateGraph
      ? canonicalOwnedSection(privateDocument.section)
      : canonicalSection(privateDocument.section),
    documentLayoutFacts: deepFreezePlainData({
      ...documentSettingsWithoutEstablished,
      kinsoku: {
        enabled: documentLayoutSettings.kinsoku.enabled,
        lineStartForbidden: [...documentLayoutSettings.kinsoku.lineStartForbidden].sort((a, b) => a - b),
        lineEndForbidden: [...documentLayoutSettings.kinsoku.lineEndForbidden].sort((a, b) => a - b),
        ...(documentLayoutSettings.kinsoku.spacedLineStartForbidden ? {
          spacedLineStartForbidden: [...documentLayoutSettings.kinsoku.spacedLineStartForbidden].sort((a, b) => a - b),
        } : {}),
        ...(documentLayoutSettings.kinsoku.spacedLineEndForbidden ? {
          spacedLineEndForbidden: [...documentLayoutSettings.kinsoku.spacedLineEndForbidden].sort((a, b) => a - b),
        } : {}),
      },
      ...(establishedKinsoku ? {
        establishedKinsoku: {
          ...establishedKinsoku,
          kinsoku: {
            enabled: establishedKinsoku.kinsoku.enabled,
            lineStartForbidden: [...establishedKinsoku.kinsoku.lineStartForbidden].sort((a, b) => a - b),
            lineEndForbidden: [...establishedKinsoku.kinsoku.lineEndForbidden].sort((a, b) => a - b),
          },
        },
      } : {}),
    }),
    fonts: deepFreezePlainData(fonts),
    fontFamilyCharsets: privateInput.fontFamilyCharsets,
    acquisitionFacts: Object.freeze({
      paragraphs: Object.freeze(paragraphFacts),
      tables: Object.freeze(tableFacts),
    }),
    mathOccurrences: privateInput.mathOccurrences,
    imageMetadata: resources.imageMetadata,
    paintDescriptors: resources.paintResources.descriptors,
    hasPaginationFields,
    requiresDomVerticalGlyphLayout,
    carriesRunLanguage,
    ...(styleReferences ? { styleReferences: Object.freeze([...styleReferences]) } : {}),
    ...(referenceParagraphs.length > 0
      ? { referenceParagraphs: Object.freeze(referenceParagraphs), bookmarkParagraphs: deepFreezePlainData(bookmarkParagraphs) }
      : {}),
    fatalParse: fatalParse === null ? null : deepFreezePlainData(fatalParse),
  });
  const adapter = Object.freeze({ document: publicInput.document, source });
  adapters.set(cacheKey, adapter);
  adapters.set(publicInput.document, adapter);
  return adapter;
}

export function layoutSourceStore(input: DocxDocumentModel): LayoutSourceStore {
  return layoutSourceModelAdapter(input).source;
}

/** Whether inline object host font facts hold any language field at all; an
 * untagged host never reaches the classifier. */
function hostFactsCarryLanguageField(facts: unknown): boolean {
  if (facts === null || typeof facts !== 'object') return false;
  const host = facts as Readonly<Record<string, unknown>>;
  return host.lang !== undefined || host.langEastAsia !== undefined || host.langBidi !== undefined
    || host.langScriptClass !== undefined;
}
