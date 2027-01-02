import type {
  TextSelectionContextOptions,
  ViewerCommentThreadContext,
} from '@silurus/ooxml-core';
import { boundedViewerCommentThreadContext } from '@silurus/ooxml-core/internal/comment-context';
import { readBoundedNativeTextSelection } from '@silurus/ooxml-core/internal/canvas-viewer-mechanics';
import type { CommentAnchorRange } from './comments.js';
import type { DocComment, DocxPlace } from './types.js';
import { paragraphTextsOf, type ParagraphText, type PlacedRun, type PlacedSlice } from './text-places.js';
import { nonNegativeInteger } from '@silurus/ooxml-core/internal/selection-data';

/** Bounds for a DOCX selection-context snapshot. Extensible per format. */
export type DocxSelectionContextOptions = TextSelectionContextOptions;

export interface DocxSelectionSourceLocator {
  readonly story: 'body' | 'header' | 'footer' | 'footnote' | 'endnote' | 'textbox';
  readonly storyInstance: string;
  readonly path: readonly number[];
}

/** Snapshot-local locator for a rendered run intersecting a DOCX text selection. */
export interface DocxSelectionRunLocator {
  readonly pageIndex: number;
  readonly runIndex: number;
  readonly paragraphId?: string;
  readonly source?: DocxSelectionSourceLocator;
}

/** Detached, bounded native-text context for a read-only AI/MCP handoff. */
export interface DocxTextSelectionContext {
  readonly format: 'docx';
  readonly kind: 'text';
  readonly text: string;
  readonly pageIndexes: readonly number[];
  readonly paragraphIds: readonly string[];
  readonly runs: readonly DocxSelectionRunLocator[];
  /** The selected text as places for a mark session (`createMarkSession`), one
   *  for each paragraph, or more where mixed text directions put other text
   *  between its parts, as far as `text` and `runs` have it. List labels and the
   *  numbers of notes are in none. */
  readonly places: readonly DocxPlace[];
  readonly truncated: boolean;
  readonly truncationReasons: readonly ('text' | 'runs')[];
  readonly textCharacters: number;
  readonly maxTextCharacters: number;
  readonly maxRunLocators: number;
}

export interface DocxPagePoint {
  readonly xPt: number;
  readonly yPt: number;
}

export interface DocxElementContext {
  readonly format: 'docx';
  readonly kind: 'element';
  readonly pageIndex: number;
  /** Index in the retained page paint snapshot, not a mutable document index. */
  readonly elementIndex: number;
  readonly elementType: 'chart' | 'image' | 'shape';
  readonly point: DocxPagePoint;
  readonly bounds: Readonly<DocxPagePoint & { widthPt: number; heightPt: number }>;
  readonly source: DocxSelectionSourceLocator;
  readonly text?: string;
  readonly mimeType?: string;
  readonly seriesCount?: number;
  readonly truncated: boolean;
  readonly truncationReasons: readonly ('text')[];
  readonly textCharacters: number;
  readonly maxTextCharacters: number;
}

/** Detached selected comment thread for read-only AI/MCP handoff. */
export interface DocxCommentSelectionContext {
  readonly format: 'docx';
  readonly kind: 'comment';
  readonly pageIndex: number;
  readonly commentId: string;
  readonly source?: DocxSelectionSourceLocator;
  readonly thread: ViewerCommentThreadContext;
  readonly truncated: boolean;
  readonly truncationReasons: readonly ('text')[];
  readonly textCharacters: number;
  readonly maxTextCharacters: number;
}

export type DocxSelectionContext =
  | DocxTextSelectionContext
  | DocxElementContext
  | DocxCommentSelectionContext;

export function createDocxCommentSelectionContext(
  comments: readonly Readonly<DocComment>[],
  anchors: readonly Readonly<CommentAnchorRange>[],
  commentId: string,
  pageIndex: number,
  options: DocxSelectionContextOptions = {},
): DocxCommentSelectionContext | null {
  const root = comments.find((comment) => comment.id === commentId && comment.parentId === undefined);
  if (!root) return null;
  const byId = new Map(comments.map((comment) => [comment.id, comment]));
  const replies = comments.filter((comment) => {
    if (comment.parentId === undefined) return false;
    let current: Readonly<DocComment> | undefined = comment;
    const seen = new Set<string>();
    while (current.parentId !== undefined && !seen.has(current.id)) {
      seen.add(current.id);
      const parent = byId.get(current.parentId);
      if (!parent) return false;
      if (parent.id === root.id) return true;
      current = parent;
    }
    return false;
  });
  const bounded = boundedViewerCommentThreadContext(
    {
      id: root.id,
      author: root.author,
      date: root.date,
      text: root.paragraphs?.join('\n') ?? root.text,
      status: root.resolved ? 'resolved' : 'active',
    },
    replies.map((reply) => ({
      id: reply.id,
      author: reply.author,
      date: reply.date,
      text: reply.paragraphs?.join('\n') ?? reply.text,
      status: reply.resolved ? 'resolved' : 'active',
    })),
    options.maxTextCharacters,
  );
  const source = anchors.find((anchor) => anchor.commentId === commentId)?.source;
  return Object.freeze({
    format: 'docx',
    kind: 'comment',
    pageIndex,
    commentId,
    ...(source ? { source: Object.freeze({ ...source, path: Object.freeze([...source.path]) }) } : {}),
    thread: bounded.thread,
    truncated: bounded.truncated,
    truncationReasons: bounded.truncated ? ['text'] as const : [],
    textCharacters: bounded.textCharacters,
    maxTextCharacters: bounded.maxTextCharacters,
  });
}

function pageIndexFor(run: HTMLElement): number | null {
  for (let element: HTMLElement | null = run; element; element = element.parentElement) {
    const index = nonNegativeInteger(element.dataset.pageIndex);
    if (index !== null) return index;
  }
  return null;
}

const SOURCE_STORIES = new Set<DocxSelectionSourceLocator['story']>([
  'body', 'header', 'footer', 'footnote', 'endnote', 'textbox',
]);

function sourceLocatorFor(run: HTMLElement): DocxSelectionSourceLocator | null {
  const story = run.dataset.sourceStory as DocxSelectionSourceLocator['story'] | undefined;
  const storyInstance = run.dataset.sourceStoryInstance;
  const encodedPath = run.dataset.sourcePath;
  if (!story || !SOURCE_STORIES.has(story) || !storyInstance || !encodedPath) return null;
  try {
    const path: unknown = JSON.parse(encodedPath);
    if (!Array.isArray(path) || path.length === 0 || path.length > 32 ||
      !path.every((index) => Number.isSafeInteger(index) && index >= 0)) return null;
    return { story, storyInstance, path: [...path] as number[] };
  } catch {
    return null;
  }
}

/** The selected parts of the runs under `root` as places. */
function selectedPlaces(
  root: HTMLElement,
  selected: readonly { readonly run: HTMLElement; readonly start: number; readonly end: number }[],
): DocxPlace[] {
  const pages = new Map<number, Map<number, { text: string } & PlacedRun>>();
  // The page before can have the start of a paragraph.
  for (const { run } of selected) for (const page of [pageIndexFor(run)! - 1, pageIndexFor(run)!]) {
    if (!pages.has(page)) pages.set(page, new Map());
  }
  const elements: { element: HTMLElement; run: PlacedRun; offset: number }[] = [];
  for (const element of root.querySelectorAll<HTMLElement>('[data-ooxml-selection-run]')) {
    const runs = pages.get(pageIndexFor(element) ?? -1);
    const runIndex = nonNegativeInteger(element.dataset.runIndex);
    if (!runs || runIndex === null) continue;
    let run = runs.get(runIndex);
    if (!run) {
      runs.set(runIndex, run = {
        text: '', source: sourceLocatorFor(element) ?? undefined, paragraphId: element.dataset.paragraphId,
        __textStart: nonNegativeInteger(element.dataset.textStart) ?? undefined,
        __textFollows: nonNegativeInteger(element.dataset.textFollows) ?? undefined,
      });
    }
    // A run that a clip edge splits is in several elements.
    elements.push({ element, run, offset: run.text.length });
    run.text += element.textContent ?? '';
  }
  const texts = paragraphTextsOf([...pages].sort(([left], [right]) => left - right)
    .map(([page, runs]) => [page, runs.values()] as const));
  const positions = new Map(elements.map(({ element }, at) => [element, at]));
  const touched = new Map<ParagraphText, PlacedSlice[]>();
  let last = -1;
  for (const { run: element, start, end } of selected) {
    const at = positions.get(element)!;
    const { run, offset } = elements[at];
    const text = texts.get(run);
    // The space where a line wraps can hang out of its table cell. It is not
    // selected, and it does not part the text around it.
    const hidden = text && texts.get(elements[last]?.run) === text ? elements.slice(last + 1, at) : [];
    last = at;
    if (!text) continue;
    const slices = touched.get(text) ?? [];
    touched.set(text, slices);
    for (const between of hidden) {
      const { dataset, textContent } = between.element;
      if (dataset.clippedAway !== undefined && texts.get(between.run) === text && !textContent?.trim()) {
        slices.push({ run: between.run, start: between.offset, end: between.offset + (textContent?.length ?? 0) });
      }
    }
    slices.push({ run, start: start + offset, end: end + offset });
  }
  return [...touched].flatMap(([text, slices]) => text.places(slices));
}

export function readDocxTextSelectionContext(
  root: HTMLElement,
  selection: Selection | null,
  options: DocxSelectionContextOptions = {},
): DocxTextSelectionContext | null {
  return docxTextSelectionContext(root, selection, options);
}

/** `withPlaces` is unset by a caller that does not read them. */
export function docxTextSelectionContext(
  root: HTMLElement,
  selection: Selection | null,
  options: DocxSelectionContextOptions = {},
  withPlaces = true,
): DocxTextSelectionContext | null {
  const bounded = readBoundedNativeTextSelection(root, selection, (run) => {
    // A run its cell clip hides wholly (text-layer.ts) is not selected text.
    if (run.dataset.clippedAway !== undefined) return null;
    const pageIndex = pageIndexFor(run);
    const runIndex = nonNegativeInteger(run.dataset.runIndex);
    if (pageIndex === null || runIndex === null) return null;
    return {
      pageIndex,
      runIndex,
      ...(run.dataset.paragraphId === undefined ? {} : { paragraphId: run.dataset.paragraphId }),
      ...(sourceLocatorFor(run) === null ? {} : { source: sourceLocatorFor(run)! }),
    } satisfies DocxSelectionRunLocator;
  }, {
    maxChars: options.maxTextCharacters,
    maxLocators: options.maxRunLocators,
    // A run split at a clip edge (text-layer.ts) is one locator.
    locatorKey: (locator) => `${locator.pageIndex}:${locator.runIndex}`,
  });
  if (!bounded) return null;
  const runs = [...bounded.locators].sort(
    (left, right) => left.pageIndex - right.pageIndex || left.runIndex - right.runIndex,
  );
  return {
    format: 'docx',
    kind: 'text',
    text: bounded.text,
    pageIndexes: [...new Set(runs.map((run) => run.pageIndex))],
    paragraphIds: [...new Set(runs.flatMap((run) => run.paragraphId ? [run.paragraphId] : []))],
    runs,
    places: withPlaces ? selectedPlaces(root, bounded.slices) : [],
    truncated: bounded.truncated,
    truncationReasons: bounded.truncationReasons,
    textCharacters: bounded.textCharacters,
    maxTextCharacters: bounded.maxTextCharacters,
    maxRunLocators: bounded.maxLocators,
  };
}
