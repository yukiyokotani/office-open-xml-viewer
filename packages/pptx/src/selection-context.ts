import type {
  MatchRunSlice,
  TextSelectionContextOptions,
  ViewerCommentThreadContext,
} from '@silurus/ooxml-core';
import { boundedViewerCommentThreadContext } from '@silurus/ooxml-core/internal/comment-context';
import type { PptxComment, PptxPlace, SlideElementOrigin } from './types.js';
import { pptxPlacesOf, textContainersOf, type PlacedRun, type PptxTextContainer } from './places.js';
import { readBoundedNativeTextSelection } from '@silurus/ooxml-core/internal/canvas-viewer-mechanics';
import { nonNegativeInteger } from '@silurus/ooxml-core/internal/selection-data';

/** Snapshot-local locator for a rendered run intersecting a PPTX text selection. */
export interface PptxSelectionRunLocator {
  readonly slideIndex: number;
  readonly runIndex: number;
  readonly shapeId?: string;
  readonly elementIndex?: number;
  readonly origin?: SlideElementOrigin;
}

export interface PptxTextSelectionContext {
  readonly format: 'pptx';
  readonly kind: 'text';
  readonly text: string;
  readonly slideIndexes: readonly number[];
  readonly shapeIds: readonly string[];
  readonly runs: readonly PptxSelectionRunLocator[];
  /** The selected text as places for a mark session (`createMarkSession`), one
   *  for each shape or table cell, or more where mixed text directions put other
   *  text between its parts, as far as `text` and `runs` have it. Text
   *  from the layout or master and text without a `shapeId` has none. */
  readonly places: readonly PptxPlace[];
  readonly truncated: boolean;
  readonly truncationReasons: readonly ('text' | 'runs')[];
  readonly textCharacters: number;
  readonly maxTextCharacters: number;
  readonly maxRunLocators: number;
}

/** Detached selected slide-comment thread for read-only AI/MCP handoff. */
export interface PptxCommentSelectionContext {
  readonly format: 'pptx';
  readonly kind: 'comment';
  readonly slideIndex: number;
  readonly commentIndex: number;
  readonly occurrenceId: string;
  readonly commentId?: string;
  readonly point?: Readonly<{ x: number; y: number }>;
  readonly thread: ViewerCommentThreadContext;
  readonly truncated: boolean;
  readonly truncationReasons: readonly ('text')[];
  readonly textCharacters: number;
  readonly maxTextCharacters: number;
}

export function createPptxCommentSelectionContext(
  comment: Readonly<PptxComment>,
  slideIndex: number,
  commentIndex: number,
  occurrenceId: string,
  options: TextSelectionContextOptions = {},
): PptxCommentSelectionContext {
  const bounded = boundedViewerCommentThreadContext(
    {
      id: comment.id,
      author: comment.author,
      date: comment.date,
      text: comment.text,
      status: comment.status ?? 'active',
    },
    (comment.replies ?? []).map((reply) => ({
      id: reply.id,
      author: reply.author,
      date: reply.date,
      text: reply.text,
      status: reply.status ?? 'active',
    })),
    options.maxTextCharacters,
  );
  return Object.freeze({
    format: 'pptx',
    kind: 'comment',
    slideIndex,
    commentIndex,
    occurrenceId,
    ...(comment.id ? { commentId: comment.id } : {}),
    ...(Number.isFinite(comment.x) && Number.isFinite(comment.y)
      ? { point: Object.freeze({ x: comment.x as number, y: comment.y as number }) }
      : {}),
    thread: bounded.thread,
    truncated: bounded.truncated,
    truncationReasons: bounded.truncated ? ['text'] as const : [],
    textCharacters: bounded.textCharacters,
    maxTextCharacters: bounded.maxTextCharacters,
  });
}

function slideIndexFor(run: HTMLElement): number | null {
  for (let element: HTMLElement | null = run; element; element = element.parentElement) {
    const index = nonNegativeInteger(element.dataset.slideIndex);
    if (index !== null) return index;
  }
  return null;
}

/** The selected parts of the runs under `root` as places. */
function selectedPlaces(
  root: HTMLElement,
  selected: readonly { readonly run: HTMLElement; readonly start: number; readonly end: number }[],
  slideId: (slideIndex: number) => number | undefined,
): PptxPlace[] {
  const slides = new Map<number, PlacedRun[]>();
  for (const { run } of selected) slides.set(slideIndexFor(run)!, []);
  for (const run of root.querySelectorAll<HTMLElement>('[data-ooxml-selection-run]')) {
    const runs = slides.get(slideIndexFor(run) ?? -1);
    const runIndex = nonNegativeInteger(run.dataset.runIndex);
    if (!runs || runIndex === null) continue;
    const { shapeId, elementOrigin, tableCell, runOrder } = run.dataset;
    const [row, column] = tableCell?.split(',').map(Number) ?? [];
    runs[runIndex] = {
      text: run.textContent ?? '', shapeId, origin: elementOrigin as SlideElementOrigin | undefined,
      elementIndex: nonNegativeInteger(run.dataset.elementIndex) ?? undefined,
      ...(tableCell ? { tableCell: { row, column } } : {}),
      ...(runOrder ? { __order: Number(runOrder) } : {}),
    };
  }
  return [...slides].sort(([left], [right]) => left - right).flatMap(([slideIndex, runs]) => {
    const { byRun } = textContainersOf(runs);
    const touched = new Map<PptxTextContainer, MatchRunSlice[]>();
    for (const { run, start, end } of selected) {
      if (slideIndexFor(run) !== slideIndex) continue;
      const runIndex = Number(run.dataset.runIndex);
      const container = byRun[runIndex];
      if (!container) continue;
      const slices = touched.get(container);
      if (slices) slices.push({ runIndex, start, end });
      else touched.set(container, [{ runIndex, start, end }]);
    }
    return [...touched].flatMap(([container, slices]) =>
      pptxPlacesOf(slideIndex, slideId(slideIndex), container, slices));
  });
}

/** Read the text that is selected in text layers of `buildPptxTextLayer` under
 *  `root`. Its places name a slide by its index; those of the viewers'
 *  `getSelectionContext` name it by its id where the file has one. */
export function readPptxTextSelectionContext(
  root: HTMLElement,
  selection: Selection | null,
  options: TextSelectionContextOptions = {},
): PptxTextSelectionContext | null {
  return pptxTextSelectionContext(root, selection, options);
}

export function pptxTextSelectionContext(
  root: HTMLElement,
  selection: Selection | null,
  options: TextSelectionContextOptions = {},
  /** `null` leaves the places out, for a caller that does not read them. */
  slideId: ((slideIndex: number) => number | undefined) | null = () => undefined,
): PptxTextSelectionContext | null {
  const bounded = readBoundedNativeTextSelection(root, selection, (run) => {
    const slideIndex = slideIndexFor(run);
    const runIndex = nonNegativeInteger(run.dataset.runIndex);
    if (slideIndex === null || runIndex === null) return null;
    const elementIndex = nonNegativeInteger(run.dataset.elementIndex);
    const origin = run.dataset.elementOrigin;
    const hasElementLocator = elementIndex !== null &&
      (origin === 'master' || origin === 'layout' || origin === 'slide');
    return {
      slideIndex,
      runIndex,
      ...(run.dataset.shapeId === undefined ? {} : { shapeId: run.dataset.shapeId }),
      ...(hasElementLocator ? { elementIndex, origin } : {}),
    } satisfies PptxSelectionRunLocator;
  }, {
    maxChars: options.maxTextCharacters,
    maxLocators: options.maxRunLocators,
  });
  if (!bounded) return null;
  const runs = [...bounded.locators].sort(
    (left, right) => left.slideIndex - right.slideIndex || left.runIndex - right.runIndex,
  );
  return {
    format: 'pptx',
    kind: 'text',
    text: bounded.text,
    slideIndexes: [...new Set(runs.map((run) => run.slideIndex))],
    shapeIds: [...new Set(runs.flatMap((run) => run.shapeId ? [run.shapeId] : []))],
    runs,
    places: slideId ? selectedPlaces(root, bounded.slices, slideId) : [],
    truncated: bounded.truncated,
    truncationReasons: bounded.truncationReasons,
    textCharacters: bounded.textCharacters,
    maxTextCharacters: bounded.maxTextCharacters,
    maxRunLocators: bounded.maxLocators,
  };
}
