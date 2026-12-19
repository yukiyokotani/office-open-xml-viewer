import { graphemeClusterOffsets } from '@silurus/ooxml-core';
import { canBisectPrefixFit, RESET_SLICED_TEXT_MEASUREMENT, slicedTextMetadata } from './advance.js';
import { placedUnitOf } from './ruby-cell.js';
import { advanceLineBoundary } from './source-cursor.js';
import type { DocGridCtx, LayoutSeg, LayoutTextSeg, OverlongWindow } from './model.js';

/** Library resource policy, not an Office line-fitting rule.
 *
 * A text segment far wider than its line (a long URL, a base64 string, a run
 * of ideographs with no space) is broken over many lines, and every line
 * re-measures, re-shapes and re-scans the whole rest of it: quadratic down
 * the segment, which exhausts the prefix-work quota and takes seconds. The
 * line breaker therefore reads such a segment through a window: when it
 * dequeues one, it processes only a prefix holding more than four line widths
 * of ink, and keeps the rest of the source unread until a tail of the window
 * reaches the window's end. Every line is decided from the window alone.
 *
 * Nothing past the window can reach the current line: the window's ink, less
 * its spaces and its last cluster, exceeds four times the widest measure a
 * line is admitted against, and no compression, hanging, retraction or
 * kerning moves a line end by more than a line. A break opportunity past the
 * window lies beyond any line, and a decision that would read further (a
 * joined unit, a justified candidate, an optional-hyphen prefix) reads a
 * unit wider than any line either way. Word, too, decides a line from the
 * text that can reach it.
 *
 * The rest belongs to the piece that ends at the window's end (the window
 * itself or the tail of its last split), found by source offset (`src`), so a
 * prefix left on a line never owns it, and the source text, which nothing
 * mutates, is the only copy of the rest. */
export interface OverlongWindowContext {
  readonly maxWidth: number;
  readonly availW: () => number;
  readonly characterGrid?: DocGridCtx;
  readonly scale: number;
  readonly strNaturalAdvance: (segment: LayoutTextSeg, text: string) => number;
  readonly prospectiveSnapAdvance: (segment: LayoutTextSeg, natural: number) => number;
  readonly reservePrefixWork: (utf16Units: number) => void;
  readonly breakerState: {
    readonly queue: { unshift(segment: LayoutSeg): void };
    justifiedUnitEnd: LayoutSeg | undefined;
  };
}

/** The shortest segment worth a window, in UTF-16 code units. */
const FIRST_WINDOW = 256;

/** Lines of ink a window holds beyond its start. */
const WINDOW_LINES = 4;

function windowSeaBreaks(offsets: readonly number[] | undefined, start: number, end: number): readonly number[] | undefined {
  if (offsets === undefined) return undefined;
  const out: number[] = [];
  for (const offset of offsets) if (offset > start && offset <= end) out.push(offset - start);
  return out;
}

/** `segment` as the source text from `start` to `end`. */
function sourceSlice(segment: LayoutTextSeg, source: LayoutTextSeg, start: number, end: number): LayoutTextSeg {
  return {
    ...segment,
    ...RESET_SLICED_TEXT_MEASUREMENT,
    text: source.text.slice(start, end),
    ...slicedTextMetadata(source, start, end),
    seaBreaks: windowSeaBreaks(source.seaBreaks, start, end),
    measuredWidth: 0,
    overlongWindow: undefined,
  };
}

/** The window `segment`'s text ends, when it is the piece holding the rest. */
function ownedWindow(segment: LayoutTextSeg): Readonly<{ window: OverlongWindow; start: number }> | undefined {
  const window = segment.overlongWindow;
  const src = segment.src;
  if (window === undefined || src === undefined || src.segIndex !== window.sourceSegIndex) return undefined;
  const start = src.charOffset - window.sourceCharOffset;
  return start >= 0 && start + segment.text.length === window.end ? { window, start } : undefined;
}

function eligible(context: OverlongWindowContext, segment: LayoutTextSeg): boolean {
  return segment.text.length > FIRST_WINDOW && segment.src !== undefined
    && placedUnitOf(segment) === undefined && segment.fitTextRegionIndex === undefined
    && !segment.tateChuYoko && !segment.verticalRun && segment.metricOnly !== true && !segment.optionalHyphen
    && segment.paragraphFinalIdeographicSpaceTail !== true && segment.paragraphFinalIdeographicSpaceTailStart !== true
    // Signed spacing outside the advance floor (a negative fitText gap) can
    // make a longer prefix narrower: no prefix bounds what follows it.
    && canBisectPrefixFit(segment, context.characterGrid, context.scale);
}

/** The end of the shortest window from `start` holding more than
 * WINDOW_LINES lines of ink, or undefined when the rest holds no more. */
function windowEnd(context: OverlongWindowContext, segment: LayoutTextSeg, source: LayoutTextSeg, start: number): number | undefined {
  const text = source.text;
  const bound = WINDOW_LINES * Math.max(context.maxWidth, context.availW());
  for (let length = FIRST_WINDOW; start + length < text.length; length *= 2) {
    // A cluster boundary depends on the text on both sides of it: read past
    // the candidate end and keep only boundaries inside the read text.
    const readEnd = Math.min(text.length, start + length * 2);
    context.reservePrefixWork(readEnd - start);
    const read = text.slice(start, readEnd);
    const boundaries = graphemeClusterOffsets(read).filter((offset) => offset > 0 && offset <= length && offset < read.length);
    if (boundaries.length < 2) continue;
    const end = boundaries.at(-1)!;
    const inkEnd = boundaries.at(-2)!;
    const candidate = sourceSlice(segment, source, start, start + end);
    const ink = read.slice(0, inkEnd);
    const spaces = ink.length - ink.replaceAll(' ', '').length;
    const natural = context.strNaturalAdvance(candidate, ink)
      - (spaces > 0 ? spaces * context.strNaturalAdvance(candidate, ' ') : 0);
    if (context.prospectiveSnapAdvance(candidate, natural) > bound) return start + end;
  }
  return undefined;
}

/** The rest of the source after `segment`, which holds the window's end, as
 * a queued segment continuing it with no break between. */
function restAfter(segment: LayoutTextSeg, window: OverlongWindow): LayoutTextSeg {
  return {
    ...sourceSlice(segment, window.source, window.end, window.source.text.length),
    // The rest continues the same word: the window's end is no break.
    joinPrev: true,
    hardJoinPrev: segment.hardJoinPrev,
    src: advanceLineBoundary(segment.src!, segment.text.length),
  };
}

/** The segment the line breaker processes in place of `segment` as it
 * dequeues it: a window of an overlong segment, the next window of a piece
 * holding the rest, or `segment` itself. */
export function windowOverlongText(context: OverlongWindowContext, segment: LayoutTextSeg): LayoutTextSeg {
  const owned = ownedWindow(segment);
  let windowed: LayoutTextSeg;
  if (owned !== undefined) {
    const { window, start } = owned;
    if (!window.source.text.startsWith(segment.text, start)) {
      // A piece whose text no longer matches its source offsets keeps its
      // text; the rest follows it as its own segment.
      context.breakerState.queue.unshift(restAfter(segment, window));
      windowed = { ...segment, overlongWindow: undefined };
    } else {
      const end = windowEnd(context, segment, window.source, start);
      windowed = sourceSlice(segment, window.source, start, end ?? window.source.text.length);
      if (end !== undefined) windowed.overlongWindow = { ...window, end };
    }
  } else {
    if (!eligible(context, segment)) return segment;
    const end = windowEnd(context, segment, segment, 0);
    if (end === undefined) return segment;
    windowed = sourceSlice(segment, segment, 0, end);
    windowed.overlongWindow = {
      source: segment, sourceSegIndex: segment.src!.segIndex, sourceCharOffset: segment.src!.charOffset, end,
    };
  }
  // A refused justified unit ends with this member (fitJustifiedCompression),
  // which now goes on as its window.
  if (context.breakerState.justifiedUnitEnd === segment) context.breakerState.justifiedUnitEnd = windowed;
  return windowed;
}

/** Placing the piece that holds a window's end (which only a path admitting
 * an overflowing segment whole does) queues the rest right after it. */
export function releaseOverlongRest(queue: { unshift(segment: LayoutSeg): void }, segment: LayoutTextSeg): void {
  const owned = ownedWindow(segment);
  if (owned !== undefined) queue.unshift(restAfter(segment, owned.window));
}
