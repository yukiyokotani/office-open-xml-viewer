import { graphemeClusterOffsets } from '@silurus/ooxml-core';
import { canBisectPrefixFit, RESET_SLICED_TEXT_MEASUREMENT, slicedTextMetadata, snapToCharsClass } from './advance.js';
import { placedUnitOf } from './ruby-cell.js';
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
 * mutates, is the only copy of the rest: it is never queued, only read again
 * by the next window or placed with the piece (wholeOverlongRest). */
export interface OverlongWindowContext {
  readonly maxWidth: number;
  readonly availW: () => number;
  readonly characterGrid?: DocGridCtx;
  readonly scale: number;
  readonly strNaturalAdvance: (segment: LayoutTextSeg, text: string) => number;
  readonly prospectiveSnapAdvance: (segment: LayoutTextSeg, natural: number) => number;
  readonly reservePrefixWork: (utf16Units: number) => void;
  readonly breakerState: {
    justifiedUnitEnd: LayoutSeg | undefined;
    readonly queue: { unshift(segment: LayoutSeg): void };
  };
}

/** The shortest segment worth a window, in UTF-16 code units. */
const FIRST_WINDOW = 256;

/** Lines of ink a window holds beyond its start. Lookahead through a word
 * joined from several runs stops at as many lines of ink (atomic-units.ts,
 * line-gaps.ts): no compression shrinks ink by that factor and only one
 * character hangs, so no line admits what lies past it. */
export const WINDOW_LINES = 4;

/** The ink a lookahead bound counts for a piece of advance `advance`: all
 * of it, or, when the piece holds a U+0020 or U+3000 space (which may hang
 * or compress at a line end), the advance of its first run of other
 * characters that starts with a visible one (a default-ignorable code point,
 * such as U+2060 WORD JOINER, has no advance and starts no run): the
 * difference of two contiguous prefixes of the piece
 * (`prefixAdvance`; a space-stripped string is no range of its segment).
 * Counting less ink only reads further. A unit whose every piece holds a
 * space (glue characters protect the spaces beside them) still counts its
 * words' ink, so its lookahead stays bounded. */
export function inkAdvance(text: string, advance: number, prefixAdvance: (end: number) => number): number {
  if (!/[ \u3000]/u.test(text)) return advance;
  const start = text.search(/[^ \u3000\p{Default_Ignorable_Code_Point}]/u);
  if (start < 0) return 0;
  const length = text.slice(start).search(/[ \u3000]/u);
  const end = length < 0 ? text.length : start + length;
  return Math.max(0, (end === text.length ? advance : prefixAdvance(end)) - (start === 0 ? 0 : prefixAdvance(start)));
}

/** The ascending break offsets inside (start, end], rebased to `start`,
 * reading only those (a source broken into many windows reads each once). */
function windowSeaBreaks(offsets: readonly number[] | undefined, start: number, end: number): readonly number[] | undefined {
  if (offsets === undefined) return undefined;
  let index = 0;
  let high = offsets.length;
  while (index < high) {
    const middle = (index + high) >>> 1;
    if (offsets[middle]! <= start) index = middle + 1;
    else high = middle;
  }
  const out: number[] = [];
  for (; index < offsets.length && offsets[index]! <= end; index += 1) out.push(offsets[index]! - start);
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
    // The paragraph-final ideographic spaces (prepareBreakQueue) end the
    // source: only the piece reaching its end holds them.
    paragraphFinalIdeographicSpaceTail: end < source.text.length ? undefined : source.paragraphFinalIdeographicSpaceTail,
    paragraphFinalIdeographicSpaceLocalCount: end < source.text.length ? undefined : source.paragraphFinalIdeographicSpaceLocalCount,
    paragraphFinalIdeographicSpaceCount: end < source.text.length ? undefined : source.paragraphFinalIdeographicSpaceCount,
    paragraphFinalIdeographicSpaceTailStart: end < source.text.length ? undefined : source.paragraphFinalIdeographicSpaceTailStart,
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

/** Whether text of `segment`'s source follows it unread: the queue's next
 * segment follows that text, not `segment`, so no unit joins across. */
export function holdsUnreadText(segment: LayoutSeg): boolean {
  if (!('text' in segment)) return false;
  const owned = ownedWindow(segment);
  return owned !== undefined && owned.window.end < owned.window.source.text.length;
}

/** The first character after `segment` in its source, when text of the
 * source follows it unread (holdsUnreadText): lookahead past `segment`
 * reads it there, not in the queue. Null when no text of `segment`'s source
 * is unread. */
export function unreadFollowingCharacter(segment: LayoutSeg): string | null {
  if (!holdsUnreadText(segment)) return null;
  const window = (segment as LayoutTextSeg).overlongWindow!;
  return String.fromCodePoint(window.source.text.codePointAt(window.end)!);
}

function eligible(context: OverlongWindowContext, segment: LayoutTextSeg): boolean {
  return segment.text.length > FIRST_WINDOW && segment.src !== undefined && !(segment.withinWindowInk !== undefined && segment.withinWindowInk <= windowInkBound(context))
    && placedUnitOf(segment) === undefined && segment.fitTextRegionIndex === undefined
    && !segment.tateChuYoko && segment.metricOnly !== true && !segment.optionalHyphen
    // Signed spacing outside the advance floor (a negative fitText gap) can
    // make a longer prefix narrower: no prefix bounds what follows it.
    && canBisectPrefixFit(segment, context.characterGrid, context.scale);
}

/** A snapped Latin or complex-script block rounds up as a whole
 * (snapToCharsAllocatedWidthPx): its pieces' snapped advances do not add up
 * to its own. Its natural advance does, and its allocation in any line block
 * is at least that natural advance less one cell of the block's slack. */
function blockSnapped(context: OverlongWindowContext, segment: LayoutTextSeg): boolean {
  return ['latin', 'complexScript'].includes(snapToCharsClass(segment, context.characterGrid) ?? '');
}

/** A window holds more ink than this, past its last cluster. */
function windowInkBound(context: OverlongWindowContext): number {
  return WINDOW_LINES * Math.max(context.maxWidth, context.availW());
}

/** Longest stretch of visible text measured as one piece, in UTF-16 units. */
const INK_CHUNK = 256;

function isHangingSpace(code: number): boolean {
  return code === 0x20 || code === 0x3000;
}

/** The end of the shortest window from `start` holding more than
 * WINDOW_LINES lines of ink, or undefined when the rest holds no more.
 * Ink is the advance of the visible text: spaces (U+0020, U+3000) may hang
 * past the line end or compress, so they count for none. Each stretch of
 * visible text is measured as its own slice of the source, so it is shaped
 * as it is placed. */
function windowEnd(context: OverlongWindowContext, segment: LayoutTextSeg, source: LayoutTextSeg, start: number): number | undefined {
  const text = source.text;
  const block = blockSnapped(context, source);
  const bound = windowInkBound(context) + (block ? (context.characterGrid?.characterPitchPt ?? 0) * context.scale : 0);
  let ink = 0;
  let position = start;
  while (position < text.length) {
    while (position < text.length && isHangingSpace(text.charCodeAt(position))) position += 1;
    let stretchEnd = position;
    const limit = Math.min(text.length, position + INK_CHUNK);
    while (stretchEnd < limit && !isHangingSpace(text.charCodeAt(stretchEnd))) stretchEnd += 1;
    // Never measure half of a surrogate pair.
    if (stretchEnd < text.length && stretchEnd > position
      && (text.charCodeAt(stretchEnd - 1) & 0xfc00) === 0xd800) stretchEnd += 1;
    if (stretchEnd <= position) break;
    context.reservePrefixWork(stretchEnd - position);
    const stretch = sourceSlice(segment, source, position, stretchEnd);
    const natural = context.strNaturalAdvance(stretch, stretch.text);
    ink += block ? natural : context.prospectiveSnapAdvance(stretch, natural);
    position = stretchEnd;
    if (ink > bound) {
      // The ink so far ends at the first cluster boundary from here; the
      // window takes one more cluster, so its ink past its last cluster is
      // over the bound. Boundaries are read from the window's start (itself
      // a boundary): one depends on the text on both sides of it, so only
      // those inside the text read count.
      for (let extra = 64; ; extra *= 2) {
        const readEnd = Math.min(text.length, position + extra);
        context.reservePrefixWork(readEnd - start);
        const read = text.slice(start, readEnd);
        const boundaries = graphemeClusterOffsets(read)
          .filter((offset) => offset >= position - start && offset > 0 && (offset < read.length || readEnd === text.length));
        if (boundaries.length >= 2) {
          const end = start + boundaries[1]!;
          if (end >= text.length) return undefined;
          return end - start >= FIRST_WINDOW ? end : boundaryFrom(context, text, start, start + FIRST_WINDOW);
        }
        if (readEnd === text.length) return undefined;
      }
    }
  }
  return undefined;
}

/** The first cluster boundary of `text` at or after `offset`, read from
 * `start` (itself a boundary), or undefined at the text's end. A window holds
 * at least FIRST_WINDOW code units: an emergency split never takes a window
 * as one minimal unit (a cluster with its hanging spaces or kinsoku marks)
 * and so places its whole rest with it. */
function boundaryFrom(context: OverlongWindowContext, text: string, start: number, offset: number): number | undefined {
  for (let extra = 64; ; extra *= 2) {
    const readEnd = Math.min(text.length, offset + extra);
    context.reservePrefixWork(readEnd - start);
    const read = text.slice(start, readEnd);
    const boundary = graphemeClusterOffsets(read)
      .find((candidate) => candidate >= offset - start && (candidate < read.length || readEnd === text.length));
    if (boundary !== undefined) return start + boundary < text.length ? start + boundary : undefined;
    if (readEnd === text.length) return undefined;
  }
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
      // A piece whose text no longer matches its source offsets is read with
      // the whole rest after it.
      windowed = wholeOverlongRest(segment)!;
    } else {
      const length = window.source.text.length;
      const found = windowEnd(context, segment, window.source, start);
      // A window widened from this start keeps at least its widened end.
      const widened = window.minStart === start && window.minEnd !== undefined;
      const end = widened ? Math.max(found ?? length, window.minEnd!) : found ?? length;
      windowed = sourceSlice(segment, window.source, start, end);
      if (end < length || widened) windowed.overlongWindow = { ...window, end };
      else windowed.withinWindowInk = windowInkBound(context);
    }
  } else {
    if (!eligible(context, segment)) return segment;
    const end = windowEnd(context, segment, segment, 0);
    if (end === undefined) {
      // Pieces cut from it hold less ink still: none is searched again.
      windowed = { ...segment, withinWindowInk: windowInkBound(context) };
    } else {
      windowed = sourceSlice(segment, segment, 0, end);
      windowed.overlongWindow = {
        source: segment, sourceSegIndex: segment.src!.segIndex, sourceCharOffset: segment.src!.charOffset, end,
      };
    }
  }
  // A refused justified unit ends with this member (fitJustifiedCompression),
  // which now goes on as its window.
  if (context.breakerState.justifiedUnitEnd === segment) context.breakerState.justifiedUnitEnd = windowed;
  return windowed;
}

/** Queue `segment` again as a window twice as long, when it is the piece
 * holding a window's end and a split was about to place it whole: the
 * window's end is no line break, so its minimal unit (a cluster with its
 * hanging spaces, kinsoku marks or combining marks) may go on past it. The
 * caller ends its processing of `segment` before changing any line state.
 * Lengths double, so a unit of n code units is found reading O(n). */
export function requeueWiderWindow(context: OverlongWindowContext, segment: LayoutTextSeg): boolean {
  const owned = ownedWindow(segment);
  if (owned === undefined) return false;
  const { window, start } = owned;
  const source = window.source;
  if (window.end >= source.text.length || !source.text.startsWith(segment.text, start)) return false;
  const minEnd = boundaryFrom(context, source.text, start, start + 2 * Math.max(FIRST_WINDOW, window.end - start))
    ?? source.text.length;
  const wider = sourceSlice(segment, source, start, minEnd);
  wider.overlongWindow = { ...window, end: minEnd, minEnd, minStart: start };
  if (context.breakerState.justifiedUnitEnd === segment) context.breakerState.justifiedUnitEnd = wider;
  context.breakerState.queue.unshift(wider);
  return true;
}

/** The whole rest of the source from `segment`, when `segment` is the piece
 * holding a window's end. Placing that piece whole (which only a path
 * admitting an overflowing segment whole does, the window being wider than
 * any line) places the whole rest with it, as placing the unwindowed
 * segment would: nothing is queued, so no copy of the piece left on the line
 * or in a queue snapshot holds the rest twice. */
export function wholeOverlongRest(segment: LayoutTextSeg): LayoutTextSeg | undefined {
  const owned = ownedWindow(segment);
  if (owned === undefined) return undefined;
  const { window, start } = owned;
  if (!window.source.text.startsWith(segment.text, start)) {
    return { ...segment, ...RESET_SLICED_TEXT_MEASUREMENT, text: segment.text + window.source.text.slice(window.end),
      ...slicedTextMetadata(window.source, start, window.source.text.length), overlongWindow: undefined };
  }
  return sourceSlice(segment, window.source, start, window.source.text.length);
}
