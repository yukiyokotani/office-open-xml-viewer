// WORD_TOP_LINE_PUNCTUATION_COMPRESSION (ECMA-376 §17.3.1.43 topLinePunct):
// a measured full-width opening mark that starts a line loses the leading half
// of its cell. The breaker widens that line's room by the half cell
// (LineBreakerState.lineStartCompressionPx) and the line plan starts the line
// that much earlier (LayoutLine.lineStartCompressionPx).

import {
  WORD_TOP_LINE_COMPRESSED_PUNCTUATION,
  wordTopLinePunctuationLanguage,
} from '../layout/line-compatibility.js';
import { isInklessLineItem } from './break-queue.js';
import { segmentPunctuationRange } from './language-parts.js';
import type { DocGridCtx, LayoutSeg, LayoutTextSeg, WrapLayoutCtx } from './model.js';

let segmenter: Intl.Segmenter | null | undefined;

/** The realm's extended-grapheme segmenter (UAX #29), or null where the
 * runtime has none: then no mark is compressed and every line whose half
 * cell matters is laid out again without it (graphemeBoundaryBefore). */
function graphemeSegmenter(): Intl.Segmenter | null {
  if (segmenter === undefined) {
    segmenter = typeof Intl !== 'undefined' && typeof Intl.Segmenter === 'function'
      ? new Intl.Segmenter(undefined, { granularity: 'grapheme' }) : null;
  }
  return segmenter;
}

/** The start of the last grapheme cluster of `text` (UAX #29), or undefined
 * without a segmenter. */
export function lastGraphemeStart(text: string): number | undefined {
  const graphemes = graphemeSegmenter();
  if (graphemes === null) return undefined;
  let start = 0;
  for (const grapheme of graphemes.segment(text)) start = grapheme.index;
  return start;
}

/** How many items past a mark are searched for the character after it. */
const MARK_LOOKAHEAD_ITEMS = 16;

/** The opening mark `seg` starts with, when the mark is in the scope of
 * WORD_TOP_LINE_PUNCTUATION_COMPRESSION: a left-to-right run whose East Asian
 * language, read at the mark's own language range, is one the rule names,
 * and the mark is a grapheme cluster of its own (UAX #29). The character
 * that decides that may lie in a later segment or run: `following` gives the
 * items after `seg`. Where it cannot be read, the mark is not compressed. */
export function topLineMark(seg: LayoutTextSeg, following: Iterable<LayoutSeg>): string | undefined {
  if (seg.topLinePunct !== true || seg.rtl === true
    || !WORD_TOP_LINE_COMPRESSED_PUNCTUATION.has(seg.text.charAt(0))) return undefined;
  const range = seg.languageRanges === undefined ? undefined : segmentPunctuationRange(seg, 0);
  const language = range ? range.langEastAsia : seg.eastAsiaLanguage;
  if (!wordTopLinePunctuationLanguage(language)) return undefined;
  const graphemes = graphemeSegmenter();
  if (graphemes === null) return undefined;
  // Every mark is one BMP unit that is not Prepend, Regional_Indicator or
  // Extended_Pictographic, so whether a boundary follows it depends on the
  // next character only (UAX #29 GB9, GB9a). Text that ends with the mark,
  // or meets an object or a break after it, leaves the mark its own cluster.
  let text = seg.text.slice(0, 8);
  if (text.length < 2) {
    let searched = 0;
    for (const item of following) {
      if (searched++ >= MARK_LOOKAHEAD_ITEMS) return undefined;
      if (isInklessLineItem(item)) continue;
      if (!('text' in item)) break;
      if (item.text.length === 0) continue;
      text += item.text.slice(0, 8);
      break;
    }
  }
  const first = graphemes.segment(text)[Symbol.iterator]().next().value;
  return first?.segment.length === 1 ? text.charAt(0) : undefined;
}

/** Whether the first inked item of `line` is text starting with such a mark;
 * `after` gives what follows the line. */
export function lineStartsWithTopLineMark(line: readonly LayoutSeg[], after: Iterable<LayoutSeg>): boolean {
  const index = line.findIndex((item) => !isInklessLineItem(item));
  const first = line[index];
  return first !== undefined && 'text' in first
    && topLineMark(first, concat(line.slice(index + 1), after)) !== undefined;
}

function* concat(head: Iterable<LayoutSeg>, tail: Iterable<LayoutSeg>): IterableIterator<LayoutSeg> {
  yield* head;
  yield* tail;
}

/** Whether a line of this paragraph pass may take the half cell at all.
 * Only lines no float touches were measured, and whether a float narrows,
 * offsets, splits or moves a line is known only once that line is placed,
 * after kinsoku has chosen what leads it. So the line breaker (at a line
 * start) and kinsoku retraction (for the line it fills next) both read this
 * one paragraph-wide fact: no exclusion can reach any of its lines. */
export function topLineAllowanceAvailable(wrapCtx: WrapLayoutCtx | undefined): boolean {
  if (wrapCtx === undefined) return true;
  return wrapCtx.hasExclusions === undefined
    ? wrapCtx.floats.length === 0 && wrapCtx.lineWindow === undefined
    : !wrapCtx.hasExclusions;
}

/** What {@link topLineAllowance} reads of its paragraph pass. */
export interface TopLineAllowanceContext {
  readonly wrapCtx?: WrapLayoutCtx;
  readonly strAdvance: (segment: LayoutTextSeg, text: string) => number;
  readonly characterGrid?: DocGridCtx;
  readonly scale: number;
}

/** The half cell a line led by `head` gains: half the advance of its mark,
 * or 0 where {@link topLineAllowanceAvailable} refuses it.
 *
 * On a linesAndChars grid (§17.6.5) the controls measured only marks whose
 * advance is the grid's character pitch; whether a mark of another size loses
 * half its own advance or half a pitch was not measured, so such a mark keeps
 * its whole cell. */
export function topLineAllowance(
  head: LayoutSeg,
  following: Iterable<LayoutSeg>,
  context: TopLineAllowanceContext,
): number {
  if (!('text' in head) || !topLineAllowanceAvailable(context.wrapCtx)) return 0;
  const mark = topLineMark(head, following);
  if (mark === undefined) return 0;
  const advance = context.strAdvance(head, mark);
  const grid = context.characterGrid;
  if (grid?.type === 'linesAndChars' && grid.characterPitchPt
    && Math.abs(advance - grid.characterPitchPt * context.scale) > PITCH_TOLERANCE_PX) return 0;
  return advance / 2;
}

/** Sub-pixel measurement noise between a mark's advance and the grid pitch. */
const PITCH_TOLERANCE_PX = 0.01;
