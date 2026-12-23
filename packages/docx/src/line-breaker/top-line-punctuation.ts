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
 * runtime has none: then no mark is compressed. */
function graphemeSegmenter(): Intl.Segmenter | null {
  if (segmenter === undefined) {
    segmenter = typeof Intl !== 'undefined' && typeof Intl.Segmenter === 'function'
      ? new Intl.Segmenter(undefined, { granularity: 'grapheme' }) : null;
  }
  return segmenter;
}

/** How many items past a mark are searched for the character after it. */
const MARK_LOOKAHEAD_ITEMS = 16;

/** The opening mark `seg` holds at `from`, where a line starts, when the mark is in the scope of
 * WORD_TOP_LINE_PUNCTUATION_COMPRESSION: a left-to-right run whose East Asian
 * language, read at the mark's own language range, is one the rule names,
 * and the mark is a grapheme cluster of its own (UAX #29). The character
 * that decides that may lie in a later segment or run: `following` gives the
 * items after `seg`. Where it cannot be read, the mark is not compressed. */
export function topLineMark(seg: LayoutTextSeg, following: Iterable<LayoutSeg>, from = 0): string | undefined {
  // The line starts at its first inked grapheme: zero-width controls before
  // the mark draw nothing (isTopLineInkless).
  const start = from + leadingZeroWidthControls(from === 0 ? seg.text : seg.text.slice(from));
  if (seg.topLinePunct !== true || seg.rtl === true
    || !WORD_TOP_LINE_COMPRESSED_PUNCTUATION.has(seg.text.charAt(start))) return undefined;
  const range = seg.languageRanges === undefined ? undefined : segmentPunctuationRange(seg, start);
  const language = range ? range.langEastAsia : seg.eastAsiaLanguage;
  if (!wordTopLinePunctuationLanguage(language)) return undefined;
  const graphemes = graphemeSegmenter();
  if (graphemes === null) return undefined;
  // Every mark is one BMP unit that is not Prepend, Regional_Indicator or
  // Extended_Pictographic, so whether a boundary follows it depends on the
  // next character only (UAX #29 GB9, GB9a). Text that ends with the mark,
  // or meets an object or a break after it, leaves the mark its own cluster.
  let text = seg.text.slice(start, start + 8);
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

/** Zero-width controls that draw nothing: ZWSP, ZWNJ, ZWJ, word joiner and
 * the zero-width no-break space. */
const ZERO_WIDTH_CONTROL_RE = /[\u200b-\u200d\u2060\ufeff]/y;

/** How many zero-width controls `text` starts with. */
function leadingZeroWidthControls(text: string): number {
  let index = 0;
  for (;;) {
    ZERO_WIDTH_CONTROL_RE.lastIndex = index;
    if (!ZERO_WIDTH_CONTROL_RE.test(text)) return index;
    index += 1;
  }
}

/** Whether `item` leaves a line without ink for the line-start decision: an
 * inkless item (isInklessLineItem), or text of zero-width controls only. */
export function isTopLineInkless(item: LayoutSeg): boolean {
  return isInklessLineItem(item)
    || ('text' in item && item.text.length > 0 && leadingZeroWidthControls(item.text) === item.text.length);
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

/** The half cell a line led by `head` (its text from `from` on) gains: half the advance of its mark,
 * or 0 where {@link topLineAllowanceAvailable} refuses it.
 *
 * On a linesAndChars grid (§17.6.5) the controls measured only marks whose
 * advance is the grid's character pitch; whether a mark of another size loses
 * half its own advance or half a pitch was not measured, so such a mark keeps
 * its whole cell, as does every mark on a grid with no positive pitch. */
export function topLineAllowance(
  head: LayoutSeg,
  following: Iterable<LayoutSeg>,
  context: TopLineAllowanceContext,
  from = 0,
): number {
  if (!('text' in head) || !topLineAllowanceAvailable(context.wrapCtx)) return 0;
  const mark = topLineMark(head, following, from);
  if (mark === undefined) return 0;
  const advance = context.strAdvance(head, mark);
  const grid = context.characterGrid;
  if (grid?.type === 'linesAndChars' && !((grid.characterPitchPt ?? 0) > 0
    && Math.abs(advance - (grid.characterPitchPt ?? 0) * context.scale) <= PITCH_TOLERANCE_PX)) return 0;
  return advance / 2;
}

/** Sub-pixel measurement noise between a mark's advance and the grid pitch. */
const PITCH_TOLERANCE_PX = 0.01;
