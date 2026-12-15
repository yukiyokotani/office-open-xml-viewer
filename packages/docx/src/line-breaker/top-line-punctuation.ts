// WORD_TOP_LINE_PUNCTUATION_COMPRESSION (ECMA-376 §17.3.1.43 topLinePunct):
// a measured full-width opening mark that starts a line loses the leading half
// of its cell. The breaker widens that line's room by the half cell
// (LineBreakerState.lineStartCompressionPx) and the line plan starts the line
// that much earlier (LayoutLine.lineStartCompressionPx).

import { graphemeClusterOffsets } from '@silurus/ooxml-core';
import {
  WORD_TOP_LINE_COMPRESSED_PUNCTUATION,
  wordTopLinePunctuationLanguage,
} from '../layout/line-compatibility.js';
import { isInklessLineItem } from './break-queue.js';
import { segmentPunctuationRange } from './language-parts.js';
import type { DocGridCtx, LayoutSeg, LayoutTextSeg, WrapLayoutCtx } from './model.js';

/** The opening mark `seg` starts with, when the mark is in the scope of
 * WORD_TOP_LINE_PUNCTUATION_COMPRESSION: a left-to-right run whose East Asian
 * language, read at the mark's own language range, is one the rule names. */
export function topLineMark(seg: LayoutTextSeg): string | undefined {
  if (seg.topLinePunct !== true || seg.rtl === true
    || !WORD_TOP_LINE_COMPRESSED_PUNCTUATION.has(seg.text.charAt(0))) return undefined;
  const range = seg.languageRanges === undefined ? undefined : segmentPunctuationRange(seg, 0);
  const language = range ? range.langEastAsia : seg.eastAsiaLanguage;
  if (!wordTopLinePunctuationLanguage(language)) return undefined;
  // Every mark is one BMP unit; a combining sequence on it is another cluster.
  // Only the head is segmented, so a long segment costs nothing per line.
  const head = seg.text.slice(0, 8);
  return (graphemeClusterOffsets(head)[0] ?? head.length) === 1 ? head.charAt(0) : undefined;
}

/** Whether the first inked item of `line` is text starting with such a mark. */
export function lineStartsWithTopLineMark(line: readonly LayoutSeg[]): boolean {
  const first = line.find((item) => !isInklessLineItem(item));
  return first !== undefined && 'text' in first && topLineMark(first) !== undefined;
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
export function topLineAllowance(head: LayoutSeg, context: TopLineAllowanceContext): number {
  if (!('text' in head) || !topLineAllowanceAvailable(context.wrapCtx)) return 0;
  const mark = topLineMark(head);
  if (mark === undefined) return 0;
  const advance = context.strAdvance(head, mark);
  const grid = context.characterGrid;
  if (grid?.type === 'linesAndChars' && grid.characterPitchPt
    && Math.abs(advance - grid.characterPitchPt * context.scale) > PITCH_TOLERANCE_PX) return 0;
  return advance / 2;
}

/** Sub-pixel measurement noise between a mark's advance and the grid pitch. */
const PITCH_TOLERANCE_PX = 0.01;
