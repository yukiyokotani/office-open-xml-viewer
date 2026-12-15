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
import type { LayoutSeg, LayoutTextSeg } from './model.js';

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

/** The half cell a line led by `head` gains: half the advance of its mark. */
export function topLineAllowance(
  head: LayoutSeg,
  strAdvance: (segment: LayoutTextSeg, text: string) => number,
): number {
  if (!('text' in head)) return 0;
  const mark = topLineMark(head);
  return mark === undefined ? 0 : strAdvance(head, mark) / 2;
}
