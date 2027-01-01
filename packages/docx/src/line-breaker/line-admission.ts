import type { createLineBreakerState, SnapBlockState } from './break-queue.js';
import { popMixedLineItem } from './mixed-space-fit.js';
import type { LayoutTextSeg } from './model.js';

type BreakerState = ReturnType<typeof createLineBreakerState>;

/** The line state one admission (performAddToLine) changes besides the pen:
 * the line's extents and the per-line facts derived from its items. Every
 * other field of the breaker state belongs to the line as a whole (its band,
 * its float gap, its place in the paragraph) and outlives any one item. */
const LINE_ADMISSION_KEYS = [
  'justifiedUnitEnd',
  'justifiedGapModel',
  'latinLineEligible',
  'latinFirstGap',
  'latinLineRoomPx',
  'lineLabelShiftPx',
  'lineHasInk',
  'lineAnchorMetrics',
  'lineTabMetrics',
  'lineSpaceMetrics',
  'lineHasContent',
  'lineHeight',
  'lineAscent',
  'lineDescent',
  'lineSignedDescent',
  'lineSignedAscent',
  'lineUnmovedAscent',
  'lineUnmovedDescent',
  'lineIntendedSingle',
  'lineHasInlinePicture',
  'lineHasEquation',
  'linePictureMarkSingle',
  'lineObjectBaselineMinimum',
  'lineObjectAdvanceMinimum',
  'lineGridCountSingle',
  'lineLatinGridCountSingle',
  'lineVisibleAscent',
  'lineVisibleDescent',
  'lineVisibleIntendedSingle',
  'lineHasVisibleMetrics',
  'lineHasRuby',
  'lineEastAsian',
] as const satisfies readonly (keyof BreakerState)[];

type LineAdmissionKey = typeof LINE_ADMISSION_KEYS[number];

/** One record per item of the current line, in line order: the line before
 * the item, what the item added to the pen, and the box it was admitted
 * with. Any suffix of the line can therefore be taken back
 * (retractLineItems), and the head of a split item admitted again, with the
 * line's extents recomputed rather than kept. */
export interface LineAdmission extends Readonly<Pick<BreakerState, LineAdmissionKey>> {
  /** The open snapToChars script block and the pads of its two edge members,
   * which a joining member re-allocates. */
  readonly snapBlock: SnapBlockState | null;
  readonly blockLeadingPadPx: number | undefined;
  readonly blockTrailingPadPx: number | undefined;
  readonly latinLineGapCount: number;
  /** The Latin space compression this item was admitted with. */
  readonly latinAppliedPx: number;
  readonly latinAppliedGapCount: number;
  /** The pen advance the admission added to the line. */
  advancePx: number;
  /** The item's own measured width as admitted (a later space compression
   * narrows the item and the line together). */
  measuredPx: number;
  readonly h: number;
  readonly asc: number;
  readonly desc: number;
}

export function captureLineAdmission(
  breakerState: BreakerState,
  h: number,
  asc: number,
  desc: number,
): LineAdmission {
  const block = breakerState.snapBlock;
  return {
    // This snapshot is on every admission. Fixed properties avoid the
    // dynamic reads and writes of copying the rollback fields in a loop.
    justifiedUnitEnd: breakerState.justifiedUnitEnd,
    justifiedGapModel: breakerState.justifiedGapModel,
    latinLineEligible: breakerState.latinLineEligible,
    latinFirstGap: breakerState.latinFirstGap,
    latinLineRoomPx: breakerState.latinLineRoomPx,
    lineLabelShiftPx: breakerState.lineLabelShiftPx,
    lineHasInk: breakerState.lineHasInk,
    lineAnchorMetrics: breakerState.lineAnchorMetrics,
    lineTabMetrics: breakerState.lineTabMetrics,
    lineSpaceMetrics: breakerState.lineSpaceMetrics,
    lineHasContent: breakerState.lineHasContent,
    lineHeight: breakerState.lineHeight,
    lineAscent: breakerState.lineAscent,
    lineDescent: breakerState.lineDescent,
    lineSignedDescent: breakerState.lineSignedDescent,
    lineSignedAscent: breakerState.lineSignedAscent,
    lineUnmovedAscent: breakerState.lineUnmovedAscent,
    lineUnmovedDescent: breakerState.lineUnmovedDescent,
    lineIntendedSingle: breakerState.lineIntendedSingle,
    lineHasInlinePicture: breakerState.lineHasInlinePicture,
    lineHasEquation: breakerState.lineHasEquation,
    linePictureMarkSingle: breakerState.linePictureMarkSingle,
    lineObjectBaselineMinimum: breakerState.lineObjectBaselineMinimum,
    lineObjectAdvanceMinimum: breakerState.lineObjectAdvanceMinimum,
    lineGridCountSingle: breakerState.lineGridCountSingle,
    lineLatinGridCountSingle: breakerState.lineLatinGridCountSingle,
    lineVisibleAscent: breakerState.lineVisibleAscent,
    lineVisibleDescent: breakerState.lineVisibleDescent,
    lineVisibleIntendedSingle: breakerState.lineVisibleIntendedSingle,
    lineHasVisibleMetrics: breakerState.lineHasVisibleMetrics,
    lineHasRuby: breakerState.lineHasRuby,
    lineEastAsian: breakerState.lineEastAsian,
    snapBlock: block,
    blockLeadingPadPx: block?.first.snapGridLeadingPadPx,
    blockTrailingPadPx: block?.last.snapGridTrailingPadPx,
    latinLineGapCount: breakerState.latinLineGaps.length,
    latinAppliedPx: breakerState.latinAppliedPx,
    latinAppliedGapCount: breakerState.latinAppliedGapCount,
    advancePx: 0,
    measuredPx: 0,
    h,
    asc,
    desc,
  };
}

function measuredWidthOf(item: BreakerState['currentLine'][number]): number {
  return 'measuredWidth' in item && typeof item.measuredWidth === 'number' ? item.measuredWidth : 0;
}

/** Record the admission of the line's last item. */
export function recordLineAdmission(
  breakerState: BreakerState,
  admission: LineAdmission,
  penBeforePx: number,
): void {
  admission.advancePx = breakerState.currentWidth - penBeforePx;
  admission.measuredPx = measuredWidthOf(breakerState.currentLine.at(-1)!);
  breakerState.admissions.push(admission);
}

/** Take the line's items from `start` on back. The line returns to its
 * state before item `start` was admitted: its pen, its extents, its open
 * snapToChars block (the block's edge members take their pads back) and its
 * Latin gaps, whose spaces keep the compression the last remaining item was
 * admitted with. Returns the items taken. */
export function retractLineItems(
  breakerState: BreakerState,
  start: number,
): BreakerState['currentLine'] {
  const line = breakerState.currentLine;
  const admissions = breakerState.admissions;
  if (admissions.length !== line.length) {
    throw new Error('Line admissions do not describe the current line');
  }
  if (start >= line.length) return [];
  const taken = line.slice(start);
  for (let index = line.length - 1; index >= start; index -= 1) {
    const admission = admissions[index]!;
    breakerState.currentWidth -= admission.advancePx + (measuredWidthOf(line[index]!) - admission.measuredPx);
    popMixedLineItem(breakerState);
  }
  const before = admissions[start]!;
  // Compression already written into the pieces (none is then pending) stays.
  if (breakerState.latinAppliedPx > 0) {
    const kept = admissions[start - 1];
    const keptPx = kept?.latinAppliedPx ?? 0;
    breakerState.currentWidth += breakerState.latinAppliedPx - keptPx;
    breakerState.latinAppliedPx = keptPx;
    breakerState.latinAppliedGapCount = kept?.latinAppliedGapCount ?? 0;
  }
  admissions.length = start;
  breakerState.kinsokuBlockedLength = Math.min(breakerState.kinsokuBlockedLength, start);
  breakerState.spacedKinsokuBlockedLength = Math.min(breakerState.spacedKinsokuBlockedLength, start);
  breakerState.unprotectedBlockedLength = Math.min(breakerState.unprotectedBlockedLength, start);
  // Retraction is rare. Keep keyed copying here, so admission can record the
  // fixed state and its metrics in one allocation.
  const values: Record<LineAdmissionKey, unknown> = breakerState;
  for (const key of LINE_ADMISSION_KEYS) values[key] = before[key];
  const block = before.snapBlock;
  if (block) {
    const restorePad = (member: LayoutTextSeg, key: 'snapGridLeadingPadPx' | 'snapGridTrailingPadPx', padPx: number | undefined) => {
      member.measuredWidth += (padPx ?? 0) - (member[key] ?? 0);
      member[key] = padPx;
    };
    restorePad(block.first, 'snapGridLeadingPadPx', before.blockLeadingPadPx);
    restorePad(block.last, 'snapGridTrailingPadPx', before.blockTrailingPadPx);
  }
  breakerState.snapBlock = block;
  breakerState.latinLineGaps.length = before.latinLineGapCount;
  return taken;
}
