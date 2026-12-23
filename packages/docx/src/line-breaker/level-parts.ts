import { resolveLevelUnits, segmentsHaveRtl, type LineOrderModel } from '../bidi-line.js';
import type { LayoutTextSeg } from './model.js';
import { hasNativeUnitReceipt } from './native-unit-contract.js';
import { rubyCellOf } from './ruby-cell.js';

/** The level of a character that UAX #9 removes (X9: a joiner, a mark). */
const REMOVED_LEVEL = 255;

/** A stretch `[start, end)` of a segment's text. */
export type SegmentPart = Readonly<{ start: number; end: number }>;

/** Text that keeps one segment: a fixed cell, or units already apart. */
const isOneCell = (segment: LayoutTextSeg): boolean => segment.fitTextRegionIndex !== undefined
  || rubyCellOf(segment) !== undefined || segment.tateChuYoko === true || segment.verticalRun === true
  || hasNativeUnitReceipt(segment);

/**
 * The parts of each text segment of a closed line between its changes of the
 * resolved UAX #9 level; no entry for a segment of one level. A line places
 * and paints whole segments, so a number and the space after it, or a sign
 * and its number, need a segment each where L2 parts them. The spaces before a
 * soft line end take the level of the line (UAX #9 L1). `ends` marks a line
 * that a paragraph mark or a break ends: there they stay in the isolate of
 * their run (WORD_RUN_DIRECTION_ISOLATE).
 */
export function lineLevelParts(
  line: readonly unknown[], baseRtl: boolean, model: LineOrderModel, ends: boolean,
): ReadonlyMap<unknown, readonly SegmentPart[]> | undefined {
  if (!baseRtl && !segmentsHaveRtl(line)) return undefined;
  const units = resolveLevelUnits(ends ? [...line, {}] : line, baseRtl, model);
  let result: Map<unknown, SegmentPart[]> | undefined;
  for (let at = 0; units && at < units.length;) {
    const { parentIndex } = units[at]!;
    if (parentIndex >= line.length) break;
    const segment = line[parentIndex] as LayoutTextSeg;
    const parts: { start: number; end: number }[] = [];
    let current: number | undefined;
    for (; units[at]?.parentIndex === parentIndex; at += 1) {
      const { startUTF16: start, endUTF16: end, level } = units[at]!;
      // It stays with the text beside it.
      const removed = level === REMOVED_LEVEL;
      if (parts.length > 0 && (removed || current === undefined || current === level)) parts.at(-1)!.end = end;
      else parts.push({ start, end });
      if (!removed) current = level;
    }
    if (parts.length > 1 && !isOneCell(segment)) (result ??= new Map()).set(segment, parts);
  }
  return result;
}
