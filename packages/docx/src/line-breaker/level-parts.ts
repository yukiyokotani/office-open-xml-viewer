import { graphemeClusterOffsets } from '@silurus/ooxml-core';
import { resolveLevelUnits, segmentsHaveRtl, type LineOrderModel } from '../bidi-line.js';
import type { LayoutTextSeg } from './model.js';
import { hasNativeUnitReceipt } from './native-unit-contract.js';
import { rubyCellOf } from './ruby-cell.js';

/** The level of a character that UAX #9 removes (X9: a joiner, a mark). */
const REMOVED_LEVEL = 255;

/** A stretch `[start, end)` of a segment's text. */
export type SegmentPart = Readonly<{ start: number; end: number }>;

/** Text that keeps one segment: a fixed cell, units already apart, or an
 * explicit control (LRE to PDI), which a piece without it would lose. */
const isOneCell = (segment: LayoutTextSeg): boolean => segment.fitTextRegionIndex !== undefined
  || rubyCellOf(segment) !== undefined || segment.tateChuYoko === true || segment.verticalRun === true
  || hasNativeUnitReceipt(segment) || /[\u202a-\u202e\u2066-\u2069]/u.test(segment.text);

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
  if (!units) return undefined;
  // The last space of a line whose text is of one level hangs beside its word
  // whatever its own level is (WORD_RTL_LINE_END_SPACE_HANGS); on a
  // left-to-right line it does not hang beside right-to-left text.
  const last = units.at(-1);
  if (!ends && last && (baseRtl || units[0]!.level % 2 === 0) && units.every((unit) => unit.level === units[0]!.level || unit === last)
    && /^ +$/u.test((line[last.parentIndex] as LayoutTextSeg).text?.slice(last.startUTF16, last.endUTF16) ?? '')) return undefined;
  let result: Map<unknown, SegmentPart[]> | undefined;
  for (let at = 0; at < units.length;) {
    const { parentIndex } = units[at]!;
    if (parentIndex >= line.length) break;
    const segment = line[parentIndex] as LayoutTextSeg;
    const parts: { start: number }[] = [];
    let current: number | undefined;
    for (; units[at]?.parentIndex === parentIndex; at += 1) {
      const { startUTF16: start, level } = units[at]!;
      // A removed character stays with the text beside it.
      if (parts.length === 0 || (level !== REMOVED_LEVEL && current !== undefined && current !== level)) parts.push({ start });
      if (level !== REMOVED_LEVEL) current = level;
    }
    if (parts.length < 2 || isOneCell(segment)) continue;
    const clusters = new Set(graphemeClusterOffsets(segment.text));
    const whole = parts.filter(({ start }) => start === 0 || clusters.has(start));
    if (whole.length > 1) {
      (result ??= new Map()).set(segment, whole.map(({ start }, index) => (
        { start, end: whole[index + 1]?.start ?? segment.text.length })));
    }
  }
  return result;
}
