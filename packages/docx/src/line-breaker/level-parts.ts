import { graphemeClusterOffsets } from '@silurus/ooxml-core';
import { computeLineVisualOrder, resolveLevelUnits, segmentsHaveRtl, type LineOrderModel } from '../bidi-line.js';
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

/** Whether the spaces that end a line would be drawn past its start edge:
 * left of right-to-left text that stands leftmost on a left-to-right line, or
 * the mirror of it. `levels` are those of the last segment's text. */
function endSpacesStandOutside(
  line: readonly unknown[], levels: readonly number[], baseRtl: boolean, model: LineOrderModel,
): boolean {
  const own = levels.at(-1)!;
  if ((own % 2 === 0) !== baseRtl) return false;
  // UAX #9 L2 within the segment: its last character is outermost only where
  // no stretch around it runs the other way.
  for (let rest = levels; ;) {
    const lowest = Math.min(...rest);
    if (lowest % 2 !== own % 2) return false;
    if (lowest === own) break;
    rest = rest.slice(rest.lastIndexOf(lowest) + 1);
  }
  return computeLineVisualOrder(line, baseRtl, model).order.at(baseRtl ? -1 : 0) === line.length - 1;
}

/**
 * The parts of each text segment of a closed line between its changes of the
 * resolved UAX #9 level; no entry for a segment of one level. A line places
 * and paints whole segments, so a number and the space after it, or a sign
 * and its number, need a segment each where L2 parts them. The spaces that end
 * the line stay in the isolate of their run (WORD_RUN_DIRECTION_ISOLATE). At a
 * soft line end (`soft`) those past the line's start edge are divided from
 * their text, so that they hang at its end (UAX #9 L1), and before mode 15
 * those after right-to-left text stay with it.
 */
export function lineLevelParts(
  line: readonly unknown[], baseRtl: boolean, model: LineOrderModel,
  soft?: Readonly<{ beforeMode15: boolean }>,
): ReadonlyMap<unknown, readonly SegmentPart[]> | undefined {
  if (!baseRtl && !segmentsHaveRtl(line)) return undefined;
  // The object after the line keeps its spaces out of L1.
  const units = resolveLevelUnits([...line, {}], baseRtl, model);
  if (!units) return undefined;
  const last = line.at(-1) as Partial<LayoutTextSeg> | undefined;
  const visible = soft ? last?.text?.replace(/ +$/u, '').length ?? 0 : 0;
  const endSpaces = visible > 0 && visible < last!.text!.length ? visible : undefined;
  const hangs = endSpaces !== undefined && endSpacesStandOutside(line, units.filter(
    ({ parentIndex, startUTF16, level }) => parentIndex === line.length - 1 && startUTF16 < endSpaces && level !== REMOVED_LEVEL,
  ).map(({ level }) => level), baseRtl, model);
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
    if (segment === last && endSpaces !== undefined) {
      const cut = parts.at(-1)!.start === endSpaces;
      if (hangs && !cut) parts.push({ start: endSpaces });
      else if (!hangs && cut && soft!.beforeMode15 && current! % 2 === 0) parts.pop();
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
