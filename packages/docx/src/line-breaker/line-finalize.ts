import type { LayoutLine, LayoutTextSeg } from './model.js';

/** Prefix and tail pieces can inherit cluster ranges for the unsplit source.
 * Refresh retained geometry through the same measurement authority. Visible
 * spaces-only admission also defers face metadata to this publication boundary. */
export function finalizeRetainedLineShapes(
  lines: readonly LayoutLine[],
  widthPolicy: 'bounded' | 'intrinsic' | 'unwrapped',
  measureText: (segment: LayoutTextSeg, clusterGeometry?: boolean) => TextMetrics,
): void {
  if (widthPolicy === 'intrinsic') return;
  for (const line of lines) {
    for (const segment of line.segments) {
      if (!('text' in segment) || segment.metricOnly || segment.text.length === 0) continue;
      segment.shapedClusters = undefined;
      if (segment.textLayoutService && segment.textShapeRequest) measureText(segment, true);
    }
  }
}

/** The fields of one part of a line that floats divide into several bands:
 * its content, its band, and what was decided for that content in that band.
 * Every other field describes the physical line (sharedLineFields). */
type LinePartField = keyof Pick<LayoutLine,
  | 'segments' | 'consumedEnd'
  // The band.
  | 'xOffset' | 'availWidth' | 'marginExtension'
  // Fitting the content into the band.
  | 'gapPlan' | 'justifiedCompressionPx' | 'hangingMarkPx' | 'lineStartCompressionPx'
  // The start of the paragraph, in the parts that hold it.
  | 'numberingFirstLine' | 'listLabelShiftPx' | 'listLabelFirstIndent'
  | 'withoutFirstIndent'
  // The end of this part; the reader asks whether any line has it.
  | 'kinsokuTablesUnsafe'>;

/** The fields every part of a physical line has in common, read from its last
 * part, up to which they accumulate. The return type makes this total: a new
 * field of LayoutLine does not compile until it is named here or among
 * LinePartField. */
export function sharedLineFields(
  last: LayoutLine,
): { [Field in Exclude<keyof LayoutLine, LinePartField>]: LayoutLine[Field] } {
  return {
    // Identity and place.
    physicalLineIndex: last.physicalLineIndex,
    topY: last.topY,
    wrapAffected: last.wrapAffected,
    wrapAllocation: last.wrapAllocation,
    // The line box: the union of the items of all parts.
    height: last.height,
    ascent: last.ascent,
    descent: last.descent,
    visibleAscent: last.visibleAscent,
    visibleDescent: last.visibleDescent,
    visibleIntendedSingle: last.visibleIntendedSingle,
    intendedSingle: last.intendedSingle,
    inlinePictureTextSingle: last.inlinePictureTextSingle,
    latinGridCountSingle: last.latinGridCountSingle,
    objectGridCellsPt: last.objectGridCellsPt,
    gridCountSingle: last.gridCountSingle,
    markAdvance: last.markAdvance,
    positionAuto: last.positionAuto,
    sharedPosition: last.sharedPosition,
    hasRuby: last.hasRuby,
    eastAsian: last.eastAsian,
    // §17.18.44: a manual break ends the whole line, not its last part alone.
    endsWithBreak: last.endsWithBreak,
  };
}
