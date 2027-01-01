import { EMU_PER_PT } from '@silurus/ooxml-core';

/** Half of one EMU (1/12700 pt), in points: the resolution of every layout
 * length comparison. This is a chosen layout resolution, not a normative
 * value. It is anchored to the integer length units of the schema:
 * unqualified DrawingML coordinates are integer EMUs
 * (ST_CoordinateUnqualified, ECMA-376 §20.1.10.19), and WordprocessingML twips (1/20 pt) and half-points are
 * whole multiples of an EMU. Universal measures (§22.9.2.15) and computed
 * lengths (font-metric line heights, auto line spacing, percentages) are not
 * on that lattice, so values closer than half an EMU can be distinct; they
 * are far below any visible difference, and the resolution is a fixed
 * constant, independent of fonts and documents.
 *
 * Layout positions are binary64 sums of such lengths. A page cursor that has
 * advanced through n blocks carries rounding of up to about n ULPs of its
 * coordinates: 60 lines of an exact 12 pt (w:line="240") placed from a
 * column top 56.6 pt down leave a 60 pt remainder measured as
 * 59.999999999999886 pt. That drift grows with the number of advances, not
 * with the magnitude of either side, so a ULP-scaled bound cannot cover it,
 * while it stays many orders of magnitude below half an EMU for any page. */
export const LAYOUT_LENGTH_RESOLUTION_PT = 1 / (2 * EMU_PER_PT);

/** Inclusive length comparison at layout resolution: `left <= right` unless
 * `left` exceeds `right` by half an EMU or more. Body flow fit decisions
 * (a required extent against the extent a region offers) and page
 * containment of their result share this predicate, so body admission
 * (paragraph-pagination.ts, body-paginator.ts including its footnote
 * admission assertion, line-fit-policy.ts) accepts exactly what page
 * containment (invariants.ts) accepts. */
export function atMostWithinLayoutPrecision(
  left: number,
  right: number,
  /** The largest magnitude among the operands either side was computed from,
   * when it exceeds both results. A coordinate rebuilt by subtraction (a note
   * band top at block end minus its reserve) carries rounding relative to
   * that operand, not to the smaller difference. Only coordinates past
   * about 2^32 pt have a ULP that exceeds the layout resolution. */
  operandMagnitude = 0,
): boolean {
  if (left <= right) return true;
  const precision = Math.max(
    LAYOUT_LENGTH_RESOLUTION_PT,
    Number.EPSILON * Math.max(1, Math.abs(left), Math.abs(right), Math.abs(operandMagnitude)),
  );
  return left - right < precision;
}
