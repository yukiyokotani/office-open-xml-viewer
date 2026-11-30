/** Half of one EMU, in points: the resolution of every layout length
 * comparison. The EMU (1/12700 pt) is the finest unit an authored OOXML length
 * can express: DrawingML coordinates are integer EMUs (ST_Coordinate,
 * ECMA-376 §20.1.10.16), and WordprocessingML twips (1/20 pt) and
 * half-points are whole multiples of it. Two authored lengths that differ
 * therefore differ by at least one EMU, so a comparison that treats values
 * closer than half an EMU as equal never merges two distinct authored lengths.
 *
 * Layout positions are binary64 sums of such lengths. A page cursor that has
 * advanced through n blocks carries rounding of up to about n ULPs of its
 * coordinates: 60 lines of an exact 12 pt (w:line="240") placed from a
 * column top 56.6 pt down leave a 60 pt remainder measured as
 * 59.999999999999886 pt. That drift grows with the number of advances, not
 * with the magnitude of either side, so a ULP-scaled bound cannot cover it,
 * while it stays many orders of magnitude below half an EMU for any page. */
export const LAYOUT_LENGTH_RESOLUTION_PT = 1 / (2 * 12700);

/** Inclusive length comparison at layout resolution: `left <= right` unless
 * `left` exceeds `right` by half an EMU or more. Every comparison of a
 * required extent with the extent a region offers, and every containment
 * check of the result, goes through this predicate, so admission
 * (paragraph-pagination.ts, body-paginator.ts, line-fit-policy.ts) accepts
 * exactly what page containment (invariants.ts) accepts. */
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
