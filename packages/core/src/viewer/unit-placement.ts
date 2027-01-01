/** Left edge of a page or slide. A unit is centered on its own, so a review rail that appears late
 * does not move it. On the right it gives way by what the rail lacks, for a rail that has room beside
 * the unit must not be cut off.
 * @param rightRail width of a rail on the right with its gap, 0 when there is none */
export function unitLeft(
  viewportWidth: number, width: number, padLeft: number, padRight: number, rightRail: number,
): number {
  const centered = (viewportWidth - width) / 2;
  if (rightRail === 0) return Math.max(padLeft, centered);
  return Math.max(padLeft, Math.min(centered, viewportWidth - padRight - rightRail - width));
}
