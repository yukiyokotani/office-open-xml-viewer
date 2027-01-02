/** The starts of the whole steps inside `[startPt, startPt + extentPt]` on a grid
 * of `stepPt` counted from `originPt`. A step that misses an end by a rounding
 * error counts as inside. */
export function gridStepsWithin(startPt: number, extentPt: number, stepPt: number, originPt = 0): number[] {
  const first = Math.ceil((startPt - originPt) / stepPt - 1e-6);
  const end = Math.floor((startPt + extentPt - originPt) / stepPt + 1e-6);
  return Array.from({ length: Math.max(0, end - first) }, (_, index) => originPt + (first + index) * stepPt);
}
