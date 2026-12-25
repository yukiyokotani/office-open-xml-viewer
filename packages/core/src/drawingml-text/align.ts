/**
 * `a:pPr@algn` (§20.1.10.59) in a physical horizontal text region. The
 * justifier owns slack distribution for `just`/`justLow`/`dist`/`thaiDist`;
 * this function supplies their unexpanded leading origin.
 */
export function drawingMlLineX(
  alignment: string | undefined,
  regionLeft: number,
  regionWidth: number,
  naturalWidth: number,
  rtl = false,
  /** PowerPoint preserves negative slack when text overflows a centred/right box. */
  allowOverflow = false,
): number {
  const slack = allowOverflow ? regionWidth - naturalWidth : Math.max(0, regionWidth - naturalWidth);
  if (alignment === 'ctr') return regionLeft + slack / 2;
  if (alignment === 'r' || (rtl && (alignment === 'l' || alignment == null))) {
    return regionLeft + slack;
  }
  return regionLeft;
}

/**
 * Where a display equation alone on its line starts, from the inset edge of a
 * text rectangle of `width`. PowerPoint and Excel centre it, whatever
 * `a:pPr@algn` says, unless `m:jc` (ECMA-376 §22.1.2.88) is `left` or `right`.
 * `margin` is where the line's text starts (`marL` with the first-line indent).
 * PowerPoint takes it off the width once and does not shift the result by it,
 * but keeps the equation out of it (PDF of boxes with margins of 0 and 36 pt).
 */
export function drawingMlEquationX(
  justification: string | undefined, width: number, margin: number, equationWidth: number,
): number {
  if (justification === 'left') return margin;
  const slack = width - margin - equationWidth;
  return Math.max(margin, justification === 'right' ? slack : slack / 2);
}

/** `just`/`justLow` leave the final or manually terminated line ragged. */
export function drawingMlLineShouldJustify(
  alignment: string | undefined,
  lastLine: boolean,
  endsWithBreak: boolean,
): boolean {
  if (alignment === 'dist' || alignment === 'thaiDist') return true;
  if (alignment === 'just' || alignment === 'justLow') return !lastLine && !endsWithBreak;
  return false;
}
