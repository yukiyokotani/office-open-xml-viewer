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
  /** Whether a line wider than the region goes past its left edge. In PowerPoint
   * a centred one does, a right-aligned one only in a body that does not wrap. */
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
 * `start` is where this line's text starts: the later equations of one
 * `m:oMathPara` start at `marL`, but their width loses the first line's margin.
 */
export function drawingMlEquationX(
  justification: string | undefined, width: number, margin: number, equationWidth: number, start = margin,
): number {
  if (justification === 'left') return start;
  const slack = width - margin - equationWidth;
  return Math.max(start, justification === 'right' ? slack : slack / 2);
}

/**
 * Where a paragraph's first line starts, as distances from the leading text
 * edge in the unit of `marL` and `indent` (`a:pPr@marL`, `@indent`,
 * §21.1.2.2.7): `marker` for the list marker, `text` for the text. A line
 * without a marker passes no `markerWidth`.
 *
 * PowerPoint's and Excel's PDFs of bulleted and numbered paragraphs, marL 0 to
 * 40 pt and indent -40 to 20 pt in both directions: a hanging line never
 * starts before the text edge, and the text follows a marker wider than the
 * indent. A positive indent moves the text and not its marker in PowerPoint;
 * the caller for Excel, which moves both, adds it to `marL`.
 */
export function drawingMlFirstLine(
  marL: number, indent: number, markerWidth?: number,
): { marker: number; text: number } {
  const marker = Math.max(0, marL + Math.min(0, indent));
  return {
    marker,
    text: markerWidth === undefined
      ? Math.max(0, marL + indent)
      : marker + Math.max(Math.abs(indent), markerWidth),
  };
}

/**
 * Advance of the U+0020 spaces that end a line, which hang past its edge in a
 * wrapping body: they take no part in centring, right alignment or
 * justification (PowerPoint's and Excel's PDFs, at a wrap, before `a:br` and
 * at the paragraph end; no-break spaces, and every space of a `wrap="none"`
 * body, do take part). `textOf` gives undefined for a tab or an object.
 */
export function drawingMlHangingSpace<S>(
  segments: readonly S[], textOf: (segment: S) => string | undefined, advance: (segment: S, text: string) => number,
): number {
  let width = 0;
  for (let i = segments.length - 1; i >= 0; i--) {
    const text = textOf(segments[i]);
    if (text === undefined) break;
    let end = text.length;
    while (end > 0 && text[end - 1] === ' ') end--;
    if (end < text.length) {
      width += advance(segments[i], text) - (end > 0 ? advance(segments[i], text.slice(0, end)) : 0);
    }
    if (end > 0) break;
  }
  return width;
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
