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
 * Where a paragraph's first line starts, as distances from the leading text
 * edge in the unit of `marL` and `indent` (`a:pPr@marL`, `@indent`,
 * §21.1.2.2.7): `marker` for the list marker, `text` for the text. A line
 * without a marker passes no `markerWidth`.
 *
 * PowerPoint's and Excel's PDFs of bulleted and numbered paragraphs, marL 0 to
 * 40 pt and indent -40 to 20 pt in both directions: a hanging line never
 * starts before the text edge, a positive indent moves the text and not its
 * marker, and the text follows a marker wider than the indent.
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
