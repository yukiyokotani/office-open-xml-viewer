/** The height of one laid-out line in a text column, in px. */
export interface ColumnLine {
  /** Space before its paragraph; dropped at the top of a further column. */
  readonly topGapPx: number;
  readonly lineHeight: number;
  /** `lineHeight` plus the space after its paragraph, which does not count at
   *  the foot of a column. */
  readonly linePx: number;
  /** Ascent of the spaced line and its descent without the line spacing, where
   *  the metric line model gives them. */
  readonly metricAscent?: number;
  readonly metricNaturalDescent?: number;
}

/** What the last line of a block takes of its height: PowerPoint ends the
 *  block at that line's natural descent, not its spaced one (#1610). */
export function lastLineHeight(line: Omit<ColumnLine, 'topGapPx' | 'linePx'>): number {
  return line.metricAscent !== undefined && line.metricNaturalDescent !== undefined
    ? line.metricAscent + line.metricNaturalDescent : line.lineHeight;
}

export interface TextColumns {
  /** Index of the first line of each column in use. */
  readonly starts: readonly number[];
  /** Height of the columns: `capacity`, or the height they had to grow to. */
  readonly height: number;
}

/**
 * Distributes the lines of a body over its text columns (ECMA-376 §21.1.2.1.1
 * a:bodyPr@numCol, which gives no rule), as PowerPoint's PDFs of the control
 * and of corpus pptx-036 have them:
 * - Each column is filled to the foot of the box before the next one starts.
 *   The last line needs only `lastLineHeight`: 14 pt Arial on an exact 20 pt
 *   line fits when 1 pt is missing, a line without extra spacing does not.
 * - When the text does not fit in all columns, they grow to the least height
 *   that holds it, and the anchor places that block: 12 of those lines in two
 *   columns of 100 pt give 6 and 6 and a block of 118.2 pt.
 * `overrun` is what the caller lets the text cross the foot by, in px.
 */
export function distributeTextColumns(
  lines: readonly ColumnLine[],
  columns: number,
  capacity: number,
  overrun: number,
): TextColumns {
  if (columns <= 1 || lines.length === 0) return { starts: [0], height: capacity };
  // The least height cannot be below an even share of the bare lines.
  const share = lines.reduce((sum, line) => sum + line.lineHeight, 0) / columns
    - Math.max(...lines.map((line) => line.lineHeight - lastLineHeight(line)));
  let limit = capacity + overrun + 1e-6;
  let grown = share > limit;
  if (grown) limit = share;
  for (;;) {
    const starts = [0];
    let used = 0;
    let foot = 0;
    let after = 0;
    // The least height that would let one more line into some column.
    let next = Infinity;
    for (const [index, line] of lines.entries()) {
      const top = used + after + line.topGapPx;
      const bottom = top + lastLineHeight(line);
      after = line.linePx - line.lineHeight;
      if (bottom > limit && starts.length < columns) next = Math.min(next, bottom);
      if (bottom > limit && starts.length < columns && index > starts[starts.length - 1]!) {
        starts.push(index);
        used = line.lineHeight;
        foot = Math.max(foot, lastLineHeight(line));
      } else {
        used = top + line.lineHeight;
        foot = Math.max(foot, bottom);
      }
    }
    // Not `<=`: a height that is not a number must not repeat for ever.
    if (!(foot > limit)) return { starts, height: grown ? limit - overrun : capacity };
    limit = Math.min(next, foot);
    grown = true;
  }
}
