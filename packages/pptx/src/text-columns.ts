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
 *   that holds it: 12 of those lines in two columns of 100 pt give 6 and 6
 *   and a block of 118.2 pt for the anchor. The split is taken from the whole
 *   lines, so that lines of one height tie and the first column takes the odd
 *   one, whatever the descents of their faces on this host.
 * - A block that fits is as high as the whole lines of its tallest column.
 * `overrun` is what the caller lets the text cross the foot by, in px.
 */
export function distributeTextColumns(
  lines: readonly ColumnLine[],
  columns: number,
  capacity: number,
  overrun: number,
): TextColumns {
  if (columns <= 1 || lines.length === 0) return { starts: [0], height: capacity };
  let limit = capacity + overrun + 1e-6;
  let grown = false;
  for (;;) {
    const starts = [0];
    let used = 0;
    let after = 0;
    // Over the columns: what is compared with the limit, and the heights of
    // the block with its last lines whole and at their natural descent.
    let foot = 0;
    let whole = 0;
    let natural = 0;
    // The least height that would let one more line into some column.
    let next = Infinity;
    for (const [index, line] of lines.entries()) {
      const last = lastLineHeight(line);
      const needed = grown ? line.lineHeight : last;
      let top = used + after + line.topGapPx;
      if (top + needed > limit && starts.length < columns) {
        next = Math.min(next, top + needed);
        if (index > starts[starts.length - 1]!) {
          starts.push(index);
          top = 0;
        }
      }
      used = top + line.lineHeight;
      after = line.linePx - line.lineHeight;
      foot = Math.max(foot, top + needed);
      whole = Math.max(whole, used);
      natural = Math.max(natural, top + last);
    }
    // Not `<=`: a height that is not a number must not repeat for ever.
    if (!(foot > limit)) return { starts, height: Math.min(grown ? natural : capacity, whole) };
    // No column is lower than an even share of the lines.
    limit = grown ? Math.min(next, foot) + 1e-6
      : lines.reduce((sum, line) => sum + line.lineHeight, 0) / columns;
    grown = true;
  }
}
