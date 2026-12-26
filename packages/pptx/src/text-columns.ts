/** The height of one laid-out line in a text column, in px. */
export interface ColumnLine {
  /** Space before its paragraph; dropped at the top of a further column. */
  readonly topGapPx: number;
  readonly lineHeight: number;
  /** `lineHeight` plus the space after its paragraph, which does not count at
   *  the foot of a column. */
  readonly linePx: number;
}

export interface TextColumns {
  /** Index of the first line of each column in use. */
  readonly starts: readonly number[];
  /** Height of the columns: `capacity`, or the height they had to grow to. */
  readonly height: number;
}

/** How much taller than its column a text may be and still fit, in points. */
export const COLUMN_OVERRUN_PT = 1.8;

/**
 * Distributes the lines of a body over its text columns (ECMA-376 §21.1.2.1.1
 * a:bodyPr@numCol, which gives no rule). PowerPoint's PDF of 79 boxes (exact
 * and percentage line spacing, space before and after, 2 and 3 columns,
 * anchors t, ctr and b):
 * - Each column is filled to the foot of the box before the next one starts.
 *   A line of 20 pt fits when 1 pt is missing and not when 1.8 or 2 pt are.
 * - When the text does not fit in all columns, they grow to the least height
 *   that holds it: 12 lines of 20 pt in two columns of 100 pt give 6 and 6,
 *   and 17 in three give 6, 6 and 5. The grown block is 118.2 pt high for the
 *   anchor, so the overrun is counted there too.
 */
export function distributeTextColumns(
  lines: readonly ColumnLine[],
  columns: number,
  capacity: number,
  overrun: number,
): TextColumns {
  if (columns <= 1 || lines.length === 0) return { starts: [0], height: capacity };
  // The least height cannot be below an even share of the bare lines.
  const share = lines.reduce((sum, line) => sum + line.lineHeight, 0) / columns;
  let limit = capacity + overrun - 1e-6;
  let grown = share > limit;
  if (grown) limit = share;
  for (;;) {
    const starts = [0];
    let used = 0;
    let after = 0;
    // The least height that would let one more line into some column.
    let next = Infinity;
    for (const [index, line] of lines.entries()) {
      const bottom = used + after + line.topGapPx + line.lineHeight;
      after = line.linePx - line.lineHeight;
      if (bottom > limit && starts.length < columns) next = Math.min(next, bottom);
      if (bottom > limit && starts.length < columns && index > starts[starts.length - 1]!) {
        starts.push(index);
        used = line.lineHeight;
      } else {
        used = bottom;
      }
    }
    if (used <= limit) return { starts, height: grown ? limit - overrun : capacity };
    limit = Math.min(next, used);
    grown = true;
  }
}
