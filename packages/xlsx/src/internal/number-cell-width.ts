/**
 * The width test of a number cell: whether its text shows, which form a
 * General number takes, and how many `#` stand in for a text that does not
 * show. One test serves all three, so they cannot disagree at a boundary.
 *
 * ECMA-376 §18.3.1.13 defines the column grid in units of the maximum digit
 * width of the workbook's normal font and §18.8.30 says only that General
 * depends on the width of the cell. What follows is Windows Excel's measured
 * behaviour (control workbooks of issue #2592: 11 pt Calibri and Noto Sans as
 * the normal font, and General ladders in a cell font of 8, 11 and 16 pt
 * Calibri and 11 pt Noto Sans under a Calibri 11 normal font, recorded at
 * 200 % display scaling):
 *
 * - Excel measures a cell's text in whole pixels of its own font: a digit of
 *   the cell font takes its rounded advance, the rounding the column grid
 *   applies to the normal font. A browser paints unhinted advances at a
 *   rounded font size, so a measured advance is scaled by
 *   `digitWidth / painted digit advance` before it is compared.
 * - The text area of a cell is its width less a padding that follows the
 *   cell font ({@link numberCellPadding}).
 * - General takes the first of its forms whose number part has at most
 *   `max(N, 5)` characters, where
 *   `N = floor((text area - advance(sign and literals)) / digitWidth)`:
 *   every character counts one digit width, a decimal point or `E` as much
 *   as a digit. The form must then also fit by its advance.
 * - Any other text shows when its advance fits; otherwise `#` fills the text
 *   area, and nothing is painted when not one `#` fits.
 *
 * Over the cell-font ladders, with the unhinted advances a browser measures,
 * this reproduces Excel in 7,785 of 7,920 cells. The misses are one or two
 * ladder steps wide, where the scaled advance of a sign, a literal or `E+`
 * differs from Excel's whole-pixel one.
 */

/** How a number cell's font measures against its cell. Pixels at the cell
 *  scale of the render. */
export interface NumberCellMetric {
  /** The width one character of a General number is budgeted: the cell
   *  font's maximum digit advance rounded as the column grid rounds the
   *  normal font's (§18.3.1.13). */
  digitWidth: number;
  /** Multiplies an advance measured in the painted font to give the advance
   *  Excel's whole-pixel digits would have. */
  advanceScale: number;
  /** The width of the cell that is not text area. */
  padding: number;
}

/** A tolerance for sums of measured glyph advances, which are single
 *  precision: a text of exactly `n` digit widths fits a text area of `n`. */
const ADVANCE_EPSILON_PX = 1e-3;

/**
 * The padding of a cell whose font has the integer digit width `digitWidth`
 * (CSS px at 100 %): two margins of a quarter digit width, rounded up, and
 * one pixel for the gridline.
 *
 * Provenance: fitted to Excel, not specified. §18.3.1.13 gives a fixed
 * "4 pixels of margin padding (two on each side), plus 1 pixel padding for
 * the gridlines", which is this expression at the digit widths 5 to 8 of the
 * usual normal fonts. Excel's column widths at 200 % carry 9 px for a normal
 * font of digit width 15 and 11 px for 17, and its General ladders in a cell
 * font of digit width 11, 15, 17 and 22 fit best with 7, 9, 11-12 and 14 px
 * (about 0.6 digit widths); this expression gives 7, 9, 11 and 13. It is
 * used rather than a proportional factor because it is the padding the
 * column grid itself was measured to carry: a cell in the normal font can
 * then never have less text area than the characters its column was sized
 * for, at any digit width.
 */
export function numberCellPadding(digitWidth: number): number {
  return 2 * Math.ceil(digitWidth / 4) + 1;
}

/** §18.3.1.13: the padding of a column, for a font that cannot be measured. */
const UNMEASURED_PADDING_PX = 5;

/**
 * The metric of a cell font from its maximum digit advance at the exact
 * size (`size pt × 96 / 72` px, unscaled: what the column grid measures for
 * the normal font) and at the painted size (`paintedDigitAdvance`, at the
 * cell scale `cs`). A font whose digits cannot be measured is taken as it
 * paints, with the §18.3.1.13 padding and no character budget.
 */
export function numberCellMetric(exactDigitAdvance: number, paintedDigitAdvance: number, cs = 1): NumberCellMetric {
  const digitWidth = Math.round(exactDigitAdvance);
  if (!(digitWidth > 0) || !(paintedDigitAdvance > 0)) {
    return { digitWidth: 0, advanceScale: 1, padding: UNMEASURED_PADDING_PX * cs };
  }
  return {
    digitWidth: digitWidth * cs,
    advanceScale: (digitWidth * cs) / paintedDigitAdvance,
    padding: numberCellPadding(digitWidth) * cs,
  };
}

/** Whether a text of the measured `advance` shows in a text area of
 *  `available` px. */
export function numberTextFits(advance: number, metric: NumberCellMetric, available: number): boolean {
  return advance * metric.advanceScale <= available + ADVANCE_EPSILON_PX;
}

/** The fewest characters a General number is always budgeted: Excel shows a
 *  five-character form (`12346`, `1E+05`) in any text area that holds its
 *  advance. */
const GENERAL_MIN_CHARS = 5;

/** The number of characters the number part of a General form may have in a
 *  text area of `available` px, `affixAdvance` being the measured advance of
 *  its sign and literals. */
export function generalCharBudget(affixAdvance: number, metric: NumberCellMetric, available: number): number {
  if (!(metric.digitWidth > 0)) return Infinity;
  const chars = Math.floor((available - affixAdvance * metric.advanceScale + ADVANCE_EPSILON_PX) / metric.digitWidth);
  return Math.max(chars, GENERAL_MIN_CHARS);
}

/** How many `#` of the measured advance `hashAdvance` fill a text area of
 *  `available` px: none when not one fits, and the cell is then empty. */
export function hashFillCount(hashAdvance: number, metric: NumberCellMetric, available: number): number {
  const width = hashAdvance * metric.advanceScale;
  return width > 0 ? Math.max(0, Math.floor((available + ADVANCE_EPSILON_PX) / width)) : 0;
}
