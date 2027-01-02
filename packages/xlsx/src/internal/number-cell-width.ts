import { COLUMN_PADDING_PX } from './grid-metrics.js';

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
 *   applies to the normal font, and every other glyph its advance at the
 *   font's exact size, rounded. A browser paints unhinted advances at a
 *   rounded font size, so the measured advances are converted before they
 *   are compared ({@link excelAdvance}).
 * - The text area of a cell is its width less a padding that follows the
 *   cell font ({@link numberCellMetric}).
 * - General takes the first of its forms whose number part has at most
 *   `max(N, 5)` characters, where
 *   `N = floor((text area - advance(sign and literals)) / digitWidth)`:
 *   every character counts one digit width, a decimal point or `E` as much
 *   as a digit. The form must then also fit by its advance.
 * - Any other text shows when its advance fits; otherwise `#` fills the text
 *   area, and nothing is painted when not one `#` fits.
 * - A line feed of a number format takes room in the test though the value
 *   is one line: the thresholds of `00<LF>000`, `"USD"<LF>0` and `"$"<LF>0`
 *   sit 10 to 16 px above those of the same text without it, at a digit
 *   width of 15. It is counted as one digit width.
 */

/** How a number cell's font measures against its cell. Pixels at the cell
 *  scale of the render. */
export interface NumberCellMetric {
  /** The width one character of a General number is budgeted: the cell
   *  font's maximum digit advance rounded as the column grid rounds the
   *  normal font's (§18.3.1.13). */
  digitWidth: number;
  /** Multiplies the advance of digits measured in the painted font to give
   *  the advance Excel's whole-pixel digits have. */
  digitScale: number;
  /** Multiplies the advance of any other text measured in the painted font
   *  to give its advance at the font's exact size. */
  textScale: number;
  /** The width of the cell that is not text area. */
  padding: number;
  /** The pixel advances are whole multiples of, at the cell scale. */
  pixel: number;
}

/** A tolerance for sums of measured glyph advances, which are single
 *  precision: a text of exactly `n` digit widths fits a text area of `n`. */
const ADVANCE_EPSILON_PX = 1e-3;

/**
 * The metric of a cell font from its maximum digit advance at the exact
 * size (`size pt × 96 / 72` px, unscaled: what the column grid measures for
 * the normal font) and at the painted size (`paintedDigitAdvance`, at the
 * cell scale `cs`), under a normal font of the digit width
 * `normalDigitWidth` (the grid's, unscaled).
 *
 * Padding. A cell in the normal font has exactly the padding the column
 * encoding allots ({@link COLUMN_PADDING_PX}), so a column sized to hold
 * `n` characters always shows `n` digits of the normal font. A cell in
 * another font has that padding times the ratio of the two digit widths.
 * Provenance: the ratio is fitted to Excel, not specified. Excel's columns
 * at 200 % carry 9 px for a normal font of digit width 15, and its General
 * ladders in a cell font of digit width 11, 22 and 17 under that normal
 * font fit best with 7, 14 and 11-12 px; the ratio gives 6.6, 13.2 and
 * 10.2. Over those ladders (7,920 cells) the rule reproduces Excel in
 * 7,851 cells with the unhinted advances a browser measures.
 *
 * A font whose digits cannot be measured is taken as it paints, with the
 * normal font's padding and no character budget.
 */
export function numberCellMetric(font: {
  /** Maximum digit advance at the exact size and at the painted size. */
  exactDigitAdvance: number; paintedDigitAdvance: number;
  /** The exact font size over the painted one, both at the cell scale. */
  exactOverPaintedSize: number;
  normalDigitWidth: number;
  cs?: number;
  /** The pixel of the output in CSS px: 1 on the screen, a dot of the printer in print. */
  pixel?: number;
}): NumberCellMetric {
  const cs = font.cs ?? 1;
  const pixel = font.pixel ?? 1;
  const digitWidth = Math.round(font.exactDigitAdvance / pixel) * pixel;
  if (!(digitWidth > 0) || !(font.paintedDigitAdvance > 0)) {
    return { digitWidth: 0, digitScale: 1, textScale: 1, padding: COLUMN_PADDING_PX * cs, pixel: cs * pixel };
  }
  return {
    digitWidth: digitWidth * cs,
    digitScale: (digitWidth * cs) / font.paintedDigitAdvance,
    textScale: font.exactOverPaintedSize,
    padding: COLUMN_PADDING_PX * cs * (font.normalDigitWidth > 0 ? digitWidth / font.normalDigitWidth : 1),
    pixel: cs * pixel,
  };
}

/** The measured advances of a text as the width test takes them: its digits
 *  and everything else apart, and the line feeds it holds. */
export interface NumberTextAdvance { digits: number; rest: number; lineFeeds?: number }

/**
 * The advance Excel's whole-pixel text measurement gives a text. Its digits
 * scale to the cell font's digit width; the rest scales to the font's exact
 * size and is rounded to a pixel, as a sign or a literal was measured to
 * move a threshold (`-`: 9 px, `USD `: 57 px at 200 % in Calibri 11, their
 * rounded advances); a line feed counts one digit width.
 *
 * Not reproduced: Excel's hinted advance of a single glyph can be a pixel
 * off its rounded outline advance (Calibri 11 at 200 %: `E` and `+` are 14 px
 * each, 28 px where the outlines round to 29), so `1E+05` shows in Excel one
 * device pixel below where it shows here.
 */
export function excelAdvance(advance: NumberTextAdvance, metric: NumberCellMetric): number {
  const rest = advance.rest * metric.textScale;
  const whole = metric.pixel > 0 ? Math.round(rest / metric.pixel - ADVANCE_EPSILON_PX) * metric.pixel : rest;
  return advance.digits * metric.digitScale + whole + (advance.lineFeeds ?? 0) * metric.digitWidth;
}

/** Whether a text of the measured `advance` shows in a text area of
 *  `available` px. */
export function numberTextFits(advance: NumberTextAdvance, metric: NumberCellMetric, available: number): boolean {
  return excelAdvance(advance, metric) <= available + ADVANCE_EPSILON_PX;
}

/** The fewest characters a General number is always budgeted: Excel shows a
 *  five-character form (`12346`, `1E+05`) in any text area that holds its
 *  advance. */
const GENERAL_MIN_CHARS = 5;

/** The number of characters the number part of a General form may have in a
 *  text area of `available` px, `affixes` being the measured advance of its
 *  sign and literals. */
export function generalCharBudget(affixes: NumberTextAdvance, metric: NumberCellMetric, available: number): number {
  if (!(metric.digitWidth > 0)) return Infinity;
  const chars = Math.floor((available - excelAdvance(affixes, metric) + ADVANCE_EPSILON_PX) / metric.digitWidth);
  return Math.max(chars, GENERAL_MIN_CHARS);
}

/** How many `#` of the measured advance `hashAdvance` fill a text area of
 *  `available` px: none when not one fits, and the cell is then empty. */
export function hashFillCount(hashAdvance: number, metric: NumberCellMetric, available: number): number {
  const width = hashAdvance * metric.textScale;
  return width > 0 ? Math.max(0, Math.floor((available + ADVANCE_EPSILON_PX) / width)) : 0;
}
