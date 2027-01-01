/**
 * Font formatting a table or PivotTable style adds to a cell. pivot-style.ts resolves the stripes
 * and other style elements.
 */
import type { StructuredCellFormat } from '../pivot-style.js';
import type { CellFont, CellXf, Run } from '../types.js';
import type { CfResult } from '../conditional-format.js';

/** The Table style font color rich-text runs take (`richRunsWithTableColor`),
 *  unless the cell's font color is its own formatting (`ownFontColor`,
 *  resolved by the parser against the Normal style): Excel draws that color
 *  over the table style's. The run rule was measured for Tables only. */
export function tableRunFontColor(format: StructuredCellFormat | undefined, xf: CellXf): string | null {
  if (xf.ownFontColor || !format?.fontColorFromTable) return null;
  return format.fontColorAuto ? AUTOMATIC_FONT_COLOR : format.fontColor ?? null;
}

/** The automatic font color (ECMA-376 §18.3.1.15 auto), the system window
 *  text color, which Excel draws black. */
const AUTOMATIC_FONT_COLOR = '#000000';

/** The table or PivotTable style font color for a cell, or null when the
 *  cell's font color is its own formatting. Measured in Excel for both: a
 *  PivotTable cell given Automatic, RGB black or red keeps that color, while
 *  one given the theme "Black, Text 1" (authored like Normal) shows the
 *  PivotTable style's color. */
export function styleFontColor(
  format: StructuredCellFormat | undefined,
  xf: CellXf,
): string | null {
  if (xf.ownFontColor) return null;
  return format?.fontColorAuto ? AUTOMATIC_FONT_COLOR : format?.fontColor ?? null;
}

/** Rich-text runs as Excel draws them under a table style font color
 *  (measured): a run whose <rPr> color is confirmed to be authored like the
 *  Normal style's (`normalColor`) takes the table color; any other run with
 *  <rPr> keeps its own color (automatic when it has none). Runs without <rPr>
 *  take the base font, whose color the caller sets to the table color.
 *  `tableColor` null (no table color, or the cell's font color is its own)
 *  leaves the runs unchanged. */
export function richRunsWithTableColor(runs: Run[], tableColor: string | null): Run[] {
  if (tableColor == null) return runs;
  return runs.map((run) => (run.font?.normalColor
    ? { ...run, font: { ...run.font, color: tableColor } }
    : run));
}

/** The cell font with its bold/italic/underline/strike composed from every
 *  formatting layer: cell style, table style and PivotTable style beneath,
 *  and conditional formatting on top, whose defined toggle (on or off) wins
 *  (CfResult). Matches the main paint path. */
export function layeredCellFont(
  base: CellFont,
  cf: CfResult,
  styleFormat: StructuredCellFormat | undefined,
): CellFont {
  const bold = cf.fontBold ?? (base.bold || !!styleFormat?.bold);
  const italic = cf.fontItalic ?? (base.italic || !!styleFormat?.italic);
  const underline = cf.fontUnderline ?? (base.underline || !!styleFormat?.underline);
  const strike = cf.fontStrike ?? (base.strike || !!styleFormat?.strike);
  return bold === base.bold && italic === base.italic &&
    underline === base.underline && strike === base.strike
    ? base
    : { ...base, bold, italic, underline, strike };
}
