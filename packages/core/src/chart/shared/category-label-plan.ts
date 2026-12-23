// Interval, angle and lines of category labels.
import type { ChartModel } from '../../types/chart';
import { chartFormatSections, formatCategoryLabel, type ChartLabelText } from '../chart-number-format.js';
import { categoryNumericAt } from '../derived-category-labels.js';
import {
  authoredCatLabelRotation, axisLabelBox, axisLabelFontCss, catLabelRotationRad, catLabelsVisible, tickLabelWidthsPx, wrapMeasuredText,
} from './axis.js';
import { chartDataTableSharesCategoryAxis, chartHasDataTable } from './data-table.js';

/** Categories from one drawn label to the next. */
export function categoryLabelSkip(chart: ChartModel): number {
  return Math.max(1, Math.floor(chart.catAxisTickLabelSkip ?? 1));
}

/** Room of a flat label. Word, PowerPoint and Excel divide the axis among the
 *  labels that are not empty. They ignore where those stand, so that names on
 *  neighbouring categories overlap beside empty ones, and also `crossBetween`
 *  and the periods of a trendline. */
export function categoryLabelRoomPx(
  chart: ChartModel, labels: readonly string[], axisPx: number, skip = categoryLabelSkip(chart),
): number {
  return skip * axisPx / Math.max(1, labels.filter(label => label).length);
}

/** The lines of a flat label, in any script broken at spaces only. A word wider
 *  than the room stays whole, as in Word. */
export function wrapCategoryLabel(ctx: CanvasRenderingContext2D, label: string | ChartLabelText, roomPx: number): string[] {
  return wrapMeasuredText(ctx, label, Math.max(1, roomPx), Infinity);
}

/** Whether flat labels are broken into their lines. In a low chart Office leaves
 *  long names on one line, over their neighbours, before they take the height of
 *  the plot: controls break them at 0.38 of the height of the chart and not at
 *  0.46. 0.4 is the share of turned labels. An authored inner plot keeps its size. */
export function flatLabelsBreak(
  ctx: CanvasRenderingContext2D, chart: ChartModel, lines: number, fontPx: number, heightPx: number,
): boolean {
  return chart.plotAreaManualLayout?.layoutTarget === 'inner'
    || lines * (axisLabelBox(ctx, chart, 'cat')?.height ?? 1) * fontPx <= heightPx * 0.4;
}

/** Categories from one label beside a vertical axis to the next: authored, else
 *  the fewest at which the lines do not overlap, as in Word, PowerPoint and Excel. */
export function sideCategoryLabelSkip(
  ctx: CanvasRenderingContext2D, chart: ChartModel, categories: readonly string[], fontPx: number, axisPx: number,
): number {
  if ((chart.categoryLevels?.length ?? 0) > 1 && chart.catAxisNoMultiLevelLabels !== true) return 1;
  const box = axisLabelBox(ctx, chart, 'cat');
  if (chart.catAxisTickLabelSkip != null || !box || !(axisPx > 0) || catLabelRotationRad(chart) !== 0) return categoryLabelSkip(chart);
  return Math.max(1, Math.ceil(box.height * fontPx / categoryLabelRoomPx(chart, categories, axisPx, 1) - 1e-6));
}

function categoryLabels(chart: ChartModel, categories: readonly string[], numeric: boolean | undefined): string[] {
  return categories.map((category, index) => formatCategoryLabel(
    category, chart.catAxisFormatCode, chart.date1904, chartFormatSections(chart, 'catAxisFormat'),
    categoryNumericAt(categories, numeric, index), chart.regionalFormat,
  ));
}

/** The labels of a line or area chart, flat ones broken into their lines. */
export function linedCategoryLabels(
  ctx: CanvasRenderingContext2D, chart: ChartModel, categories: readonly string[], numeric: boolean | undefined,
  fontPx: number, axisPx: number, heightPx: number,
): string[] {
  const labels = categoryLabels(chart, categories, numeric);
  if (!axisLabelBox(ctx, chart, 'cat') || catLabelRotationRad(chart) !== 0 || !labels.some(label => /\s/.test(label))) return labels;
  const roomPx = categoryLabelRoomPx(chart, labels, axisPx);
  const previous = ctx.font;
  ctx.font = axisLabelFontCss(chart, 'cat', fontPx);
  const lined = labels.map(label => wrapCategoryLabel(ctx, label, roomPx).join('\n'));
  ctx.font = previous;
  return flatLabelsBreak(ctx, chart, Math.max(...lined.map(label => label.split('\n').length)), fontPx, heightPx) ? lined : labels;
}

/** The interval and the angle that Office gives category labels where the file
 *  leaves them open, or null for flat labels of every category. ECMA-376 leaves
 *  both to the application (§21.2.2.208). Found in 253 controls of Word, PowerPoint
 *  and Excel with 1 to 200 categories at 7, 10 and 14 pt: the smallest interval
 *  wins at which the labels fit flat, wrapped at spaces only, else at 45 degrees,
 *  else upright. Lines of turned labels may touch but not overlap. `axisPx` is the
 *  axis above flat labels, which Office measures before it turns them. An authored
 *  interval that fits at no angle leaves labels upright if that is narrower.
 *
 *  Not followed: the taller lines that Office gives East Asian fonts, which turn
 *  dense labels upright a little earlier, and charts too low for turned labels.
 *  Labels of a date axis, a data table or several levels have rules of their own. */
export function planCategoryLabels(
  ctx: CanvasRenderingContext2D, chart: ChartModel, categories: readonly string[], numeric: boolean | undefined,
  fontPx: number, axisPx: number,
): Pick<ChartModel, 'catAxisTickLabelSkip' | 'catAxisLabelRotation'> | null {
  const autoAngle = !authoredCatLabelRotation(chart);
  const autoSkip = chart.catAxisTickLabelSkip == null;
  const box = axisLabelBox(ctx, chart, 'cat');
  if (!box || (!autoAngle && !autoSkip) || chart.catAxisIsDate === true || chart.catAxisHidden || !catLabelsVisible(chart)
    || categories.length < 2 || !(axisPx > 0) || (chart.categoryLevels?.length ?? 0) > 1 && chart.catAxisNoMultiLevelLabels !== true
    || chartHasDataTable(chart) && chartDataTableSharesCategoryAxis(chart)) return null;
  const labels = categoryLabels(chart, categories, numeric);
  const authored = categoryLabelSkip(chart);
  const measured = [...new Set(labels.filter((label, index) => label && (autoSkip || index % authored === 0)))];
  if (measured.length === 0) return null;
  const widest = (texts: string[]): number => tickLabelWidthsPx(ctx, chart, 'cat', fontPx, texts).reduce((a, b) => Math.max(a, b), 0);
  const word = widest([...new Set(measured.flatMap(label => label.split(/\s+/)))]);
  const line = box.height * fontPx;
  const resolved = (skip: number, degrees: number): ReturnType<typeof planCategoryLabels> => ({
    catAxisTickLabelSkip: skip, catAxisLabelRotation: autoAngle ? degrees * 60000 : chart.catAxisLabelRotation,
  });
  const authoredSin = Math.abs(Math.sin(catLabelRotationRad(chart)));
  for (let skip = authored; ; skip++) {
    const room = categoryLabelRoomPx(chart, labels, axisPx, skip);
    if (autoAngle ? word <= room : authoredSin > 0 ? line <= room * authoredSin : word <= room) {
      return skip === 1 ? null : resolved(skip, 0);
    }
    if (autoAngle) {
      if (line <= room * Math.SQRT1_2) return resolved(skip, -45);
      if (line <= room) return resolved(skip, -90);
    }
    if (!autoSkip) return resolved(skip, widest(measured) > line ? -90 : 0);
    if (skip >= labels.length) return null;
  }
}
