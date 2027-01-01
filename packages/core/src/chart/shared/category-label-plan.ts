// Interval, angle and lines of category labels.
import type { ChartModel } from '../../types/chart';
import { categoryTickLabeler } from '../category-tick-label.js';
import type { ChartLabelText } from '../chart-number-format.js';
import {
  authoredCatLabelRotation, axisLabelBox, axisLabelFontCss, catLabelRotationRad, catLabelsVisible, chartDateAxisPlan, labelWords, tickLabelWidthsPx, wrapMeasuredText,
} from './axis.js';
import { chartDataTableSharesCategoryAxis, chartHasDataTable } from './data-table.js';
import { dateLabelFraction } from './secondary-axis.js';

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
  return skip * axisPx / namedLabels(labels);
}

function namedLabels(labels: readonly string[]): number {
  return Math.max(1, labels.filter(label => label).length);
}

/** The lines of a flat label, in any script broken at spaces only. A word wider
 *  than the room stays whole, as in Word. */
export function wrapCategoryLabel(ctx: CanvasRenderingContext2D, label: string | ChartLabelText, roomPx: number): string[] {
  return wrapMeasuredText(ctx, label, Math.max(1, roomPx), Infinity);
}

/** Whether flat labels are broken into their lines. Office leaves long names on
 *  one line, over their neighbours, where the broken ones would be higher than
 *  the plot that is left above them. `plotPx` is the plot above one line. An
 *  authored inner plot keeps its size. */
export function flatLabelsBreak(
  ctx: CanvasRenderingContext2D, chart: ChartModel, lines: number, fontPx: number, plotPx: number,
): boolean {
  return chart.plotAreaManualLayout?.layoutTarget === 'inner'
    || (2 * lines - 1) * (axisLabelBox(ctx, chart, 'cat')?.height ?? 1) * fontPx <= plotPx;
}

/** Categories from one label beside a vertical axis to the next: authored, else
 *  the fewest at which the lines do not overlap, as in Word, PowerPoint and Excel.
 *  Excel also leaves out innermost labels of several levels. These labels are
 *  drawn flat whatever their angle. */
export function sideCategoryLabelSkip(
  ctx: CanvasRenderingContext2D, chart: ChartModel, categories: readonly string[], fontPx: number, axisPx: number,
): number {
  const box = axisLabelBox(ctx, chart, 'cat');
  if (chart.catAxisTickLabelSkip != null || !box || !(axisPx > 0)) return categoryLabelSkip(chart);
  return Math.max(1, Math.ceil(box.height * fontPx / categoryLabelRoomPx(chart, categories, axisPx, 1) - 1e-6));
}

function categoryLabels(chart: ChartModel, categories: readonly string[], numeric: boolean | undefined): ChartLabelText[] {
  const labelAt = categoryTickLabeler(chart, categories, numeric);
  return categories.map((_, index) => labelAt(index));
}

/** The labels of a line or area chart, flat ones broken into their lines. */
export function linedCategoryLabels(
  ctx: CanvasRenderingContext2D, chart: ChartModel, categories: readonly string[], numeric: boolean | undefined,
  fontPx: number, axisPx: number, plotPx: number,
): string[] {
  const texts = categoryLabels(chart, categories, numeric);
  const labels = texts.map(label => label.text);
  if (!axisLabelBox(ctx, chart, 'cat') || catLabelRotationRad(chart) !== 0 || !labels.some(label => /\s/.test(label))) return labels;
  const roomPx = categoryLabelRoomPx(chart, labels, axisPx);
  const previous = ctx.font;
  ctx.font = axisLabelFontCss(chart, 'cat', fontPx);
  const lined = texts.map(label => wrapCategoryLabel(ctx, label, roomPx).join('\n'));
  ctx.font = previous;
  return flatLabelsBreak(ctx, chart, Math.max(...lined.map(label => label.split('\n').length)), fontPx, plotPx) ? lined : labels;
}

type CategoryLabelPlan = Pick<ChartModel,
  'catAxisTickLabelSkip' | 'catAxisLabelRotation' | 'catAxisMajorUnit' | 'catAxisMajorTimeUnit'>;

/** The same for a date axis. Office takes the automatic interval first, for
 *  upright labels, and then the angle: flat, 45 degrees or upright. In the Excel
 *  exports of date-intervals-r1 to -r3, at 6.5 to 24 pt, the interval leaves each
 *  label between 1.196 and 1.205 lines, and the angle between 1.17 and 1.19.
 *  Labels of an authored interval that lie over each other upright are thinned
 *  out, which is library policy: Office draws them all. */
function planDateLabels(
  ctx: CanvasRenderingContext2D, chart: ChartModel, categories: readonly string[],
  fontPx: number, axisPx: number, lineHeight: number,
): CategoryLabelPlan | null {
  const flat = authoredCatLabelRotation(chart) ? null : dateLabelFraction(ctx, chart, categories, fontPx, axisPx);
  const plan = flat == null ? null : chartDateAxisPlan(chart, categories, undefined, Math.min(flat, 1.2 * lineHeight / axisPx));
  if (flat == null || !plan) return null;
  const line = 1.18 * lineHeight / axisPx;
  const pitch = plan.majorTicks.reduce((least, tick, index) => index
    ? Math.min(least, Math.abs(tick.fraction - plan.majorTicks[index - 1].fraction)) : least, Infinity);
  const skip = Math.max(1, Math.ceil(fontPx / axisPx / pitch - 1e-9));
  if (flat <= pitch && skip === 1) {
    // Flat labels at the interval that the painter finds itself.
    const own = chartDateAxisPlan(chart, categories, undefined, flat)?.automatic;
    if (own?.unit === plan.automatic?.unit && own?.step === plan.automatic?.step) return null;
  }
  return {
    ...plan.automatic && { catAxisMajorUnit: plan.automatic.step, catAxisMajorTimeUnit: plan.automatic.unit },
    catAxisTickLabelSkip: skip,
    catAxisLabelRotation: flat <= pitch ? 0 : (line <= pitch * Math.SQRT1_2 ? -45 : -90) * 60000,
  };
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
 *  Labels of a data table or several levels have rules of their own. */
export function planCategoryLabels(
  ctx: CanvasRenderingContext2D, chart: ChartModel, categories: readonly string[], numeric: boolean | undefined,
  fontPx: number, axisPx: number,
): CategoryLabelPlan | null {
  const autoAngle = !authoredCatLabelRotation(chart);
  const autoSkip = chart.catAxisTickLabelSkip == null;
  const box = axisLabelBox(ctx, chart, 'cat');
  if (!box || (!autoAngle && !autoSkip) || chart.catAxisHidden || !catLabelsVisible(chart)
    || categories.length < 2 || !(axisPx > 0) || (chart.categoryLevels?.length ?? 0) > 1 && chart.catAxisNoMultiLevelLabels !== true
    || chartHasDataTable(chart) && chartDataTableSharesCategoryAxis(chart)) return null;
  if (chart.catAxisIsDate === true) return planDateLabels(ctx, chart, categories, fontPx, axisPx, box.height * fontPx);
  const texts = categoryLabels(chart, categories, numeric);
  const labels = texts.map(label => label.text);
  const authored = categoryLabelSkip(chart);
  const measured = [...new Set(labels.filter((label, index) => label && (autoSkip || index % authored === 0)))];
  if (measured.length === 0) return null;
  const widest = (texts: string[]): number => tickLabelWidthsPx(ctx, chart, 'cat', fontPx, texts).reduce((a, b) => Math.max(a, b), 0);
  const word = widest([...new Set(texts.flatMap((label, index) => autoSkip || index % authored === 0 ? labelWords(label) : []))]);
  const line = box.height * fontPx;
  const resolved = (skip: number, degrees: number): CategoryLabelPlan => ({
    catAxisTickLabelSkip: skip, catAxisLabelRotation: autoAngle ? degrees * 60000 : chart.catAxisLabelRotation,
  });
  const authoredSin = Math.abs(Math.sin(catLabelRotationRad(chart)));
  // Counted once: thousands of categories try as many intervals.
  const named = namedLabels(labels);
  for (let skip = authored; ; skip++) {
    const room = skip * axisPx / named;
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
