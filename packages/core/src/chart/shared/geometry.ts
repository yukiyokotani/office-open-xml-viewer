// Classic chart geometry helpers.
import { drawingmlLineDashArray, pptxPresetDashArray } from '../../draw/dash.js';
import type { ChartModel, ChartRect } from '../../types/chart';


export function clamp(v: number, lo: number, hi: number): number {
  return v < lo ? lo : v > hi ? hi : v;
}


/** Whether a plotted y lies above or below the plot, beyond rounding. */
export const leavesPlot = (y: number, plotTop: number, plotHeight: number): boolean =>
  y < plotTop - 0.01 || y > plotTop + plotHeight + 0.01;


/** Whether the bounds of a date axis (`<c:dateAx>` `<c:min>` / `<c:max>`,
 * §21.2.2.107 / §21.2.2.95) leave out some of its `points`. */
export const datesLeavePlot = (dates: { positions: readonly number[] } | null | undefined): boolean =>
  dates?.positions.some(at => at < 0 || at > 1) === true;


/** What {@link paintWithin} cuts lines and the like at: the rows of the plot over the
 * whole chart, so that an outer line keeps its ends, or the plot where a date axis
 * leaves points out. There Excel cuts lines and areas, and leaves out markers, bars,
 * error bars, drop and high-low lines. The value axis still covers all the values,
 * and data labels stay (control of 15 charts). */
export const markRect = (
  frame: ChartRect, plot: ChartRect, dates: { positions: readonly number[] } | null | undefined,
): ChartRect => datesLeavePlot(dates) ? plot : { x: frame.x, y: plot.y, w: frame.w, h: plot.h };


/** Paint marks that follow the values, cut at `rect`. Lines, their error bars
 * and trendlines end at the plot edge, and a line on a bound loses its outer
 * half; markers of points beyond it are left out whole, and data labels only
 * stay inside the chart frame. Bubbles are cut like lines, and
 * so are drop and high-low lines and up/down bars (PowerPoint control exports).
 * Inferred: stock charts and ChartEx Pareto lines. */
export function paintWithin(
  target: CanvasRenderingContext2D,
  rect: ChartRect,
  paint: () => void,
): void {
  target.save();
  target.beginPath();
  target.rect(rect.x, rect.y, rect.w, rect.h);
  target.clip();
  paint();
  target.restore();
}


/** Append `pts` to the CURRENT path starting from `pts[0]` (which the caller has
 *  already `moveTo`'d, or the first point is the current pen position). When
 *  `smooth` and there are ≥3 points, draw a Catmull-Rom → cubic-Bézier curve
 *  through the points (tangents from neighbours, the same formula scatter uses,
 *  ECMA-376 §21.2.2.194); otherwise straight `lineTo` segments. The caller owns
 *  `beginPath`/`moveTo`/`stroke`/`fill` so this composes into both the line
 *  stroke and the area fill's top edge. */
export function appendCurve(
  ctx: CanvasRenderingContext2D,
  pts: Array<{ x: number; y: number }>,
  smooth: boolean,
): void {
  if (pts.length === 0) return;
  if (smooth && pts.length >= 3) {
    for (let i = 0; i < pts.length - 1; i++) {
      const p0 = pts[i - 1] ?? pts[i];
      const p1 = pts[i];
      const p2 = pts[i + 1];
      const p3 = pts[i + 2] ?? p2;
      const cp1x = p1.x + (p2.x - p0.x) / 6;
      const cp1y = p1.y + (p2.y - p0.y) / 6;
      const cp2x = p2.x - (p3.x - p1.x) / 6;
      const cp2y = p2.y - (p3.y - p1.y) / 6;
      ctx.bezierCurveTo(cp1x, cp1y, cp2x, cp2y, p2.x, p2.y);
    }
  } else {
    for (let i = 1; i < pts.length; i++) ctx.lineTo(pts[i].x, pts[i].y);
  }
}


export function dashPatternForPreset(
  preset: string | undefined, lineWidth = 1, cap?: string | null,
): number[] {
  const scale = Number.isFinite(lineWidth) && lineWidth > 0 ? lineWidth : 1;
  return pptxPresetDashArray(preset ?? 'solid', scale, cap);
}


/** Set the dash and the cap of one line together, for its `lineWidth`. A line
 * without a cap has flat ends: never those of the series drawn before it, whose
 * round caps (Office's default for a series line) would close the gaps. */
export function setPresetLineDash(
  ctx: CanvasRenderingContext2D, preset: string | null | undefined, cap?: string | null,
): void {
  ctx.setLineDash(dashPatternForPreset(preset ?? undefined, ctx.lineWidth, cap));
  ctx.lineCap = cap === 'rnd' ? 'round' : cap === 'sq' ? 'square' : 'butt';
}


export function dashPatternForLine(
  customDash: ChartModel['chartBorderCustomDash'],
  preset: string | null | undefined,
  lineWidth = 1,
  cap?: string | null,
): number[] {
  const scale = Number.isFinite(lineWidth) && lineWidth > 0 ? lineWidth : 1;
  return drawingmlLineDashArray(customDash, preset, scale, cap);
}
