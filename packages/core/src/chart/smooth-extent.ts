// Value extent of smoothed classic lines (`<c:smooth val="1"/>`, §21.2.2.194).
import type { ChartModel, ChartSeries } from '../types/chart';

import { classicDataPointLineStyle } from './classic-data-point-style.js';

/** Category-index runs a category-axis line series is drawn as. Shared by the
 * line painters and the automatic-axis extent so both see the same curve.
 * A hidden source cell always breaks the run. A blank cell follows
 * `<c:dispBlanksAs>` (§21.2.2.42): `gap` breaks the run, `span` skips the point
 * and keeps the run going, `zero` plots it. `blanksArePlotted` is set for
 * stacked series, whose blank cells already contribute 0 to the stack. `order`
 * is that of the dates (see `dateOrder`): a blank breaks the run at its date.
 *
 * `hasPlace` tells whether the plotted value has a place on the axis. Zero and
 * less have none on a logarithmic one and count as blank there: `gap` breaks the
 * line, the other two join its neighbours, for a blank cell too (PowerPoint
 * control export chart-review). PowerPoint also leaves out the piece of a smoothed
 * line next to such a gap; here that piece is drawn. */
export function classicLineRunIndices(
  series: ChartSeries,
  n: number,
  dispBlanksAs: string | null | undefined,
  blanksArePlotted = false,
  order?: readonly number[],
  hasPlace: (pointIndex: number) => boolean = () => true,
): number[][] {
  const dispBlanks = dispBlanksAs ?? 'gap';
  const runs: number[][] = [];
  let run: number[] = [];
  const flush = (): void => {
    if (run.length > 0) runs.push(run);
    run = [];
  };
  for (let at = 0; at < n; at++) {
    const ci = order?.[at] ?? at;
    if (series.sourceHidden?.[ci] === true) {
      flush();
      continue;
    }
    if (!hasPlace(ci) || (!blanksArePlotted && series.values[ci] == null && dispBlanks !== 'zero')) {
      if (dispBlanks === 'gap') flush();
      continue;
    }
    run.push(ci);
  }
  flush();
  return runs;
}

/** Whether a smoothed series' curve counts toward its axes. Excel 365 decides
 * per series: removing the series line (`a:ln/a:noFill`, markers only) keeps
 * the axis at the points for line and scatter, while hiding only some point
 * segments (`c:dPt` line `noFill`) still widens it to the whole curve. */
export function seriesPaintsSmoothedLine(
  chart: ChartModel,
  series: ChartSeries,
  styleIndex: number,
  smooth = series.smooth === true,
): boolean {
  return smooth
    && classicDataPointLineStyle(chart, 'dataPointLine', series, undefined, styleIndex).paint !== null;
}

/** Clamps a logarithmic bound to the positive finite doubles. */
const positiveFinite = (value: number): number =>
  Math.min(Math.max(value, Number.MIN_VALUE), Number.MAX_VALUE);

/** The value range of the smoothed curves drawn through `runs`, each an
 * ordered list of one coordinate (y for category charts; x or y for scatter).
 *
 * A smoothed line is painted as the Catmull-Rom Bézier `appendCurve` builds
 * (control points p1 + (p2 - p0) / 6 and p2 - (p3 - p1) / 6, ends clamped),
 * and that curve overshoots its points: a run leaving a flat stretch of zeros
 * dips below zero. Excel's automatic value axis covers the drawn curve, not
 * only the points. Observed in Excel 365 (Mac) on line, stacked line, a line
 * over columns, a secondary-axis line, and smooth scatter, for both gap and
 * span blanks (an all-positive series gets a -1 minimum; a peak above the
 * nice maximum raises it). A dip that stays above zero keeps the automatic
 * zero baseline, which the caller's axis planner already applies.
 *
 * Each coordinate of the Bézier depends only on that coordinate of its
 * control points, so the extent is computed per axis. Control points are
 * placed in pixel space, which is linear in the value for a linear axis and in
 * log(value) for a logarithmic one (`logBase`): the curve is evaluated in that
 * space. A log-axis run holding a non-positive value has no finite pixel
 * position and contributes no curve. Runs of fewer than three points are
 * drawn straight and add nothing beyond their points, which the caller's
 * point extent already covers. Exact cubic extrema are used. */
export function smoothCurveExtent(
  runs: Iterable<ReadonlyArray<number>>,
  logBase?: number | null,
): [number, number] | null {
  const log = logBase != null && Number.isFinite(logBase) && logBase >= 2;
  const toSpace = (value: number): number => log ? Math.log(value) / Math.log(logBase) : value;
  const fromSpace = (value: number): number => log ? logBase ** value : value;
  let lo = Infinity;
  let hi = -Infinity;
  const include = (value: number): void => {
    if (value < lo) lo = value;
    if (value > hi) hi = value;
  };
  for (const run of runs) {
    if (run.length < 3) continue;
    if (run.some(value => !Number.isFinite(value) || (log && value <= 0))) continue;
    const p = run.map(toSpace);
    for (let i = 0; i < p.length - 1; i++) {
      const p0 = p[i - 1] ?? p[i];
      const p1 = p[i];
      const p2 = p[i + 1];
      const p3 = p[i + 2] ?? p2;
      const c1 = p1 + (p2 - p0) / 6;
      const c2 = p2 - (p3 - p1) / 6;
      include(p1);
      include(p2);
      // B'(t) / 3 = a t² + b t + c for the cubic p1, c1, c2, p2, normalised
      // by its largest coefficient so neither huge nor tiny magnitudes
      // overflow or lose their extrema.
      const rawA = -p1 + 3 * c1 - 3 * c2 + p2;
      const rawB = 2 * (p1 - 2 * c1 + c2);
      const rawC = c1 - p1;
      const scale = Math.max(Math.abs(rawA), Math.abs(rawB), Math.abs(rawC));
      if (!(scale > 0) || !Number.isFinite(scale)) continue;
      const a = rawA / scale;
      const b = rawB / scale;
      const c = rawC / scale;
      const roots: number[] = [];
      if (Math.abs(a) <= 1e-12) {
        if (Math.abs(b) > 1e-12) roots.push(-c / b);
      } else {
        const disc = b * b - 4 * a * c;
        if (disc >= 0) {
          const sq = Math.sqrt(disc);
          roots.push((-b + sq) / (2 * a), (-b - sq) / (2 * a));
        }
      }
      for (const t of roots) {
        if (!(t > 0 && t < 1)) continue;
        const u = 1 - t;
        include(u * u * u * p1 + 3 * u * u * t * c1 + 3 * u * t * t * c2 + t * t * t * p2);
      }
    }
  }
  if (!Number.isFinite(lo)) return null;
  // A logarithmic extent beyond the double range underflows to zero or
  // overflows to Infinity; keep it a positive finite bound.
  return log
    ? [positiveFinite(fromSpace(lo)), positiveFinite(fromSpace(hi))]
    : [lo, hi];
}
