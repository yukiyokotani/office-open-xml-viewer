import type { ChartModel } from '../types/chart.js';
import { MAX_AXIS_TICKS } from './axis-scale.js';
import { isCrossBetween } from './axis-style.js';
import { usesVisibleSecondaryCategories } from './plot-groups.js';
import { scatterXValue } from './shared/scatter-geometry.js';

/** The slots of a category axis: `before` empty ones, the categories, and those
 * that the forward periods of the trendlines add. */
export interface CategorySlots {
  before: number;
  count: number;
}

/**
 * Slots that `<c:backward>` and `<c:forward>` of the trendlines add before and
 * after the categories. ECMA-376 §§21.2.2.13 and 21.2.2.73 define the periods
 * only for the line. PowerPoint control exports (chart-2332-trend, -trend2)
 * extend the axis until it holds the end of the line: up to the edge of a slot
 * under `between`, its tick under `midCat`. A backward period adds whole slots
 * under both. On a date axis a slot is a base unit. The longest period of the
 * series on the axis counts, and a moving average has none.
 *
 * `secondaryBetween` is the crossBetween of a visible secondary category axis,
 * whose series extend only that axis.
 */
export function trendlineSlots(
  chart: ChartModel,
  secondaryBetween?: boolean,
): { before: number; after: number } {
  let backward = 0;
  let forward = 0;
  chart.series.forEach((series, index) => {
    if (!series.trendLines?.length) return;
    const group = chart.plotGroups?.find(({ seriesStart, seriesCount }) =>
      index >= seriesStart && index < seriesStart + seriesCount);
    // The periods of points with numeric x values are no categories.
    if (group?.kind === 'scatter' || group?.kind === 'bubble' || series.seriesType === 'scatter') return;
    if (usesVisibleSecondaryCategories(chart, group) !== (secondaryBetween != null)) return;
    for (const trendline of series.trendLines) {
      if (trendline.trendlineType === 'movingAvg') continue;
      backward = Math.max(backward, trendline.backward || 0);
      forward = Math.max(forward, trendline.forward || 0);
    }
  });
  return {
    before: Math.max(0, Math.floor(backward)),
    after: Math.max(0, secondaryBetween ?? isCrossBetween(chart) ? Math.ceil(forward - 0.5) : Math.floor(forward)),
  };
}

/** Whether the points of a scatter group beside columns stand along the categories:
 * x = 1 is the first one. That is so when its x axis is deleted and states no
 * bounds (Word, PowerPoint and Excel control exports). Dates are unmeasured. */
export function scatterUsesCategoryAxis(chart: ChartModel, horizontalBars: boolean): boolean {
  const axis = chart.secondaryCatAxis;
  return !horizontalBars && axis?.hidden === true && axis.min == null && axis.max == null
    && chart.catAxisIsDate !== true;
}

/** Categories that such a scatter group needs for its largest x value. */
function scatterSlots(chart: ChartModel): number {
  const bars = chart.plotGroups?.find(({ kind }) => kind === 'bar');
  if (!bars || !scatterUsesCategoryAxis(chart, bars.barDirection === 'bar')) return 0;
  let last = 0;
  for (const series of chart.series) {
    if (series.seriesType !== 'scatter') continue;
    const xs = series.categories ?? chart.categories;
    series.values.forEach((value, index) => {
      if (value != null) last = Math.max(last, scatterXValue(xs, index, false) ?? 0);
    });
  }
  return isCrossBetween(chart) ? Math.ceil(last - 0.5) : Math.ceil(last);
}

export function categorySlots(
  chart: ChartModel,
  categoryCount: number,
  secondaryBetween?: boolean,
): CategorySlots {
  // Every slot can hold a tick, so the shared tick ceiling bounds a broken period.
  const slots = trendlineSlots(chart, secondaryBetween);
  const before = Math.min(MAX_AXIS_TICKS, slots.before);
  const after = Math.min(MAX_AXIS_TICKS, Math.max(slots.after, scatterSlots(chart) - categoryCount));
  return { before, count: before + categoryCount + after };
}

/** Where the point of a category stands along the axis. */
export function categorySlotFraction(
  slots: CategorySlots,
  index: number,
  between: boolean,
  reversed: boolean,
): number {
  const slot = slots.before + index;
  const fraction = between ? (slot + 0.5) / slots.count
    : slots.count === 1 ? 0.5 : slot / (slots.count - 1);
  return reversed ? 1 - fraction : fraction;
}
