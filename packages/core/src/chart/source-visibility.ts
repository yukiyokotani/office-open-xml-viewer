import type {
  ChartDataLabelOverride,
  ChartDataPointOverride,
  ChartModel,
  ChartSeries,
} from '../types/chart';
import { classicPlotDispatch, indexChartPlotGroups, usesVisibleSecondaryCategories } from './plot-groups.js';
import { categoriesAreDates, sourceFormatCode } from './category-tick-label.js';
import { sharedCategoriesNumeric } from './category-spacing.js';

interface VisibilityPlan {
  keep: number[];
  remap: Int32Array;
}

function makeVisibilityPlan(hidden: readonly boolean[], pointCount: number): VisibilityPlan | null {
  if (!hidden.some(Boolean)) return null;
  const count = Math.max(pointCount, hidden.length);
  const keep: number[] = [];
  const remap = new Int32Array(count);
  remap.fill(-1);
  for (let index = 0; index < count; index++) {
    if (hidden[index] === true) continue;
    remap[index] = keep.length;
    keep.push(index);
  }
  return { keep, remap };
}

function select<T>(values: readonly T[] | null | undefined, plan: VisibilityPlan): T[] | null | undefined {
  if (values == null) return values;
  const selected: T[] = [];
  for (const index of plan.keep) {
    if (index < values.length) selected.push(values[index]);
  }
  return selected;
}

function reindexOverrides<T extends ChartDataPointOverride | ChartDataLabelOverride>(
  overrides: readonly T[] | null | undefined,
  plan: VisibilityPlan,
): T[] | null | undefined {
  if (overrides == null) return overrides;
  const result: T[] = [];
  for (const override of overrides) {
    if (override.idx >= plan.remap.length) continue;
    const mapped = plan.remap[override.idx];
    if (mapped >= 0) result.push({ ...override, idx: mapped });
  }
  return result;
}

function pointCount(series: ChartSeries): number {
  return Math.max(
    series.values.length,
    series.categories?.length ?? 0,
    series.sourceHidden?.length ?? 0,
    series.dataPointColors?.length ?? 0,
    series.dataLabelColors?.length ?? 0,
    series.catFormatCodes?.length ?? 0,
    series.bubbleSizes?.length ?? 0,
    ...((series.errBars ?? []).flatMap(errorBars => [
      errorBars.plus.length,
      errorBars.minus.length,
    ])),
  );
}

function applyPlanToSeries(series: ChartSeries, plan: VisibilityPlan): ChartSeries {
  return {
    ...series,
    values: select(series.values, plan) ?? [],
    categories: select(series.categories, plan),
    categoryOuterLevels: series.categoryOuterLevels?.map(level => select(level, plan) ?? []),
    sourceHidden: select(series.sourceHidden, plan),
    dataPointColors: select(series.dataPointColors, plan),
    dataLabelColors: select(series.dataLabelColors, plan),
    catFormatCodes: select(series.catFormatCodes, plan),
    bubbleSizes: select(series.bubbleSizes, plan),
    dataPointOverrides: reindexOverrides(series.dataPointOverrides, plan),
    dataLabelOverrides: reindexOverrides(series.dataLabelOverrides, plan),
    errBars: series.errBars?.map(errorBars => ({
      ...errorBars,
      plus: select(errorBars.plus, plan) ?? [],
      minus: select(errorBars.minus, plan) ?? [],
    })),
  };
}

function suppressHiddenSeriesPoints(series: ChartSeries): ChartSeries {
  const hidden = series.sourceHidden;
  if (!hidden?.some(Boolean)) return series;
  const suppress = <T>(values: readonly T[] | null | undefined, missing: T) => {
    if (values == null) return values;
    return values.map((value, index) => hidden[index] === true ? missing : value);
  };
  return {
    ...series,
    values: suppress(series.values, null) ?? [],
    bubbleSizes: suppress(series.bubbleSizes, null),
    errBars: series.errBars?.map(errorBars => ({
      ...errorBars,
      plus: suppress(errorBars.plus, null) ?? [],
      minus: suppress(errorBars.minus, null) ?? [],
    })),
  };
}

function isScatterLike(chart: ChartModel): boolean {
  return chart.chartType === 'scatter' || chart.chartType === 'bubble';
}

function allSourcePointsHidden(series: ChartSeries): boolean {
  const hidden = series.sourceHidden;
  return hidden != null && hidden.length > 0 && hidden.every(Boolean);
}

function projectPlotGroups(
  chart: ChartModel,
  keptSeriesIndices: readonly number[],
): ChartModel['plotGroups'] {
  if (chart.plotGroups == null) return chart.plotGroups;
  const kept = new Set(keptSeriesIndices);
  let projectedStart = 0;
  return chart.plotGroups.map(group => {
    let projectedCount = 0;
    const end = group.seriesStart + group.seriesCount;
    for (let index = group.seriesStart; index < end; index++) {
      if (kept.has(index)) projectedCount++;
    }
    const projected = {
      ...group,
      seriesStart: projectedStart,
      seriesCount: projectedCount,
    };
    projectedStart += projectedCount;
    return projected;
  });
}

const EXCEL_AUTOMATIC_SCATTER_MARKERS = [
  'diamond', 'square', 'triangle', 'x', 'star', 'circle',
] as const;

// Provenance for the Office compatibility style synthesized below. Keep this
// out of the public ChartSeries model: the fact exists only for the filtered
// object identity produced in this realm, and must never be reconstructed from
// coincidentally equal paint arrays.
const filteredScatterAutomaticPointStyles = new WeakSet<ChartSeries>();

export function hasFilteredScatterAutomaticPointStyle(series: ChartSeries): boolean {
  return filteredScatterAutomaticPointStyles.has(series);
}

function applyExcelFilteredScatterAutomaticStyle(
  chart: ChartModel,
  series: ChartSeries,
): ChartSeries {
  const accents = chart.themeAccentColors;
  const hasDirectPointStyle = series.dataPointColors?.some(color => color != null) === true
    || (series.dataPointOverrides?.length ?? 0) > 0;
  const hasDirectMarkerStyle = series.markerSymbol != null
    || series.markerFill != null
    || series.markerFillPaintAuthored === true
    || series.markerLine != null
    || series.markerLinePaintAuthored === true;
  if (
    chart.scatterStyle !== 'marker'
    || !accents?.length
    || hasDirectPointStyle
    || hasDirectMarkerStyle
    || series.lineHidden === true
  ) return series;

  // Current Excel restyles the compacted visible points of an otherwise
  // unformatted `scatterStyle="marker"` series as consecutive automatic
  // theme entries. Keep this compatibility behavior after the normative
  // plotVisOnly filtering step so hidden source slots consume no palette entry.
  const styled: ChartSeries = {
    ...series,
    dataPointColors: series.values.map((_, index) => accents[index % accents.length]),
    dataPointOverrides: series.values.map((_, index) => ({
      idx: index,
      markerSymbol: EXCEL_AUTOMATIC_SCATTER_MARKERS[
        index % EXCEL_AUTOMATIC_SCATTER_MARKERS.length
      ],
    })),
  };
  filteredScatterAutomaticPointStyles.add(styled);
  return styled;
}

/** `c:auto`: an automatic category axis over dates is a date axis (Word,
 * PowerPoint and Excel control exports of auto-date-r1). Its label skip counts
 * the units of the automatic interval: days on a short axis, months over two
 * years (date-skip-r1). An authored date axis has no label skip. It stays a
 * category axis where the painters have no date axis: in 3-D and beside a second
 * category axis that is drawn. */
function withAutomaticDateAxis(chart: ChartModel): ChartModel {
  if (chart.catAxisIsDate === true) {
    return chart.catAxisTickLabelSkip == null ? chart : { ...chart, catAxisTickLabelSkip: undefined };
  }
  if (chart.catAxisAutoType !== true || chart.threeD != null
    || !/line|area|bar|stock/i.test(chart.chartType)
    || chart.secondaryCatAxis != null && chart.secondaryCatAxis.hidden !== true
    || (chart.categoryLevels?.length ?? 0) > 1 || !categoriesAreDates(chart)) return chart;
  const dated = { ...chart, catAxisIsDate: true };
  // Of a source in General the linked labels take the format of the first date.
  const [{ catFormatCode: source, catFormatCodes: points }] = chart.series;
  if (points && !(source && sourceFormatCode(source)) && chart.catAxisNumberFormat?.sourceLinked !== false) {
    dated.catAxisFormatCode = points[chart.categories.findIndex(category => category.trim() !== '')];
  }
  return classicPlotDispatch(dated) === classicPlotDispatch(chart) ? dated : chart;
}

/** A date axis has no place for a point without a date: PowerPoint and Excel
 * drop it, and the line connects its neighbours. Without any date the categories
 * are text (control exports chart-2332-dates2). */
function withoutUndatedPoints(source: ChartModel): ChartModel {
  const chart = withAutomaticDateAxis(source);
  if (chart.catAxisIsDate !== true) return chart;
  const undated = chart.categories.map(category => category.trim() === '');
  if (!undated.includes(true)) return chart;
  if (!undated.includes(false)) return { ...chart, catAxisIsDate: false };
  // Text among the dates makes a text axis, which keeps every point.
  if (chart.categories.some(category => !Number.isFinite(Number(category)))) return chart;
  return withoutSourcePoints(chart, undated, false);
}

/**
 * Apply ECMA-376 §21.2.2.146 once, before any chart-family extent, stacking,
 * trendline, error-bar, or label work. Hosts only contribute aligned source
 * visibility facts; this shared step owns their rendering semantics.
 */
export function applyPlotVisibleOnly(chart: ChartModel): ChartModel {
  if (chart.plotVisibleOnly !== true) return withoutUndatedPoints(chart);

  if (isScatterLike(chart)) {
    const keptSeriesIndices: number[] = [];
    return {
      ...chart,
      series: chart.series.flatMap((series, seriesIndex) => {
        const effective = series.categories == null
          ? { ...series, categories: chart.categories, categoriesNumeric: sharedCategoriesNumeric(chart.categoriesNumeric, series) }
          : series;
        const hidden = effective.sourceHidden;
        const plan = hidden && makeVisibilityPlan(hidden, pointCount(effective));
        if (!plan) {
          keptSeriesIndices.push(seriesIndex);
          return [effective];
        }
        if (plan.keep.length === 0) return [];
        keptSeriesIndices.push(seriesIndex);
        const filtered = applyPlanToSeries(effective, plan);
        return chart.chartType === 'scatter'
          ? [applyExcelFilteredScatterAutomaticStyle(chart, filtered)]
          : [filtered];
      }),
      // Plot groups own contiguous slices of the flattened series array.
      // Filtering whole source series must project those ranges in lockstep;
      // otherwise a later combo-chart group inherits the removed group's
      // point-style domain and axis/family policy.
      plotGroups: projectPlotGroups(chart, keptSeriesIndices),
    };
  }

  return withoutUndatedPoints(withoutSourcePoints(chart, chart.categorySourceHidden, true));
}

/** `hidden` marks shared categories; `ownPoints` also applies the masks of the series. */
function withoutSourcePoints(
  chart: ChartModel, hidden: readonly boolean[] | null | undefined, ownPoints: boolean,
): ChartModel {
  const globalPointCount = Math.max(
    chart.categories.length,
    ...(chart.categoryLevels?.map(level => level.length) ?? []),
    ...chart.series.map(pointCount),
  );
  const categoryPlan = hidden
    ? makeVisibilityPlan(hidden, globalPointCount)
    : null;
  // The chart-level category mask describes the shared list from the
  // first series. A distinct list on the other axis has different source rows.
  const groups = categoryPlan && chart.secondaryCatAxis != null && chart.secondaryCatAxis.hidden !== true
    && classicPlotDispatch(chart) !== 'unsupported'
    && chart.plotGroups?.some(group => usesVisibleSecondaryCategories(chart, group))
    ? indexChartPlotGroups(chart) : null;
  const sharedCategoryAxis = groups?.[0]?.categoryAxis;
  const distinctCategoryAxis = groups?.find((group, index) =>
    group != null && group.categoryAxis !== sharedCategoryAxis && chart.series[index].categories?.length
  )?.categoryAxis;
  const keptSeriesIndices: number[] = [];
  const series = chart.series.flatMap((source, seriesIndex) => {
    const onDistinctAxis = distinctCategoryAxis != null
      && groups?.[seriesIndex]?.categoryAxis === distinctCategoryAxis;
    // A scatter group beside columns has x values of its own (PowerPoint control
    // export chart-review of a blank date); `sourceHidden` covers their rows.
    const ownsXValues = source.seriesType === 'scatter' && source.categories?.length;
    const plan = onDistinctAxis || ownsXValues ? null : categoryPlan;
    const categoryFiltered = plan ? applyPlanToSeries(source, plan) : source;
    if (plan?.keep.length === 0 || (ownPoints && allSourcePointsHidden(categoryFiltered))) return [];
    keptSeriesIndices.push(seriesIndex);
    return [ownPoints ? suppressHiddenSeriesPoints(categoryFiltered) : categoryFiltered];
  });
  const plotGroups = projectPlotGroups(chart, keptSeriesIndices);
  if (!categoryPlan) return { ...chart, series, plotGroups };

  const subtotalIndices = chart.subtotalIndices.flatMap(index => {
    if (index >= categoryPlan.remap.length) return [];
    const mapped = categoryPlan.remap[index];
    return mapped >= 0 ? [mapped] : [];
  });
  const categories = select(chart.categories, categoryPlan) ?? [];
  // A series without its own list may state the provenance of the shared
  // list it reads (`sharedCategoriesNumeric`). When filtering leaves no
  // shared list, that statement has nothing to refer to and is dropped, so
  // it cannot attach to whichever list the renderer falls back to.
  const projectedSeries = categories.length === 0 && chart.categories.length > 0
    ? series.map(entry => entry.categories == null && entry.categoriesNumeric !== undefined
      ? { ...entry, categoriesNumeric: undefined }
      : entry)
    : series;
  return {
    ...chart,
    categories,
    categoryLevels: chart.categoryLevels?.map(level => select(level, categoryPlan) ?? []),
    categorySourceHidden: select(chart.categorySourceHidden, categoryPlan),
    subtotalIndices,
    series: projectedSeries,
    plotGroups,
  };
}
