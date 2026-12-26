// Classic bar chart family.
import { categoryNameLabel, categoryTickLabeler } from '../category-tick-label.js';
import { dateOrder } from '../date-axis.js';
import { classicLineRunIndices, seriesPaintsSmoothedLine, smoothCurveExtent } from '../smooth-extent.js';
import type { ChartDataLabelOverride, ChartDataPointOverride, ChartLabelBox, ChartModel, ChartRect, ChartSeries } from '../../types/chart';
import type { DataLabelRect } from '../data-label-layout.js';
import type { RichDataLabelOptions } from '../rich-data-label.js';
import type { DataLabelTextStyle } from '../data-label-style.js';

import { classicDataPointFillDecision } from '../classic-data-point-style.js';

import { chartStyleEffectOwner, paintChartStyleEffects } from '../style-effects.js';
import { mergeChartLabelBoxes } from '../label-box.js';

import {
  effectiveMarkerSymbol,
  hasVisiblePointMarkerOverride,
  markerFillColorFor,
  markerFillPaintFor,
  pointHasMarkerDetail,
  seriesHasMarkerDetail,
} from '../marker-style.js';
import { chartVariesColorsByPoint } from '../legend-entry-plan.js';
import {
  AXIS_OUTER_TEXT_MARGIN_PT,
  computeChartFrame,
  catAxisLabelBandH,
  plotBottomPadPx,
  chartLegendBands,
  plotRightPad,
  chartAxisTitleBands,
  axisTitleFontPx,
  chartTextFontSizePx,
  chartManualOuterAxisInsets,
  categoryTickLabelGapPx,
  axisTitleMargin,
  valueTickLabelGapPx,
  resolveManualLayoutRect,
  axisTitleBreakThicknessPx,
} from '../layout.js';
import type { ChartFrame, ChartPad } from '../layout.js';
import { planNumericValueAxis, finiteDataExtent } from '../axis-scale.js';
import { axisLineWidthPx, resolveAxisLine, isCrossBetween } from '../axis-style.js';
import { chartFormatSections, formatCategoryLabel, type ChartLabelSource, type ChartLabelText } from '../chart-number-format.js';
import { categoryNumericAt, withDerivedHeldBreaks } from '../derived-category-labels.js';
import { authoredExtraLinesHeight, authoredLineCount, authoredTextLines, axisLabelLineHeightPx, fillAuthoredText, fillSideLabelLines, measureAuthoredTextWidth } from '../chart-text-lines.js';
import {
  categoryLabelAnchorFraction,
  categoryLabelOffsetPx,
  resolveCategoryGapWidthPercent,
  type CategoryGapPolicy,
} from '../category-spacing.js';

import { resolveChartExLabel } from '../chart-ex-label.js';
import {
  chartExBarBodyIsVisible,
  chartExColumnDateCategoryIsVisible,
  chartExColumnPointStyleIndex,
  chartExColumnSharedPlanApplies,
  planChartExColumnDateCategoryVisibility,
  planChartExColumnValueAxis,
} from '../chart-ex-column-paint.js';
import {
  chartDataPointStyleRole,
  chartModelIsChartEx,
  chartSeriesVariesByPoint,
  rawLinkedChartStyleRole,
} from '../effective-style.js';

import { paintPlotAreaFrame } from '../plot-area-frame.js';
import {
  chartStyleDirectFillDecision,
  chartStyleDirectNoFillDecision,
  chartStyleLineDecision,
} from '../style-paint.js';

import { chartColor, indexPointOverrides, pieSliceColor, applyClassicStyleLine, paintClassicVaryingLineSegments, chartExSeriesFormatIndex } from '../shared/palette.js';
import type { IndexedLinePoint } from '../shared/palette.js';
import { chartFontFamily, chartFontCss } from '../shared/fonts.js';
import {
  chartDateAxisPlan,
  axisLabelAscentPx, axisLabelBox, axisTickOutwardExtentPx, axisTitleBandPx, axisTitleCentrePx, axisTitleExtentPx, belowSecondAxisPx,
  categoryLabelDepth, categoryLabelReachPx, drawAxisTitles, drawCategoryTickLabel, fitTurnedLabelInsets, frameBetweenLabels,
  cutLabelLines, horizontalTickLabelY, moveOuterAxisInsets, plotSideSpacePx, plotVerticalPads, primaryAxisTitleExtents, secondaryAxisTitleText,
  tickLabelBandPx, tickLabelGapPx, tickLabelReachPx, tickLabelWidthsPx, turnedLabelHangs, turnedLabelRisePx, valueAxisPlacement, wrapFittedLabel,
  OFFICE_AXIS_PT, type PlotSideAxis,
} from '../shared/axis.js';
import {
  chartDataTableSharesCategoryAxis, chartDataTableGap, chartDataTableCategoryWidth, chartDataTableSlots,
  chartHasDataTable, chartDataTableBaseHeight, chartDataTableHeaderWidth,
  measureChartDataTable, drawChartDataTable,
} from '../shared/data-table.js';
import { createDataLabelLegendKeyResolver, measuredLegendReserve, drawLegendForLayout } from '../shared/legend.js';
import type { DataLabelLegendKey, MeasuredLegendLayout } from '../shared/legend.js';
import { drawAxisTick, horizontalLabelRoomPx, horizontalTickLabels, strokeAxisSegment, strokeValueGridlineH, valGridStroke, valMinorGridStroke, drawCatMajorGridlines, catGridStroke, catGridlineFractions, catTickFractions, secondaryMajorGridStroke, secondaryMinorGridStroke, catAxisReversed, drawValMajorGridlines, valueGridOrAxisVisible, formatPrimaryValueAxisTick, planValueAxis, hasPlaceOnAxis, widenExtent, axisLabelPx, wrapMeasuredText, catLabelsVisible, catLabelRotationRad, drawRotatedCatLabel } from '../shared/axis.js';
import { categoryTrendlineAxis, drawSeriesTrendlines, trendlineLegendSeries } from '../shared/trendline.js';
import { dateLabelFraction, forEachErrorBarEndpoint, computeSecondaryAxis, planValueAxisPair, secondaryLabelLinePt, formatSecondaryValueAxisTick, drawSecondaryValueGridlines, drawSecondaryValueAxis, drawSecondaryCategoryAxis, secondaryCategoryLabelExtraH, secondaryCategoryLabelSide, secondaryCategoryScale, secondaryAxisSpace } from '../shared/secondary-axis.js';
import { chartExTitleBand, drawChartTitleForLayout, officeTitleBand } from '../shared/title.js';
import type { MeasuredTitleBand } from '../shared/title.js';
import { dataLabelWithinAxis, customRichDataLabelOptions, drawBoundedDataLabelText, drawDataLabelText } from '../shared/data-labels.js';
import { categorySlotFraction, categorySlots, scatterUsesCategoryAxis } from '../category-slots.js';
import {
  categoryLabelRoomPx, categoryLabelSkip, flatLabelsBreak, planCategoryLabels, sideCategoryLabelSkip, wrapCategoryLabel,
} from '../shared/category-label-plan.js';
import { drawSideCategoryLevels, planSideCategoryLevels, type SideCategoryLevels } from '../shared/side-category-levels.js';
import { DATE_TICK_IS_NUMERIC, chartCategories, chartCategoriesNumeric, selectedCategoriesNumeric, sharedCategoriesNumeric } from '../category-spacing.js';
import { applyDecorationLineStyle, chartStyleRoleLine, chartStyleRoleErrorBar, chartStyleRoleLeaderLine, drawDropLineEnvelopes } from '../shared/style-roles.js';
import { drawLineGroupDecorations, markersAboveUpDownBars, axisCrossingValue, categoryAxisCrossingValue, farAxisSides } from '../shared/line-decorations.js';
import { drawCategoryErrorBars, errorBarCapHalfPx, errorBarLineWidthPx, scaledErrorBars } from '../shared/error-bars.js';
import { drawsLinesOverHorizontalBars, usesVisibleSecondaryCategories } from '../plot-groups.js';
import { axisPairPitchPx, axisPairTitlePx, joinedPlotSide, paintHorizontalBarPairs, type BarPairPart } from './horizontal-bar-pair.js';
import { rejectOversizedCanvasChart } from '../shared/resource.js';
import { drawScatterSeriesLayer, scatterCoordinates } from '../shared/scatter-paint.js';
import { drawChartMarker, seriesHasResolvedMarkerDetail } from '../shared/markers.js';
import { clamp, appendCurve, datesLeavePlot, leavesPlot, markRect, paintWithin, dashPatternForPreset } from '../shared/geometry.js';

import { chartExDataPointFill, chartExDataPointPaint, paintClassicDataPointPath, paintClassicDataPointRect, applyChartExSeriesLineStyle, applyResolvedChartExLineStyle, chartExLegendSeries, resolveChartExLineChain, resolveChartExPointFill, resolveChartExPointLine, chartExSolidLineCarrier } from '../shared/chartex-style.js';

// ═══════════════════════════════════════════════════════════════════════════
// Bar chart — vertical columns + horizontal bars, clustered + stacked +
// percentStacked. Also handles mixed bar+line series (seriesType per series).
// ═══════════════════════════════════════════════════════════════════════════

/**
 * MS ChartEx does not expose a value-axis label-offset property. Office vector
 * output from histogram, box-and-whisker, and Pareto charts (10 pt and 12 pt
 * labels, with and without cross ticks) places the visible label edge about
 * 6.2–7.5 pt from the axis centreline. Keep this compatibility fallback
 * ChartEx-only; classic axes retain their existing font-relative contract.
 */
export function chartExValueTickLabelOffsetPx(ptToPx: number): number {
  return 7 * ptToPx;
}

/** Horizontal bars on two axis pairs (`bar-pair` in plot-groups.ts). */
export function renderHorizontalBarPairs(
  ctx: CanvasRenderingContext2D, chart: ChartModel, r: ChartRect, ptToPx: number, shapeRotationDeg = 0,
): void {
  paintHorizontalBarPairs(chart, (part, pair) => paintBarChart(ctx, part, r, ptToPx, { pair }, shapeRotationDeg));
}

export function renderBarChart(...args: Parameters<typeof paintBarChart>): void {
  const painter = paintBarChart(...args);
  while (!painter.next().done) { /* All layers of one chart follow each other. */ }
}

function* paintBarChart(
  ctx: CanvasRenderingContext2D,
  chart: ChartModel,
  r: ChartRect,
  ptToPx: number,
  options: {
    /** One of the two axis pairs of horizontal bars. */
    pair?: BarPairPart;
    gapPolicy?: CategoryGapPolicy;
    semanticLineNoStyleFallback?: boolean;
    /** The `mixed-bar` route (plot-groups.ts): a mix of area, column and line
     * groups that `bar-combo` does not take. A series without a color takes
     * the palette slot of its legend key, the area and line groups also paint
     * their error bars and drop lines, and the areas their data labels.
     * `bar-combo` charts keep what they have always painted. */
    mixed?: boolean;
  } = {},
  shapeRotationDeg = 0,
): Generator<void, void, void> {
  const mixed = options.mixed === true;
  const pair = options.pair;
  const wholeChart = pair?.whole ?? chart;
  const { x, y, w, h } = r;
  const isH = chart.chartType === 'clusteredBarH' || chart.chartType === 'stackedBarH' || chart.chartType === 'stackedBarHPct';
  const stacked = chart.chartType.startsWith('stacked');
  const pct = chart.chartType === 'stackedBarPct' || chart.chartType === 'stackedBarHPct';

  const plotGroupBySeries = new Map<ChartSeries, NonNullable<ChartModel['plotGroups']>[number]>();
  for (const group of chart.plotGroups ?? []) {
    for (let index = group.seriesStart; index < group.seriesStart + group.seriesCount; index++) {
      const series = chart.series[index];
      if (series) plotGroupBySeries.set(series, group);
    }
  }
  const independentSeries = new Set(isH ? [] : chart.series.filter(series =>
    usesVisibleSecondaryCategories(chart, plotGroupBySeries.get(series))));
  const seriesKind = (series: ChartSeries): string | null | undefined =>
    independentSeries.has(series) ? plotGroupBySeries.get(series)?.kind : series.seriesType;
  const allBarSeries = chart.series.filter(series => {
    const kind = seriesKind(series);
    return kind !== 'line' && kind !== 'scatter' && kind !== 'area';
  });
  const groupIsHorizontal = (series: ChartSeries): boolean => series.barGroupDirection != null
    ? series.barGroupDirection === 'bar'
    : isH;
  // The first bar group owns the visible axis orientation, but Excel retains
  // each later CT_BarChart group's own barDir. Consequently a schema-valid
  // shared-axis plot may contain vertical columns over horizontal bars. Keep
  // every group in this one data pass; category/value geometry is selected per
  // series below while axes remain owned by the first compatibility family.
  const barSeries = allBarSeries;
  const fallbackBarGroupKey = (series: ChartSeries): string =>
    series.useSecondaryAxis === true ? 'secondary-default' : 'primary-default';
  const barGroupKey = (series: ChartSeries): string => series.barGroupIndex != null
    ? `group-${series.barGroupIndex}`
    : fallbackBarGroupKey(series);
  const groupGrouping = (series: ChartSeries): string => series.barGroupGrouping
    ?? (pct ? 'percentStacked' : stacked ? 'stacked' : 'clustered');
  const groupIsStacked = (series: ChartSeries): boolean => {
    const grouping = groupGrouping(series);
    return grouping === 'stacked' || grouping === 'percentStacked';
  };
  const groupIsPercent = (series: ChartSeries): boolean =>
    groupGrouping(series) === 'percentStacked';
  const lineSeries = chart.series.filter(series => seriesKind(series) === 'line');
  const areaSeries = chart.series.filter(series => seriesKind(series) === 'area');
  const scatterSeries = chart.series.filter(series => seriesKind(series) === 'scatter');
  const sourceSeriesIndices = new Map(wholeChart.series.map((series, index) => [series, index]));
  /** Palette and format slot: per family in `bar-combo`, per chart in a mix. */
  const seriesSlot = (series: ChartSeries, familyIndex: number): number =>
    mixed || pair ? sourceSeriesIndices.get(series) ?? familyIndex : familyIndex;
  const axisPercentState = new Map<string, { count: number; percentCount: number }>();
  for (const group of chart.plotGroups ?? []) {
    if (group.seriesCount === 0) continue;
    const state = axisPercentState.get(group.valueAxis) ?? { count: 0, percentCount: 0 };
    state.count++;
    if (group.grouping === 'percentStacked') state.percentCount++;
    axisPercentState.set(group.valueAxis, state);
  }
  const axisUsesPercentSpace = (group: NonNullable<ChartModel['plotGroups']>[number]): boolean => {
    const state = axisPercentState.get(group.valueAxis);
    return state != null && state.count === state.percentCount;
  };
  const dataLabelLegendKey = createDataLabelLegendKeyResolver(wholeChart, ptToPx);

  const isSecondarySeries = (series: ChartSeries): boolean =>
    series.useSecondaryAxis === true || independentSeries.has(series);
  const linesOverBars = isH && !chartModelIsChartEx(chart) && drawsLinesOverHorizontalBars(chart);
  const sec = (!isH || linesOverBars) && chart.series.some(isSecondarySeries)
    ? chart.secondaryValAxis ?? null : null;
  const secondaryBarSeries = sec
    ? barSeries.filter(series => series.useSecondaryAxis === true)
    : [];
  const primaryBarSeries = sec
    ? barSeries.filter(series => series.useSecondaryAxis !== true)
    : barSeries;
  const secondaryCategorySeries = independentSeries.size > 0
    ? [...independentSeries]
    : secondaryBarSeries;
  const secondaryCat = secondaryCategorySeries.length > 0 ? chart.secondaryCatAxis : null;
  const firstSeriesOwnsSharedCategories = independentSeries.has(chart.series[0]) && !chart.series[0].categories?.length;
  const categoryOwner = firstSeriesOwnsSharedCategories
    ? undefined : secondaryCategorySeries.find(series => series.categories?.length);
  const secondaryCategories = categoryOwner?.categories ?? chart.categories;
  const secondaryCategoriesNumeric = categoryOwner
    ? categoryOwner.categoriesNumeric
    : sharedCategoriesNumeric(chart.categoriesNumeric, secondaryCategorySeries[0]);
  const secondaryCategoriesScale = secondaryCat && sec
    ? secondaryCategoryScale(secondaryCategories.length, secondaryCat, sec, chart)
    : null;

  // The parser stores the first series' categories on the chart. If the
  // secondary line came first, recover the columns' own primary categories.
  const primaryCategoryOwner = firstSeriesOwnsSharedCategories
    ? [...primaryBarSeries, ...areaSeries, ...lineSeries].find(series =>
      series.categories?.length && !independentSeries.has(series))
    : undefined;
  const primaryCategories = primaryCategoryOwner?.categories;
  const chartInnerLevel = chart.categoryLevels?.[0];
  const chartLevelsMatchPrimary = primaryCategories != null && chartInnerLevel?.length === primaryCategories.length
    && chartInnerLevel.every((label, index) => label === primaryCategories[index])
    && (chartInnerLevel.length !== chart.categories.length
      || chartInnerLevel.some((label, index) => label !== chart.categories[index]));
  const primaryCategoryChart = primaryCategories
    ? {
      ...chart,
      categories: primaryCategories,
      categoriesNumeric: primaryCategoryOwner?.categoriesNumeric,
      // Older models can supply primary levels on the chart itself.
      categoryLevels: primaryCategoryOwner?.categoryOuterLevels?.length
        ? [primaryCategories, ...primaryCategoryOwner.categoryOuterLevels]
        : chartLevelsMatchPrimary ? chart.categoryLevels : undefined,
    }
    : chart;
  const cats = chartCategories(primaryCategoryChart);
  const catsNumeric = chartCategoriesNumeric(primaryCategoryChart);
  // Per label: a list a ChartEx delegate assembled from several sources keeps
  // each label's own provenance (derived-category-labels.ts).
  const catNumericAt = (index: number): boolean | undefined => categoryNumericAt(cats, catsNumeric, index);
  const categoryLabelAt = categoryTickLabeler(chart, cats, catsNumeric);
  // A point label's category: the series' own entry, else the chart's, with
  // the provenance of whichever list supplied it.
  const pointCategoryText = (series: ChartSeries, index: number): ChartLabelSource => {
    const own = series.categories?.[index];
    // A derived list (histogram bin labels) also carries the positions of
    // the separators its labels were generated with.
    if (own == null && primaryCategoryOwner && independentSeries.has(series)) {
      const numeric = sharedCategoriesNumeric(chart.categoriesNumeric, series);
      return withDerivedHeldBreaks(chart.categories, index, categoryNameLabel(chart, series, chart.categories, index, categoryNumericAt(chart.categories, numeric, index)));
    }
    return own != null
      ? withDerivedHeldBreaks(series.categories!, index, categoryNameLabel(chart, series, series.categories!, index, categoryNumericAt(series.categories!, series.categoriesNumeric, index)))
      : withDerivedHeldBreaks(cats, index, categoryNameLabel(chart, series, cats, index, selectedCategoriesNumeric(primaryCategoryChart, cats, catNumericAt(index), series)));
  };
  const n = cats.length;
  const slots = categorySlots(chart, n);
  const valueAxis = !isH && chart.chartexPrimaryAxisRight === true
    ? { axis: 1, labels: 1, labelsFar: true } : valueAxisPlacement(chart, cats);
  const primaryAxisRight = !isH && valueAxis.labels === 1 && valueAxis.labelsFar;
  if (n === 0) return;
  if (independentSeries.size > 0 && rejectOversizedCanvasChart(
    ctx, r, n * (barSeries.length + areaSeries.length + lineSeries.length - independentSeries.size)
      + secondaryCategories.length * independentSeries.size
      + (primaryCategoryOwner?.categoryOuterLevels?.reduce((slots, level) => slots + Math.max(n, level.length), 0) ?? 0),
  )) return;
  const pointOrder = chart.catAxisIsDate === true ? dateOrder(cats) : undefined;
  const overlayOrder = (series: ChartSeries) => independentSeries.has(series) ? undefined : pointOrder;
  const overlayCountFor = (series: ChartSeries): number =>
    independentSeries.has(series) ? secondaryCategories.length : n;
  const barGroups = new Map<string, ChartSeries[]>();
  for (const barSeriesEntry of barSeries) {
    const key = barGroupKey(barSeriesEntry);
    const group = barGroups.get(key);
    if (group) group.push(barSeriesEntry);
    else barGroups.set(key, [barSeriesEntry]);
  }
  const twoColumnPairs = barSeries.some(series => independentSeries.has(series));
  const barGroupFor = (series: ChartSeries): ChartSeries[] =>
    barGroups.get(barGroupKey(series)) ?? [series];
  const percentDenominators = new Map<string, number[]>();
  for (const [key, members] of barGroups) {
    const count = overlayCountFor(members[0]);
    const totals = new Array<number>(count).fill(0);
    for (const member of members) {
      for (let categoryIndex = 0; categoryIndex < count; categoryIndex++) {
        totals[categoryIndex] += Math.abs(member.values[categoryIndex] ?? 0);
      }
    }
    percentDenominators.set(key, totals);
  }
  const percentDenominator = (series: ChartSeries, categoryIndex: number): number =>
    percentDenominators.get(barGroupKey(series))?.[categoryIndex] || 1;
  const percentGroupMultiplier = (series: ChartSeries): number => {
    const group = plotGroupBySeries.get(series);
    return group == null || axisUsesPercentSpace(group) ? 100 : 1;
  };
  const percentFactor = (series: ChartSeries, categoryIndex: number): number => {
    if (!groupIsPercent(series)) return 1;
    return percentGroupMultiplier(series) / percentDenominator(series, categoryIndex);
  };
  const overlayPlottedValues = new Map<ChartSeries, number[]>();
  const overlayBaseValues = new Map<ChartSeries, number[]>();
  const overlayPercentFactors = new Map<ChartSeries, number[]>();
  // Members of a stacked overlay group that rest on the member below them.
  const restsOnOverlay = new Set<ChartSeries>();
  for (const series of [...lineSeries, ...areaSeries]) {
    const count = overlayCountFor(series);
    overlayPlottedValues.set(series, Array.from(
      { length: count }, (_, index) => series.values[index] ?? 0,
    ));
    overlayBaseValues.set(series, new Array<number>(count).fill(0));
  }
  for (const group of chart.plotGroups ?? []) {
    if (group.seriesCount === 0 || (group.kind !== 'line' && group.kind !== 'area')) continue;
    const members = chart.series.slice(group.seriesStart, group.seriesStart + group.seriesCount);
    const stackedGroup = group.grouping === 'stacked' || group.grouping === 'percentStacked';
    const percentGroup = group.grouping === 'percentStacked';
    const multiplier = percentGroup && axisUsesPercentSpace(group) ? 100 : 1;
    const count = overlayCountFor(members[0]);
    const factors: number[] = [];
    if (percentGroup) for (const series of members) overlayPercentFactors.set(series, factors);
    if (stackedGroup) members.slice(1).forEach(series => restsOnOverlay.add(series));
    for (let categoryIndex = 0; categoryIndex < count; categoryIndex++) {
      const denominator = percentGroup
        ? members.reduce((sum, series) => sum + Math.abs(series.values[categoryIndex] ?? 0), 0) || 1
        : 1;
      if (percentGroup) factors[categoryIndex] = multiplier / denominator;
      // The raw values are summed and then divided, as is the denominator, so a
      // full percent stack is exactly 100: summed shares can pass it by an ulp,
      // which would plan the axis one unit further.
      const scaled = (sum: number): number => percentGroup ? sum / denominator * multiplier : sum;
      let running = 0;
      for (const series of members) {
        const raw = series.values[categoryIndex] ?? 0;
        const baseValues = overlayBaseValues.get(series);
        const plottedValues = overlayPlottedValues.get(series);
        if (baseValues == null || plottedValues == null) continue;
        baseValues[categoryIndex] = stackedGroup ? scaled(running) : 0;
        running = stackedGroup ? running + raw : raw;
        plottedValues[categoryIndex] = scaled(running);
      }
    }
  }
  const overlayValue = (series: ChartSeries, categoryIndex: number): number =>
    overlayPlottedValues.get(series)?.[categoryIndex] ?? series.values[categoryIndex] ?? 0;
  const overlayBase = (series: ChartSeries, categoryIndex: number): number =>
    overlayBaseValues.get(series)?.[categoryIndex] ?? 0;
  const effectiveBarErrorBars = (
    series: ChartSeries,
  ): NonNullable<ChartSeries['errBars']> => {
    if (!groupIsPercent(series)) return series.errBars ?? [];
    return scaledErrorBars(series.errBars, index => percentFactor(series, index)) ?? [];
  };

  // §21.2.2.227 varyColors belongs to each chart-group child, and applies when
  // its series is the only one of the chart (chartSeriesVariesByPoint).
  // Models produced before plot-group metadata existed retain the chart-level
  // fallback for backward compatibility.
  const barVariesByPoint = (series: ChartSeries): boolean => {
    const group = plotGroupBySeries.get(series);
    if (group?.kind === 'bar' || group?.kind === 'bar3D') {
      return chart.series.length === 1 && group.varyColors === true;
    }
    return chartVariesColorsByPoint(chart);
  };
  const pointOverrides = barSeries.map(series =>
    new Map((series.dataPointOverrides ?? []).map(point => [point.idx, point])),
  );
  const labelOverrides = barSeries.map(series =>
    new Map((series.dataLabelOverrides ?? []).map(label => [label.idx, label])),
  );
  const barStyleIndices = barSeries.map((series, index) =>
    chartExSeriesFormatIndex(series, seriesSlot(series, index))
  );
  // The shared classic-style adapter intentionally exposes effective roles in
  // the historical `chartex*Style` fields. Do not use those aliases as a file-
  // format discriminator: the ChartEx chart type (or a ChartEx delegate) is.
  // Otherwise a classic bar+line combo would drop every non-bar legend entry
  // by entering the ChartEx synthetic-series path.
  const isChartExColumn = chartModelIsChartEx(chart);
  const usesChartExColumnSharedPlan = isChartExColumn
    && chartExColumnSharedPlanApplies(chart, barSeries);
  const styledBarLegendSeries = new Map<ChartSeries, ChartSeries>();
  if (isChartExColumn) {
    barSeries.forEach((series, index) => {
      const styleIndex = barStyleIndices[index];
      const fill = series.color
        ?? chartExDataPointFill(chart, styleIndex, barSeries.length, series.chartexStyle);
      styledBarLegendSeries.set(series, chartExLegendSeries(
        chart,
        series.name,
        series,
        chart.chartexDataPointStyle,
        styleIndex,
        barSeries.length,
        fill,
        false,
        true,
        true,
      ));
    });
  }
  const varyingBarSeriesIndex = barSeries.findIndex(barVariesByPoint);
  const varyingBarSeries = varyingBarSeriesIndex >= 0
    ? barSeries[varyingBarSeriesIndex]
    : undefined;
  const legendChart: ChartModel = {
    ...wholeChart,
    series: (isChartExColumn ? barSeries : wholeChart.series).map(series =>
      styledBarLegendSeries.get(series) ?? series
    ),
  };

  // Honor the parser-resolved title font size when present; otherwise use the
  // shared fixed fallback. Reserve the title band from the actual drawn size
  // so the plot shrinks to avoid overlap.
  // Shared frame bands, see officeTitleBand and OFFICE_AXIS_PT.
  const titleBand: MeasuredTitleBand = isChartExColumn
    ? chartExTitleBand(ctx, chart, w, h, ptToPx)
    : officeTitleBand(ctx, chart, w, h, ptToPx);
  // Axis-label font (XML @sz when set) — sizes the bottom tick-label band the
  // same way the line/area families do.
  const catAxFontPx = axisLabelPx(chart.catAxisFontSizeHpt, h, ptToPx);
  const valAxLabelFontPx = axisLabelPx(chart.valAxisFontSizeHpt, h, ptToPx);
  const catLabelBox = axisLabelBox(ctx, chart, 'cat');
  const valLabelBox = axisLabelBox(ctx, chart, 'val');
  const catLabelAscentPx = catLabelBox && catLabelBox.ascent * catAxFontPx;
  const valLabelAscentPx = valLabelBox && valLabelBox.ascent * valAxLabelFontPx;
  // Distances from the axis rules to labels of a size. ChartEx keeps its own.
  const catLabelGapPx = (fontPx: number): number => tickLabelGapPx(
    catLabelBox, fontPx, isH ? 'beside' : 'below', ptToPx,
    chart.catAxisFontSizeHpt != null ? categoryTickLabelGapPx(fontPx) : 3, chart.catAxisLabelOffsetPercent,
  );
  const valLabelGapPx = (fontPx: number): number => tickLabelGapPx(
    valLabelBox, fontPx, isH ? 'below' : 'beside', ptToPx, chartExValueTickLabelOffsetPx(ptToPx),
  );
  const allCategoryLevels = !chartHasDataTable(chart)
    && chart.catAxisNoMultiLevelLabels !== true
    && (primaryCategoryChart.categoryLevels?.length ?? 0) > 1
    ? primaryCategoryChart.categoryLevels!
    : null;
  const categoryLevels = isH ? null : allCategoryLevels;
  const sideLevelsAt = (fontPx: number, slotPx: number): SideCategoryLevels | null =>
    isH && allCategoryLevels ? planSideCategoryLevels(
      ctx, allCategoryLevels, n, slotPx, axisLabelLineHeightPx(fontPx), catLabelGapPx(fontPx), w / 2,
    ) : null;
  // Extra height authored breaks add to one outer category level (its labels
  // are elided, never width-wrapped, so only authored breaks add lines).
  const outerCategoryLevelExtraH = (levelIndex: number, fontPx: number): number =>
    authoredExtraLinesHeight(
      (categoryLevels?.[levelIndex] ?? []).filter(label => (label ?? '') !== ''),
      axisLabelLineHeightPx(fontPx),
    );
  let multiLevelCategoryBandH = categoryLevels
    ? (categoryLevels.length - 1) * (catAxFontPx + 4)
    : 0;
  for (let levelIndex = 1; levelIndex < (categoryLevels?.length ?? 0); levelIndex++) {
    multiLevelCategoryBandH += outerCategoryLevelExtraH(levelIndex, catAxFontPx);
  }
  const hasDataTable = chartHasDataTable(chart);
  const tableOwnsCategoryLabels = hasDataTable && chartDataTableSharesCategoryAxis(chart);
  const dataTableBaseH = chartDataTableBaseHeight(hasDataTable ? wholeChart : chart, ptToPx);
  const dataTableHeaderW = chartDataTableHeaderWidth(ctx, hasDataTable ? wholeChart : chart, ptToPx);
  const leg = measuredLegendReserve(ctx, legendChart, w, h, ptToPx);
  const { legRightW, legLeftW, legTopH, legBottomH } = chartLegendBands(
    leg, chart.legendOverlay === true,
  );
  // Axis-title bands sized from the *actual* title font (honoring XML @sz)
  // plus a small gap, so big titles get a wide enough gutter
  // and never collide with the tick labels.
  const axBands = chartAxisTitleBands(chart, w, h, ptToPx);
  const catTitlePx = axBands.catFontPx;
  const valTitlePx = axBands.valFontPx;
  // Horizontal bars swap semantic axes: category title belongs in the left
  // band, while the horizontal value-axis title belongs in the bottom band.
  const catTitleH = isH
    ? (chart.valAxisTitle
      ? valTitlePx + axisTitleMargin(h) + 4 + axisTitleBreakThicknessPx(
        chart.valAxisTitle, valTitlePx, 'horizontal',
        chart.valAxisTitleRotation, chart.valAxisTitleVerticalMode,
      )
      : 0)
    : axBands.catBandH;
  const valTitleW = isH
    ? (chart.catAxisTitle
      ? catTitlePx + axisTitleMargin(w) + 4 + axisTitleBreakThicknessPx(
        chart.catAxisTitle, catTitlePx, 'left',
        chart.catAxisTitleRotation, chart.catAxisTitleVerticalMode,
      )
      : 0)
    : axBands.valBandW;
  const axisTitles = isChartExColumn ? undefined : primaryAxisTitleExtents(ctx, chart, ptToPx, isH);
  // Value-axis scales are computed up-front (before `pad`) so the side gutters
  // can be sized to the actual tick-label widths instead of a fixed fraction of
  // the chart width — short numeric labels otherwise leave a big empty gap
  // between the axis title and the labels (PowerPoint sizes the gutter to fit
  // the labels). The scales depend only on the series data, not on `pad`.
  // Vertical pads first (independent of the side gutters) so the plot height —
  // and the value-axis length — are known before the scale + label measuring.
  // The value-axis LENGTH drives the auto major unit (Excel targets a roughly
  // constant gridline spacing, so a longer axis gets finer ticks).
  // Top: title band + a small breathing gap above the topmost gridline.
  // Bottom: PowerPoint's tick-label band (gap + line-height + margin) sized to
  // the label font — the category labels for columns, the value-axis labels for
  // horizontal bars (both a single line of text). A hidden bottom axis keeps a
  // minimal gap. Matches the line/area reserve so the four families agree.
  const secondaryCatFontPx = chartTextFontSizePx(secondaryCat?.fontSizeHpt, ptToPx) ?? 9 * ptToPx;
  const secondaryCatLabelGap = categoryLabelOffsetPx(
    categoryTickLabelGapPx(secondaryCatFontPx), secondaryCat?.labelOffsetPercent,
  );
  const secondaryCatLabelBandH = secondaryCat && !secondaryCat.hidden
    && secondaryCategories.length > 0 && secondaryCat.tickLabelPos !== 'none'
    ? secondaryCatFontPx
      + secondaryCategoryLabelExtraH(secondaryCategories, secondaryCat, chart, secondaryCatFontPx, secondaryCategoriesNumeric)
      + secondaryCatLabelGap + 2
    : 0;
  const secondaryCatTitleFontPx = axisTitleFontPx(secondaryCat?.titleFontSizeHpt, ptToPx);
  const secondaryCatTitleExtraH = axisTitleBreakThicknessPx(
    secondaryCat?.title, secondaryCatTitleFontPx, 'horizontal',
    secondaryCat?.titleRotation, secondaryCat?.titleVerticalMode,
  );
  const showsSecondaryCatTitle = secondaryCat?.title && !secondaryCat.hidden && secondaryCategories.length > 0;
  const valueLabelsTop = isH && valueAxis.labels === 1;
  const classicAxisRight = primaryAxisRight && chart.chartexPrimaryAxisRight !== true;
  const showsValueLabels = !chart.valAxisHidden && chart.valAxisTickLabelPos !== 'none';
  const showsCategoryLabels = !chart.catAxisHidden && catLabelsVisible(chart) && !tableOwnsCategoryLabels;
  // Horizontal bar categories run from bottom to top by default in the
  // existing category-slot contract; preserve that orientation while using
  // the same calendar coordinate plan as every other date-axis family.
  const planDates = (axisPx = 0) => chartDateAxisPlan(
    chart,
    cats,
    isH ? !catAxisReversed(chart) : catAxisReversed(chart),
    dateLabelFraction(ctx, chart, cats, catAxFontPx, axisPx, isH),
  );
  const turnedLabels = !isH && showsCategoryLabels && catLabelBox ? categoryLabelDepth(
    ctx, chart, cats, catsNumeric, catAxFontPx, catLabelBox.height * catAxFontPx,
    h - titleBand.bandH - legTopH - legBottomH - (axisTitles?.cat ?? 0), w, planDates,
  ) : undefined;
  // The labels of the horizontal axis.
  const horizontalLabelBandH = isH
    ? showsValueLabels && valLabelBox
      ? tickLabelBandPx(valLabelGapPx(valAxLabelFontPx), valLabelBox.height * valAxLabelFontPx, ptToPx) : 0
    : turnedLabels ? tickLabelBandPx(catLabelGapPx(catAxFontPx), turnedLabels.depth, ptToPx) + multiLevelCategoryBandH : 0;
  const baseDataTableGap = chartDataTableGap(chart, catAxFontPx, horizontalLabelBandH);
  const verticalPads = (
    inside: number, labelsAbove: boolean, secondaryTopBandH = 0, titleAbove = valueLabelsTop,
  ): { t: number; b: number } => {
    const topH = titleBand.bandH + legTopH;
    const bottomH = dataTableBaseH + (isH ? 0 : baseDataTableGap) + legBottomH;
    if (!axisTitles) {
      const t = topH + valAxLabelFontPx / 2 + 2 + secondaryTopBandH;
      return { t, b: plotBottomPadPx(
        h, t, catAxisLabelBandH(catAxFontPx, chart.catAxisLabelOffsetPercent),
        multiLevelCategoryBandH + catTitleH + bottomH, ptToPx,
      ) };
    }
    const title = isH ? axisTitles.val : axisTitles.cat;
    let bottom: PlotSideAxis = {
      band: labelsAbove || (hasDataTable && !isH) ? 0 : horizontalLabelBandH, inside, title: titleAbove ? 0 : title,
      table: hasDataTable,
    };
    let top: PlotSideAxis = {
      band: secondaryTopBandH > 0 ? tickLabelBandPx(0, secondaryTopBandH, ptToPx) : labelsAbove ? horizontalLabelBandH : 0,
      title: titleAbove ? title : 0,
    };
    if (pair) {
      Object.assign(pair.own.sides, { bottom, top });
      bottom = joinedPlotSide(bottom, pair.other.sides.bottom, h, ptToPx);
      top = joinedPlotSide(top, pair.other.sides.top, h, ptToPx);
    }
    return plotVerticalPads(h, ptToPx, {
      bottom,
      top,
      lineH: !isH && showsValueLabels && valLabelBox ? valLabelBox.height * valAxLabelFontPx : 0,
    }, topH, bottomH);
  };
  const estimatedPads = verticalPads(isH ? valueAxis.labels : 0, valueLabelsTop);
  const basePlotHeight = h - estimatedPads.t - estimatedPads.b + (turnedLabels?.extraPx ?? 0) + (axisTitles?.catExtraH ?? 0);
  let horizontalCategoryLabelTextW = 0;
  let automaticHorizontalCategoryLabelBandW = 0;
  let sideLevelsW = 0;
  let horizontalCategoryLabelBandW = 0;
  if (isH && !chart.catAxisHidden && catLabelsVisible(chart)) {
    // The paint path derives an unauthored tick font from the category slot,
    // not the overall chart height. Use the same resolver here so tall charts
    // do not reserve a gutter for a much larger font than they actually draw.
    const measuredHorizontalCatTickFontPx = chart.catAxisFontSizeHpt != null
      ? catAxFontPx
      : Math.max(8, Math.min(11, (basePlotHeight / slots.count) * 0.5));
    ctx.save();
    ctx.font = chartFontCss(
      measuredHorizontalCatTickFontPx,
      chartFontFamily(chart, chart.catAxisFontFace, 'minor'),
      chart.catAxisFontBold ?? false,
      chart.catAxisFontItalic ?? false,
    );
    const skip = sideCategoryLabelSkip(ctx, chart, cats, measuredHorizontalCatTickFontPx, basePlotHeight);
    for (const categoryIndex of cats.keys()) {
      if (categoryIndex % skip !== 0) continue;
      horizontalCategoryLabelTextW = Math.max(
        horizontalCategoryLabelTextW,
        measureAuthoredTextWidth(ctx, categoryLabelAt(categoryIndex).text),
      );
    }
    sideLevelsW = sideLevelsAt(measuredHorizontalCatTickFontPx, basePlotHeight / slots.count)?.widthPx ?? 0;
    ctx.restore();
    horizontalCategoryLabelBandW = horizontalCategoryLabelTextW + sideLevelsW + categoryLabelOffsetPx(
      chart.catAxisFontSizeHpt != null
        ? valueTickLabelGapPx(measuredHorizontalCatTickFontPx)
        : 4,
      chart.catAxisLabelOffsetPercent,
    ) + AXIS_OUTER_TEXT_MARGIN_PT * ptToPx;
    automaticHorizontalCategoryLabelBandW = tickLabelBandPx(
      catLabelGapPx(measuredHorizontalCatTickFontPx), horizontalCategoryLabelTextW + sideLevelsW, ptToPx,
    );
  }
  const catTitleBandW = isH && axisTitles && axisTitles.cat > 0 ? axisTitleBandPx(axisTitles.cat, ptToPx) : 0;
  // Auto layout keeps at least half of the frame available to the data plot;
  // labels beyond that measured budget are elided at paint time. Outer category
  // levels stay whole and take more (Word and PowerPoint control exports), which
  // leaves the innermost labels at most a quarter of the frame. That quarter is
  // ours. Authored outer layouts still use the full measured band in
  // `manualOuterInsets` below.
  const wholeCategoryLabelBandW = automaticHorizontalCategoryLabelBandW;
  const categoryLabelBandW = (halfBandW: number): number => Math.min(
    wholeCategoryLabelBandW,
    Math.max(0, halfBandW, sideLevelsW && w / 4 + Math.min(sideLevelsW, halfBandW)),
  );
  automaticHorizontalCategoryLabelBandW = categoryLabelBandW(w / 2 - catTitleBandW - legLeftW);
  // Horizontal bars run the value axis along the (wide) bottom, so its length is
  // the plot WIDTH. Estimate it from the same measured category-label band that
  // the final frame uses so automatic tick density agrees with painted geometry.
  const edgeMarginPx = plotSideSpacePx(w, ptToPx, [{}, {}])[0].labels;
  const pwEst = isH
    ? w - Math.max(automaticHorizontalCategoryLabelBandW, edgeMarginPx) - catTitleBandW - legLeftW - legRightW - edgeMarginPx
    : 0;
  const plottedBarValue = (seriesIndex: number, categoryIndex: number): number => {
    const owner = barSeries[seriesIndex];
    const raw = owner?.values[categoryIndex] ?? 0;
    if (!owner || !groupIsStacked(owner)) return raw;
    const group = barGroupFor(owner);
    const percent = groupIsPercent(owner);
    let denominator = 1;
    if (percent) {
      denominator = group.reduce(
        (sum, series) => sum + Math.abs(series.values[categoryIndex] ?? 0), 0,
      ) || 1;
    }
    let cumulative = 0;
    const ownerIndex = group.indexOf(owner);
    for (let index = 0; index <= ownerIndex; index++) {
      const candidate = group[index]?.values[categoryIndex] ?? 0;
      if ((raw < 0) === (candidate < 0)) cumulative += candidate;
    }
    return percent ? cumulative / denominator * percentGroupMultiplier(owner) : cumulative;
  };

  // Value-axis extent. Bars extend from the zero line (the category-axis
  // crossing) toward each value, so the axis must span both the positive and
  // negative reach of the data (ECMA-376 §21.2.2.16 barChart). Negative values
  // pull the axis minimum below 0; positive values push the maximum above it.
  // Clustered charts take the raw extremes; stacked charts accumulate positive
  // and negative contributions on separate sides of the zero line (Excel stacks
  // opposite signs opposite ways), so `dataMax`/`dataMin` come from each
  // category's positive-sum and negative-sum.
  const primaryPlotGroups = (chart.plotGroups ?? []).filter(group =>
    group.seriesCount > 0 && group.valueAxis !== 'secondary'
  );
  const primaryPercentAxis = primaryPlotGroups.length > 0
    ? primaryPlotGroups.every(group => group.grouping === 'percentStacked')
    : primaryBarSeries.some(groupIsPercent);
  const secondaryPlotGroups = (chart.plotGroups ?? []).filter(group =>
    group.seriesCount > 0 && group.valueAxis === 'secondary'
  );
  const secondaryPercentAxis = secondaryPlotGroups.length > 0
    ? secondaryPlotGroups.every(group => group.grouping === 'percentStacked')
    : secondaryBarSeries.some(groupIsPercent);
  const overlayErrors = (series: ChartSeries): ChartSeries['errBars'] => {
    const factors = overlayPercentFactors.get(series);
    return factors ? scaledErrorBars(series.errBars, index => factors[index] ?? 1) : series.errBars;
  };
  // The automatic range of a logarithmic axis always contains 1, that of a
  // percent axis 0. Any other axis follows the values (OFFSET_AXIS_PADDING).
  const logarithmic = !hasPlaceOnAxis(0, chart.valAxisLogBase, primaryPercentAxis);
  const reachesZero = logarithmic || primaryPercentAxis || isChartExColumn;
  let dataMax = reachesZero ? 0 : -Infinity;
  let dataMin = logarithmic ? 1 : reachesZero ? 0 : Infinity;
  const includeInRange = (value: number): void => {
    dataMax = Math.max(dataMax, value);
    if (hasPlaceOnAxis(value, chart.valAxisLogBase, primaryPercentAxis)) dataMin = Math.min(dataMin, value);
  };
  // What a percentStacked axis draws beyond its stacks: planValueAxis snaps
  // error bars and curves to the percent unit.
  const percentExtent: [number, number] = [0, 0];
  const includeDrawn = (value: number): void => {
    if (primaryPercentAxis) widenExtent(percentExtent, value); else includeInRange(value);
  };
  for (let ci = 0; ci < n; ci++) {
    const primaryGroups = new Map<string, ChartSeries[]>();
    for (const series of primaryBarSeries) {
      const key = barGroupKey(series);
      const members = primaryGroups.get(key);
      if (members) members.push(series); else primaryGroups.set(key, [series]);
    }
    for (const members of primaryGroups.values()) {
      const owner = members[0];
      const isStackedGroup = groupIsStacked(owner);
      const isPercentGroup = groupIsPercent(owner);
      const denominator = isPercentGroup
        ? members.reduce((sum, series) => sum + Math.abs(series.values[ci] ?? 0), 0) || 1
        : 1;
      let posSum = 0;
      let negSum = 0;
      for (const series of members) {
        const value = series.values[ci];
        if (value == null) continue;
        if (!isStackedGroup) { includeInRange(value); continue; }
        const sum = value >= 0 ? (posSum += value) : (negSum += value);
        includeInRange(isPercentGroup ? sum / denominator * percentGroupMultiplier(owner) : sum);
      }
    }
  }
  // A blank cell adds 0 to a stacked line, as in the line painter.
  const overlayBlanksArePlotted = (series: ChartSeries): boolean => mixed
    && /tacked$/.test(plotGroupBySeries.get(series)?.grouping ?? '');
  const overlayRuns = (series: ChartSeries): number[][] => classicLineRunIndices(
    series, overlayCountFor(series), chart.dispBlanksAs, overlayBlanksArePlotted(series), overlayOrder(series),
    ci => sec && isSecondarySeries(series)
      ? hasPlaceOnAxis(overlayValue(series, ci), sec.logBase, secondaryPercentAxis)
      : hasPlaceOnAxis(overlayValue(series, ci), chart.valAxisLogBase, primaryPercentAxis),
  );
  // A smoothed overlay line's automatic axis covers the curve it draws (see
  // smoothCurveExtent), on whichever value axis it rides.
  const overlayCurveExtent = (
    series: ChartSeries,
    logBase: number | null | undefined,
  ): [number, number] | null => {
    if (seriesKind(series) !== 'line'
      || !seriesPaintsSmoothedLine(
        chart, series, chartExSeriesFormatIndex(series, sourceSeriesIndices.get(series) ?? 0),
      )) return null;
    return smoothCurveExtent(overlayRuns(series).map(run => run.map(ci => overlayValue(series, ci))), logBase);
  };
  // Combo line series plotted on the PRIMARY value axis (a bar+line chart whose
  // line rides the same `<c:valAx>` as the bars — no secondary axis, or one the
  // line doesn't opt into) must expand the primary axis extent just like the
  // bars do. Excel scales a shared value axis to encompass EVERY series on it,
  // regardless of chart type; a tall line point can exceed the bar stack, so
  // sizing to the bars alone would clip the line. The line is an unstacked overlay, so each raw datum widens the range
  // directly. Secondary-axis line series are excluded (they own an independent
  // scale, mirrored by the `yOf` split below). `sec` matches the draw-time gate.
  for (const s of [...lineSeries, ...areaSeries]) {
    if (sec && isSecondarySeries(s)) continue;
    for (let ci = 0; ci < n; ci++) {
      if (s.values[ci] == null) continue;
      includeInRange(overlayValue(s, ci));
    }
    overlayCurveExtent(s, chart.valAxisLogBase)?.forEach(includeDrawn);
  }

  // Error bars are part of the plotted value geometry. Their endpoints must
  // participate in automatic scaling; otherwise a valid endpoint can extend
  // beyond an axis planned only from the underlying series values.
  for (const series of primaryBarSeries) {
    const seriesIndex = barSeries.indexOf(series);
    for (const errorBars of effectiveBarErrorBars(series)) {
      forEachErrorBarEndpoint(
        { ...series, errBars: [errorBars] },
        isH ? 'x' : 'y',
        categoryIndex => series.values[categoryIndex] == null
          ? null
          : plottedBarValue(seriesIndex, categoryIndex),
        includeDrawn,
      );
    }
  }
  // No control shows an area over horizontal bars, so its decorations stay out.
  const areaDecorations = mixed || !isH;
  for (const series of areaDecorations ? [...lineSeries, ...areaSeries] : lineSeries) {
    if (sec && isSecondarySeries(series)) continue;
    forEachErrorBarEndpoint(
      { ...series, errBars: overlayErrors(series) },
      'y',
      index => series.values[index] == null
        ? null : overlayValue(series, index),
      includeDrawn,
    );
  }
  if (primaryPercentAxis) {
    if (primaryBarSeries.some(series => series.values.some(value => value != null && value > 0))) {
      dataMax = Math.max(dataMax, 100);
    }
    if (primaryBarSeries.some(series => series.values.some(value => value != null && value < 0))) {
      dataMin = Math.min(dataMin, -100);
    }
  }
  if (pair) {
    pair.own.extent = [dataMin, dataMax];
    pair.own.categoryW = Math.max(0, automaticHorizontalCategoryLabelBandW - edgeMarginPx) + catTitleBandW;
    yield;
    if (pair.bothCategories) {
      // The labels of both pairs share the half of the frame, a quarter each if need be.
      automaticHorizontalCategoryLabelBandW = Math.min(
        automaticHorizontalCategoryLabelBandW,
        Math.max(0, Math.max(w / 4, w / 2 - pair.other.categoryW) - catTitleBandW - legLeftW),
      );
    }
    if (pair.sharedScale && pair.other.extent) {
      dataMin = Math.min(dataMin, pair.other.extent[0]);
      dataMax = Math.max(dataMax, pair.other.extent[1]);
    }
  }
  // A scatter group whose axis is deleted is measured on the first value axis,
  // when that lies in the same direction, and widens its range. The bounds of
  // the deleted axis do not count (Word, PowerPoint and Excel control exports).
  // Unmeasured: a percent axis, which keeps the two scales apart.
  const scatterAxisOnValueAxis = !primaryPercentAxis
    && (isH ? chart.secondaryCatAxis : chart.secondaryValAxis)?.hidden === true;
  const scatterXOnValueAxis = isH && scatterAxisOnValueAxis;
  const scatterYOnValueAxis = !isH && scatterAxisOnValueAxis;
  const scatterEntries = scatterSeries.map((series, index) => ({ series, index: sourceSeriesIndices.get(series) ?? index }));
  const scatterLogBases = {
    x: scatterXOnValueAxis ? chart.valAxisLogBase : chart.secondaryCatAxis?.logBase,
    y: scatterYOnValueAxis ? chart.valAxisLogBase : chart.secondaryValAxis?.logBase,
  };
  const scatterPoints = scatterCoordinates(
    chart, scatterEntries, false,
    () => ({ style: chart.scatterStyle ?? 'marker', isBubble: false }),
    scatterLogBases,
  );
  if (scatterAxisOnValueAxis) scatterPoints[isH ? 'x' : 'y'].forEach(includeInRange);
  if (dataMin > dataMax) dataMin = dataMax = 0;
  if (chart.valMax != null) {
    dataMax = primaryPercentAxis ? chart.valMax * 100 : chart.valMax;
  }
  if (chart.valMin != null) {
    dataMin = primaryPercentAxis ? chart.valMin * 100 : chart.valMin;
  }
  if (dataMax === 0 && dataMin === 0) dataMax = 1;
  // Secondary value-axis scale (combo charts). INDEPENDENT of the primary unless
  // one of the two is deleted (see planValueAxisPair): its own "nice" major unit / gridline count. Its axis is the vertical right edge,
  // so its length is the plot height. Explicit `<c:scaling>` wins. Computed by
  // the shared `computeSecondaryAxis` helper (same math the line/area families
  // reuse); the fallback keeps the no-secondary path unchanged.
  const renderedBarSeries = new Set(barSeries);
  const allBarSeriesSet = new Set(allBarSeries);
  const secondaryScaleSeries = chart.series
    .filter(series => !allBarSeriesSet.has(series) || renderedBarSeries.has(series))
    .map(series => {
      if (!isSecondarySeries(series)) return series;
      if (overlayPlottedValues.has(series)) {
        // Plan from the values the overlay paints: stacked and percentStacked
        // groups are cumulative/normalized there, not raw.
        return {
          ...series,
          useSecondaryAxis: true,
          values: (independentSeries.has(series)
            ? series.values.slice(0, secondaryCategories.length)
            : series.values).map((value, index) => value == null ? value : overlayValue(series, index)),
          errBars: overlayErrors(series),
        };
      }
      if (renderedBarSeries.has(series)) {
        const seriesIndex = barSeries.indexOf(series);
        return {
          ...series,
          values: series.values.slice(0, twoColumnPairs ? overlayCountFor(series) : undefined).map((value, index) => value == null
            ? value
            : plottedBarValue(seriesIndex, index)),
          errBars: effectiveBarErrorBars(series),
        };
      }
      if (!secondaryPercentAxis) return series;
      return {
        ...series,
        values: series.values.map(value => value == null ? value : value * 100),
        errBars: overlayErrors(series),
      };
    });
  if (secondaryPercentAxis && secondaryBarSeries[0]) {
    const percentBounds: number[] = [];
    if (secondaryBarSeries.some(series =>
      series.values.some(value => value != null && value > 0))) percentBounds.push(100);
    if (secondaryBarSeries.some(series =>
      series.values.some(value => value != null && value < 0))) percentBounds.push(-100);
    secondaryScaleSeries.push({
      ...secondaryBarSeries[0],
      values: percentBounds,
      errBars: [],
    });
  }
  const secondaryCurveValues: number[] = [];
  if (sec) {
    for (const series of lineSeries) {
      if (!isSecondarySeries(series)) continue;
      const curve = overlayCurveExtent(series, sec.logBase);
      if (curve) secondaryCurveValues.push(...curve);
    }
  }
  // One by one: a cache can hold more values than a call takes arguments.
  if (sec) for (const value of scatterPoints.y) secondaryCurveValues.push(value);
  const scatterOwnsSecondary = chart.series.every(series => !isSecondarySeries(series) || seriesKind(series) === 'scatter');
  const planSecondaryScale = (plotHeight: number, axis: typeof sec, also: readonly number[]) => computeSecondaryAxis(
    axis,
    secondaryScaleSeries,
    plotHeight / ptToPx,
    'y',
    secondaryPercentAxis,
    false,
    undefined,
    undefined,
    [...secondaryCurveValues, ...also],
    secondaryLabelLinePt(
      ctx, chart, sec, chartTextFontSizePx(sec?.fontSizeHpt, ptToPx) ?? Math.max(8, Math.min(11, h / 20)), ptToPx,
    ),
    scatterOwnsSecondary,
  );

  // A deleted value axis has no ticks whose density needs adapting to the
  // available screen length. Office falls back to its default automatic scale
  // target in that case. Feeding the plot length into the visible-tick planner
  // over-refines the major unit and stretches bars relative to slide-authored
  // overlay labels.
  let valueAxisW = pwEst - (pair?.other.categoryW ?? 0);
  const planPrimaryScale = (
    plotHeight: number, axes: ChartModel, [low, high]: readonly [number, number], beyond: readonly [number, number],
  ) => {
    const valAxisLenPt = chart.valAxisHidden && !pair?.sharedScale
      ? undefined : (isH ? valueAxisW : plotHeight) / ptToPx;
    // `planValueAxis` folds in the CH6 major unit / logBase / orientation; with
    // none set it is byte-identical to `valueAxisScale` + a linear map.
    return usesChartExColumnSharedPlan
      ? planChartExColumnValueAxis(chart, primaryBarSeries, n, valAxisLenPt)
      : planValueAxis(
        axes,
        low,
        high,
        valAxisLenPt,
        primaryPercentAxis,
        isH ? 'horizontal' : 'vertical',
        beyond,
        !showsValueLabels ? undefined
          : isH ? horizontalTickLabels(
            ctx, chart, 'val', valAxLabelFontPx, ptToPx,
            horizontalLabelRoomPx(w - legLeftW - legRightW, ptToPx, [axisTitles?.cat ?? 0, 0]),
            value => formatPrimaryValueAxisTick(chart, value, primaryPercentAxis),
          )
            : valLabelBox && valLabelBox.height * valAxLabelFontPx / ptToPx,
      );
  };
  const planScales = (plotHeight: number, secondaryPlotHeight: number) => planValueAxisPair(
    chart, sec, [dataMin, dataMax], percentExtent, [primaryPercentAxis, secondaryPercentAxis],
    (axes, data, beyond) => planPrimaryScale(plotHeight, axes, data, beyond),
    (axis, also) => planSecondaryScale(secondaryPlotHeight, axis, also),
  );
  const { color: catLineColor, width: catLineW } = resolveAxisLine(chart.catAxisLineColor, chart.catAxisLineWidthEmu, ptToPx);
  const drawCatLine = !chart.catAxisHidden && !chart.catAxisLineHidden;
  const primaryLabelsVisible = !chart.catAxisHidden && catLabelsVisible(chart) && (isH || !tableOwnsCategoryLabels);
  const visibleSecondaryCat = secondaryCat && !secondaryCat.hidden && secondaryCategories.length > 0
    ? secondaryCat : null;
  const resolveSecondaryBands = (plan: ReturnType<typeof planPrimaryScale>, secScale: ReturnType<typeof planSecondaryScale>) => {
    const primaryCatCrossValue = categoryAxisCrossingValue(chart, plan.min, plan.max, primaryPercentAxis);
    // The category axis crosses the value scale, including for bar baselines.
    const secondaryCrossing = secScale
      ? categoryAxisCrossingValue(chart, secScale.min, secScale.max, secondaryPercentAxis, true)
      : 0;
    const secondaryCrossingSide = secScale
      ? secondaryCategoryLabelSide(undefined, secondaryCrossing, secScale, sec?.orientation === 'maxMin')
      : 'inside';
    const secondaryEdgeLabelSide = secScale
      ? secondaryCategoryLabelSide(secondaryCat?.tickLabelPos, secondaryCrossing, secScale, sec?.orientation === 'maxMin')
      : 'inside';
    // Excel control, #2368: coincident category rules stack outward. The lower
    // secondary rule (including its ticks) clears the primary labels, and
    // stands above both titles (control two-axis-titles-r1, the same in Word,
    // PowerPoint and Excel).
    // With its labels at the opposite edge the rule stays on the primary one
    // (PowerPoint control chart-2332-trend2; inferred for a rule at the top).
    const secondaryNextTo = visibleSecondaryCat?.tickLabelPos !== 'high' && visibleSecondaryCat?.tickLabelPos !== 'low';
    const labelsOpposite = !secondaryNextTo && (secondaryEdgeLabelSide === 'top') !== (secondaryCrossingSide === 'top');
    const categorySides = farAxisSides(
      plan, plan.frac, chart.catAxisCrossesAt, chart.catAxisCrosses, chart.catAxisTickLabelPos,
    );
    // A reversed first value axis puts the first category axis at the top: its
    // labels and title go there, and the second rule stands outside first labels
    // at its own edge (control chart-2332-reversed, the same in PowerPoint, Word
    // and Excel). Not measured, and as before: a first axis at the maximum,
    // `high` labels of an axis that is not reversed, and a data table.
    const reversedToTop = visibleSecondaryCat != null && chart.valAxisOrientation === 'maxMin'
      && categorySides.axis && !hasDataTable;
    // Multi-level rows, and labels beside another second axis, keep hanging
    // from their anchor.
    const categoryLabelsAbove = !isH && categorySides.labels && primaryLabelsVisible && !categoryLevels
      && (!visibleSecondaryCat || reversedToTop);
    const categoryTitleAbove = reversedToTop && !chart.catAxisHidden;
    const firstLabelsAtRule = reversedToTop && primaryLabelsVisible && !categorySides.labels
      && secondaryCrossingSide === 'bottom';
    const axesCoincide = secScale != null
      && Math.abs(secScale.makeToY(0, 1)(secondaryCrossing) - (1 - plan.frac(primaryCatCrossValue))) < 1e-9;
    const secondaryStacked = visibleSecondaryCat != null && secScale != null && (drawCatLine || primaryLabelsVisible)
      && !labelsOpposite
      && (axesCoincide || firstLabelsAtRule);
    const secondaryAxisSide = secondaryStacked && secondaryCrossingSide !== 'top'
      ? 'bottom' : secondaryCrossingSide;
    const secondaryLabelSide = secondaryNextTo ? secondaryAxisSide : secondaryEdgeLabelSide;
    const labelsOnSecondaryRule = secondaryNextTo || (secondaryLabelSide === secondaryAxisSide
      && (secondaryAxisSide === 'top' || secondaryStacked || !primaryLabelsVisible));
    const secondaryTickWidth = resolveAxisLine(visibleSecondaryCat?.lineColor, visibleSecondaryCat?.lineWidthEmu, ptToPx).width;
    const secondaryLabelAscentPx = axisLabelAscentPx(ctx, chart, visibleSecondaryCat, secondaryCatFontPx);
    const secondaryTickExtent = (inward: boolean): number => {
      if (!visibleSecondaryCat || visibleSecondaryCat.lineHidden) return 0;
      const extent = (mode: string | null | undefined, level: 'major' | 'minor'): number =>
        inward ? categoryTickInwardExtentPx(mode, level, secondaryTickWidth, ptToPx, secondaryLabelAscentPx)
          : axisTickOutwardExtentPx(mode, level, secondaryTickWidth, ptToPx, secondaryLabelAscentPx);
      return Math.max(extent(visibleSecondaryCat.majorTickMark, 'major'),
        visibleSecondaryCat.dateAxis ? 0 : extent(visibleSecondaryCat.minorTickMark, 'minor'));
    };
    const secondaryTickOut = secondaryTickExtent(false);
    // Excel control, #2368: the interior rule's outward ticks point down
    // toward its nextTo labels. At an edge they point out of the plot.
    const secondaryTicksAbove = (labelsOnSecondaryRule ? secondaryLabelSide : secondaryAxisSide) === 'top';
    const primaryTopTickExtent = secondaryStacked && secondaryAxisSide === 'top' && drawCatLine
      ? Math.max(
        categoryTickInwardExtentPx(chart.catAxisMajorTickMark, 'major', catLineW, ptToPx, catLabelAscentPx),
        categoryTickInwardExtentPx(chart.catAxisMinorTickMark, 'minor', catLineW, ptToPx, catLabelAscentPx),
      ) : 0;
    const primaryTopLabelsH = reversedToTop && categoryLabelsAbove && (secondaryAxisSide === 'top' || secondaryLabelSide === 'top')
      ? horizontalLabelBandH - tickLabelBandPx(0, 0, ptToPx) : 0;
    // Both titles stand below both axes, the first one before the second, also
    // with the second labels at the top, a data table or a deleted first axis
    // (same control). So does the margin outside the labels. Unmeasured: `low`
    // second labels with a first axis elsewhere, which stay below its title.
    const titlesBelow = secondaryAxisSide === 'bottom' && axisTitles;
    const belowBothAxes = secondaryStacked && titlesBelow;
    // Labels without a size may be painted larger than their band, up to 11 px.
    const unsizedLabelsH = belowBothAxes && primaryLabelsVisible && chart.catAxisFontSizeHpt == null && catAxFontPx < 11
      ? catLabelGapPx(11) - catLabelGapPx(catAxFontPx) + (catLabelBox?.height ?? 1) * (11 - catAxFontPx) : 0;
    // Below a first axis without labels the second rule clears its ticks, and the
    // margin of that edge stands below the second labels (the same control and
    // two-axis-height-review, all with a first title and outward major ticks;
    // that the gap follows the ticks is inferred).
    const clearsTicksOnly = belowBothAxes && !primaryLabelsVisible && axisTitles.cat > 0;
    const primaryTickOut = clearsTicksOnly
      ? axisTickOutwardExtentPx(chart.catAxisMajorTickMark, 'major', catLineW, ptToPx, catLabelAscentPx) : 0;
    const secondaryRuleOffset = secondaryStacked
      ? Math.max(primaryTopTickExtent, primaryTopLabelsH) + primaryTickOut + secondaryTickExtent(true)
        + (catLineW + secondaryTickWidth) / 2 + unsizedLabelsH : 0;
    const labelsOnRuleBandH = labelsOnSecondaryRule && secondaryCatLabelBandH > 0
      ? secondaryCatLabelBandH + Math.max(0, secondaryTickOut - secondaryCatLabelGap) : 0;
    // A rule on the first one, with its labels at the bottom, has the first labels
    // above it (inferred).
    const secondaryRuleTextH = Math.max(secondaryTickOut, labelsOnRuleBandH,
      secondaryAxisSide === 'top' && !secondaryStacked ? primaryTopLabelsH : 0);
    const secondaryTitleExtent = titlesBelow && showsSecondaryCatTitle ? axisTitleExtentPx(
      ctx, chart, secondaryAxisTitleText(secondaryCat), 'horizontal', ptToPx,
    ) : 0;
    const secondaryCatTitleBandH = !showsSecondaryCatTitle ? 0
      : titlesBelow ? axisTitleBandPx(secondaryTitleExtent, ptToPx) : secondaryCatTitleFontPx + 6 + secondaryCatTitleExtraH;
    // The margin below the second labels, which the first ones otherwise lend.
    const secondaryMarginH = belowBothAxes && !primaryLabelsVisible && !clearsTicksOnly ? tickLabelBandPx(0, 0, ptToPx) : 0;
    const secondaryRuleLiftH = belowBothAxes ? belowSecondAxisPx(primaryLabelsVisible, categoryTitleAbove ? 0 : axisTitles.cat, ptToPx)
      + (clearsTicksOnly ? OFFICE_AXIS_PT.titleMargin * ptToPx : 0) : 0;
    const secondaryRuleBandH = secondaryRuleOffset + secondaryRuleTextH + secondaryMarginH + secondaryCatTitleBandH;
    // Second labels alone at the bottom have the margin of labels, not the wider
    // one of an edge without any (control chart-2332-reversed).
    const spareMarginH = categoryLabelsAbove && labelsOnRuleBandH > 0
      ? Math.max(0, plotSideSpacePx(h, ptToPx, [{}, {}])[0].labels - tickLabelBandPx(0, 0, ptToPx)) : 0;
    const attachedLabelsH = labelsOnRuleBandH - spareMarginH;
    const attachedBottomBandH = secondaryAxisSide === 'bottom' && !secondaryStacked
      ? titlesBelow ? attachedLabelsH : secondaryRuleBandH : 0;
    const detachedBottomLabelsH = secondaryLabelSide === 'bottom' && !labelsOnSecondaryRule ? secondaryCatLabelBandH : 0;
    const secondaryTopBandH = secondaryAxisSide === 'top'
      ? secondaryRuleBandH : secondaryLabelSide === 'top' ? primaryTopLabelsH + secondaryCatLabelBandH : 0;
    const secondaryBottomBandH = (secondaryAxisSide !== 'bottom' ? 0
      : titlesBelow && !secondaryStacked ? attachedLabelsH + secondaryCatTitleBandH : secondaryRuleBandH) + detachedBottomLabelsH;
    return {
      categorySides, categoryLabelsAbove, categoryTitleAbove, primaryTopLabelsH, spareMarginH,
      secondaryCrossing, secondaryCrossingSide, secondaryAxisSide, secondaryStacked,
      secondaryLabelSide, labelsOnSecondaryRule, secondaryTicksAbove, secondaryTickOut,
      secondaryRuleOffset, secondaryRuleTextH, attachedBottomBandH, detachedBottomLabelsH,
      secondaryTopBandH, secondaryBottomBandH, secondaryCatTitleBandH, secondaryTitleExtent, secondaryRuleLiftH,
      secondaryReplacesPrimary: axesCoincide && labelsOnSecondaryRule && !primaryLabelsVisible && !tableOwnsCategoryLabels,
    };
  };

  // Category positions do not depend on the plot size; an automatic interval
  // does, so each layout pass plans its ticks again.
  let dateAxisPlan = planDates();
  const chartExDateCategoryVisible = usesChartExColumnSharedPlan
    ? planChartExColumnDateCategoryVisibility(chart, barSeries, dateAxisPlan)
    : null;

  const labelSkip = isChartExColumn || categoryLevels ? 1 : categoryLabelSkip(chart);
  const paintChartTitle = (): void => {
    if (pair?.second) return;
    drawChartTitleForLayout(ctx, chart, x, y, w, h, y + titleBand.topPad, titleBand.fontPx, titleBand.lines);
  };
  const resolvePlotLayout = (plotHeight: number, secondaryPlotHeight = plotHeight) => {
    const [plan, secScale] = planScales(plotHeight, secondaryPlotHeight);
    const bands = resolveSecondaryBands(plan, secScale);
    const {
      secondaryTopBandH, secondaryBottomBandH,
      secondaryAxisSide, secondaryCrossing, secondaryRuleTextH, secondaryCatTitleBandH,
      categorySides, categoryLabelsAbove, categoryTitleAbove,
    } = bands;
    // Labels beside an axis at the right edge of horizontal bars.
    const categoryLabelsRight = isH && categorySides.labels && primaryLabelsVisible;
    const categoryTitleRight = pair != null && categorySides.axis && !chart.catAxisHidden;
    // Share of the plot between its bottom or left edge and the rule that the
    // category labels stand at.
    const categoryLabelsInside = visibleSecondaryCat || categoryLabelsRight
      || (chart.catAxisTickLabelPos ?? 'nextTo') !== 'nextTo'
      ? 0 : plan.frac(categoryAxisCrossingValue(chart, plan.min, plan.max, primaryPercentAxis));
    const { t: padT, b: padB } = verticalPads(
      isH ? valueAxis.labels : categoryLabelsInside, categoryLabelsAbove || valueLabelsTop, secondaryTopBandH,
      valueLabelsTop || categoryTitleAbove,
    );
    const secTickFontPx = Math.max(8, Math.min(11, h / 20));
    const measuredValTickFontPx = chart.valAxisFontSizeHpt != null
      ? valAxLabelFontPx
      : Math.max(8, Math.min(11, plotHeight / 20));
    const valueLabels = showsValueLabels
      ? plan.majorLines.map(value => formatPrimaryValueAxisTick(chart, value, primaryPercentAxis)) : [];
    const secFontPx = chartTextFontSizePx(sec?.fontSizeHpt, ptToPx) ?? secTickFontPx;
    const secSpace = secondaryAxisSpace(
      ctx, chart, sec, sec && !sec.hidden && sec.tickLabelPos !== 'none'
        ? (secScale?.majorLines ?? []).map(value => formatSecondaryValueAxisTick(chart, sec, value, secondaryPercentAxis)) : [],
      secFontPx, ptToPx,
    );
    // Labels centred on the ends of the horizontal axis.
    const reach = isH
      ? tickLabelReachPx(ctx, chart, 'val', measuredValTickFontPx, [0, valueLabels.length - 1].flatMap(index =>
        valueLabels[index] == null ? [] : [[plan.frac(plan.majorLines[index]), valueLabels[index]] as const]), w)
      : !isChartExColumn && showsCategoryLabels
        ? categoryLabelReachPx(ctx, chart, cats, catsNumeric, catAxFontPx, w) : undefined;
    const hangs = turnedLabels && turnedLabelHangs(ctx, chart, cats, catsNumeric, catAxFontPx, {
      above: categoryLabelsAbove, maxWidthPx: turnedLabels.maxWidthPx, datePlans: turnedLabels.datePlans,
    });
    // A value-axis tick label with authored breaks (a number format containing a
    // line feed) is a block of lines. On a vertical axis the block is centred on
    // its tick, so the top label rises half the extra lines above the single-line
    // half-label reserve; below a horizontal (bar) value axis the lines hang
    // downward and deepen the bottom band. Both are exactly 0 without breaks.
    const primaryValueLabelExtraH = authoredExtraLinesHeight(valueLabels, axisLabelLineHeightPx(measuredValTickFontPx));
    const valueLabelTopExtraH = Math.max(isH ? 0 : primaryValueLabelExtraH, secSpace.extraLinesH) / 2;
    const horizontalValueLabelExtraH = isH ? primaryValueLabelExtraH : 0;

    const secondaryBandW = (secondaryW: number): number => secSpace.gapW > 0 ? secondaryW + secSpace.gapW : 0;
    const frameFor = (valLabelTextW: number, secondaryLabelW: number): ChartFrame => {
      const secLabelBandW = secondaryBandW(secondaryLabelW);
      const secondaryW = secLabelBandW + secSpace.titleW;
      const pad: ChartPad = {
        t: padT + valueLabelTopExtraH + (valueLabelsTop ? horizontalValueLabelExtraH : 0),
        b: padB + secondaryBottomBandH + (valueLabelsTop ? 0 : horizontalValueLabelExtraH),
        l: 0, r: 0,
      };
      if (axisTitles) {
        const primary = isH
          ? { band: automaticHorizontalCategoryLabelBandW, inside: categoryLabelsInside, title: axisTitles.cat }
          : {
            band: showsValueLabels ? tickLabelBandPx(valLabelGapPx(measuredValTickFontPx), valLabelTextW, ptToPx) : 0,
            inside: valueAxis.labelsFar ? 1 - valueAxis.labels : valueAxis.labels,
            title: axisTitles.val,
          };
        // The title follows value labels at the right edge.
        const far = isH ? categoryLabelsRight : valueAxis.labelsFar;
        const titleRight = classicAxisRight || categoryTitleRight;
        let sides: [PlotSideAxis, PlotSideAxis] = [
          { ...(far ? {} : primary), title: titleRight ? 0 : primary.title },
          far || categoryTitleRight ? { ...(far ? primary : {}), title: titleRight ? primary.title : 0 }
            : { band: secLabelBandW, title: secSpace.title },
        ];
        let endReach = reach;
        if (pair) {
          Object.assign(pair.own.sides, { left: sides[0], right: sides[1] });
          pair.own.reach = reach ?? [0, 0];
          sides = [
            joinedPlotSide(sides[0], pair.other.sides.left, w, ptToPx),
            joinedPlotSide(sides[1], pair.other.sides.right, w, ptToPx),
          ];
          endReach = [Math.max(pair.own.reach[0], pair.other.reach[0]), Math.max(pair.own.reach[1], pair.other.reach[1])];
        }
        const [left, right] = plotSideSpacePx(w, ptToPx, sides, { reach: endReach, hangs, hangSize: w - legLeftW - legRightW });
        pad.l = legLeftW + Math.max(left.labels + left.title, dataTableHeaderW);
        pad.r = legRightW + right.labels + right.title;
      } else {
        // ~12px tick+gap to the axis + ~4px to the title.
        const primaryW = (chart.valAxisHidden ? 0 : valLabelTextW + 16) + valTitleW;
        pad.l = legLeftW + Math.max(primaryAxisRight ? secondaryW : primaryW, dataTableHeaderW);
        pad.r = legRightW + plotRightPad(leg, chart.legendOverlay === true, w * 0.03)
          + (primaryAxisRight ? primaryW : secondaryW);
      }
      pad.t = manualHorizontalLegendPlotInset(
        chart, leg, 't', x, y, w, h, pad.t, secondaryTopBandH > 0,
      );
      if (secondaryBottomBandH > 0) {
        pad.b = manualHorizontalLegendPlotInset(
          chart, leg, 'b', x, y, w, h, pad.b, true,
        );
      }

      // `layoutTarget="outer"` includes tick labels and axis titles, but not the
      // chart title or legend. Convert only those measured axis bands to the inner
      // bar/column plot rectangle; an explicit `inner` target ignores the insets in
      // `computeChartFrame`.
      const manualOuterInsets = isH
        ? {
            t: 0,
            r: categoryLabelsRight ? horizontalCategoryLabelBandW
              : Math.max(chart.valAxisHidden ? 0 : measuredValTickFontPx / 2, secondaryW),
            b: chart.valAxisHidden ? 0 : measuredValTickFontPx + horizontalValueLabelExtraH + catTitleH,
            l: chart.catAxisHidden ? 0 : (categoryLabelsRight ? 0 : horizontalCategoryLabelBandW) + valTitleW,
          }
        : chartManualOuterAxisInsets({
            valAxisHidden: chart.valAxisHidden,
            catAxisHidden: chart.catAxisHidden,
            valLabelWidth: valLabelTextW,
            valLabelFontPx: measuredValTickFontPx,
            catLabelFontPx: turnedLabels?.depth ?? catAxFontPx * (catLabelBox?.height ?? 1),
            valLabelGapPx: isChartExColumn
              ? chart.valAxisFontSizeHpt != null ? valueTickLabelGapPx(measuredValTickFontPx) : 12
              : valLabelGapPx(measuredValTickFontPx),
            catLabelGapPx: catLabelGapPx(catAxFontPx),
            outerTextMarginPx: AXIS_OUTER_TEXT_MARGIN_PT * ptToPx,
            valTitleBandW: valTitleW,
            catTitleBandH: catTitleH,
            // Without the margin outside the labels.
            secondaryBandW: Math.max(0, secondaryW - (isChartExColumn ? 0 : tickLabelBandPx(0, 0, ptToPx))),
            valLabelExtraTopPx: valueLabelTopExtraH,
          });
      if (valueLabelsTop) {
        manualOuterInsets.t = manualOuterInsets.b;
        manualOuterInsets.b = 0;
      }
      moveOuterAxisInsets(manualOuterInsets, classicAxisRight, categoryLabelsAbove, categoryTitleAbove ? 0 : catTitleH);
      if (hangs) fitTurnedLabelInsets(manualOuterInsets, hangs, (chart.plotAreaManualLayout?.w ?? 1) * w);
      if (pair) {
        const { outer } = pair.other;
        pair.own.outer = { ...manualOuterInsets };
        manualOuterInsets.t += outer.t;
        manualOuterInsets.b += outer.b;
        manualOuterInsets.l += outer.l;
        manualOuterInsets.r = Math.max(manualOuterInsets.r, outer.r);
      }
      // Plot-area placement: honor `<c:plotArea><c:layout><c:manualLayout>` when
      // present (ECMA-376 §21.2.2.32). Templates use this to keep bars from
      // overflowing into side annotations; an explicit inner rectangle keeps the
      // data region separate from adjacent authored content.
      // An inner target places the data region directly. An outer target is
      // converted with the existing axis insets before the bands are positioned.
      return computeChartFrame(chart, x, y, w, h, ptToPx, {
        titleBand,
        legendReserve: leg,
        pad,
        honorPlotAreaManualLayout: true,
        manualOuterInsets,
      });
    };
    const { frame, valLabelMaxW, secLabelW, secLabelMaxW } = frameBetweenLabels(
      [isH ? 0 : Math.max(0, ...tickLabelWidthsPx(ctx, chart, 'val', measuredValTickFontPx, valueLabels)), secSpace.textW],
      isChartExColumn || chart.plotAreaManualLayout?.layoutTarget === 'inner', frameFor,
    );
    const secLabelBandW = secondaryBandW(secLabelW);
    let { px0, pw } = frame.plotRect;
    // Levels beside an authored inner plot have the room from the edge of the
    // chart, over the axis title and a legend on the left (PowerPoint controls).
    const levelsFromEdge = sideLevelsW > 0 && !pair && chart.plotAreaManualLayout?.layoutTarget === 'inner'
      && frame.plotAreaManualLayoutApplied && !categoryLabelsRight;
    if (levelsFromEdge) {
      // Word, PowerPoint and Excel move the left edge of a plot that leaves too
      // little room for the whole labels: the levels then begin at the edge of
      // the chart. An axis inside the plot leaves more room, but the plot moves
      // as far. The right edge, which Office moves by a few points without a
      // rule we know, stays, unless the plot gets narrower than 8 % of the
      // chart, the width it had in the only control with too little room.
      // A tenth of a pixel keeps rounding from cutting the widest label.
      const labelsEndX = (bandW: number): number => x + bandW - tickLabelBandPx(0, 0, ptToPx) + 0.1;
      if (labelsEndX(wholeCategoryLabelBandW) > px0 + categoryLabelsInside * pw) {
        const left = Math.max(px0, labelsEndX(categoryLabelBandW(w / 2)));
        if (left > px0) pw = Math.max(px0 + pw - left, 0.08 * w);
        px0 = left;
      }
    }
    const hasSecondaryBands = secondaryTopBandH > 0 || secondaryBottomBandH > 0;
    let ph = hasSecondaryBands ? Math.max(1, frame.plotRect.ph) : frame.plotRect.ph;
    let py0 = hasSecondaryBands && !frame.plotAreaManualLayoutApplied && frame.plotRect.ph < 1
      ? Math.min(frame.plotRect.py0, y + h - ph)
      : frame.plotRect.py0;

    // Horizontal DrawingML category text (`wrap="square"`) wraps within its
    // category slot. Measure the complete strings with the actual tick font and
    // preserve every word instead of replacing most labels with an ellipsis.
    // An authored inner plot rectangle already leaves its own label band; for an
    // automatic/outer layout, move the plot bottom up by the additional wrapped
    // lines so they remain inside the chart frame.
    if (dateAxisPlan) dateAxisPlan = planDates(isH ? ph : pw);
    const catLabelRotation = catLabelRotationRad(chart);
    const wrappedColumnCategories: string[][] = [];
    // Height the inner category labels need beyond one line (measured wraps
    // and authored breaks) — reserved below the plot — and the part of it that
    // comes from authored breaks alone, which lowers the outer multi-level rows.
    // Width-wrapped text without breaks keeps its historical outer-row offset.
    let innerCategoryExtraH = 0;
    let innerAuthoredExtraH = 0;
    if (pw > 0 && ph > 0 && !tableOwnsCategoryLabels && !isH && !dateAxisPlan && !chart.catAxisHidden && catLabelsVisible(chart) && catLabelRotation === 0) {
      const slotW = pw / slots.count;
      const wrapFontPx = chart.catAxisFontSizeHpt != null
        ? catAxFontPx
        : Math.max(8, Math.min(11, slotW * 0.5));
      ctx.save();
      ctx.font = chartFontCss(
        wrapFontPx,
        chartFontFamily(chart, chart.catAxisFontFace, 'minor'),
        chart.catAxisFontBold ?? false,
        chart.catAxisFontItalic ?? false,
      );
      const roomPx = isChartExColumn || categoryLevels ? 0 : categoryLabelRoomPx(chart, cats, pw);
      for (const categoryIndex of cats.keys()) {
        if (roomPx > 0 && categoryIndex % labelSkip !== 0) {
          wrappedColumnCategories.push([]);
          continue;
        }
        // Wrapping gets the label with the positions of its generated group
        // separators, so a grouped number is not split at them.
        const label = withDerivedHeldBreaks(cats, categoryIndex, categoryLabelAt(categoryIndex));
        wrappedColumnCategories.push(roomPx > 0 ? wrapCategoryLabel(ctx, label, roomPx) : wrapMeasuredText(
          ctx,
          label,
          Math.max(1, slotW),
          numericCategoryMetricTolerance(label, wrapFontPx),
        ));
      }
      ctx.restore();
      const maxLines = Math.max(1, ...wrappedColumnCategories.map(lines => lines.length));
      if (maxLines > 1) innerCategoryExtraH = (maxLines - 1) * (wrapFontPx + 2);
      innerAuthoredExtraH = authoredExtraLinesHeight(
        cats.map((_, categoryIndex) => categoryLabelAt(categoryIndex).text),
        axisLabelLineHeightPx(wrapFontPx),
      );
      if (roomPx > 0 && maxLines > 1 && !flatLabelsBreak(ctx, chart, maxLines, wrapFontPx, ph)) {
        // Painted with their authored breaks only.
        wrappedColumnCategories.length = 0;
        innerCategoryExtraH = innerAuthoredExtraH;
      }
    } else if (pw > 0 && ph > 0 && !tableOwnsCategoryLabels && !isH && !chart.catAxisHidden && catLabelsVisible(chart)) {
      // Date-axis and rotated column labels are not width-wrapped, but their
      // authored breaks still stack lines (perpendicular to rotated text).
      const labelFontPx = chart.catAxisFontSizeHpt != null
        ? catAxFontPx
        : Math.max(8, Math.min(11, (pw / slots.count) * 0.5));
      const labels = dateAxisPlan
        ? dateAxisPlan.labelTicks.map(tick =>
          formatCategoryLabel(String(tick.serial), chart.catAxisFormatCode, chart.date1904, chartFormatSections(chart, 'catAxisFormat'), DATE_TICK_IS_NUMERIC, chart.regionalFormat))
        : cats.map((_, categoryIndex) =>
          categoryLabelAt(categoryIndex).text);
      innerCategoryExtraH = authoredExtraLinesHeight(
        labels,
        axisLabelLineHeightPx(labelFontPx),
        catLabelRotation,
      );
      innerAuthoredExtraH = innerCategoryExtraH;
    }
    const manualInner = chart.plotAreaManualLayout?.layoutTarget === 'inner' &&
      chart.plotAreaManualLayout.w != null && chart.plotAreaManualLayout.h != null;
    const dataTableGap = baseDataTableGap + (hasDataTable && !categoryLabelsAbove ? innerCategoryExtraH : 0);
    // Labels next to an axis inside the plot first use the plot below it.
    const innerReserveH = Math.max(0, innerCategoryExtraH - (isChartExColumn || categoryLabelsAbove
      ? 0 : Math.max(0, categoryLabelsInside * ph - horizontalLabelBandH)));
    if (!manualInner && innerReserveH > 0) {
      ph = Math.max(1, ph - innerReserveH);
      if (categoryLabelsAbove) py0 += innerReserveH;
    }
    // An authored inner plot leaves these lines to the axis and title below them.
    const unreservedLabelsH = manualInner && !hasDataTable && !categoryLabelsAbove ? innerReserveH : 0;

    const dataTableWidth = chartDataTableCategoryWidth(
      // Without the margin outside the labels.
      chart, pw, primaryAxisRight ? 0 : Math.max(0, secLabelBandW + secSpace.titleW - tickLabelBandPx(0, 0, ptToPx)),
    );
    const dataTableLayout = hasDataTable && pw > 0 && ph > 0
      ? measureChartDataTable(
        ctx, pair ? wholeChart : primaryCategoryChart,
        dataTableWidth / chartDataTableSlots(pair ? wholeChart : primaryCategoryChart).count, ptToPx,
      )
      : null;
    if (dataTableLayout && dataTableLayout.totalHeight > dataTableBaseH) {
      ph = Math.max(1, ph - (dataTableLayout.totalHeight - dataTableBaseH));
    }

    // An interior nextTo block can reach the primary bottom row if its crossing
    // sits just inside the plot. Make room below that crossing while keeping
    // the primary bottom row at its reserved position.
    let interiorCategoryOverflowH = 0;
    if (ph > 0 && secondaryAxisSide === 'inside' && secScale) {
      const ruleFraction = secScale.makeToY(0, 1)(secondaryCrossing);
      const textH = secondaryRuleTextH + secondaryCatTitleBandH;
      if (ruleFraction > 0 && ruleFraction * ph + textH > ph) {
        const availablePlotH = Math.min(ph, Math.max(1, (ph - textH) / ruleFraction));
        if (frame.plotAreaManualLayoutApplied) {
          interiorCategoryOverflowH = ruleFraction * ph + textH - ph;
        } else {
          interiorCategoryOverflowH = ph - availablePlotH;
          ph = availablePlotH;
        }
      }
    }
    return {
      plan, secScale, bands, frame, px0, py0, pw, ph,
      catLabelRotation, wrappedColumnCategories, innerAuthoredExtraH, interiorCategoryOverflowH,
      dataTableGap, dataTableWidth, dataTableLayout, secFontPx, secLabelBandW,
      valLabelMaxW, secLabelMaxW, categorySides, categoryLabelsAbove, categoryLabelsRight, categoryLabelsInside, levelsFromEdge,
      padB, padT: padT + valueLabelTopExtraH,
      categoryTitleRight,
      unreservedLabelsH, valueLabelTopExtraH,
    };
  };

  // The scale affects tick widths and crossing sides, and those the layout.
  // Office counts the band of a second category axis, with the margin outside
  // its labels, as part of the plot when it chooses the steps, also in an
  // authored inner plot, but not the titles (controls chart-2332-trend3 and
  // two-axis-titles-r1; no control has an authored outer plot). A second axis in
  // place of a first one without labels adds the margin only (Word control
  // two-axis-height-review: at the bottom, with both titles, in an automatic
  // plot; inferred for others). Below a data table the margin alone is too
  // little, and Office has still more steps than ours there. An axis whose
  // labels would then stand closer than 0.8 of their font size (0.81 in the
  // controls) follows the plot itself. That limit is ours, as is the one to the
  // height without the second axis; an axis inside the plot takes no band and
  // has no title in it.
  let heights: [number, number?] = [basePlotHeight];
  let layout = resolvePlotLayout(...heights);
  if (visibleSecondaryCat && layout.ph > 0) {
    const { bands, frame } = layout;
    const bandH = bands.secondaryTopBandH - bands.primaryTopLabelsH + bands.secondaryBottomBandH + bands.spareMarginH
      - (bands.secondaryAxisSide === 'inside' ? 0 : bands.secondaryCatTitleBandH);
    const scaleH = layout.ph + (bandH > 0 ? (bands.secondaryReplacesPrimary ? 0 : bandH) + tickLabelBandPx(0, 0, ptToPx) : 0);
    const height = frame.plotAreaManualLayoutApplied ? scaleH : Math.min(basePlotHeight, scaleH);
    heights = [height];
    layout = resolvePlotLayout(...heights);
    const { ph, plan, secScale, secFontPx, valueLabelTopExtraH } = layout;
    const crowded = (lines: readonly number[] | undefined, fontPx: number): boolean =>
      ph < (0.8 * fontPx + valueLabelTopExtraH) * ((lines?.length ?? 0) - 1);
    const primaryCrowded = showsValueLabels && crowded(plan.majorLines, valAxLabelFontPx);
    const secondaryCrowded = sec != null && !sec.hidden && crowded(secScale?.majorLines, secFontPx);
    if (primaryCrowded || secondaryCrowded) {
      heights = [primaryCrowded ? ph : height, secondaryCrowded ? ph : height];
      layout = resolvePlotLayout(...heights);
    }
  }
  if (isH && !pair && layout.pw > 0) {
    // The labels have to fit on the drawn axis: an authored plot and the reach of the
    // last label change its length.
    valueAxisW = layout.pw;
    const { min, max, step } = planScales(heights[0], heights[1] ?? heights[0])[0];
    if (min !== layout.plan.min || max !== layout.plan.max || step !== layout.plan.step) {
      layout = resolvePlotLayout(...heights);
    }
  }
  if (pair) {
    pair.own.rect = { px0: layout.px0, py0: layout.py0, pw: layout.pw, ph: layout.ph };
    yield;
    if (pair.second) Object.assign(layout, pair.other.rect);
  }
  const {
    plan, secScale, bands, frame, px0, py0, pw, ph,
    catLabelRotation, wrappedColumnCategories, innerAuthoredExtraH, interiorCategoryOverflowH,
    dataTableGap, dataTableWidth, dataTableLayout, secFontPx, secLabelBandW,
    valLabelMaxW, secLabelMaxW, categorySides, categoryLabelsAbove, categoryLabelsRight, categoryLabelsInside, levelsFromEdge, padB, padT,
    categoryTitleRight,
    unreservedLabelsH,
  } = layout;
  // The second axis pair stands outside the labels of the first one.
  const pairPitch = (side: 'left' | 'right' | 'top' | 'bottom'): number => pair?.second
    ? axisPairPitchPx(pair.other.sides[side], pair.own.sides[side], ptToPx) : 0;
  const valueLabelShift = valueAxis.labels === 1 ? -pairPitch('top') : valueAxis.labels === 0 ? pairPitch('bottom') : 0;
  const categoryLabelShift = categoryLabelsRight ? pairPitch('right') : -pairPitch('left');
  const {
    secondaryCrossing, secondaryCrossingSide, secondaryAxisSide, secondaryStacked,
    secondaryLabelSide, labelsOnSecondaryRule, secondaryTicksAbove, secondaryTickOut,
    secondaryRuleOffset, secondaryRuleTextH, attachedBottomBandH, detachedBottomLabelsH,
    secondaryBottomBandH, secondaryCatTitleBandH, secondaryTitleExtent, secondaryRuleLiftH,
  } = bands;
  const titleH = titleBand.bandH;
  const { step } = plan;
  const primaryCatCrossValue = categoryAxisCrossingValue(chart, plan.min, plan.max, primaryPercentAxis);
  // Nothing is painted before this.
  const labelled = isH ? null : planCategoryLabels(
    ctx, chart, cats, catsNumeric,
    chart.catAxisFontSizeHpt != null ? catAxFontPx : Math.max(8, Math.min(11, pw / slots.count * 0.5)), pw,
  );
  if (labelled) {
    renderBarChart(ctx, { ...chart, ...labelled }, r, ptToPx, options, shapeRotationDeg);
    return;
  }
  paintChartTitle();
  const paintLegend = (): void => {
    if (pair?.second) return;
    const legendPaints = varyingBarSeries && wholeChart.series.length === 1
      ? varyingBarSeries.values.map((_, pointIndex) => classicDataPointFillDecision(
        chart,
        varyingBarSeries,
        pointOverrides[varyingBarSeriesIndex].get(pointIndex),
        pointIndex,
        pointIndex,
      ))
      : isChartExColumn
        ? [
          ...barSeries.map((series, index) => chartExDataPointPaint(
            chart, barStyleIndices[index], barSeries.length, series.chartexStyle, series.color,
          )),
          ...trendlineLegendSeries(barSeries).map(() => undefined),
        ]
        : [];
    drawLegendForLayout(
      ctx, legendChart, leg, x, y, w, h, px0, py0, pw, ph,
      titleH, ptToPx, legendPaints,
    );
  };
  if (pw <= 0 || ph <= 0) {
    paintLegend();
    return;
  }

  if (!pair?.second) paintPlotAreaFrame(ctx, chart, px0, py0, pw, ph, ptToPx, shapeRotationDeg);

  // `axMax`/`step` (primary) and `sMin`/`sMax`/`sStep` (secondary) were computed
  // above the `pad` block so the gutters could be sized to the labels. The
  // line-mapping helpers need the now-final plot rect, so they live here. Line
  // series bound to the secondary axis map through `toYSecondary`; everything
  // else uses the primary `axMax`.
  // Primary value → pixel. `axRange`/`axMin` generalize the old `v / axMax`
  // mapping so the zero line sits wherever the axis crosses it (mid-plot when
  // the data straddles zero); positive-only data keeps `axMin === 0`, so the
  // mapping is unchanged. `valX`/`valY` give the on-axis pixel for a value on
  // the value axis (X for horizontal bars, Y for columns).
  const valY = (v: number): number => py0 + ph - plan.frac(v) * ph;
  const valX = (v: number): number => px0 + plan.frac(v) * pw;
  const toYPrimaryLine = (value: number): number => valY(value);
  // Secondary line series map through the shared scale's factory (identical to
  // the old inline `py0 + ph - ((v - sMin) / sRange) * ph`; `makeToY` uses the
  // same `(max - min) || 1` range). Falls back to the primary map when there is
  // no secondary axis so `toYSecondary` stays callable.
  const toYSecondary = secScale ? secScale.makeToY(py0, ph) : valY;
  const toYSecondarySeries = (value: number): number => toYSecondary(value);
  const secondaryCatAxisY = secondaryCrossingSide === 'top' ? py0
    : secondaryCrossingSide === 'bottom' ? py0 + ph : toYSecondary(secondaryCrossing);
  // A bar group sharing the secondary value scale still owns primary categories.
  const secondaryBarBaseY = independentSeries.size > 0 && secScale
    ? toYSecondary(axisCrossingValue(undefined, undefined, secScale.min, secScale.max, secondaryPercentAxis ? null : sec?.logBase))
    : secondaryCatAxisY;

  // Resolved value-axis gridline stroke (`<c:majorGridlines><c:spPr><a:ln>` or
  // the faint `#e0e0e0`/0.5 px default). The vertical (horizontal-bar) path
  // strokes gridlines inline, so it reads `grid.color`/`grid.width` directly.
  const grid = valGridStroke(chart, ptToPx);
  ctx.textBaseline = 'middle';
  const drawnValTickFontPx = chart.valAxisFontSizeHpt != null
    ? valAxLabelFontPx
    : Math.max(8, Math.min(11, ph / 20));
  ctx.font = chartFontCss(
    drawnValTickFontPx,
    chartFontFamily(chart, chart.valAxisFontFace, 'minor'),
    chart.valAxisFontBold ?? false,
    chart.valAxisFontItalic ?? false,
  );
  // Honor `<c:valAx><c:txPr>…<a:solidFill>` when present (ECMA-376 §21.2.2.*);
  // otherwise keep the neutral gray default.
  const valLabelColor = chart.valAxisFontColor ? `#${chart.valAxisFontColor}` : '#555';
  ctx.fillStyle = valLabelColor;

  // Labels of a value axis inside the plot are painted above the bars.
  const interiorValueLabels: Array<() => void> = [];
  const paintValueLabel = (paint: () => void): void => {
    if (valueAxis.labels > 0 && valueAxis.labels < 1) interiorValueLabels.push(paint);
    else paint();
  };
  const valueLabelFont = ctx.font;
  if (valueGridOrAxisVisible(chart)) {
    // Minor gridlines (under the majors) when the file declares them.
    const minorGrid = valMinorGridStroke(chart, ptToPx);
    for (const val of plan.minorLines) {
      if (!isH) {
        strokeValueGridlineH(ctx, px0, pw, valY(val), false, minorGrid);
      } else {
        const gx = valX(val);
        ctx.strokeStyle = minorGrid.color; ctx.lineWidth = minorGrid.width;
        const previousDash = minorGrid.dash.length > 0 && ctx.getLineDash ? ctx.getLineDash() : [];
        if (minorGrid.dash.length > 0) ctx.setLineDash(minorGrid.dash);
        ctx.beginPath(); ctx.moveTo(gx, py0); ctx.lineTo(gx, py0 + ph); ctx.stroke();
        if (minorGrid.dash.length > 0) ctx.setLineDash(previousDash);
      }
    }
    const drawMajorGrid = drawValMajorGridlines(chart);
    const drawLabels = !chart.valAxisHidden && chart.valAxisTickLabelPos !== 'none';
    for (const val of plan.majorLines) {
      // The zero line is the emphasized gridline (`si === 0` was that line only
      // while the axis was anchored at 0; with a negative minimum it moves up).
      const isZero = Math.abs(val) < step * 1e-9;
      const label = formatPrimaryValueAxisTick(chart, val, primaryPercentAxis);
      if (!isH) {
        const gy = valY(val);
        if (drawMajorGrid) strokeValueGridlineH(ctx, px0, pw, gy, isZero, grid);
        if (drawLabels) {
          const align = valueAxis.labelsFar ? 'left' : 'right';
          const gap = valLabelGapPx(drawnValTickFontPx);
          paintValueLabel(() => {
            ctx.textAlign = align;
            fillAuthoredText(
              ctx, label, px0 + valueAxis.labels * pw + (valueAxis.labelsFar ? gap : -gap), gy,
              axisLabelLineHeightPx(drawnValTickFontPx), valLabelMaxW,
            );
          });
        }
      } else {
        const gx = valX(val);
        if (drawMajorGrid) {
          // Explicit gridline color ⇒ uniform stroke (no zero-line emphasis),
          // matching PowerPoint; otherwise keep the `#aaa`/1 px baseline rule.
          ctx.strokeStyle = grid.explicit ? grid.color : isZero ? '#aaa' : grid.color;
          ctx.lineWidth = grid.explicit ? grid.width : isZero ? 1 : grid.width;
          const previousDash = grid.dash.length > 0 && ctx.getLineDash ? ctx.getLineDash() : [];
          if (grid.dash.length > 0) ctx.setLineDash(grid.dash);
          ctx.beginPath(); ctx.moveTo(gx, py0); ctx.lineTo(gx, py0 + ph); ctx.stroke();
          if (grid.dash.length > 0) ctx.setLineDash(previousDash);
        }
        if (drawLabels) {
          paintValueLabel(() => {
            ctx.textAlign = 'center';
            drawCategoryTickLabel(
              ctx, label, gx, py0 + ph - valueAxis.labels * ph + valueLabelShift, valLabelGapPx(drawnValTickFontPx), valueAxis.labelsFar, 0,
              valLabelBox, drawnValTickFontPx,
            );
          });
        }
      }
    }
  }

  if (sec && secScale) {
    drawSecondaryValueGridlines(ctx, sec, secScale, toYSecondary, px0, pw, ptToPx);
  }

  // Category-axis MAJOR gridlines (`<c:catAx><c:majorGridlines>`, §21.2.2.100).
  // Perpendicular to the value gridlines: vertical for a column chart (cat axis
  // runs along x), horizontal for a horizontal-bar chart (cat axis runs along
  // y). Positioned at the same fractions as the category ticks — band
  // boundaries under crossBetween="between" (bar default), category centers
  // under "midCat". Drawn under the bars (like value gridlines). Office omits
  // these by default so the common path is byte-stable.
  if (!chart.catAxisHidden && drawCatMajorGridlines(chart)) {
    const cg = catGridStroke(chart, ptToPx);
    ctx.strokeStyle = cg.color;
    ctx.lineWidth = cg.width;
    const previousDash = cg.dash.length > 0 && ctx.getLineDash ? ctx.getLineDash() : [];
    if (cg.dash.length > 0) ctx.setLineDash(cg.dash);
    const gridlineFractions = dateAxisPlan
      ? dateAxisPlan.majorTicks.map(tick => tick.fraction)
      : catGridlineFractions(chart, slots, isH);
    for (const frac of gridlineFractions) {
      ctx.beginPath();
      if (!isH) {
        const gx = px0 + frac * pw;
        ctx.moveTo(gx, py0); ctx.lineTo(gx, py0 + ph);
      } else {
        const gy = py0 + frac * ph;
        ctx.moveTo(px0, gy); ctx.lineTo(px0 + pw, gy);
      }
      ctx.stroke();
    }
    if (cg.dash.length > 0) ctx.setLineDash(previousDash);
  }

  if (secondaryCat && !secondaryCat.hidden && secondaryCategoriesScale) {
    const scale = secondaryCategoriesScale;
    const drawSecondaryGrids = (
      count: number, fractionAt: (index: number) => number,
      stroke: ReturnType<typeof secondaryMajorGridStroke>,
    ): void => {
      ctx.save();
      ctx.strokeStyle = stroke.color;
      ctx.lineWidth = stroke.width;
      ctx.setLineDash(stroke.dash);
      for (let index = 0; index < count; index++) {
        const gx = px0 + fractionAt(index) * pw;
        ctx.beginPath();
        ctx.moveTo(gx, py0);
        ctx.lineTo(gx, py0 + ph);
        ctx.stroke();
      }
      ctx.restore();
    };
    if (secondaryCat.minorGridlines && secondaryCat.dateAxis !== true) {
      drawSecondaryGrids(scale.tickCount - 1, scale.minorTick, secondaryMinorGridStroke(secondaryCat, ptToPx));
    }
    if (secondaryCat.majorGridlines) {
      drawSecondaryGrids(scale.tickCount, scale.tick, secondaryMajorGridStroke(secondaryCat, ptToPx));
    }
  }

  if (pair) yield;

  // Axis rules. The CATEGORY axis runs along the bars' baseline — bottom
  // (horizontal) for a column chart, left (vertical) for a horizontal bar
  // chart — and the VALUE axis is perpendicular to it. The previous code
  // assumed the left rule was always the value axis, so a horizontal bar
  // chart whose value axis is `<c:delete val="1">` drew
  // no axis line at all even though its category axis carries an explicit
  // `<c:spPr><a:ln>`. `<a:noFill>` on a line suppresses just the rule (labels
  // stay) → `*AxisLineHidden`; an `<a:solidFill>` gives `*AxisLineColor`/Width
  // (ECMA-376 §21.2.2.* line props). Office leaves the value-axis rule off by
  // default (gridlines stand in), so only draw it when the file specifies one.
  // Colour defaults to '#aaa' (Office's faint default rule); the EMU `<a:ln@w>`
  // is scaled to canvas px by `ptToPx`. See `resolveAxisLine`.
  const { color: valLineColor, width: valLineW } = resolveAxisLine(chart.valAxisLineColor, chart.valAxisLineWidthEmu, ptToPx);
  const drawValLine = !chart.valAxisHidden && !chart.valAxisLineHidden && chart.valAxisLineColor != null;
  const valueAxisX = px0 + valueAxis.axis * pw;
  const valueAxisY = py0 + ph - valueAxis.axis * ph + (valueAxis.axis === valueAxis.labels ? valueLabelShift : 0);
  const primaryCatAxisY = !isH ? valY(primaryCatCrossValue) : py0 + ph;
  const categoryCrossing = plan.frac(primaryCatCrossValue);
  const primaryCatAxisX = isH
    ? valX(primaryCatCrossValue) + (categoryCrossing === (categoryLabelsRight ? 1 : 0) ? categoryLabelShift : 0) : px0;
  const categoryLabelAxisY = categoryLabelsAbove ? py0 : !isH && (chart.catAxisTickLabelPos ?? 'nextTo') === 'nextTo'
    ? primaryCatAxisY + (Math.abs(primaryCatAxisY - (py0 + ph)) < 0.01 ? interiorCategoryOverflowH : 0)
    : py0 + ph + attachedBottomBandH + interiorCategoryOverflowH;
  const catMajorTickSkip = Math.max(1, Math.floor(chart.catAxisTickMarkSkip ?? 1));
  const categoryLabelAxisX = px0 + (categoryLabelsRight ? pw : categoryLabelsInside * pw) + categoryLabelShift;
  const multiLevelBoundariesOwnMajorTicks = allCategoryLevels != null
    && primaryLabelsVisible
    && dateAxisPlan == null
    && slots.count === n
    && !chart.catAxisLineHidden
    && isCrossBetween(chart)
    && Math.abs(isH ? categoryLabelAxisX - primaryCatAxisX : categoryLabelAxisY - primaryCatAxisY) < 0.01;
  // Axis rules + tick marks are drawn AFTER the bars/line (see `drawAxesOnTop`
  // below) so the bars don't paint over the category baseline — PowerPoint
  // keeps the axis line crisp on top of the columns.
  const drawAxesOnTop = (): void => {
    if (!isH) {
      if (drawCatLine) strokeAxisSegment(ctx, px0, primaryCatAxisY, px0 + pw, primaryCatAxisY, catLineColor, catLineW, chart.catAxisLineDash);
      if (drawValLine) {
        strokeAxisSegment(ctx, valueAxisX, py0, valueAxisX, py0 + ph, valLineColor, valLineW, chart.valAxisLineDash);
      }
    } else {
      if (drawCatLine) strokeAxisSegment(ctx, primaryCatAxisX, py0, primaryCatAxisX, py0 + ph, catLineColor, catLineW, chart.catAxisLineDash);
      if (drawValLine) strokeAxisSegment(ctx, px0, valueAxisY, px0 + pw, valueAxisY, valLineColor, valLineW, chart.valAxisLineDash);
    }

    // Axis major tick marks (`<c:*Ax><c:majorTickMark>` — ECMA-376 §21.2.2.101).
    // PowerPoint draws short ruler ticks even when the axis rule itself is light,
    // so the bar renderer must emit them too (the line renderer already does).
    // `drawAxisTick`'s `axis` arg selects GEOMETRY: 'val' = vertical rule with
    // horizontal ticks, 'cat' = horizontal rule with vertical ticks. For a
    // column chart the value axis is vertical (left) and the category axis
    // horizontal (bottom); a horizontal bar chart swaps the two.
    if (!chart.valAxisHidden && chart.valAxisMajorTickMark && chart.valAxisMajorTickMark !== 'none') {
      for (const val of plan.majorLines) {
        if (!isH) {
          drawAxisTick(ctx, chart.valAxisMajorTickMark, 'val', valueAxisX, valY(val), valLineColor, valLineW, valueAxis.axis === 1, chart.valAxisLineHidden, 'major', ptToPx, chart.valAxisLineDash, valLabelAscentPx);
        } else {
          drawAxisTick(ctx, chart.valAxisMajorTickMark, 'cat', valueAxisY, valX(val), valLineColor, valLineW, valueAxis.axis === 1, chart.valAxisLineHidden, 'major', ptToPx, chart.valAxisLineDash, valLabelAscentPx);
        }
      }
    }
    if (!chart.valAxisHidden && chart.valAxisMinorTickMark && chart.valAxisMinorTickMark !== 'none') {
      for (const value of plan.minorTicks) {
        if (!isH) {
          drawAxisTick(ctx, chart.valAxisMinorTickMark, 'val', valueAxisX, valY(value), valLineColor, valLineW, valueAxis.axis === 1, chart.valAxisLineHidden, 'minor', ptToPx, chart.valAxisLineDash, valLabelAscentPx);
        } else {
          drawAxisTick(ctx, chart.valAxisMinorTickMark, 'cat', valueAxisY, valX(value), valLineColor, valLineW, valueAxis.axis === 1, chart.valAxisLineHidden, 'minor', ptToPx, chart.valAxisLineDash, valLabelAscentPx);
        }
      }
    }
    // Category-axis major ticks share the major-grid positions: with
    // crossBetween="between" they mark the N+1 interval boundaries, while
    // labels and minor ticks sit at the N category centres. This distinction
    // matters when both levels use `cross`: Office's major boundary marks
    // remain visibly longer than its centred minor marks.
    if (!chart.catAxisHidden && chart.catAxisMajorTickMark && chart.catAxisMajorTickMark !== 'none') {
      // Multi-level category brackets already occupy every interval boundary.
      // They absorb the coincident major tick into one continuous stroke below,
      // avoiding darker/thicker Canvas seams from painting the same segment
      // twice. Mid-category ticks remain independent of those boundaries.
      const ordinalFractions = multiLevelBoundariesOwnMajorTicks
        ? []
        : catTickFractions(chart, slots, isH);
      const tickFractions = dateAxisPlan
        ? dateAxisPlan.majorTicks.map(tick => tick.fraction)
        : ordinalFractions;
      for (const frac of tickFractions) {
        if (!isH) {
          drawAxisTick(ctx, chart.catAxisMajorTickMark, 'cat', primaryCatAxisY, px0 + frac * pw, catLineColor, catLineW, categorySides.axis, chart.catAxisLineHidden, 'major', ptToPx, chart.catAxisLineDash, catLabelAscentPx);
        } else {
          drawAxisTick(ctx, chart.catAxisMajorTickMark, 'val', primaryCatAxisX, py0 + frac * ph, catLineColor, catLineW, categorySides.axis, chart.catAxisLineHidden, 'major', ptToPx, chart.catAxisLineDash, catLabelAscentPx);
        }
      }
    }
    if (!chart.catAxisHidden && chart.catAxisMinorTickMark && chart.catAxisMinorTickMark !== 'none') {
      const intervals = isCrossBetween(chart) ? slots.count : slots.count - 1;
      const mirrored = slots.before > 0 && catAxisReversed(chart) !== isH;
      const ordinalFractions = Array.from({ length: Math.max(0, intervals - slots.before) }, (_, ci) => {
        const fraction = (slots.before + ci + 0.5) / intervals;
        return mirrored ? 1 - fraction : fraction;
      });
      const tickFractions = dateAxisPlan
        ? dateAxisPlan.minorTicks.map(tick => tick.fraction)
        : ordinalFractions;
      for (const frac of tickFractions) {
        if (!isH) {
          drawAxisTick(ctx, chart.catAxisMinorTickMark, 'cat', primaryCatAxisY, px0 + frac * pw, catLineColor, catLineW, categorySides.axis, chart.catAxisLineHidden, 'minor', ptToPx, chart.catAxisLineDash, catLabelAscentPx);
        } else {
          drawAxisTick(ctx, chart.catAxisMinorTickMark, 'val', primaryCatAxisX, py0 + frac * ph, catLineColor, catLineW, categorySides.axis, chart.catAxisLineHidden, 'minor', ptToPx, chart.catAxisLineDash, catLabelAscentPx);
        }
      }
    }
  };

  // Bar cluster geometry — ECMA-376 §21.2.2.13 (gapWidth = % of bar width
  // between categories, default 150) and §21.2.2.25 (overlap = signed % of
  // bar width within a cluster, default 0). Within a cluster the pitch
  // between consecutive bars is `barW * (1 - overlap/100)`, so with N series:
  //   clusterWidth = barW + (N - 1) * barW * (1 - overlap/100)
  //   catGap       = clusterWidth + barW * gapWidth/100
  //                = barW * (1 + (N-1) * (1 - overlap/100) + gapWidth/100)
  // Solving for barW gives the formula below. Stacked charts render one bar
  // per category so we treat them as N=1 and overlap=0.

  // midCat puts the points on the tick marks. PowerPoint control exports: alone
  // and beside an area or a line, columns stay centered on the points, one step
  // is their whole category, and the plot edge cuts the outer ones. Columns on
  // the secondary axis are inferred. Horizontal bars do the same in Word and
  // PowerPoint. A date axis places its columns by its own plan; the plot edge
  // cuts them too (chart 59 of the control exports auto-date-r1).
  const pointsOnTicks = !dateAxisPlan && slots.count > 1 && !isCrossBetween(chart);
  const categoryGap = (horizontal: boolean): number =>
    (horizontal ? ph : pw) / (pointsOnTicks ? slots.count - 1 : slots.count);
  const categoryOrigin = (horizontal: boolean): number =>
    (horizontal ? py0 : px0) - (pointsOnTicks ? categoryGap(horizontal) / 2 : 0);
  const catGap = categoryGap(isH);
  const clipOuterBars = (series: ChartSeries, paint: () => void): void => {
    const cut = independentSeries.has(series) ? sec?.crossBetween === 'midCat'
      : pointsOnTicks || datesLeavePlot(dateAxisPlan) || dateAxisPlan && !isCrossBetween(chart);
    if (cut) paintWithin(ctx, { x: px0, y: py0, w: pw, h: ph }, paint); else paint();
  };
  const catRev = catAxisReversed(chart);
  // Horizontal categories run upwards unless the axis is reversed.
  const categorySlotIndex = (ci: number, horizontal: boolean): number => horizontal === catRev
    ? slots.before + ci : slots.count - 1 - slots.before - ci;
  const categoryBandSize = (ci: number, horizontal = isH): number => dateAxisPlan
    ? dateAxisPlan.categoryBandFractions[ci]! * (horizontal ? ph : pw)
    : categoryGap(horizontal);
  const categoryStart = (ci: number, horizontal = isH): number => dateAxisPlan
    ? (horizontal ? py0 : px0)
      + dateAxisPlan.positions[ci]! * (horizontal ? ph : pw)
      - categoryBandSize(ci, horizontal) / 2
    : categoryOrigin(horizontal)
      + categorySlotIndex(ci, horizontal) * categoryGap(horizontal);
  // The dates of horizontal bars are placed from the top. A line over them runs
  // across the plot in the order of the categories.
  const dateX = (fraction: number): number => px0 + (isH ? 1 - fraction : fraction) * pw;
  const categoryCenterX = (ci: number): number => dateAxisPlan
    ? dateX(dateAxisPlan.positions[ci]!)
    : categoryOrigin(false) + categorySlotIndex(ci, false) * categoryGap(false) + categoryGap(false) / 2;
  // Columns on a visible second category axis stand on its categories.
  const ownScale = (series: ChartSeries) => independentSeries.has(series) ? secondaryCategoriesScale : null;
  const barBandSize = (series: ChartSeries, ci: number): number => {
    const scale = ownScale(series);
    return scale ? pw / scale.slotCount : categoryBandSize(ci, groupIsHorizontal(series));
  };
  const barBandStart = (series: ChartSeries, ci: number): number => {
    const scale = ownScale(series);
    return scale ? px0 + scale.center(ci) * pw - barBandSize(series, ci) / 2 : categoryStart(ci, groupIsHorizontal(series));
  };
  const barCategoryCount = barSeries.reduce((count, series) => Math.max(count, overlayCountFor(series)), 0);
  const clusterGeometry = (group: readonly ChartSeries[], categorySize: number) => {
    const owner = group[0];
    const isStackedGroup = owner ? groupIsStacked(owner) : stacked;
    const effective = isStackedGroup ? 1 : Math.max(1, group.length);
    // The overlap of the chart is that of the first group that states one. A group
    // without its own has the default 0 (Word, PowerPoint and Excel exports).
    const rawOverlap = owner?.barGroupOverlap ?? (chart.plotGroups && owner ? 0 : chart.barOverlap) ?? 0;
    const overlapPct = isStackedGroup || !Number.isFinite(rawOverlap)
      ? 0
      : Math.max(-100, Math.min(100, rawOverlap));
    const gapWidthPct = resolveCategoryGapWidthPercent(
      owner?.barGroupGapWidth ?? (twoColumnPairs ? null : chart.barGapWidth),
      options.gapPolicy ?? 'legacy',
    );
    const denom = 1 + (effective - 1) * (1 - overlapPct / 100) + gapWidthPct / 100;
    const barW = categorySize / denom;
    const clusterGap = isStackedGroup ? 0 : barW * (1 - overlapPct / 100);
    const clusterWidth = barW + (effective - 1) * clusterGap;
    return { barW, clusterGap, catStart: (categorySize - clusterWidth) / 2 };
  };
  // Clustered horizontal bars stand from the first series at the bottom to the
  // last at the top, as the categories do, and turn with reversed categories.
  // Word, PowerPoint and Excel exports agree.
  const clusterIndex = (group: readonly ChartSeries[], series: ChartSeries): number => {
    const index = Math.max(0, group.indexOf(series));
    return groupIsHorizontal(series) && !catRev ? group.length - 1 - index : index;
  };
  type BarSeriesLinePoint = {
    categoryStart: number;
    categoryEnd: number;
    valueEnd: number;
  };
  const hasVerifiedBarSeriesLines = (chart.barGroupDecorations ?? []).some(
    decoration => decoration.seriesLines?.length === 1,
  );
  const barSeriesLinePoints: Array<Array<BarSeriesLinePoint | null>> | null =
    hasVerifiedBarSeriesLines
      ? barSeries.map(series => new Array<BarSeriesLinePoint | null>(overlayCountFor(series)).fill(null))
      : null;

  // Series with categories of their own have none of these dates.
  const valueRows = markRect(r, { x: px0, y: py0, w: pw, h: ph }, independentSeries.size === 0 ? dateAxisPlan : null);
  const overlayYMap = (series: ChartSeries) =>
    sec && isSecondarySeries(series) ? toYSecondarySeries : toYPrimaryLine;
  const paintOverlayErrorBars = (
    series: ChartSeries, color: string, xAt: (index: number) => number, count: number,
  ): void => {
    for (const errorBars of overlayErrors(series) ?? []) {
      paintWithin(ctx, valueRows, () => drawCategoryErrorBars(
        ctx, series, chartStyleRoleErrorBar(chart, errorBars),
        Math.min(count, series.values.length), xAt,
        overlayYMap(series), index => overlayValue(series, index), color, ptToPx,
      ));
    }
  };
  // Area and line labels go above every group, so they are queued here and
  // painted after the lines.
  const deferredOverlayLabels: (() => void)[] = [];
  const deferOverlayLabels = (
    s: ChartSeries,
    pointOverrides: ReadonlyMap<number, ChartDataPointOverride>,
    xAt: (index: number) => number,
    count: number,
    defaultPosition: string,
    markerGapAt: (point: ChartDataPointOverride | undefined) => number,
    labelYAt?: (index: number) => number,
  ): void => {
    if (!chart.showDataLabels && !s.seriesDataLabels && !s.dataLabelOverrides?.length) return;
    deferredOverlayLabels.push(() => {
      const secondary = sec != null && isSecondarySeries(s);
      const yOf = overlayYMap(s);
      const overrides = indexPointOverrides(s.dataLabelOverrides);
      const seriesLabels = s.seriesDataLabels;
      const leader = seriesLabels?.showLeaderLines ? chartStyleRoleLeaderLine(chart, seriesLabels) : null;
      if (leader && !leader.paintAuthored) leader.color ??= 'a6a6a6';
      const group = plotGroupBySeries.get(s);
      const percent = group?.grouping === 'percentStacked';
      const percentMultiplier = group && axisUsesPercentSpace(group) ? 100 : 1;
      for (let ci = 0; ci < count; ci++) {
        if (s.sourceHidden?.[ci] === true) continue;
        // The date axis can crop points of the shared categories.
        const datePosition = independentSeries.has(s) ? undefined : dateAxisPlan?.positions[ci];
        if (datePosition != null && (datePosition < 0 || datePosition > 1)) continue;
        const raw = s.values[ci];
        if (raw == null || !dataLabelWithinAxis(
          chart, overlayValue(s, ci), secondary && secScale ? secScale : plan,
        )) continue;
        const label = resolveChartExLabel(
          chart, s, ci, pointCategoryText(s, ci), raw,
          {
            visible: chart.showDataLabels,
            showVal: chart.showDataLabels && !percent,
            showPercent: chart.showDataLabels && percent,
            showCatName: false,
          },
          overrides,
          percent ? (overlayValue(s, ci) - overlayBase(s, ci)) / percentMultiplier : undefined,
          secondary ? sec.displayUnits : chart.valAxisDisplayUnits,
        );
        if (!label) continue;
        const pointX = xAt(ci);
        const pointY = labelYAt?.(ci) ?? yOf(overlayValue(s, ci));
        drawDataLabelText(
          ctx, pointX, pointY, label.source,
          // The chart-wide position is that of the first labelled group, often
          // the columns. A series with labels carries the one of its own group.
          label.position ?? (seriesLabels ? null : chart.dataLabelPosition) ?? defaultPosition,
          chartTextFontSizePx(label.fontSizeHpt ?? chart.dataLabelFontSizeHpt, ptToPx)
            ?? Math.max(9, Math.min(11, ph / 25)),
          s.dataLabelColors?.[ci] ?? label.fontColor ?? s.labelColor ?? chart.dataLabelFontColor ?? undefined,
          label.fontBold ?? chart.dataLabelFontBold ?? false,
          chartFontFamily(chart, label.fontFace ?? chart.dataLabelFontFace, 'minor'),
          markerGapAt(pointOverrides.get(ci)), r, label.manualLayout, r,
          label.richRuns, ptToPx, face => chartFontFamily(chart, face, 'minor'),
          label.showLegendKey
            ? dataLabelLegendKey(sourceSeriesIndices.get(s) ?? 0, ci) : undefined,
          label.textStyle, label.labelBox, shapeRotationDeg,
          leader && label.manualLayout ? box => {
            const edgeX = clamp(pointX, box.x, box.x + box.w);
            const edgeY = clamp(pointY, box.y, box.y + box.h);
            if (pointX === edgeX && pointY === edgeY) return;
            ctx.save();
            if (applyDecorationLineStyle(ctx, leader, ptToPx, r, shapeRotationDeg)) {
              ctx.beginPath();
              ctx.moveTo(pointX, pointY);
              ctx.lineTo(edgeX, edgeY);
              ctx.stroke();
            }
            ctx.restore();
          } : undefined,
          !isChartExColumn,
        );
      }
    });
  };

  // An overlay series and its decorations share the count, spacing and crossing
  // of its points: the visible secondary category axis for a group bound to
  // it, else the primary categories.
  const lineGeometry = (scale: typeof secondaryCategoriesScale) => ({
    lineScale: scale,
    lineCount: scale?.count ?? n,
    lineX: scale
      ? (index: number): number => px0 + scale.center(index) * pw
      : categoryCenterX,
  });
  const primaryLines = lineGeometry(null);
  const secondaryLines = independentSeries.size > 0
    ? lineGeometry(secondaryCategoriesScale) : primaryLines;
  const overlayGeometry = (series: ChartSeries | undefined) =>
    series && independentSeries.has(series) ? secondaryLines : primaryLines;
  const overlayTrendlineAxis = (series: ChartSeries) => {
    const { lineScale, lineCount, lineX } = overlayGeometry(series);
    return categoryTrendlineAxis(lineCount, lineX, lineScale ? null : dateAxisPlan, dateX);
  };

  // A classic combo chart may place an `<c:areaChart>` group behind a
  // `<c:barChart>` group. Area series are not bars: they share the category
  // coordinate system, map through their bound value axis, and fill as in an
  // area chart: from the category axis, or from the area below in a stack
  // (inferred from the area controls, no control covers a combo). Paint them before columns so the
  // later bar group remains visible, matching Excel's foreground columns for
  // this mixed-family layout.
  for (let at = 0; at < areaSeries.length; at++) {
    const si = chart.firstAreaInFront ? areaSeries.length - 1 - at : at;
    const series = areaSeries[si];
    const pointOverrides = indexPointOverrides(series.dataPointOverrides);
    const chartIndex = sourceSeriesIndices.get(series) ?? si;
    const styleIndex = chartExSeriesFormatIndex(series, chartIndex);
    const color = chartColor(chartIndex, series);
    const fillDecision = classicDataPointFillDecision(chart, series, undefined, styleIndex);
    const { lineScale, lineCount, lineX } = overlayGeometry(series);
    const secondary = sec != null && series.useSecondaryAxis === true;
    const toAxisY = secondary ? toYSecondarySeries : toYPrimaryLine;
    const axisY = lineScale ? secondaryCatAxisY : secondary ? secondaryBarBaseY : primaryCatAxisY;
    const onLogAxis = ((secondary ? sec.logBase : chart.valAxisLogBase) ?? 0) >= 2;
    const yOf = (value: number): number => onLogAxis && value <= 0 ? axisY : toAxisY(value);
    // A blank in a stack counts as 0 (PowerPoint control export: gap is ignored).
    const dispBlanks = /tacked$/.test(plotGroupBySeries.get(series)?.grouping ?? '')
      ? 'zero' : chart.dispBlanksAs ?? 'zero';
    let run: Array<{ x: number; y: number; baseY: number }> = [];
    const paintRun = (): void => {
      if (run.length === 0) return;
      const cut = dateAxisPlan != null || run.some(({ y }) => leavesPlot(y, py0, ph));
      if (cut) {
        ctx.save();
        ctx.beginPath();
        ctx.rect(px0, py0, pw, ph);
        ctx.clip();
      }
      ctx.beginPath();
      ctx.moveTo(run[0].x, run[0].baseY);
      ctx.lineTo(run[0].x, run[0].y);
      appendCurve(ctx, run, false);
      for (let index = run.length - 1; index >= 0; index--) {
        ctx.lineTo(run[index].x, run[index].baseY);
      }
      ctx.closePath();
      paintClassicDataPointPath(ctx, fillDecision, {
        x: run[0].x,
        y: py0,
        w: Math.max(1, run[run.length - 1].x - run[0].x),
        h: ph,
      }, color, ptToPx, shapeRotationDeg);
      if (applyClassicStyleLine(
        ctx, chart, 'dataPoint', series, undefined, styleIndex, color,
        1.5, ptToPx, { x: px0, y: py0, w: pw, h: ph }, shapeRotationDeg,
      )) {
        ctx.stroke();
      }
      if (cut) ctx.restore();
      run = [];
    };
    const order = overlayOrder(series);
    for (let at = 0; at < lineCount; at++) {
      const ci = order?.[at] ?? at;
      if (series.sourceHidden?.[ci] === true) {
        paintRun();
        continue;
      }
      const value = series.values[ci];
      if (value == null) {
        if (dispBlanks === 'gap') paintRun();
        if (dispBlanks !== 'zero') continue;
      }
      run.push({
        x: lineX(ci),
        y: yOf(overlayValue(series, ci)),
        baseY: restsOnOverlay.has(series) ? yOf(overlayBase(series, ci)) : axisY,
      });
    }
    paintRun();

    const resolvedMarkerDetail = seriesHasResolvedMarkerDetail(chart, series, chartIndex);
    const seriesMarkersVisible = (series.showMarker === true || seriesHasMarkerDetail(series))
      && series.markerSymbol !== 'none';
    if (seriesMarkersVisible || hasVisiblePointMarkerOverride(series)) {
      const markerRadius = Math.max(2, 2.5 * ptToPx);
      for (let ci = 0; ci < lineCount; ci++) {
        if (series.sourceHidden?.[ci] === true) continue;
        const value = series.values[ci];
        if (value == null) continue;
        const point = pointOverrides.get(ci);
        const symbol = effectiveMarkerSymbol(series, point, 'circle', seriesMarkersVisible);
        if (symbol === 'none') continue;
        const markerX = lineX(ci);
        const markerY = yOf(overlayValue(series, ci));
        if (leavesPlot(markerY, py0, ph) || leavesPlot(markerX, px0, pw)) continue;
        if (resolvedMarkerDetail || pointHasMarkerDetail(point)) {
          const lineWidthEmu = point?.markerLineWidthEmu ?? series.markerLineWidthEmu;
          drawChartMarker(
            ctx, chart, series, point, ci, markerX, markerY, symbol,
            point?.markerSize ?? series.markerSize ?? 5,
            markerFillColorFor(series, point, ci, color),
            point?.markerLine ?? series.markerLine ?? null,
            ptToPx,
            lineWidthEmu != null ? axisLineWidthPx(lineWidthEmu, ptToPx) : undefined,
            markerFillPaintFor(series, point, ci),
            shapeRotationDeg,
          );
        } else {
          ctx.fillStyle = color;
          ctx.beginPath();
          ctx.arc(markerX, markerY, markerRadius, 0, Math.PI * 2);
          ctx.fill();
        }
      }
    }
    if (areaDecorations) {
      paintOverlayErrorBars(series, color, lineX, lineCount);
      drawSeriesTrendlines(
        ctx, series, color, overlayTrendlineAxis(series), yOf, ptToPx,
        { chart, chartRect: r, plotRect: { x: px0, y: py0, w: pw, h: ph }, shapeRotationDeg },
      );
    }
    // At half the height of the band the area fills (PowerPoint control exports
    // beside columns, beside a line and of stacked areas).
    deferOverlayLabels(series, pointOverrides, lineX, lineCount, 'ctr', () => 0, index =>
      (yOf(overlayValue(series, index))
        + (restsOnOverlay.has(series) ? yOf(overlayBase(series, index)) : axisY)) / 2);
  }
  if (areaDecorations) {
    for (const decoration of chart.areaGroupDecorations ?? []) {
      const style = decoration.dropLines
        && chartStyleRoleLine(chart, decoration.dropLines, 'dropLine');
      if (!style || !applyDecorationLineStyle(ctx, style, ptToPx)) continue;
      const members = areaSeries.filter(series => (series.areaGroupIndex ?? 0) === decoration.groupIndex);
      const { lineScale, lineCount, lineX } = overlayGeometry(members[0]);
      paintWithin(ctx, valueRows, () => drawDropLineEnvelopes(
        ctx, members, lineCount, lineX, overlayYMap,
        series => lineScale ? secondaryCatAxisY : sec && isSecondarySeries(series) ? secondaryBarBaseY : primaryCatAxisY,
        (series, index) => series.values[index] == null ? null : overlayValue(series, index),
      ));
    }
  }

  // Office paints the labels over all bars: in a stack a label may pass the end of
  // its segment. The columns on a second pair of category axes come after all
  // others (control chart-2332-columns2).
  const barLabels: (() => void)[] = [];
  const queueLabel = (paint: () => void): void => {
    if (isChartExColumn) paint(); else barLabels.push(paint);
  };
  for (const secondPair of twoColumnPairs ? [false, true] : [false]) for (let ci = 0; ci < barCategoryCount; ci++) {
    // Stacked charts accumulate positive and negative contributions on opposite
    // sides of the zero line, so each category tracks two running offsets.
    const positiveOffsets = new Map<string, number>();
    const negativeOffsets = new Map<string, number>();
    for (let si = 0; si < barSeries.length; si++) {
      const s = barSeries[si];
      const seriesIsHorizontal = groupIsHorizontal(s);
      if (ci >= overlayCountFor(s) || independentSeries.has(s) !== secondPair) continue;
      const categorySize = barBandSize(s, ci);
      const secondary = sec != null && s.useSecondaryAxis === true;
      const group = barGroupFor(s);
      const groupKey = barGroupKey(s);
      const isStackedGroup = groupIsStacked(s);
      const isPercentGroup = groupIsPercent(s);
      const stackSum = isPercentGroup
        ? group.reduce((sum, member) => sum + Math.abs(member.values[ci] ?? 0), 0) || 1
        : 1;
      const posOffset = positiveOffsets.get(groupKey) ?? 0;
      const negOffset = negativeOffsets.get(groupKey) ?? 0;
      const groupIndex = clusterIndex(group, s);
      const { barW, clusterGap, catStart } = clusterGeometry(group, categorySize);
      const valueY = secondary && secScale ? secScale.makeToY(py0, ph) : valY;
      // Clustered bars start where their category axis crosses the value axis.
      const groupBaseY = independentSeries.has(s) ? secondaryCatAxisY : secondary ? secondaryBarBaseY : valY(primaryCatCrossValue);
      const raw = s.values[ci] ?? 0;
      // Signed value in axis units (percent keeps its sign — a negative slice of
      // a percentStacked chart reaches below the zero line).
      const sv = isPercentGroup
        ? (raw / stackSum) * percentGroupMultiplier(s)
        : raw;
      const negative = sv < 0;
      // The base may lie away from zero, so a value with no place on the axis
      // (a blank, or zero on a logarithmic axis) must not reach to zero.
      const unplotted = !isStackedGroup && (s.values[ci] == null
        || (((secondary ? sec?.logBase : chart.valAxisLogBase) ?? 0) >= 2 && raw <= 0));
      const useNegativeStyle = negative
        && (s.invertIfNegative === true || s.automaticNegativeStyle === true);
      // A `<c:dPt>` fill is an explicit point override regardless of the
      // chart-group `varyColors` flag (§21.2.2.52). varyColors only controls
      // the fallback palette for points without an override.
      const pointOverride = pointOverrides[si].get(ci);
      const pointColor = pointOverride?.color ?? s.dataPointColors?.[ci];
      const seriesVariesByPoint = barVariesByPoint(s);
      const pointStyleIndex = isChartExColumn
        ? chartExColumnPointStyleIndex(chart, s, si, ci)
        : seriesVariesByPoint ? ci : barStyleIndices[si];
      const styleFill = classicDataPointFillDecision(
        chart, s, pointOverride, pointStyleIndex, ci,
      );
      const color = styleFill?.fillType === 'solid'
        ? (styleFill.color.startsWith('#') ? styleFill.color : `#${styleFill.color}`)
        : pointColor
          ? `#${pointColor}`
          : seriesVariesByPoint ? pieSliceColor(ci, s) : chartColor(seriesSlot(s, si), s);
      const invertedPaint = useNegativeStyle
        ? s.automaticNegativeStyle === true || s.invertedFillHidden === true
          ? null
          : s.invertedFill
        : undefined;
      const rawDataPointStyle = rawLinkedChartStyleRole(chart, 'dataPoint');
      const pointStructuredFill = chartStyleDirectFillDecision(
        pointOverride?.chartexStyle, rawDataPointStyle, pointStyleIndex,
      );
      const pointNoFill = pointOverride?.fillHidden === true
        ? chartStyleDirectNoFillDecision(rawDataPointStyle)
        : undefined;
      const pointOwnsFill = pointStructuredFill !== undefined
        || pointNoFill !== undefined
        || pointOverride?.color != null;
      // ChartEx columns (histogram/pareto) use the ChartEx direct-format
      // cascade, in which a direct point or series no-fill/no-line owns its
      // atom without the classic allowNo*Override gate.
      const chartExPointFill = isChartExColumn
        ? resolveChartExPointFill(
          chart, s, pointOverride, pointStyleIndex, barSeries.length,
        )
        : undefined;
      const pointPaint = chartExPointFill !== undefined
        ? chartExPointFill
        : pointOwnsFill
          ? styleFill
          : invertedPaint !== undefined
            ? invertedPaint
            : styleFill;
      // PowerPoint-observed (16.113, synthetic column/bar controls): a
      // gradient outline is laid out per column/bar, and a path gradient
      // fills each bar's own rectangle. Pattern outlines keep a phase shared
      // across the chart, which resolveFill anchors to the slide root.
      // ChartEx columns (histogram, Pareto) do not retain a structured
      // outline at all: gradient and pattern outlines are omitted.
      const applyPointOutline = (
        target: CanvasRenderingContext2D,
        bounds: ChartRect,
      ): boolean => {
        if (isChartExColumn) {
          const outline = resolveChartExPointLine(
            chart, s, pointOverride, pointStyleIndex, barSeries.length, color,
          );
          if (outline.paint && outline.paint.fillType !== 'solid') return false;
          return applyResolvedChartExLineStyle(target, outline, ptToPx);
        }
        const hasPointLine = pointOverride?.lineHidden != null
          || pointOverride?.lineColor != null
          || pointOverride?.lineWidthEmu != null
          || pointOverride?.lineDash != null
          || pointOverride?.chartexStyle?.linePaintAuthored === true
          || pointOverride?.chartexStyle?.lineHidden === true;
        if (hasPointLine) {
          return applyClassicStyleLine(
            target, chart, 'dataPoint', s, pointOverride, pointStyleIndex, color,
            1, ptToPx, bounds, shapeRotationDeg, false,
          );
        }
        if (useNegativeStyle
          && (s.invertedLineHidden != null
            || s.invertedLineColor != null
            || s.invertedLineWidthEmu != null)) {
          if (s.invertedLineHidden) return false;
          target.strokeStyle = `#${s.invertedLineColor ?? '000000'}`;
          target.lineWidth = axisLineWidthPx(s.invertedLineWidthEmu, ptToPx);
          target.setLineDash([]);
          return true;
        }
        if (s.automaticNegativeStyle === true) {
          target.strokeStyle = '#000000';
          target.lineWidth = 0.75 * ptToPx;
          target.setLineDash([]);
          return true;
        }
        const omittedAlternateLineFallback = useNegativeStyle
          && chart.chartType === 'clusteredBar'
          && chart.legacyChartStyle === 2
          && s.invertedFillAuthored === true
          && s.invertedFill != null
          && s.invertedLineAuthored === false;
        const seriesOwnsOutline = s.lineHidden === true
          || s.lineColor != null
          || s.lineWidthEmu != null;
        if (omittedAlternateLineFallback && seriesOwnsOutline) {
          if (s.lineHidden || !s.lineColor) return false;
          target.strokeStyle = `#${s.lineColor}`;
          target.lineWidth = axisLineWidthPx(s.lineWidthEmu, ptToPx);
          target.setLineDash([]);
          return true;
        }
        // Office 2010's alternate negative-fill extension records no line
        // provenance when `<a:ln>` is omitted. The observed Style 2 clustered
        // column boundary supplies a black 0.75pt outline; keep that
        // application default here, after direct point/series line ownership,
        // instead of forging an authored line in the shared parser model.
        if (omittedAlternateLineFallback) {
          target.strokeStyle = '#000000';
          target.lineWidth = 0.75 * ptToPx;
          target.setLineDash([]);
          return true;
        }
        const linkedDataPoint = chartDataPointStyleRole(
          chart, 'dataPoint', sourceSeriesIndices.get(s) ?? si,
        ) ?? chart.chartexDataPointStyle;
        const pointStructuredLine = chartStyleLineDecision(
          pointOverride?.chartexStyle, pointStyleIndex,
        );
        const directStructuredLine = pointStructuredLine !== undefined
          ? pointStructuredLine : chartStyleLineDecision(s.chartexStyle, pointStyleIndex);
        if (!linkedDataPoint && !isChartExColumn && directStructuredLine === undefined
          && !s.lineColor && s.lineHidden !== true) {
          return false;
        }
        return applyClassicStyleLine(
          target, chart, 'dataPoint', s, pointOverride, pointStyleIndex, color,
          1, ptToPx, bounds, shapeRotationDeg, false,
        );
      };
      const pointEffect = chartStyleEffectOwner(
        pointOverride?.chartexStyle,
        s.chartexStyle,
      );
      const paintBarAt = (
        target: CanvasRenderingContext2D,
        bx: number,
        by: number,
        barPaintWidth: number,
        barPaintHeight: number,
      ): void => {
        paintClassicDataPointRect(
          target,
          pointPaint === undefined ? s.fillPattern : pointPaint,
          { x: bx, y: by, w: barPaintWidth, h: barPaintHeight },
          color,
          ptToPx,
          shapeRotationDeg,
        );
        if (barPaintWidth > 0 && barPaintHeight > 0 && applyPointOutline(
          target, { x: bx, y: by, w: barPaintWidth, h: barPaintHeight },
        )) {
          const outlineW = target.lineWidth;
          target.strokeRect(
            bx + outlineW / 2,
            by + outlineW / 2,
            Math.max(0, barPaintWidth - outlineW),
            Math.max(0, barPaintHeight - outlineW),
          );
        }
      };

      if (!seriesIsHorizontal) {
        const bx = isStackedGroup
          ? barBandStart(s, ci) + catStart
          : barBandStart(s, ci) + catStart + groupIndex * clusterGap;
        // A date axis can explicitly crop categories through min/max. Marks
        // wholly outside that authored plot interval do not bleed into the
        // value-axis/title gutter.
        if (!chartExColumnDateCategoryIsVisible(chartExDateCategoryVisible, si, ci)
          || bx + barW <= px0 || bx >= px0 + pw) continue;
        // Column: the bar spans between its base and the value. Stacked
        // bars start at the running offset for their sign; clustered bars start
        // at the category axis.
        const y0 = isStackedGroup ? valueY(negative ? negOffset : posOffset) : groupBaseY;
        const y1 = isStackedGroup
          ? valueY((negative ? negOffset : posOffset) + sv)
          : unplotted ? y0 : valueY(sv);
        const by = clamp(Math.min(y0, y1), py0, py0 + ph);
        const barBottom = clamp(Math.max(y0, y1), py0, py0 + ph);
        const barH = Math.max(0, barBottom - by);
        const hangs = barH > 0 ? y1 > y0 : negative;
        if (barSeriesLinePoints && s.values[ci] != null) {
          barSeriesLinePoints[si][ci] = {
            categoryStart: bx,
            categoryEnd: bx + barW,
            valueEnd: clamp(y1, py0, py0 + ph),
          };
        }
        if (!isChartExColumn || chartExBarBodyIsVisible({
          categoryStart: bx,
          categoryEnd: bx + barW,
          valueStart: y0,
          valueEnd: y1,
          clipCategory: true,
          categoryClipStart: px0,
          categoryClipEnd: px0 + pw,
          valueClipStart: py0,
          valueClipEnd: py0 + ph,
        })) {
          clipOuterBars(s, () => paintChartStyleEffects(
            ctx,
            pointEffect,
            chartDataPointStyleRole(chart, 'dataPoint', sourceSeriesIndices.get(s) ?? si),
            pointStyleIndex,
            { x: bx, y: by, w: barW, h: barH },
            ptToPx,
            target => paintBarAt(target, bx, by, barW, barH),
          ));
        }
        const seriesLabels = s.seriesDataLabels;
        // A blank takes the place of a zero in a stack, but has no label.
        const label = s.values[ci] == null ? null : resolveChartExLabel(
          chart, s, ci, pointCategoryText(s, ci), raw,
          {
            visible: chart.showDataLabels,
            showVal: chart.showDataLabels && !isPercentGroup,
            showPercent: chart.showDataLabels && isPercentGroup,
            showCatName: false,
          },
          labelOverrides[si],
          isPercentGroup ? sv / 100 : undefined,
          s.useSecondaryAxis && sec ? sec.displayUnits : chart.valAxisDisplayUnits,
        );
        const labelPosition = label?.position ?? chart.dataLabelPosition ?? (isStackedGroup ? 'ctr' : null);
        const labelSpan = barLabelSpan(y0, y1, py0, py0 + ph);
        if (label && (chart.showDataLabelsOverMax !== false
          || barLabelWithinAxis(labelSpan, labelPosition, py0, py0 + ph))) {
          // ECMA-376 §21.2.2.30 / §21.1.2.3.2 — data label font size comes from
          // `<c:dLbls><c:txPr>...<a:defRPr@sz>` (hundredths of a point). When
          // the file specifies one we honor it; otherwise the proportional
          // heuristic keeps small bars readable.
          const sizeHpt = label.fontSizeHpt ?? chart.dataLabelFontSizeHpt;
          const lsz = chartTextFontSizePx(sizeHpt, ptToPx)
            ?? Math.max(7, Math.min(11, barW * 0.6));
          const authoredLabel = labelOverrides[si].get(ci);
          const bold = label.fontBold
            || (seriesLabels?.fontBold == null && authoredLabel?.fontBold == null);
          const labelFont = chartFontFamily(
            chart, label.fontFace ?? chart.dataLabelFontFace, 'minor',
          );
          queueLabel(() => {
            ctx.font = `${label.textStyle.fontItalic ? 'italic ' : ''}${bold ? 'bold ' : ''}${lsz}px ${labelFont}`;
            // drawBarDataLabel takes (bx, by, barL=length, barW=thickness). For
            // a vertical column bar, "length" is the bar's height and
            // "thickness" is its horizontal width — pass them in that order.
            // Previously the args were (barW, barH) which silently swapped the
            // two and made `cx = bx + barW/2` (the horizontal-center formula
            // inside the helper) use the bar's HEIGHT instead of its width,
            // pushing data labels far to the right of the bar.
            drawBarDataLabel(
              ctx, label.source,
              bx, by, barH, barW,
              'vertical',
              labelPosition,
              s.dataLabelColors?.[ci] ?? label.fontColor ?? s.labelColor ?? chart.dataLabelFontColor ?? null,
              lsz,
              { x, y, w, h },
              authoredLabel?.manualLayout,
              hangs,
              customRichDataLabelOptions(
                chart,
                authoredLabel,
                ptToPx,
                labelFont,
                bold,
                label.textStyle,
              ),
              label.showLegendKey
                ? dataLabelLegendKey(sourceSeriesIndices.get(s) ?? si, ci)
                : undefined,
              label.textStyle,
              ptToPx,
              mergeChartLabelBoxes(authoredLabel?.labelBox, seriesLabels?.labelBox),
              shapeRotationDeg,
              labelSpan,
              isStackedGroup,
              !isChartExColumn,
            );
          });
        }
      } else {
        // Cluster positions are local to the owning `<c:barChart>` group.
        // A second overlay group restarts at its own first bar; using the
        // flattened plot-area series index pushes it outside the category
        // slot when preceding groups contain more series.
        const siVisual = groupIndex;
        const by = isStackedGroup
          ? categoryStart(ci, true) + catStart
          : categoryStart(ci, true) + catStart + siVisual * clusterGap;
        const x0 = isStackedGroup ? valX(negative ? negOffset : posOffset) : valX(primaryCatCrossValue);
        const x1 = isStackedGroup ? valX((negative ? negOffset : posOffset) + sv) : unplotted ? x0 : valX(sv);
        const bx = clamp(Math.min(x0, x1), px0, px0 + pw);
        const barRight = clamp(Math.max(x0, x1), px0, px0 + pw);
        const barL = Math.max(0, barRight - bx);
        const pointsLeft = barL > 0 ? x1 < x0 : negative;
        if (barSeriesLinePoints && s.values[ci] != null) {
          barSeriesLinePoints[si][ci] = {
            categoryStart: by,
            categoryEnd: by + barW,
            valueEnd: clamp(x1, px0, px0 + pw),
          };
        }
        if (!isChartExColumn || chartExBarBodyIsVisible({
          categoryStart: by,
          categoryEnd: by + barW,
          valueStart: x0,
          valueEnd: x1,
          clipCategory: false,
          valueClipStart: px0,
          valueClipEnd: px0 + pw,
        })) {
          clipOuterBars(s, () => paintChartStyleEffects(
            ctx,
            pointEffect,
            chartDataPointStyleRole(chart, 'dataPoint', sourceSeriesIndices.get(s) ?? si),
            pointStyleIndex,
            { x: bx, y: by, w: barL, h: barW },
            ptToPx,
            target => paintBarAt(target, bx, by, barL, barW),
          ));
        }
        const seriesLabels = s.seriesDataLabels;
        // A blank takes the place of a zero in a stack, but has no label.
        const label = s.values[ci] == null ? null : resolveChartExLabel(
          chart, s, ci, pointCategoryText(s, ci), raw,
          {
            visible: chart.showDataLabels,
            showVal: chart.showDataLabels && !isPercentGroup,
            showPercent: chart.showDataLabels && isPercentGroup,
            showCatName: false,
          },
          labelOverrides[si],
          isPercentGroup ? sv / 100 : undefined,
          s.useSecondaryAxis && sec ? sec.displayUnits : chart.valAxisDisplayUnits,
        );
        const labelPosition = label?.position ?? chart.dataLabelPosition ?? (isStackedGroup ? 'ctr' : null);
        const labelSpan = barLabelSpan(x0, x1, px0, px0 + pw);
        if (label && (chart.showDataLabelsOverMax !== false
          || barLabelWithinAxis(labelSpan, labelPosition, px0, px0 + pw))) {
          const sizeHpt = label.fontSizeHpt ?? chart.dataLabelFontSizeHpt;
          const lsz = chartTextFontSizePx(sizeHpt, ptToPx)
            ?? Math.max(7, Math.min(11, barW * 0.6));
          const authoredLabel = labelOverrides[si].get(ci);
          const bold = label.fontBold
            || (seriesLabels?.fontBold == null && authoredLabel?.fontBold == null);
          const labelFont = chartFontFamily(
            chart, label.fontFace ?? chart.dataLabelFontFace, 'minor',
          );
          queueLabel(() => {
            ctx.font = `${label.textStyle.fontItalic ? 'italic ' : ''}${bold ? 'bold ' : ''}${lsz}px ${labelFont}`;
            drawBarDataLabel(
              ctx, label.source,
              bx, by, barL, barW,
              'horizontal',
              labelPosition,
              s.dataLabelColors?.[ci] ?? label.fontColor ?? s.labelColor ?? chart.dataLabelFontColor ?? null,
              lsz,
              { x, y, w, h },
              authoredLabel?.manualLayout,
              pointsLeft,
              customRichDataLabelOptions(
                chart,
                authoredLabel,
                ptToPx,
                labelFont,
                bold,
                label.textStyle,
              ),
              label.showLegendKey
                ? dataLabelLegendKey(sourceSeriesIndices.get(s) ?? si, ci)
                : undefined,
              label.textStyle,
              ptToPx,
              mergeChartLabelBoxes(authoredLabel?.labelBox, seriesLabels?.labelBox),
              shapeRotationDeg,
              labelSpan,
              isStackedGroup,
              !isChartExColumn,
            );
          });
        }
      }
      if (isStackedGroup) {
        if (negative) negativeOffsets.set(groupKey, negOffset + sv);
        else positiveOffsets.set(groupKey, posOffset + sv);
      }
    }
  }

  // `CT_BarChart/serLines` uses one group-owned line style. MS-OE376
  // 2.1.1578 defines each segment as joining adjacent data points in the same
  // series. Office vector output resolves those points to the value-end edge of
  // each stacked bar and clips the segment to the category gap: columns join
  // right/left facing edges, horizontal bars join bottom/top facing edges.
  // Missing points break the sequence instead of inventing a zero-valued end.
  if (barSeriesLinePoints) {
    const barSeriesByGroup = new Map<number, number[]>();
    for (let seriesIndex = 0; seriesIndex < barSeries.length; seriesIndex++) {
      const groupIndex = barSeries[seriesIndex].barGroupIndex ?? 0;
      const members = barSeriesByGroup.get(groupIndex);
      if (members) members.push(seriesIndex);
      else barSeriesByGroup.set(groupIndex, [seriesIndex]);
    }
    for (const decoration of chart.barGroupDecorations ?? []) {
      // CT_BarChart permits multiple serLines children. The single-child Office
      // geometry is verified; precedence/association for multiple children is
      // application-defined and remains fail-closed until its boundary output is
      // adjudicated rather than guessing first/last/cyclic style semantics.
      if (decoration.seriesLines?.length !== 1) {
        continue;
      }
      ctx.save();
      const seriesLineStyle = chartStyleRoleLine(
        chart, decoration.seriesLines[0], 'seriesLine',
      );
      if (!applyDecorationLineStyle(ctx, seriesLineStyle, ptToPx)) {
        ctx.restore();
        continue;
      }
      ctx.beginPath();
      ctx.rect(px0, py0, pw, ph);
      ctx.clip();
      for (const seriesIndex of barSeriesByGroup.get(decoration.groupIndex) ?? []) {
        const points = barSeriesLinePoints[seriesIndex];
        const seriesIsHorizontal = groupIsHorizontal(barSeries[seriesIndex]);
        for (let categoryIndex = 0; categoryIndex + 1 < points.length; categoryIndex++) {
          const current = points[categoryIndex];
          const next = points[categoryIndex + 1];
          if (!current || !next) continue;
          const currentCenter = (current.categoryStart + current.categoryEnd) / 2;
          const nextCenter = (next.categoryStart + next.categoryEnd) / 2;
          const forward = nextCenter >= currentCenter;
          ctx.beginPath();
          if (!seriesIsHorizontal) {
            ctx.moveTo(
              forward ? current.categoryEnd : current.categoryStart,
              current.valueEnd,
            );
            ctx.lineTo(
              forward ? next.categoryStart : next.categoryEnd,
              next.valueEnd,
            );
          } else {
            ctx.moveTo(
              current.valueEnd,
              forward ? current.categoryEnd : current.categoryStart,
            );
            ctx.lineTo(
              next.valueEnd,
              forward ? next.categoryStart : next.categoryEnd,
            );
          }
          ctx.stroke();
        }
      }
      ctx.restore();
    }
  }

  // CT_BarSer permits the same trendline and error-bar children as line
  // series. Paint both above the filled rectangles and below axes/labels.
  // Geometry is derived from the same gapWidth/overlap cluster calculation as
  // the bars, so a clustered series' adornments remain centered on its bars.
  const barCategoryCenter = (series: ChartSeries, categoryIndex: number): number => {
    const group = barGroupFor(series);
    const groupIndex = clusterIndex(group, series);
    const geometry = clusterGeometry(group, barBandSize(series, categoryIndex));
    const start = barBandStart(series, categoryIndex) + geometry.catStart;
    if (groupIsStacked(series)) return start + geometry.barW / 2;
    return start + groupIndex * geometry.clusterGap + geometry.barW / 2;
  };
  for (let seriesIndex = 0; seriesIndex < barSeries.length; seriesIndex++) {
    const series = barSeries[seriesIndex];
    const seriesIsHorizontal = groupIsHorizontal(series);
    const secondary = sec != null && series.useSecondaryAxis === true;
    const valueAt = seriesIsHorizontal
      ? valX
      : secondary && secScale ? secScale.makeToY(py0, ph) : valY;
    const color = chartColor(seriesSlot(series, seriesIndex), series);
    const plotted = (categoryIndex: number): number =>
      plottedBarValue(seriesIndex, categoryIndex);
    for (const errorBars of effectiveBarErrorBars(series)) {
      paintWithin(ctx, { x: px0, y: py0, w: pw, h: ph }, () => drawBarErrorBars(
        ctx, series, chartStyleRoleErrorBar(chart, errorBars), overlayCountFor(series), seriesIsHorizontal,
        categoryIndex => barCategoryCenter(series, categoryIndex),
        valueAt,
        plotted, color, ptToPx,
      ));
    }
    // The line keeps the distance of the series' bars from the category centres.
    const start = seriesIsHorizontal ? py0 : px0;
    const length = seriesIsHorizontal ? ph : pw;
    const own = ownScale(series);
    const center = (index: number): number => own ? px0 + own.center(index) * pw
      : categoryStart(index, seriesIsHorizontal) + categoryGap(seriesIsHorizontal) / 2;
    const offset = barCategoryCenter(series, 0)
      - (dateAxisPlan ? start + dateAxisPlan.positions[0] * length : center(0));
    const trendlineAxis = categoryTrendlineAxis(
      overlayCountFor(series), index => center(index) + offset,
      dateAxisPlan, fraction => start + fraction * length + offset,
    );
    drawSeriesTrendlines(
      ctx, series, color,
      trendlineAxis,
      valueAt,
      ptToPx,
      {
        chart, chartRect: r, plotRect: { x: px0, y: py0, w: pw, h: ph },
        shapeRotationDeg,
      },
      (index, value) => seriesIsHorizontal
        ? ({
          x: valueAt(value),
          y: trendlineAxis.toX(index),
        })
        : ({
          x: trendlineAxis.toX(index),
          y: valueAt(value),
        }),
    );
  }

  if (pair) {
    yield;
    ctx.textBaseline = 'middle';
  }
  for (const paintLabel of barLabels) paintLabel();

  if (primaryLabelsVisible) {
    // `<c:catAx><c:txPr>…<a:solidFill>` colors the category tick labels.
    ctx.fillStyle = chart.catAxisFontColor ? `#${chart.catAxisFontColor}` : '#555';
    const drawnCatTickFontPx = chart.catAxisFontSizeHpt != null
      ? catAxFontPx
      : Math.max(8, Math.min(11, catGap * 0.5));
    ctx.font = chartFontCss(
      drawnCatTickFontPx,
      chartFontFamily(chart, chart.catAxisFontFace, 'minor'),
      chart.catAxisFontBold ?? false,
      chart.catAxisFontItalic ?? false,
    );
    const gap = catLabelGapPx(drawnCatTickFontPx);
    const categoryLabelEdgeX = levelsFromEdge ? x : x + legLeftW + catTitleBandW;
    // Column: each label is centered in a category slot of width `catGap`, so
    // cap it just under that so neighbours don't collide. Horizontal bars: the
    // label sits right-aligned in the left gutter between the val-title/legend
    // band and the plot edge, so cap it at that band width.
    const catSlotMaxPx = catGap - 4;
    const horizLabelAxisX = px0 + categoryLabelsInside * pw + (categoryLabelsRight ? 0 : categoryLabelShift);
    // The margin at the edge of the chart is spare for labels wider than estimated
    // and beside an authored plot.
    const sideLevels = sideLevelsAt(drawnCatTickFontPx, catGap);
    const horizLabelMaxPx = (categoryLabelsRight
      ? x + w - legRightW - gap - (px0 + pw) - categoryLabelShift
        - (categoryTitleRight && catTitleBandW > 0 ? catTitleBandW + (OFFICE_AXIS_PT.titleEdge - OFFICE_AXIS_PT.title) * ptToPx : 0)
      : pair && !pair.second && axisPairPitchPx(pair.own.sides.left, pair.other.sides.left, ptToPx) > 0
        ? pair.own.sides.left.band! - gap
        : horizLabelAxisX - gap - categoryLabelEdgeX) - (sideLevels?.widthPx ?? OFFICE_AXIS_PT.nameEdge * ptToPx);
    // `<c:catAx><c:txPr><a:bodyPr rot>` rotates the column labels (0 = flat).
    const rotRad = catLabelRotation;
    const labelEntries = dateAxisPlan
      ? dateAxisPlan.labelTicks.map(tick => ({
        raw: formatCategoryLabel(String(tick.serial), chart.catAxisFormatCode, chart.date1904, chartFormatSections(chart, 'catAxisFormat'), DATE_TICK_IS_NUMERIC, chart.regionalFormat),
        fraction: tick.labelFraction,
        categoryIndex: -1,
      }))
      : cats.map((_, categoryIndex) => ({
        // §21.2.2.71: a category-axis numFmt formats numeric-serial categories
        // (e.g. dateAx serials → real dates). No-op for string categories.
        raw: categoryLabelAt(categoryIndex).text,
        fraction: null,
        categoryIndex,
      }));
    const drawnLabelSkip = isH
      ? sideCategoryLabelSkip(ctx, chart, cats, drawnCatTickFontPx, ph) : labelSkip;
    for (const entry of labelEntries) {
      const { raw } = entry;
      if (entry.categoryIndex > 0 && entry.categoryIndex % drawnLabelSkip !== 0) continue;
      if (!isH) {
        const anchor = entry.fraction != null || entry.categoryIndex < 0
          ? { fraction: entry.fraction ?? 0.5, textAlign: 'center' as CanvasTextAlign }
          : categoryLabelAnchorFraction(
            slots.before + entry.categoryIndex,
            slots.count,
            isCrossBetween(chart),
            catRev,
            chart.catAxisLabelAlignment,
          );
        const lx = px0 + anchor.fraction * pw;
        ctx.textAlign = anchor.textAlign;
        // Rotation elides against a longer diagonal budget. Horizontal labels
        // use the measured word-wrap computed from this category slot.
        const budget = rotRad === 0 ? catSlotMaxPx
          : (chart.plotAreaManualLayout?.layoutTarget === 'inner' ? undefined : turnedLabels?.maxWidthPx) ?? ph * 0.4;
        if (rotRad === 0) {
          const lines = entry.categoryIndex >= 0
            ? (wrappedColumnCategories[entry.categoryIndex] ?? authoredTextLines(raw))
            : authoredTextLines(raw);
          const labelY = horizontalTickLabelY(
            ctx, catLabelBox, drawnCatTickFontPx, categoryLabelAxisY, gap, categoryLabelsAbove,
          );
          lines.forEach((line, lineIndex) => ctx.fillText(
            line, lx,
            labelY + (categoryLabelsAbove ? lineIndex + 1 - lines.length : lineIndex) * (drawnCatTickFontPx + 2),
          ));
        } else {
          drawRotatedCatLabel(
            ctx, raw, lx, categoryLabelAxisY + (categoryLabelsAbove ? -1 : 1) * (gap + turnedLabelRisePx(raw, rotRad, drawnCatTickFontPx)), rotRad,
            axisLabelLineHeightPx(drawnCatTickFontPx), budget, categoryLabelsAbove,
          );
        }
      } else {
        const ly = entry.fraction != null
          ? py0 + entry.fraction * ph
          : categoryStart(entry.categoryIndex, true) + catGap / 2;
        const boxStart = categoryLabelsRight ? categoryLabelAxisX + gap
          : categoryLabelEdgeX + tickLabelBandPx(0, sideLevels?.widthPx ?? 0, ptToPx);
        const boxEnd = horizLabelAxisX - gap;
        // Labels on the right start beside the axis; a PowerPoint control
        // export shows it with `lblAlgn="ctr"`, no control covers `r`.
        const alignment = categoryLabelsRight ? 'l' : chart.catAxisLabelAlignment;
        // Labels beside a vertical axis end at it. `lblAlgn="ctr"` (§21.2.2.90),
        // which Office writes on every category axis, does not centre them in
        // the gutter: PowerPoint, Word and Excel PDFs align the right ends of
        // labels of unequal width. `l` left of the axis is unmeasured.
        const lx = alignment === 'l' ? boxStart : boxEnd;
        // Names wider than the room beside the plot wrap in it, inside a word if
        // need be, over as many whole lines as their category is high (53 Excel
        // controls at 6, 8 and 12 pt).
        const lineH = axisLabelLineHeightPx(drawnCatTickFontPx);
        const label = entry.categoryIndex < 0 ? raw : categoryLabelAt(entry.categoryIndex);
        fillSideLabelLines(
          ctx,
          horizLabelMaxPx > 0 ? cutLabelLines(
            ctx, wrapFittedLabel(ctx, label, horizLabelMaxPx),
            Math.max(1, authoredLineCount(raw), Math.floor(catGap / lineH)), horizLabelMaxPx,
          ) : [],
          lx, ly, alignment === 'l' ? 'left' : 'right', lineH,
        );
      }
    }

    if (sideLevels) {
      const side = categoryLabelsRight ? 1 : -1;
      const tickInPx = multiLevelBoundariesOwnMajorTicks ? categoryTickInwardExtentPx(
        chart.catAxisMajorTickMark, 'major', catLineW, ptToPx, catLabelAscentPx,
      ) : 0;
      ctx.strokeStyle = catLineColor;
      ctx.lineWidth = catLineW;
      ctx.setLineDash([]);
      drawSideCategoryLevels(
        ctx, sideLevels, n,
        categoryLabelAxisX + side * (gap + Math.max(0, Math.min(horizontalCategoryLabelTextW, horizLabelMaxPx))),
        categoryLabelsRight,
        boundary => {
          const fraction = (slots.before + boundary) / slots.count;
          return py0 + (catRev ? fraction : 1 - fraction) * ph;
        },
        axisLabelLineHeightPx(drawnCatTickFontPx), gap,
        chart.catAxisLineHidden ? null : {
          startX: boundary => categoryLabelAxisX - side * (boundary % catMajorTickSkip === 0 ? tickInPx : 0),
        },
      );
    }

    if (!isH && categoryLevels) {
      const rowHeight = drawnCatTickFontPx + 4;
      ctx.textAlign = 'center';
      ctx.textBaseline = 'top';
      ctx.strokeStyle = catLineColor;
      ctx.lineWidth = catLineW;
      ctx.setLineDash([]);
      const boundaryStartY = (boundaryIndex: number): number => {
        if (!multiLevelBoundariesOwnMajorTicks
          || boundaryIndex % catMajorTickSkip !== 0) {
          return categoryLabelAxisY;
        }
        return categoryLabelAxisY - categoryTickInwardExtentPx(
          chart.catAxisMajorTickMark, 'major', catLineW, ptToPx, catLabelAscentPx,
        );
      };

      const boundaryX = (boundaryIndex: number): number => {
        const fraction = (slots.before + boundaryIndex) / slots.count;
        return px0 + (catRev ? 1 - fraction : fraction) * pw;
      };

      // Each boundary in the innermost category level separates adjacent
      // labels. Boundaries shared by an outer level are extended below by the
      // outer-level brackets drawn next; extend the remaining boundaries
      // through the first label band here.
      const outerBoundaryIndices = new Set<number>();
      for (let levelIndex = 1; levelIndex < categoryLevels.length; levelIndex++) {
        const level = categoryLevels[levelIndex] ?? [];
        for (let categoryIndex = 0; categoryIndex < n; categoryIndex++) {
          if ((level[categoryIndex] ?? '') !== '') outerBoundaryIndices.add(categoryIndex);
        }
        outerBoundaryIndices.add(n);
      }
      // Rows below the inner labels start after the inner level's authored
      // extra lines and after every shallower outer level's authored extra
      // lines (width wraps keep the historical single-line offset).
      const innerLabelExtraH = innerAuthoredExtraH;
      const levelExtraH = categoryLevels.map((_level, levelIndex) => levelIndex === 0
        ? innerLabelExtraH
        : outerCategoryLevelExtraH(levelIndex, drawnCatTickFontPx));
      const levelRowTop = (levelIndex: number): number => {
        let top = categoryLabelAxisY + gap + levelIndex * rowHeight;
        for (let shallower = 0; shallower < levelIndex; shallower++) top += levelExtraH[shallower];
        return top;
      };
      const firstBandBottom = categoryLabelAxisY + gap + drawnCatTickFontPx + 2 + innerLabelExtraH;
      for (let boundaryIndex = 0; boundaryIndex <= n; boundaryIndex++) {
        if (outerBoundaryIndices.has(boundaryIndex)) continue;
        const boundary = boundaryX(boundaryIndex);
        ctx.beginPath();
        ctx.moveTo(boundary, boundaryStartY(boundaryIndex));
        ctx.lineTo(boundary, firstBandBottom);
        ctx.stroke();
      }

      const outerBoundaryBottoms = new Map<number, number>();
      for (let levelIndex = 1; levelIndex < categoryLevels.length; levelIndex++) {
        const level = categoryLevels[levelIndex] ?? [];
        const starts: number[] = [];
        for (let categoryIndex = 0; categoryIndex < n; categoryIndex++) {
          if ((level[categoryIndex] ?? '') !== '') starts.push(categoryIndex);
        }
        for (let groupIndex = 0; groupIndex < starts.length; groupIndex++) {
          const start = starts[groupIndex];
          const end = starts[groupIndex + 1] ?? n;
          const label = level[start] ?? '';
          const left = Math.min(boundaryX(start), boundaryX(end));
          const right = Math.max(boundaryX(start), boundaryX(end));
          const rowTop = levelRowTop(levelIndex);
          const alignment = chart.catAxisLabelAlignment;
          const labelX = alignment === 'l'
            ? left
            : alignment === 'r' ? right : (left + right) / 2;
          ctx.textAlign = alignment === 'l' ? 'left' : alignment === 'r' ? 'right' : 'center';
          fillAuthoredText(
            ctx,
            label,
            labelX,
            rowTop,
            axisLabelLineHeightPx(drawnCatTickFontPx),
            Math.max(0, right - left - 4),
          );
          const bracketBottom = rowTop + drawnCatTickFontPx + 2 + levelExtraH[levelIndex];
          for (const boundaryIndex of [start, end]) {
            outerBoundaryBottoms.set(
              boundaryIndex,
              Math.max(outerBoundaryBottoms.get(boundaryIndex) ?? categoryLabelAxisY, bracketBottom),
            );
          }
        }
      }
      // A boundary can belong to both neighbouring groups, and at deeper
      // levels the same category index can recur. Paint each authored
      // boundary once to its deepest required extent so coincident strokes do
      // not become darker or wider.
      for (const [boundaryIndex, bracketBottom] of outerBoundaryBottoms) {
        const boundary = boundaryX(boundaryIndex);
        ctx.beginPath();
        ctx.moveTo(boundary, boundaryStartY(boundaryIndex));
        ctx.lineTo(boundary, bracketBottom);
        ctx.stroke();
      }
    }
  }

  if (lineSeries.length > 0 && (!isH || linesOverBars)) {
    const markersAboveBars: Array<() => void> = [];
    const drawDecorations = (phase: 'background' | 'foreground'): void => {
      // No control shows them over horizontal bars.
      if (isH) return;
      for (const geometry of new Set([primaryLines, secondaryLines])) {
        const { lineScale, lineCount, lineX } = geometry;
        const decorations = chart.lineGroupDecorations?.filter(decoration =>
          chart.series.some(series => series.lineGroupIndex === decoration.groupIndex
            && independentSeries.has(series)) === (geometry !== primaryLines));
        if (!decorations?.length) continue;
        paintWithin(ctx, valueRows, () => drawLineGroupDecorations(
          ctx, { ...chart, lineGroupDecorations: decorations }, lineCount, lineX, overlayYMap,
          series => lineScale ? secondaryCatAxisY
            : mixed && sec && isSecondarySeries(series) ? secondaryBarBaseY : primaryCatAxisY,
          (series, index) => series.values[index] == null ? null : overlayValue(series, index),
          lineScale ? pw / Math.max(1, lineScale.slotCount) : catGap,
          ptToPx, shapeRotationDeg, phase,
        ));
      }
    };
    drawDecorations('background');
    const clipLineToDatePlot = dateAxisPlan != null && independentSeries.size === 0;
    if (clipLineToDatePlot) {
      ctx.save();
      ctx.beginPath();
      ctx.rect(px0, py0, pw, ph);
      ctx.clip();
    }
    for (let si = 0; si < lineSeries.length; si++) {
      const s = lineSeries[si];
      const pointOverrides = indexPointOverrides(s.dataPointOverrides);
      const color = chartColor(seriesSlot(s, barSeries.length + si), s);
      // Series bound to the secondary axis map through its scale; others use
      // the primary (bar) value axis.
      const yOf = overlayYMap(s);
      const { lineCount, lineX } = overlayGeometry(s);
      const plotted = (ci: number): number => overlayValue(s, ci);
      const sourceIndex = sourceSeriesIndices.get(s) ?? si;
      const varyingLinePaint = chartSeriesVariesByPoint(chart, sourceIndex);
      const styleIndex = chartExSeriesFormatIndex(s, sourceIndex);
      const hasAuthoredLine = s.chartexStyle != null
        || s.lineHidden != null
        || s.lineColor != null
        || s.lineWidthEmu != null
        || chart.chartexDataPointLineStyle != null;
      const smooth = s.smooth === true;
      const runs: IndexedLinePoint[][] = overlayRuns(s).map(run => run.map(ci => ({ x: lineX(ci), y: yOf(plotted(ci)), index: ci })));
      if (varyingLinePaint) {
        paintWithin(ctx, valueRows, () => paintClassicVaryingLineSegments(
          ctx, chart, s, runs, smooth, false, color,
          2, ptToPx, { x: px0, y: py0, w: pw, h: ph }, shapeRotationDeg,
          options.semanticLineNoStyleFallback !== false,
        ));
      } else {
        const strokeOverlayRuns = (target: CanvasRenderingContext2D): void => {
          target.beginPath();
          for (const points of runs) {
            target.moveTo(points[0].x, points[0].y);
            appendCurve(target, points, smooth);
          }
          target.stroke();
        };
        const paintOverlayLine = (target: CanvasRenderingContext2D): void => {
          if (isChartExColumn) {
            // PowerPoint-observed ChartEx Pareto line: direct `a:ln`, then the
            // dataPoint role line, then dataPointLine, else the dataPoint fill
            // colour at the 0.75 pt default. Geometry follows the same roles.
            const roles = [chart.chartexDataPointStyle, chart.chartexDataPointLineStyle];
            const paretoLine = resolveChartExLineChain(
              chart, chartExSolidLineCarrier(s, styleIndex), roles, roles, styleIndex,
              lineSeries.length,
              `#${chartExDataPointFill(chart, styleIndex, lineSeries.length, s.chartexStyle)}`,
              { linkedNoStyleFallback: true },
            );
            if (!applyResolvedChartExLineStyle(
              // No bounds: structured Pareto line paint stays solid, and the
              // paint-work budget charges it as one solid line.
              target, { ...paretoLine, semanticFallback: false }, ptToPx,
            )) return;
            strokeOverlayRuns(target);
            return;
          }
          const visible = hasAuthoredLine
            ? applyChartExSeriesLineStyle(
              target,
              chart,
              chart.chartexDataPointLineStyle,
              s,
              styleIndex,
              lineSeries.length,
              color,
              ptToPx,
              { linkedNoStyleFallback: options.semanticLineNoStyleFallback },
            )
            : true;
          if (!visible) return;
          if (!hasAuthoredLine) {
            target.strokeStyle = color;
            target.lineWidth = 2;
            target.setLineDash([]);
          }
          paintWithin(target, valueRows, () => strokeOverlayRuns(target));
        };
        paintChartStyleEffects(
          ctx,
          chartStyleEffectOwner(s.chartexStyle),
          chart.chartStyleRoles?.dataPointLine,
          styleIndex,
          { x: px0, y: py0, w: pw, h: ph },
          ptToPx,
          paintOverlayLine,
        );
      }
      paintOverlayErrorBars(s, color, lineX, lineCount);
      const seriesMarkersVisible = s.showMarker !== false && s.markerSymbol !== 'none';
      const drawMarkers = seriesMarkersVisible || hasVisiblePointMarkerOverride(s);
      const hasMarkerDetail = seriesHasResolvedMarkerDetail(chart, s, sourceIndex);
      const paintMarkers = (): void => {
        if (drawMarkers) {
          for (let ci = 0; ci < lineCount; ci++) {
            if (s.sourceHidden?.[ci] === true) continue;
            const v = s.values[ci];
            if (v == null) continue;
            const lx = lineX(ci);
            const ly = yOf(plotted(ci));
            if (leavesPlot(ly, py0, ph) || leavesPlot(lx, px0, pw)) continue;
            const point = pointOverrides.get(ci);
            const symbol = effectiveMarkerSymbol(s, point, 'circle', seriesMarkersVisible);
            if (symbol === 'none') continue;
            if (hasMarkerDetail || pointHasMarkerDetail(point)) {
              const lineWidthEmu = point?.markerLineWidthEmu ?? s.markerLineWidthEmu;
              drawChartMarker(
                ctx, chart, s, point, ci, lx, ly, symbol,
                point?.markerSize ?? s.markerSize ?? 5,
                markerFillColorFor(s, point, ci, color),
                point?.markerLine ?? s.markerLine ?? null,
                ptToPx,
                lineWidthEmu != null ? axisLineWidthPx(lineWidthEmu, ptToPx) : undefined,
                markerFillPaintFor(s, point, ci),
                shapeRotationDeg,
              );
            } else {
              ctx.fillStyle = color;
              ctx.beginPath(); ctx.arc(lx, ly, 3, 0, Math.PI * 2); ctx.fill();
            }
          }
        }
      };
      if (!isH && markersAboveUpDownBars(chart, s, styleIndex)) markersAboveBars.push(paintMarkers);
      else paintMarkers();
      // Trendlines (`<c:trendline>`, §21.2.2.211) for the combo line series.
      drawSeriesTrendlines(
        ctx, s, color,
        overlayTrendlineAxis(s), yOf, ptToPx,
        {
          chart, chartRect: r, plotRect: { x: px0, y: py0, w: pw, h: ph },
          shapeRotationDeg,
        },
      );
      if (!isChartExColumn) {
        deferOverlayLabels(s, pointOverrides, lineX, lineCount, 'r', (point): number => {
          const symbol = effectiveMarkerSymbol(s, point, 'circle', seriesMarkersVisible);
          return !drawMarkers || symbol === 'none' ? 0
            : hasMarkerDetail || pointHasMarkerDetail(point)
              ? (point?.markerSize ?? s.markerSize ?? 5) * ptToPx / 2
              : 3;
        });
      }
    }
    drawDecorations('foreground');
    for (const paintMarkers of markersAboveBars) paintMarkers();
    if (clipLineToDatePlot) ctx.restore();
  }
  for (const drawLabels of deferredOverlayLabels) drawLabels();

  // A scatter group can be overlaid on a bar chart with its own pair of
  // numeric axes (ECMA-376 CT_ScatterChart `axId`, first X then Y). This is the
  // standard construction for dot/range plots: an invisible horizontal bar
  // series supplies category labels and the visible scatter markers plus
  // custom X error bars supply the dots and connecting ranges.
  if (scatterPoints.x.length > 0) {
    const xAxis = chart.secondaryCatAxis;
    const xExtent = finiteDataExtent(scatterPoints.x);
    const xScale = planNumericValueAxis({
      dataMin: xExtent.min,
      dataMax: xExtent.max,
      explicitMin: xAxis?.min,
      explicitMax: xAxis?.max,
      axisLenPt: pw / ptToPx,
      axisOrientation: 'horizontal',
      majorUnit: xAxis?.majorUnit,
      logBase: xAxis?.logBase,
      reversed: xAxis?.orientation === 'maxMin',
    });
    // The points stand on the visible axis. Horizontal bars leave that axis out.
    const yScale = secScale ?? computeSecondaryAxis(
      chart.secondaryValAxis ?? { hidden: true, min: null, max: null, title: null, lineHidden: true, majorTickMark: 'none' },
      scatterSeries, ph / ptToPx,
      'y', false, false, () => true, undefined, scatterPoints.y, undefined, true,
    )!;
    drawScatterSeriesLayer(
      ctx,
      chart,
      scatterEntries,
      false,
      scatterXOnValueAxis ? valX
        : scatterUsesCategoryAxis(chart, isH)
          ? value => px0 + categorySlotFraction(slots, value - 1, isCrossBetween(chart), catAxisReversed(chart)) * pw
          : value => px0 + xScale.fraction(value) * pw,
      scatterYOnValueAxis ? valY : yScale.makeToY(py0, ph),
      r,
      px0,
      py0,
      pw,
      ph,
      ptToPx,
      false,
      chart.scatterStyle ?? 'marker',
      { x, y, w, h },
      scatterYOnValueAxis ? plan : yScale,
      undefined,
      shapeRotationDeg,
      undefined,
      scatterLogBases,
    );
  }

  // Primary axis rules + ticks on top of the bars/line so the category
  // baseline stays visible (the bars would otherwise paint over it).
  drawAxesOnTop();
  if (interiorValueLabels.length > 0) {
    ctx.font = valueLabelFont;
    ctx.fillStyle = valLabelColor;
    ctx.textBaseline = 'middle';
    for (const paint of interiorValueLabels) paint();
  }

  // First labels at the top may have moved the plot down for more lines.
  const layoutTopY = Math.min(frame.plotRect.py0, py0);
  // The primary bottom labels, table and title keep this band, even for an
  // authored plot. A stacked secondary rule stands `secondaryRuleLiftH` higher.
  const primaryBottomBandEnd = layoutTopY + Math.max(frame.plotRect.ph, ph)
    + (padB - legBottomH) + attachedBottomBandH + unreservedLabelsH
    + (frame.plotAreaManualLayoutApplied ? interiorCategoryOverflowH : 0);
  if (visibleSecondaryCat && secondaryCategoriesScale) {
    const titleAbove = secondaryAxisSide === 'top';
    // The first title stands inside the second one, as below (inferred).
    const firstTitleInsideH = bands.categoryTitleAbove && axisTitles?.cat ? axisTitleBandPx(axisTitles.cat, ptToPx) : 0;
    const axisY = !secondaryStacked ? secondaryCatAxisY
      : titleAbove ? layoutTopY - secondaryRuleOffset : primaryBottomBandEnd - secondaryRuleLiftH + secondaryRuleOffset;
    const labelY = labelsOnSecondaryRule ? axisY : secondaryLabelSide === 'top' ? layoutTopY - bands.primaryTopLabelsH
      : primaryBottomBandEnd + (secondaryStacked && secondaryAxisSide === 'bottom'
        ? secondaryBottomBandH - detachedBottomLabelsH : 0);
    // Excel control, #2368: the title stays outside the rule and its own
    // labels, even when high/low puts the labels on the opposite plot edge.
    // Below both axes it stands where a primary title does, from the lower end.
    const titleAnchorY = secondaryTitleExtent > 0
      ? primaryBottomBandEnd + secondaryBottomBandH - attachedBottomBandH - axisTitleCentrePx(secondaryTitleExtent, ptToPx)
        - (secondaryCatTitleFontPx + secondaryCatTitleExtraH) / 2 - 2
      : axisY + (titleAbove ? -secondaryRuleTextH - firstTitleInsideH : secondaryRuleTextH);
    drawSecondaryCategoryAxis(
      ctx, chart, visibleSecondaryCat, secondaryCategories, r, px0, pw, ptToPx,
      {
        scale: secondaryCategoriesScale, axisY, ticksAbove: secondaryTicksAbove,
        labelY, labelSide: secondaryLabelSide, titleAnchorY, titleAbove,
        labelTickClearance: labelsOnSecondaryRule ? secondaryTickOut : 0,
      },
      secondaryCategoriesNumeric,
    );
  }

  // Secondary value axis (right edge). Independent scale: its own "nice" major
  // unit drives the tick labels, positioned via `toYSecondary` (NOT aligned to
  // the primary gridlines — PowerPoint places them independently). Draws its
  // rule + ticks on the right; ticks mirror the left axis ("out" points right).
  if (sec && secScale) {
    drawSecondaryValueAxis(
      ctx, chart, sec, secScale, toYSecondary, r, px0, py0, pw, ph, ptToPx,
      secFontPx, secLabelBandW, valLabelColor, secondaryPercentAxis,
      primaryAxisRight ? 'left' : 'right', secLabelMaxW,
    );
  }

  if (dataTableLayout) {
    const tableY = py0 + ph + attachedBottomBandH + interiorCategoryOverflowH + (isH
      ? (showsValueLabels && !valueLabelsTop ? horizontalLabelBandH - tickLabelBandPx(0, 0, ptToPx) : h * 0.02)
      : dataTableGap) + (pair ? axisPairPitchPx(pair.own.sides.bottom, pair.other.sides.bottom, ptToPx) : 0);
    drawChartDataTable(
      ctx, pair ? wholeChart : primaryCategoryChart, dataTableLayout, px0, tableY, dataTableWidth, x + legLeftW, ptToPx,
    );
  }

  paintLegend();
  // The title of the first axis pair stands inside that of the second one.
  const pairTitle = (side: 'left' | 'right' | 'top' | 'bottom'): number =>
    pair && !pair.second ? axisPairTitlePx(pair.other.sides[side], ptToPx) : 0;
  drawAxisTitles(
    ctx, chart, x, y, w, h, px0, py0, pw, ph,
    (levelsFromEdge ? 0 : legLeftW) + pairTitle('left'), secondaryBottomBandH > 0
      ? y + h - primaryBottomBandEnd - (secondaryRuleLiftH > 0 ? secondaryBottomBandH - secondaryCatTitleBandH : 0)
      : legBottomH + pairTitle('bottom'),
    catTitlePx, valTitlePx, isH,
    valueLabelsTop ? y + titleH + legTopH + pairTitle('top')
      : classicAxisRight ? x + w - legRightW : undefined,
    axisTitles,
    categoryTitleRight ? x + w - legRightW - pairTitle('right')
      : bands.categoryTitleAbove
        ? layoutTopY - padT + titleH + legTopH + (secondaryAxisSide === 'top' ? secondaryCatTitleBandH : 0)
        : undefined,
  );
}

/** The base and end between which a bar places its label: a base outside the
 * plot moves to the edge where the bar enters, the end stays uncut (PowerPoint
 * control exports). A bar that does not enter the plot keeps both (inferred). */
function barLabelSpan(base: number, end: number, low: number, high: number): [number, number] {
  const enters = Math.max(base, end) > low && Math.min(base, end) < high;
  return [enters ? clamp(base, low, high) : base, end];
}

/** `c:showDLblsOverMax` 0 hides the label of a bar that has no part in the plot,
 * and one whose anchor (base, middle or end) lies beyond it. The value does not
 * decide: a 95 on an axis to 80 keeps a centred label (PowerPoint and Excel
 * control exports). */
function barLabelWithinAxis(
  [base, end]: readonly [number, number], position: string | null, low: number, high: number,
): boolean {
  const slack = 1e-6;
  if (Math.max(base, end) < low - slack || Math.min(base, end) > high + slack) return false;
  // A base on the edge with the end beyond it belongs to a bar outside.
  if (base <= low + slack ? end < low - slack : base >= high - slack && end > high + slack) return false;
  const anchor = position === 'inBase' ? base : position === 'ctr' ? (base + end) / 2 : end;
  return anchor >= low - slack && anchor <= high + slack;
}

/**
 * Draw a bar data label with the ECMA-376 §21.2.2.16 `dLblPos` semantics.
 *
 * For a vertical bar the coordinates describe the rectangle top-left + width +
 * height; for a horizontal bar they describe the bar's left-edge `bx`, top `by`,
 * length `barL`, and thickness `barW`. When `position` is "inBase" / "inEnd" /
 * "ctr" the label sits inside the bar; "outEnd" (default for clustered bars)
 * nudges the text just past the far edge. An explicit `color` overrides the
 * default dark label fill — Excel's workbook typically pairs "inBase" with a
 * white text color so labels stay readable against the bar fill.
 */
export function drawBarDataLabel(
  ctx: CanvasRenderingContext2D,
  text: ChartLabelSource,
  bx: number, by: number, barL: number, barW: number,
  orient: 'vertical' | 'horizontal',
  position: string | null,
  color: string | null,
  fontSizePx: number,
  layoutReferenceRect: DataLabelRect,
  manualLayout?: ChartDataLabelOverride['manualLayout'],
  negative = false,
  rich?: RichDataLabelOptions,
  legendKey?: DataLabelLegendKey,
  textStyle?: DataLabelTextStyle,
  ptToPx = 1,
  labelBox?: ChartLabelBox,
  shapeRotationDeg = 0,
  /** Base and end of the bar along the value axis ({@link barLabelSpan}). */
  uncut?: readonly [number, number],
  stacked = false,
  /** Not for ChartEx, whose labels in Office are not measured. */
  office = true,
): void {
  // The label stands where the uncut bar puts it, also beyond the plot, and only
  // the chart frame holds it, also across the bar: the label of a column that the
  // plot edge halves stands on that edge.
  const held = uncut?.every(Number.isFinite) ? uncut : undefined;
  const start = held ? Math.min(...held) : orient === 'vertical' ? by : bx;
  const length = held ? Math.abs(held[1] - held[0]) : barL;
  const rect = orient === 'vertical'
    ? { x: bx, y: start, w: barW, h: length }
    : { x: start, y: by, w: length, h: barW };
  if (held && length > 0.01) negative = orient === 'vertical' ? held[1] > held[0] : held[1] < held[0];
  drawBoundedDataLabelText(
    ctx,
    text,
    { kind: 'bar', rect, orientation: orient, negative, position: position ?? 'outEnd', office, stacked, held: held != null },
    layoutReferenceRect,
    fontSizePx,
    color ? `#${color}` : '#333',
    manualLayout,
    layoutReferenceRect,
    rich,
    legendKey,
    textStyle,
    ptToPx,
    labelBox,
    shapeRotationDeg,
  );
}

/** Draw value-axis error bars for a bar/column series. CT_ErrBars `errDir`
 * follows the numeric axis: Y for columns and X for horizontal bars. Deltas
 * have already been expanded by the shared parser (percentage/fixed/stdDev/
 * custom), so this layer only maps the authored geometry. */
function drawBarErrorBars(
  ctx: CanvasRenderingContext2D,
  s: ChartSeries,
  eb: NonNullable<ChartSeries['errBars']>[number],
  n: number,
  horizontal: boolean,
  categoryAt: (ci: number) => number,
  valueAt: (value: number) => number,
  plotted: (ci: number) => number,
  fallbackColor: string,
  ptToPx: number,
): void {
  if (eb.hidden === true || (eb.linePaintAuthored === true && eb.color == null)) return;
  if ((!horizontal && eb.dir === 'x') || (horizontal && eb.dir === 'y')) return;
  const drawPlus = eb.barType === 'plus' || eb.barType === 'both';
  const drawMinus = eb.barType === 'minus' || eb.barType === 'both';
  ctx.save();
  ctx.strokeStyle = eb.color ? `#${eb.color}` : fallbackColor;
  ctx.lineWidth = errorBarLineWidthPx(eb, ptToPx);
  ctx.setLineDash(dashPatternForPreset(eb.dash, ctx.lineWidth));
  const capHalf = errorBarCapHalfPx(ptToPx);
  for (let ci = 0; ci < n; ci++) {
    if (s.values[ci] == null) continue;
    const pv = plotted(ci);
    const category = categoryAt(ci);
    const origin = valueAt(pv);
    const drawSegment = (delta: number): void => {
      const endpoint = valueAt(pv + delta);
      ctx.beginPath();
      if (horizontal) {
        ctx.moveTo(origin, category); ctx.lineTo(endpoint, category);
      } else {
        ctx.moveTo(category, origin); ctx.lineTo(category, endpoint);
      }
      ctx.stroke();
      if (!eb.noEndCap) {
        ctx.save(); ctx.setLineDash([]); ctx.beginPath();
        if (horizontal) {
          ctx.moveTo(endpoint, category - capHalf); ctx.lineTo(endpoint, category + capHalf);
        } else {
          ctx.moveTo(category - capHalf, endpoint); ctx.lineTo(category + capHalf, endpoint);
        }
        ctx.stroke(); ctx.restore();
      }
    };
    if (drawPlus) { const value = eb.plus[ci]; if (value != null) drawSegment(value); }
    if (drawMinus) { const value = eb.minus[ci]; if (value != null) drawSegment(-value); }
  }
  ctx.restore();
}

/** Office keeps short numeric category labels on one line when its native
 * theme-font metrics fit the slot. A browser without that Office font may use
 * a slightly wider fallback and otherwise split `10` into `1` / `0`. Permit a
 * small metric-only overhang for numeric tokens; ordinary text still obeys the
 * exact measured slot and genuinely over-wide numbers continue to wrap. */
function numericCategoryMetricTolerance(label: ChartLabelText, fontPx: number): number {
  // The rule classifies the label as en-US writes it: a generated group
  // separator counts as `,` whatever symbol the host locale paints (fr-FR
  // `1 234` is the same number token as `1,234`). The decimal separator needs
  // no mapping: the rule accepts `.` and `,` alike. Width is still measured
  // on the painted text.
  let text = label.text;
  for (const at of label.heldBreaks) text = `${text.slice(0, at)},${text.slice(at + 1)}`;
  return /^[+-]?(?:\d+(?:[.,]\d*)?|[.,]\d+)%?$/.test(text)
    ? fontPx * 0.15
    : 0;
}

function categoryTickInwardExtentPx(
  mode: string | null | undefined,
  level: 'major' | 'minor',
  lineWidth: number,
  ptToPx: number,
  labelAscentPx: number | undefined,
): number {
  return axisTickOutwardExtentPx(mode === 'in' ? 'out' : mode === 'cross' ? 'cross' : null,
    level, lineWidth, ptToPx, labelAscentPx);
}

/** Expand the automatic plot inset only when the authored legend box is
 * outside the plot on its reserved side. Keep the automatic gap for the
 * axis bands between the legend and the plot. */
function manualHorizontalLegendPlotInset(
  chart: ChartModel,
  legend: MeasuredLegendLayout | null,
  side: 't' | 'b',
  x: number,
  y: number,
  w: number,
  h: number,
  automaticInset: number,
  /** Only with a secondary category band on this side: without one, a top
   *  legend keeps the long-standing rule that the plot clears the moved box
   *  wherever it was dragged. */
  gateByHalf: boolean,
): number {
  if (!legend?.office
    || legend.side !== side
    || chart.legendOverlay === true
    || chart.legendManualLayout == null) return automaticInset;
  const { box } = legend.office;
  const defaultBox = { ...box, x: x + box.x, y: y + box.y };
  const manualBox = resolveManualLayoutRect(
    chart.legendManualLayout,
    { x, y, w, h },
    defaultBox,
  );
  if (!manualBox) return automaticInset;
  // With a secondary category band on this side, a legend dragged to the
  // opposite half of the chart (Excel keeps legendPos and writes the new box)
  // no longer occupies the band, so it reserves only the automatic inset and
  // the band keeps the plot sized. Otherwise the plot clears the moved box,
  // however far into the chart it was dragged.
  const boxCentreY = manualBox.y + manualBox.h / 2;
  if (side === 'b') {
    if (gateByHalf && boxCentreY < y + h / 2) return automaticInset;
    const automaticGap = Math.max(0, defaultBox.y - (y + h - automaticInset));
    return Math.max(automaticInset, y + h - manualBox.y + automaticGap);
  }
  if (gateByHalf && boxCentreY > y + h / 2) return automaticInset;
  const automaticGap = Math.max(0, y + automaticInset - (defaultBox.y + defaultBox.h));
  return Math.max(
    automaticInset,
    manualBox.y + manualBox.h - y + automaticGap,
  );
}
