// Classic line chart family.
import { classicLineRunIndices, seriesPaintsSmoothedLine, smoothCurveExtent } from '../smooth-extent.js';
import type { ChartModel, ChartRect, ChartSeries } from '../../types/chart';

import { chartStyleEffectOwner, paintChartStyleEffects } from '../style-effects.js';

import {
  effectiveMarkerSymbol,
  hasVisiblePointMarkerOverride,
  markerFillColorFor,
  markerFillPaintFor,
  pointHasMarkerDetail,
} from '../marker-style.js';

import {
  AXIS_OUTER_TEXT_MARGIN_PT,
  computeChartFrame,
  catAxisLabelBandH,
  plotBottomPadPx,
  chartLegendBands,
  plotRightPad,
  chartAxisTitleBands,
  chartTextFontSizePx,
  chartManualOuterAxisInsets,
  categoryTickLabelGapPx,
  valueTickLabelGapPx,
} from '../layout.js';

import { axisLineWidthPx, resolveAxisLine, isCrossBetween } from '../axis-style.js';
import { chartFormatSections, formatCategoryLabel } from '../chart-number-format.js';
import { authoredExtraLinesHeight, axisLabelLineHeightPx, fillAuthoredText, measureAuthoredTextWidth } from '../chart-text-lines.js';

import { categoryLabelAnchorFraction, categoryLabelOffsetPx } from '../category-spacing.js';

import { effectiveDataLabelLabel } from '../data-label-content.js';

import { chartSeriesVariesByPoint } from '../effective-style.js';

import { paintPlotAreaFrame } from '../plot-area-frame.js';

import { chartColor, indexPointOverrides, applyClassicStyleLine, paintClassicVaryingLineSegments, chartExSeriesFormatIndex } from '../shared/palette.js';
import type { IndexedLinePoint } from '../shared/palette.js';
import { chartFontFamily, chartFontCss } from '../shared/fonts.js';
import { axisLabelAscentPx, drawAxisTitles, fitValueLabelWidths, moveOuterAxisInsets, valueAxisPlacement, plotTopMarginPx } from '../shared/axis.js';
import {
  chartDataTableSharesCategoryAxis, chartDataTableGap, chartDataTableCategoryWidth,
  chartHasDataTable, chartDataTableBaseHeight, chartDataTableHeaderWidth,
  measureChartDataTable, drawChartDataTable,
} from '../shared/data-table.js';
import { createDataLabelLegendKeyResolver, measuredLegendReserve, drawLegendForLayout } from '../shared/legend.js';
import { drawAxisTick, strokeAxisSegment, strokeValueGridlineH, valGridStroke, valMinorGridStroke, drawCatMajorGridlines, catGridStroke, catGridlineFractions, catAxisReversed, catTickFractions, drawValMajorGridlines, formatPrimaryValueAxisTick, displayUnitDivisor, planValueAxis, hasPlaceOnAxis, widenExtent, axisLabelPx, catLabelsVisible, catLabelRotationRad, drawRotatedCatLabel } from '../shared/axis.js';
import { drawSeriesTrendlines } from '../shared/trendline.js';
import { chartDateAxisPlan, dateLabelFraction, forEachErrorBarEndpoint, computeSecondaryAxis, formatSecondaryValueAxisTick, drawSecondaryValueGridlines, drawSecondaryValueAxis, secondaryAxisTitleBandW } from '../shared/secondary-axis.js';
import { measuredCartesianTitleBand, drawChartTitleForLayout } from '../shared/title.js';
import { dataLabelWithinAxis, drawDataLabelText, drawCategoryDataLabels } from '../shared/data-labels.js';
import { DATE_TICK_IS_NUMERIC, chartCategories, chartCategoriesNumeric, selectedCategoriesNumeric } from '../category-spacing.js';
import { categoryNumericAt } from '../derived-category-labels.js';
import { chartStyleRoleErrorBar } from '../shared/style-roles.js';
import { drawLineGroupDecorations, axisCrossingValue, categoryAxisCrossingValue, farAxisSides } from '../shared/line-decorations.js';
import { drawChartMarker, seriesHasResolvedMarkerDetail } from '../shared/markers.js';
import { appendCurve, leavesPlot, paintWithin } from '../shared/geometry.js';
import { drawCategoryErrorBars, withPercentErrorBars } from '../shared/error-bars.js';

// ═══════════════════════════════════════════════════════════════════════════
// Line chart
// ═══════════════════════════════════════════════════════════════════════════
export function renderLineChart(
  ctx: CanvasRenderingContext2D,
  chart: ChartModel,
  r: ChartRect,
  ptToPx: number,
  shapeRotationDeg = 0,
): void {
  chart = withPercentErrorBars(chart);
  const { x, y, w, h } = r;
  const cats = chartCategories(chart);
  const catsNumeric = chartCategoriesNumeric(chart);
  const n = cats.length; if (n === 0) return;
  const dataLabelLegendKey = createDataLabelLegendKeyResolver(chart, ptToPx);

  const legacyGrouping = chart.chartType === 'stackedLinePct'
    ? 'percentStacked' : chart.chartType === 'stackedLine' ? 'stacked' : 'standard';
  const lineGroups = chart.plotGroups?.filter(group => group.kind === 'line') ?? [{
    kind: 'line' as const,
    seriesStart: 0,
    seriesCount: chart.series.length,
    categoryAxis: 'primary' as const,
    valueAxis: 'primary' as const,
    seriesAxis: 'none' as const,
    grouping: legacyGrouping,
  }];
  const stackedBySeries = new Array<boolean>(chart.series.length).fill(false);
  const percentBySeries = new Array<boolean>(chart.series.length).fill(false);
  const secondaryBySeries = new Array<boolean>(chart.series.length).fill(false);
  const percentTotalsBySeries = new Array<number[] | null>(chart.series.length).fill(null);
  const plottedValues = chart.series.map(() => new Array<number>(n).fill(0));
  const allPercentByAxis = new Map<string, boolean>();
  for (const group of lineGroups) {
    const axis = group.valueAxis;
    allPercentByAxis.set(
      axis,
      (allPercentByAxis.get(axis) ?? true) && group.grouping === 'percentStacked',
    );
  }
  for (const group of lineGroups) {
    const grouping = group.grouping ?? 'standard';
    const stacked = grouping === 'stacked' || grouping === 'percentStacked';
    const pct = grouping === 'percentStacked';
    const members = chart.series.slice(group.seriesStart, group.seriesStart + group.seriesCount);
    const percentMultiplier = pct && allPercentByAxis.get(group.valueAxis) === true ? 100 : 1;
    const totals = pct
      ? cats.map((_, categoryIndex) => members.reduce(
          (sum, series) => sum + Math.abs(series.values[categoryIndex] ?? 0), 0,
        ) || 1)
      : null;
    // Raw sums, divided as a whole: a full percent stack is then exactly 100,
    // while summed shares can pass it by an ulp and move the axis one unit.
    const running = new Array<number>(n).fill(0);
    for (let offset = 0; offset < members.length; offset++) {
      const seriesIndex = group.seriesStart + offset;
      stackedBySeries[seriesIndex] = stacked;
      percentBySeries[seriesIndex] = pct;
      secondaryBySeries[seriesIndex] = group.valueAxis === 'secondary';
      percentTotalsBySeries[seriesIndex] = totals;
      for (let categoryIndex = 0; categoryIndex < n; categoryIndex++) {
        const raw = members[offset].values[categoryIndex] ?? 0;
        if (!stacked) {
          plottedValues[seriesIndex][categoryIndex] = raw;
          continue;
        }
        const sum = running[categoryIndex] += raw;
        plottedValues[seriesIndex][categoryIndex] = totals
          ? sum / totals[categoryIndex] * percentMultiplier : sum;
      }
    }
  }
  const plotted = (seriesIndex: number, categoryIndex: number): number =>
    plottedValues[seriesIndex]?.[categoryIndex] ?? 0;
  const primaryGroups = lineGroups.filter(group => group.valueAxis !== 'secondary');
  const axisIsPercent = primaryGroups.length > 0
    && primaryGroups.every(group => group.grouping === 'percentStacked');
  // How null cells are plotted (`<c:dispBlanksAs>`, §21.2.2.42). Default "gap"
  // preserves the historical line break (byte-stable). "zero" treats a null as
  // 0; "span" bridges the neighbours with a straight line (skip the null but
  // keep the run going). Only unstacked charts see nulls — a stacked sum already
  // reads null as 0 — so the value only steers the unstacked path below.
  const dispBlanks = chart.dispBlanksAs ?? 'gap';

  // Combo line charts may bind some series to a SECONDARY value axis drawn on
  // the right (ECMA-376 §21.2.2.* — a second `<c:valAx>` with axPos="r"). `sec`
  // is non-null only when the axis is declared AND at least one series opts in;
  // secondary series are then excluded from the PRIMARY scale and mapped through
  // the secondary one. Each group stacks on its own axis. When `sec` is null
  // every series stays on the primary axis.
  const secondaryGroups = lineGroups.filter(group => group.valueAxis === 'secondary');
  const secondaryAxisIsPercent = secondaryGroups.length > 0
    && secondaryGroups.every(group => group.grouping === 'percentStacked');
  const sec = chart.secondaryValAxis && chart.series.some(
    (series, index) => secondaryBySeries[index] || (
      chart.plotGroups == null && series.useSecondaryAxis === true
    ),
  )
    ? chart.secondaryValAxis
    : null;
  const seriesIndexByIdentity = new Map(chart.series.map((series, index) => [series, index]));
  const isSecondarySeries = (series: ChartSeries): boolean => {
    const index = seriesIndexByIdentity.get(series) ?? -1;
    return sec != null && (secondaryBySeries[index]
      || (chart.plotGroups == null && series.useSecondaryAxis === true));
  };

  // Resolve the primary extent before frame placement. An authored
  // `layoutTarget="outer"` rectangle includes the value-axis labels, so its
  // conversion to the inner plot rectangle needs the width of the formatted
  // tick labels. This is the same extent used again for the final scale below.
  let dataMin = Infinity; let dataMax = -Infinity;
  const isLogAxis = chart.valAxisLogBase != null && chart.valAxisLogBase >= 2;
  const includeInRange = (value: number): void => {
    if (!hasPlaceOnAxis(value, chart.valAxisLogBase, axisIsPercent)) return;
    dataMin = Math.min(dataMin, value); dataMax = Math.max(dataMax, value);
  };
  for (let ci = 0; ci < n; ci++) {
    for (let si = 0; si < chart.series.length; si++) {
      if (isSecondarySeries(chart.series[si])) continue;
      if (!stackedBySeries[si] && chart.series[si].values[ci] == null) continue;
      const v = plotted(si, ci);
      includeInRange(v);
    }
  }
  // A smoothed line's automatic axis covers the curve it draws (see
  // smoothCurveExtent), stacked series included. On a percentStacked axis the
  // curve and the error bars go to planValueAxis, which snaps them to the
  // percent unit.
  const smoothedCurveExtent = (si: number, logBase: number | null | undefined) => {
    const series = chart.series[si];
    if (!seriesPaintsSmoothedLine(chart, series, chartExSeriesFormatIndex(series, si))) {
      return null;
    }
    return smoothCurveExtent(
      classicLineRunIndices(series, n, dispBlanks, stackedBySeries[si])
        .map(run => run.map(ci => plotted(si, ci))),
      logBase,
    );
  };
  const percentExtent: [number, number] = [0, 0];
  for (let si = 0; si < chart.series.length; si++) {
    if (isSecondarySeries(chart.series[si])) continue;
    const curve = smoothedCurveExtent(si, chart.valAxisLogBase);
    if (!curve) continue;
    for (const value of curve) {
      if (axisIsPercent) widenExtent(percentExtent, value); else includeInRange(value);
    }
  }
  const secondaryCurveValues: number[] = [];
  for (let si = 0; si < chart.series.length; si++) {
    if (!isSecondarySeries(chart.series[si])) continue;
    const curve = smoothedCurveExtent(si, sec?.logBase);
    if (curve) secondaryCurveValues.push(...curve);
  }
  for (let si = 0; si < chart.series.length; si++) {
    const series = chart.series[si];
    if (isSecondarySeries(series)) continue;
    forEachErrorBarEndpoint(
      series,
      'y',
      index => series.values[index] == null ? null : plotted(si, index),
      value => {
        if (axisIsPercent && !isLogAxis) widenExtent(percentExtent, value); else includeInRange(value);
      },
    );
  }
  if (!isFinite(dataMin)) { dataMin = 0; dataMax = 1; }
  if (chart.valMin != null) dataMin = axisIsPercent ? chart.valMin * 100 : chart.valMin;
  else if (axisIsPercent && dataMin > 0 && !isLogAxis) dataMin = 0;
  if (chart.valMax != null) dataMax = axisIsPercent ? chart.valMax * 100 : chart.valMax;
  else if (axisIsPercent && dataMax < 0) dataMax = 0;

  // Shared frame bands. Title + category-label bands follow PowerPoint's chart
  // auto-layout (font-proportional, pinned to the demo slide-5 line-chart PDF);
  // see cartesianTitleBand / catAxisLabelBandH in layout.ts. The default 0.22
  // side-legend reserve is unchanged.
  let titleBand = measuredCartesianTitleBand(ctx, chart, w, h, ptToPx);
  let titleFontPx = titleBand.fontPx;
  let titleTopPad = titleBand.topPad;
  let titleH = titleBand.bandH;
  const leg = measuredLegendReserve(ctx, chart, w, h, ptToPx);
  const { legRightW, legLeftW, legTopH, legBottomH } = chartLegendBands(
    leg, chart.legendOverlay === true,
  );
  const catAxFontPx = axisLabelPx(chart.catAxisFontSizeHpt, h, ptToPx);
  const valAxFontPx = axisLabelPx(chart.valAxisFontSizeHpt, h, ptToPx);
  const catLabelAscentPx = axisLabelAscentPx(ctx, chart, 'cat', catAxFontPx);
  const valLabelAscentPx = axisLabelAscentPx(ctx, chart, 'val', valAxFontPx);
  // Axis-title bands use the real title font (XML @sz when set), independent of
  // the tick-label sizes above, so 18pt titles get a wide enough gutter.
  const axBands = chartAxisTitleBands(chart, w, h, ptToPx);
  const catTitlePx = axBands.catFontPx;
  const valTitlePx = axBands.valFontPx;
  const catTitleH = axBands.catBandH;
  const valTitleW = axBands.valBandW;
  const hasDataTable = chartHasDataTable(chart);
  const tableOwnsCategoryLabels = hasDataTable && chartDataTableSharesCategoryAxis(chart);
  let dataTableGap = chartDataTableGap(chart, catAxFontPx);
  const dataTableBaseH = chartDataTableBaseHeight(chart, ptToPx);
  const dataTableHeaderW = chartDataTableHeaderWidth(ctx, chart, ptToPx);

  // Vertical pads (independent of the right gutter) so an estimated plot height
  // is known before the secondary-axis scale + right-gutter measurement — the
  // same up-front ordering the bar renderer uses. The top adds half a value-axis
  // label so the topmost gridline label rides above the plot; the bottom reserves
  // PowerPoint's full category-label band (gap + line-height + margin).
  let padT = titleH + legTopH + valAxFontPx / 2 + 2;
  const topMargin = legTopH + plotTopMarginPx(ctx, chart, h, valAxFontPx, ptToPx);
  let padB = plotBottomPadPx(
    h, Math.max(padT, topMargin),
    hasDataTable ? 0 : catAxisLabelBandH(catAxFontPx, chart.catAxisLabelOffsetPercent),
    (hasDataTable ? dataTableBaseH + dataTableGap : 0) + catTitleH + legBottomH, ptToPx,
  );
  const phEst = h - Math.max(padT, topMargin) - padB;

  // Secondary value-axis scale (shared helper). Its axis is the vertical right
  // edge, so its length is the plot height. Null when there is no secondary axis.
  const secScale = computeSecondaryAxis(
    sec,
    chart.series,
    phEst / ptToPx,
    'y',
    secondaryAxisIsPercent,
    false,
    (_series, index) => secondaryBySeries[index]
      || (chart.plotGroups == null && chart.series[index].useSecondaryAxis === true),
    (series, pointIndex, seriesIndex) => !stackedBySeries[seriesIndex]
      && series.values[pointIndex] == null
      ? null : plotted(seriesIndex, pointIndex),
    secondaryCurveValues,
  );
  // Right-edge gutter for the secondary tick labels + rotated title. Measured
  // with the SAME font/format the axis is drawn with so the reserve matches the
  // painted labels (mirrors the bar renderer). Zero when there is no secondary
  // axis, so `pad.r` is unchanged on the common single-axis path.
  const secTickFontPx = Math.max(8, Math.min(11, h / 20));
  const secFontPx = chartTextFontSizePx(sec?.fontSizeHpt, ptToPx) ?? secTickFontPx;
  let secLabelTextW = 0;
  if (sec && secScale && !sec.hidden) {
    const prevFont = ctx.font;
    ctx.font = chartFontCss(
      secFontPx,
      chartFontFamily(chart, sec.fontFace, 'minor'),
      false,
      sec.fontItalic ?? false,
    );
    let wmax = 0;
    for (const value of secScale.majorLines) {
      wmax = Math.max(wmax, measureAuthoredTextWidth(ctx, formatSecondaryValueAxisTick(chart, sec, value, secondaryAxisIsPercent)));
    }
    secLabelTextW = wmax;
    ctx.font = prevFont;
  }
  const secTitleBandW = sec && sec.title
    ? secondaryAxisTitleBandW(sec, ptToPx)
    : 0;

  // Fixed gutter terms (2.2 x label font + 10 px, 5 % right): library policy,
  // see ChartPad in layout.ts.
  let titleLeftBandW = legLeftW + Math.max(
    valAxFontPx * 2.2 + 10 + valTitleW,
    dataTableHeaderW,
  );
  const secLabelGapW = sec && secScale && !sec.hidden ? 18 : 0;
  let secLabelBandW = secLabelGapW > 0 ? secLabelTextW + secLabelGapW : 0;
  // Set only by the overflow fallback below; labels are then elided to it.
  let secLabelMaxW: number | undefined;
  let titleRightBandW = legRightW + plotRightPad(leg, chart.legendOverlay === true, w * 0.05) + secLabelBandW + secTitleBandW;

  const provisionalPlan = planValueAxis(
    chart, dataMin, dataMax, phEst / ptToPx, axisIsPercent, 'vertical', percentExtent,
  );
  const valueAxis = valueAxisPlacement(chart, n);
  const valueRight = valueAxis.labels === 1;
  const categorySides = farAxisSides(
    provisionalPlan, provisionalPlan.frac,
    chart.catAxisCrossesAt, chart.catAxisCrosses, chart.catAxisTickLabelPos,
  );
  // Rotated labels keep hanging from their anchor.
  const categoryLabelsAbove = categorySides.labels && !chart.catAxisHidden
    && !tableOwnsCategoryLabels && catLabelRotationRad(chart) === 0;
  const categoryTopBandH = categoryLabelsAbove
    ? catAxisLabelBandH(catAxFontPx, chart.catAxisLabelOffsetPercent) : 0;
  padT += categoryTopBandH;
  if (categoryLabelsAbove && !hasDataTable) padB = h * 0.04 + catTitleH + legBottomH;
  let primaryLabelWidth = 0;
  if (
    !chart.valAxisHidden
    && chart.valAxisTickLabelPos !== 'none'
    && (chart.chartexParetoSortDescending != null || valueRight
      || (chart.plotAreaManualLayout != null
        && chart.plotAreaManualLayout.layoutTarget !== 'inner'))
  ) {
    const previousFont = ctx.font;
    ctx.font = chartFontCss(
      valAxFontPx,
      chartFontFamily(chart, chart.valAxisFontFace, 'minor'),
      chart.valAxisFontBold ?? false,
      chart.valAxisFontItalic ?? false,
    );
    for (const value of provisionalPlan.majorLines) {
      primaryLabelWidth = Math.max(
        primaryLabelWidth,
        measureAuthoredTextWidth(ctx, formatPrimaryValueAxisTick(chart, value, axisIsPercent)),
      );
    }
    ctx.font = previousFont;
  }
  // Standalone ChartEx Pareto has a percentage axis at the chart edge. A
  // measured 100% tick needs more width than the ordinary line-axis estimate.
  if (chart.chartexParetoSortDescending != null) {
    titleLeftBandW = Math.max(titleLeftBandW,
      legLeftW + primaryLabelWidth + 10 + valTitleW);
  }
  if (valueRight) {
    titleLeftBandW = legLeftW + Math.max(w * 0.05, dataTableHeaderW);
    titleRightBandW = legRightW + w * 0.02
      + Math.max(valAxFontPx * 2.2, primaryLabelWidth) + 10 + valTitleW;
  }
  // Value tick labels with authored breaks (a number format containing a line
  // feed) are centred on their ticks, so the top label rises half its extra
  // lines above the single-line half-label reserve. Exactly 0 without breaks.
  const valueLabelTopExtraH = Math.max(
    chart.valAxisHidden || chart.valAxisTickLabelPos === 'none'
      ? 0
      : authoredExtraLinesHeight(
        provisionalPlan.majorLines.map(value => formatPrimaryValueAxisTick(chart, value, axisIsPercent)),
        axisLabelLineHeightPx(valAxFontPx),
      ),
    sec && secScale && !sec.hidden && sec.tickLabelPos !== 'none'
      ? authoredExtraLinesHeight(
        secScale.majorLines.map(value => formatSecondaryValueAxisTick(chart, sec, value, secondaryAxisIsPercent)),
        axisLabelLineHeightPx(secFontPx),
      )
      : 0,
  ) / 2;
  padT += valueLabelTopExtraH;
  // Pad based on actual label metrics rather than magic percents so an explicit
  // <c:txPr sz="1000"> (10pt) correctly compresses the plot area.
  const pad = {
    t: Math.max(padT, topMargin + valueLabelTopExtraH),
    r: titleRightBandW,
    b: padB,
    l: titleLeftBandW,
  };

  const manualOuterInsets = chartManualOuterAxisInsets({
    valAxisHidden: chart.valAxisHidden,
    catAxisHidden: chart.catAxisHidden,
    valLabelWidth: primaryLabelWidth,
    valLabelFontPx: valAxFontPx,
    catLabelFontPx: catAxFontPx,
    valLabelGapPx: chart.valAxisFontSizeHpt != null
      ? valueTickLabelGapPx(valAxFontPx)
      : 6,
    catLabelGapPx: chart.catAxisFontSizeHpt != null
      ? categoryLabelOffsetPx(
        categoryTickLabelGapPx(catAxFontPx),
        chart.catAxisLabelOffsetPercent,
      )
      : categoryLabelOffsetPx(5, chart.catAxisLabelOffsetPercent),
    outerTextMarginPx: AXIS_OUTER_TEXT_MARGIN_PT * ptToPx,
    valTitleBandW: valTitleW,
    catTitleBandH: catTitleH,
    secondaryBandW: secLabelBandW + secTitleBandW,
    valLabelExtraTopPx: valueLabelTopExtraH,
  });
  moveOuterAxisInsets(manualOuterInsets, valueRight, categoryLabelsAbove, catTitleH);

  let lineFrame = computeChartFrame(chart, x, y, w, h, ptToPx, {
    titleBand,
    legendReserve: leg,
    pad,
    honorPlotAreaManualLayout: true,
    manualOuterInsets,
  });
  // Overflow fallback (see `fitValueLabelWidths`): when the measured secondary
  // tick labels leave no plot, or primary labels at the right take more width
  // than the plot. The band enters the right pad and an outer-layout inset
  // linearly, so without label text the plot would be `pw + rightLabelW` wide.
  // Primary labels keep at least the band they have at the left.
  let valLabelMaxW: number | undefined;
  const rightLabelW = valueRight ? primaryLabelWidth : secLabelTextW;
  const minLabelW = valueRight ? valAxFontPx * 2.2 : 0;
  if (rightLabelW > minLabelW && (valueRight
    ? rightLabelW > lineFrame.plotRect.pw && chart.plotAreaManualLayout?.layoutTarget !== 'inner'
    : lineFrame.plotRect.pw <= 0)) {
    const [fittedW] = fitValueLabelWidths([rightLabelW], lineFrame.plotRect.pw + rightLabelW);
    const labelMaxW = Math.max(minLabelW, fittedW);
    const narrowedW = rightLabelW - labelMaxW;
    if (valueRight) valLabelMaxW = labelMaxW;
    else {
      secLabelMaxW = labelMaxW;
      secLabelBandW -= narrowedW;
    }
    pad.r -= narrowedW;
    if (manualOuterInsets.r > 0) manualOuterInsets.r -= narrowedW;
    lineFrame = computeChartFrame(chart, x, y, w, h, ptToPx, {
      titleBand,
      legendReserve: leg,
      pad,
      honorPlotAreaManualLayout: true,
      manualOuterInsets,
    });
  }
  // The automatic title box follows the inner plot width. Resolve that width
  // from the same frame that owns the axis/legend gutters, then run one stable
  // vertical-layout pass if wrapping adds title lines.
  const plotWidthTitleBand = measuredCartesianTitleBand(
    ctx,
    chart,
    lineFrame.plotRect.pw,
    h,
    ptToPx,
  );
  if (Math.abs(plotWidthTitleBand.bandH - titleBand.bandH) > 0.01) {
    titleBand = plotWidthTitleBand;
    titleFontPx = titleBand.fontPx;
    titleTopPad = titleBand.topPad;
    titleH = titleBand.bandH;
    padT = titleH + legTopH + valAxFontPx / 2 + 2 + valueLabelTopExtraH + categoryTopBandH;
    pad.t = Math.max(padT, topMargin + valueLabelTopExtraH);
    lineFrame = computeChartFrame(chart, x, y, w, h, ptToPx, {
      titleBand,
      legendReserve: leg,
      pad,
      honorPlotAreaManualLayout: true,
      manualOuterInsets,
    });
  }
  const { px0, pw } = lineFrame.plotRect;
  let { py0, ph } = lineFrame.plotRect;
  drawChartTitleForLayout(
    ctx, chart,
    chart.titleManualLayout || !chart.titleRichRuns?.length ? x : px0, y,
    chart.titleManualLayout || !chart.titleRichRuns?.length ? w : pw, h,
    y + titleTopPad, titleFontPx,
  );
  if (pw <= 0 || ph <= 0) {
    drawLegendForLayout(ctx, chart, leg, x, y, w, h, px0, py0, pw, ph, titleH + 2, ptToPx);
    return;
  }

  const dataTableWidth = chartDataTableCategoryWidth(chart, pw, secLabelBandW + secTitleBandW);
  const dataTableLayout = hasDataTable
    ? measureChartDataTable(ctx, chart, dataTableWidth / n, ptToPx)
    : null;
  if (dataTableLayout && dataTableLayout.totalHeight > dataTableBaseH) {
    ph = Math.max(1, ph - (dataTableLayout.totalHeight - dataTableBaseH));
  }
  const dateAxisPlan = chartDateAxisPlan(
    chart, cats, undefined, dateLabelFraction(ctx, chart, cats, catAxFontPx, pw),
  );
  const catLabelRotation = catLabelRotationRad(chart);
  // Category labels as painted below (authored tickLblSkip interval, date-axis
  // ticks formatted by the axis numFmt).
  const categoryLabelInterval = Math.max(1, Math.floor(chart.catAxisTickLabelSkip ?? 1));
  const categoryLabelTexts = (): string[] => dateAxisPlan
    ? dateAxisPlan.majorTicks.map(tick =>
      formatCategoryLabel(String(tick.serial), chart.catAxisFormatCode, chart.date1904, chartFormatSections(chart, 'catAxisFormat'), DATE_TICK_IS_NUMERIC, chart.regionalFormat))
    : Array.from({ length: Math.ceil(n / categoryLabelInterval) }, (_, index) =>
      formatCategoryLabel((cats[index * categoryLabelInterval] ?? '').toString(), chart.catAxisFormatCode, chart.date1904, chartFormatSections(chart, 'catAxisFormat'), categoryNumericAt(cats, catsNumeric, index * categoryLabelInterval), chart.regionalFormat));
  // Authored breaks in a category label stack extra lines below the first;
  // an automatic/outer layout lifts the plot bottom by them, as the column
  // family does for its wrapped labels. An authored inner rectangle already
  // leaves its own label band. Exactly 0 without breaks.
  // Labels above the plot lower its top instead. Rotated labels at the top
  // edge hang into the plot and need no band.
  const categoryLabelsNextTo = (chart.catAxisTickLabelPos ?? 'nextTo') === 'nextTo';
  if (!chart.catAxisHidden && !tableOwnsCategoryLabels && catLabelsVisible(chart)
    && (categoryLabelsAbove || categoryLabelsNextTo || !categorySides.labels)) {
    const manualInner = chart.plotAreaManualLayout?.layoutTarget === 'inner' &&
      chart.plotAreaManualLayout.w != null && chart.plotAreaManualLayout.h != null;
    const categoryLabelExtraH = authoredExtraLinesHeight(
      categoryLabelTexts(),
      axisLabelLineHeightPx(catAxFontPx),
      catLabelRotation,
    );
    if (hasDataTable && !categoryLabelsAbove) dataTableGap += categoryLabelExtraH;
    if (!manualInner && categoryLabelExtraH > 0) {
      ph = Math.max(1, ph - categoryLabelExtraH);
      if (categoryLabelsAbove) py0 += categoryLabelExtraH;
    }
  }

  paintPlotAreaFrame(ctx, chart, px0, py0, pw, ph, ptToPx, shapeRotationDeg);

  // Value axis is vertical → its length is the plot height (axis-length-aware
  // auto major unit, same model as the bar/column renderer). `planValueAxis`
  // folds in the CH6 major unit / logBase / orientation; with none set it is
  // byte-identical to the old `valueAxisScale` + linear `toY`.
  const plan = planValueAxis(
    chart, dataMin, dataMax, ph / ptToPx, axisIsPercent, 'vertical', percentExtent,
  );
  if (plan.max - plan.min === 0) return;

  const toY = (v: number) => py0 + ph - plan.frac(v) * ph;
  // Secondary series map through their own scale; `secScale` is null on the
  // common single-axis path so `yMapFor` always returns the primary `toY`.
  const toYSecondary = secScale ? secScale.makeToY(py0, ph) : toY;
  const yMapFor = (s: ChartSeries): ((v: number) => number) =>
    isSecondarySeries(s) ? toYSecondary : toY;
  const primaryCategoryAxisY = toY(
    categoryAxisCrossingValue(chart, plan.min, plan.max, axisIsPercent),
  );
  const secondaryCategoryAxisY = sec && secScale
    ? toYSecondary(axisCrossingValue(
      chart.secondaryCatAxis?.crossesAt,
      chart.secondaryCatAxis?.crosses,
      secScale.min,
      secScale.max,
    ))
    : primaryCategoryAxisY;
  const categoryAxisYFor = (series: ChartSeries): number =>
    isSecondarySeries(series) ? secondaryCategoryAxisY : primaryCategoryAxisY;
  const primaryCatLine = resolveAxisLine(chart.catAxisLineColor, chart.catAxisLineWidthEmu, ptToPx);
  const primaryValLine = resolveAxisLine(chart.valAxisLineColor, chart.valAxisLineWidthEmu, ptToPx);
  const primaryCatTickColor = chart.catAxisLineColor != null ? primaryCatLine.color : undefined;
  const primaryCatTickWidth = chart.catAxisLineWidthEmu != null ? primaryCatLine.width : undefined;
  const primaryValTickColor = chart.valAxisLineColor != null ? primaryValLine.color : undefined;
  const primaryValTickWidth = chart.valAxisLineWidthEmu != null ? primaryValLine.width : undefined;
  // crossBetween="between" (default) insets the first/last category by half a
  // step so points aren't flush against the axes. "midCat" anchors them.
  // A `maxMin` category orientation (§21.2.2.130) mirrors the index left↔right.
  const between = isCrossBetween(chart);
  const catRev = catAxisReversed(chart);
  const toX = dateAxisPlan
    ? (i0: number) => px0 + dateAxisPlan.positions[i0]! * pw
    : between
      ? (i0: number) => { const i = catRev ? n - 1 - i0 : i0; return px0 + ((i + 0.5) / n) * pw; }
      : (i0: number) => { const i = catRev ? n - 1 - i0 : i0; return px0 + (n === 1 ? pw / 2 : (i / (n - 1)) * pw); };

  const valueAxisX = px0 + valueAxis.axis * pw;
  const valueAxisRight = valueAxis.axis === 1;
  if (!chart.valAxisHidden) {
    ctx.font = chartFontCss(
      valAxFontPx,
      chartFontFamily(chart, chart.valAxisFontFace, 'minor'),
      chart.valAxisFontBold ?? false,
      chart.valAxisFontItalic ?? false,
    );
    ctx.textBaseline = 'middle';
    // Resolved gridline stroke (`<c:majorGridlines><c:spPr><a:ln>` or default).
    const grid = valGridStroke(chart, ptToPx);
    const minorGrid = valMinorGridStroke(chart, ptToPx);
    // Minor gridlines first (under the majors), then major gridlines + ticks +
    // labels. Minor lines are only populated when the file declares them.
    for (const v of plan.minorLines) strokeValueGridlineH(ctx, px0, pw, toY(v), false, minorGrid);
    const drawMajorGrid = drawValMajorGridlines(chart);
    const drawLabels = chart.valAxisTickLabelPos !== 'none';
    for (const v of plan.majorLines) {
      const gy = toY(v);
      if (drawMajorGrid) strokeValueGridlineH(ctx, px0, pw, gy, v === 0, grid);
      drawAxisTick(ctx, chart.valAxisMajorTickMark, 'val', valueAxisX, gy, primaryValTickColor, primaryValTickWidth, valueAxisRight, chart.valAxisLineHidden, 'major', ptToPx, chart.valAxisLineDash, valLabelAscentPx);
      if (drawLabels) {
        ctx.fillStyle = chart.valAxisFontColor ? `#${chart.valAxisFontColor}` : '#555';
        ctx.textAlign = valueAxis.labelsFar ? 'left' : 'right';
        const gap = chart.valAxisFontSizeHpt != null
          ? valueTickLabelGapPx(valAxFontPx)
          : 6;
        fillAuthoredText(
          ctx, formatPrimaryValueAxisTick(chart, v, axisIsPercent),
          px0 + valueAxis.labels * pw + (valueAxis.labelsFar ? gap : -gap), gy,
          axisLabelLineHeightPx(valAxFontPx), valLabelMaxW,
        );
      }
    }
    if (chart.valAxisMinorTickMark && chart.valAxisMinorTickMark !== 'none') {
      for (const value of plan.minorTicks) {
        drawAxisTick(ctx, chart.valAxisMinorTickMark, 'val', valueAxisX, toY(value), primaryValTickColor, primaryValTickWidth, valueAxisRight, chart.valAxisLineHidden, 'minor', ptToPx, chart.valAxisLineDash, valLabelAscentPx);
      }
    }
  }


  if (sec && secScale) {
    drawSecondaryValueGridlines(ctx, sec, secScale, toYSecondary, px0, pw, ptToPx);
  }

  // Category-axis MAJOR gridlines (`<c:catAx><c:majorGridlines>`, §21.2.2.100):
  // vertical lines at the category ticks across the plot height. Off by default
  // (byte-stable). Shared placement with the bar renderer via
  // `categoryGridlineFractions`.
  if (!chart.catAxisHidden && drawCatMajorGridlines(chart)) {
    const cg = catGridStroke(chart, ptToPx);
    ctx.strokeStyle = cg.color;
    ctx.lineWidth = cg.width;
    const previousDash = cg.dash.length > 0 && ctx.getLineDash ? ctx.getLineDash() : [];
    if (cg.dash.length > 0) ctx.setLineDash(cg.dash);
    const fractions = dateAxisPlan
      ? dateAxisPlan.majorTicks.map(tick => tick.fraction)
      : catGridlineFractions(chart, n);
    for (const frac of fractions) {
      const gx = px0 + frac * pw;
      ctx.beginPath(); ctx.moveTo(gx, py0); ctx.lineTo(gx, py0 + ph); ctx.stroke();
    }
    if (cg.dash.length > 0) ctx.setLineDash(previousDash);
  }

  // Axis lines: bottom (category) + left (value). Both default to visible
  // unless hidden explicitly. Office treats `<c:spPr><a:ln><a:noFill>` as
  // suppressing the rule and tick marks while retaining labels/gridlines.
  if (!chart.catAxisHidden && !chart.catAxisLineHidden) {
    strokeAxisSegment(
      ctx, px0, primaryCategoryAxisY, px0 + pw, primaryCategoryAxisY,
      primaryCatLine.color, primaryCatLine.width, chart.catAxisLineDash,
    );
  }
  if (!chart.valAxisHidden && !chart.valAxisLineHidden) {
    strokeAxisSegment(
      ctx, valueAxisX, py0, valueAxisX, py0 + ph,
      primaryValLine.color, primaryValLine.width, chart.valAxisLineDash,
    );
  }

  // CT_LineChart owns drop lines, high-low lines, and up/down bars at the
  // group level (ECMA-376 §21.2.2 EG_LineChartShared / CT_LineChart). Paint
  // this background geometry before the series so authored lines and markers
  // remain on top, as in Office. Group provenance prevents a second line group
  // in a combo chart from inheriting the first group's decorations.
  const decorationSlotWidth = dateAxisPlan
    ? (dateAxisPlan.categoryBandFractions[0] ?? 0) * pw
    : between ? pw / n : n > 1 ? pw / (n - 1) : pw;
  const lineSeriesIndex = new Map(
    chart.series.map((series, seriesIndex) => [series, seriesIndex]),
  );
  paintWithin(ctx, { x, y: py0, w, h: ph }, () => drawLineGroupDecorations(
    ctx, chart, n, toX, yMapFor,
    categoryAxisYFor,
    (series, index) => {
      const seriesIndex = lineSeriesIndex.get(series);
      return seriesIndex != null ? plotted(seriesIndex, index) : null;
    },
    decorationSlotWidth, ptToPx, shapeRotationDeg, 'background',
  ));

  // Line width and marker size come from OOXML in points (<a:ln w=EMU> /
  // <c:marker><c:size val=pt>). Omitted series strokes keep the PowerPoint
  // defaults (2.25pt line, 5pt marker diameter) scaled to the viewport.
  const lineWidthPx = Math.max(1, 2.25 * ptToPx);
  const markerR = Math.max(2, 2.5 * ptToPx);
  const dataLabelPx = axisLabelPx(chart.dataLabelFontSizeHpt, h, ptToPx);
  // Data labels are a chart-wide foreground layer. Painting them inside the
  // per-series loop lets a later series line (or trendline) cross labels that
  // belong to an earlier series. Excel keeps every series label above all
  // series geometry, so collect the label painters and flush them only after
  // every line, error bar, marker, and trendline has been painted.
  const deferredDataLabels: Array<() => void> = [];
  const lineBounds = { x: px0, y: py0, w: pw, h: ph };
  const valueRows = { x, y: py0, w, h: ph };
  for (let si = 0; si < chart.series.length; si++) {
    const s = chart.series[si];
    const seriesStacked = stackedBySeries[si];
    const seriesPercentTotals = percentTotalsBySeries[si];
    const pointOverrides = indexPointOverrides(s.dataPointOverrides);
    const color = chartColor(si, s);
    const styleIndex = chartExSeriesFormatIndex(s, si);
    // Secondary series ride their own vertical scale; primary series (and every
    // series when there is no secondary axis) map through the primary `toY`.
    const yOf = yMapFor(s);
    const smooth = s.smooth === true;
    const runs: IndexedLinePoint[][] = classicLineRunIndices(s, n, dispBlanks, seriesStacked)
      .map(run => run.map(ci => ({ x: toX(ci), y: yOf(plotted(si, ci)), index: ci })));
    if (chartSeriesVariesByPoint(chart, si)) {
      paintWithin(ctx, valueRows, () => paintClassicVaryingLineSegments(
        ctx, chart, s, runs, smooth, false, color, lineWidthPx,
        ptToPx, lineBounds, shapeRotationDeg,
      ));
    } else {
      const paintSeriesLine = (target: CanvasRenderingContext2D): void => {
        if (!applyClassicStyleLine(
          target, chart, 'dataPointLine', s, undefined, styleIndex, color,
          lineWidthPx, ptToPx, lineBounds, shapeRotationDeg,
        )) return;
        paintWithin(target, valueRows, () => {
          target.beginPath();
          for (const points of runs) {
            if (points.length === 0) continue;
            target.moveTo(points[0].x, points[0].y);
            appendCurve(target, points, smooth);
          }
          target.stroke();
        });
      };
      paintChartStyleEffects(
        ctx,
        chartStyleEffectOwner(s.chartexStyle),
        chart.chartStyleRoles?.dataPointLine,
        styleIndex,
        lineBounds,
        ptToPx,
        paintSeriesLine,
      );
    }

    // Error bars (`<c:errBars>`, §21.2.2.20) — drawn under the markers so the
    // dots overlay the bar tips. Only fires for series that carry them.
    const plottedOf = (ci: number): number => plotted(si, ci);
    for (const eb of s.errBars ?? []) {
      paintWithin(ctx, valueRows, () => drawCategoryErrorBars(
        ctx, s, chartStyleRoleErrorBar(chart, eb), n, toX, yOf, plottedOf, color, ptToPx,
      ));
    }

    ctx.fillStyle = color;
    // ECMA-376 §21.2.2.32 — when the series resolves to no marker, skip the
    // data-point dots but keep data labels. Markers / labels pin to the plotted
    // (cumulative) value so they ride the stacked line, not the raw datum.
    const seriesMarkersVisible = s.showMarker !== false && s.markerSymbol !== 'none';
    const drawMarkers = seriesMarkersVisible || hasVisiblePointMarkerOverride(s);
    // Series carrying explicit `<c:marker>` detail route through drawMarker
    // (symbol/size/fill/line + per-point `<c:dPt>` overrides). Series without
    // any detail keep the historical fixed-circle fast path unchanged
    // (byte-stable). `markerSymbol: "none"` is caught by the showMarker gate.
    const hasMarkerDetail = seriesHasResolvedMarkerDetail(chart, s, si);
    // Per-point / series-level data labels (`<c:dLbl idx>` / `<c:dLbls>`) take
    // precedence over the family's simple `showDataLabels` value dump. Merely
    // decide the route here; painting is deferred until all series geometry is
    // complete so labels remain the chart-wide foreground layer.
    const perPointLabels = (s.dataLabelOverrides?.length ?? 0) > 0 || s.seriesDataLabels != null;
    if (perPointLabels) {
      deferredDataLabels.push(() => {
        drawCategoryDataLabels(
          ctx, s, cats, n, toX, yOf, plottedOf, ph, ptToPx, chart.date1904 ?? false,
          // Mirror the marker loop's gate just below: stacked series never see a
          // plotted null (a stacked sum already reads null as 0), and unstacked
          // "zero" mode plots the null at 0 — both cases get a label too.
          seriesStacked || dispBlanks === 'zero',
          chartFontFamily(chart, chart.dataLabelFontFace, 'minor'),
          // §21.2.2.48 `<c:dLblPos>` precedence: per-point/series positions win,
          // else the chart-level position, else the line-chart default `'r'`.
          chart.dataLabelPosition ?? 'r',
          { x, y, w, h },
          { x, y, w, h },
          percentBySeries[si] && seriesPercentTotals
            ? ci => (s.values[ci] ?? 0) / seriesPercentTotals[ci]
            : undefined,
          ci => {
            if (!drawMarkers) return 0;
            const dpt = pointOverrides.get(ci);
            if (!hasMarkerDetail && !pointHasMarkerDetail(dpt)) return markerR;
            const symbol = effectiveMarkerSymbol(s, dpt, 'circle', seriesMarkersVisible);
            if (symbol === 'none') return 0;
            return ((dpt?.markerSize ?? s.markerSize ?? 5) / 2) * ptToPx;
          },
          face => chartFontFamily(chart, face, 'minor'),
          isSecondarySeries(s) ? sec?.displayUnits : chart.valAxisDisplayUnits,
          ci => dataLabelLegendKey(si, ci),
          value => dataLabelWithinAxis(
            chart, value,
            isSecondarySeries(s) && secScale ? secScale : plan,
          ),
          shapeRotationDeg,
          selectedCategoriesNumeric(chart, cats, catsNumeric, s),
          chart.regionalFormat,
        );
      });
    }
    for (let ci = 0; ci < n; ci++) {
      if (s.sourceHidden?.[ci] === true) continue;
      // A null point gets a marker/label only in "zero" mode (plotted at 0);
      // "gap"/"span" leave the hole empty.
      if (!seriesStacked && s.values[ci] == null && dispBlanks !== 'zero') continue;
      const pv = plotted(si, ci);
      if (drawMarkers && !leavesPlot(yOf(pv), py0, ph)) {
        const dpt = pointOverrides.get(ci);
        if (hasMarkerDetail || pointHasMarkerDetail(dpt)) {
          const symbol = effectiveMarkerSymbol(s, dpt, 'circle', seriesMarkersVisible);
          if (symbol !== 'none') {
            const sizePt = dpt?.markerSize ?? s.markerSize ?? 5;
            const fill = markerFillColorFor(s, dpt, ci, color);
            const line = dpt?.markerLine ?? s.markerLine ?? null;
            const lineWidthEmu = dpt?.markerLineWidthEmu ?? s.markerLineWidthEmu;
            drawChartMarker(
              ctx, chart, s, dpt, ci, toX(ci), yOf(pv), symbol, sizePt, fill, line, ptToPx,
              lineWidthEmu != null ? axisLineWidthPx(lineWidthEmu, ptToPx) : undefined,
              markerFillPaintFor(s, dpt, ci), shapeRotationDeg,
            );
          }
        } else {
          ctx.beginPath(); ctx.arc(toX(ci), yOf(pv), markerR, 0, Math.PI * 2); ctx.fill();
        }
      }
    }

    if (chart.showDataLabels && !perPointLabels) {
      deferredDataLabels.push(() => {
        for (let ci = 0; ci < n; ci++) {
          if (s.sourceHidden?.[ci] === true) continue;
          if (!seriesStacked && s.values[ci] == null && dispBlanks !== 'zero') continue;
          const pv = plotted(si, ci);
          // §21.2.2.48 `<c:dLblPos>`: the family-level value dump honors the
          // chart-level position (else the line default `'r'`). The marker gap
          // stays directional while the whole label layer is painted last.
          const labelText = effectiveDataLabelLabel({
            regionalFormat: chart.regionalFormat,
            showValue: true,
            sourceValue: s.values[ci] ?? 0,
            valueDivisor: displayUnitDivisor(
              isSecondarySeries(s) ? sec?.displayUnits : chart.valAxisDisplayUnits,
            ),
            formatCode: chart.dataLabelFormatCode ?? s.valFormatCode ?? null,
            date1904: chart.date1904,
          });
          drawDataLabelText(
            ctx, toX(ci), yOf(pv), labelText,
            chart.dataLabelPosition ?? 'r', dataLabelPx,
            chart.dataLabelFontColor ?? undefined, chart.dataLabelFontBold ?? false,
            chartFontFamily(chart, chart.dataLabelFontFace, 'minor'),
            drawMarkers ? markerR + 1 : 2,
            { x, y, w, h },
          );
        }
      });
    }

    // Trendlines (`<c:trendline>`, §21.2.2.211) over this series' points —
    // drawn on top of the line/markers, dashed, in the series color unless the
    // trendline declares its own `<a:ln>`.
    drawSeriesTrendlines(
      ctx, s, color, toX, yOf, ptToPx, undefined,
      {
        chart, chartRect: r, plotRect: { x: px0, y: py0, w: pw, h: ph },
        shapeRotationDeg,
      },
    );
  }

  paintWithin(ctx, { x, y: py0, w, h: ph }, () => drawLineGroupDecorations(
    ctx, chart, n, toX, yMapFor,
    categoryAxisYFor,
    (series, index) => {
      const seriesIndex = lineSeriesIndex.get(series);
      return seriesIndex != null ? plotted(seriesIndex, index) : null;
    },
    decorationSlotWidth, ptToPx, shapeRotationDeg, 'foreground',
  ));

  for (const drawLabels of deferredDataLabels) drawLabels();

  if (!chart.catAxisHidden) {
    const catLabelColor = chart.catAxisFontColor ? `#${chart.catAxisFontColor}` : '#555';
    ctx.fillStyle = catLabelColor; ctx.textAlign = 'center'; ctx.textBaseline = 'top';
    ctx.font = chartFontCss(
      catAxFontPx,
      chartFontFamily(chart, chart.catAxisFontFace, 'minor'),
      chart.catAxisFontBold ?? false,
      chart.catAxisFontItalic ?? false,
    );
    // Tick marks and labels have independent authored skip intervals
    // (§21.2.2.205/§21.2.2.206). When tickLblSkip is absent every non-empty
    // cached category is paintable; sparse caches deliberately use blank
    // indices to author intervals such as every second year.
    const majorTickXs = dateAxisPlan
      ? dateAxisPlan.majorTicks.map(tick => px0 + tick.fraction * pw)
      : catTickFractions(chart, n)
        .map(fraction => px0 + fraction * pw);
    for (const tx of majorTickXs) {
      drawAxisTick(ctx, chart.catAxisMajorTickMark, 'cat', primaryCategoryAxisY, tx, primaryCatTickColor, primaryCatTickWidth, categorySides.axis, chart.catAxisLineHidden, 'major', ptToPx, chart.catAxisLineDash, catLabelAscentPx);
    }
    if (chart.catAxisMinorTickMark && chart.catAxisMinorTickMark !== 'none' && dateAxisPlan) {
      for (const tick of dateAxisPlan.minorTicks) {
        drawAxisTick(
          ctx, chart.catAxisMinorTickMark, 'cat', primaryCategoryAxisY,
          px0 + tick.fraction * pw, primaryCatTickColor, primaryCatTickWidth,
          categorySides.axis, chart.catAxisLineHidden, 'minor', ptToPx, chart.catAxisLineDash, catLabelAscentPx,
        );
      }
    }
    const showLabels = !tableOwnsCategoryLabels && catLabelsVisible(chart);
    const labelInterval = categoryLabelInterval;
    const rotRad = catLabelRotation;
    const labelEntries = dateAxisPlan
      ? dateAxisPlan.majorTicks.map(tick => ({
        label: formatCategoryLabel(String(tick.serial), chart.catAxisFormatCode, chart.date1904, chartFormatSections(chart, 'catAxisFormat'), DATE_TICK_IS_NUMERIC, chart.regionalFormat),
        x: px0 + tick.labelFraction * pw,
        categoryIndex: -1,
      }))
      : Array.from({ length: Math.ceil(n / labelInterval) }, (_, index) => {
        const ci = index * labelInterval;
        return {
          label: formatCategoryLabel((cats[ci] ?? '').toString(), chart.catAxisFormatCode, chart.date1904, chartFormatSections(chart, 'catAxisFormat'), categoryNumericAt(cats, catsNumeric, ci), chart.regionalFormat),
          x: toX(ci),
          categoryIndex: ci,
        };
      });
    for (const entry of labelEntries) {
      const anchor = entry.categoryIndex < 0
        ? null
        : categoryLabelAnchorFraction(
          entry.categoryIndex,
          n,
          isCrossBetween(chart),
          catAxisReversed(chart),
          chart.catAxisLabelAlignment,
        );
      const tx = anchor ? px0 + anchor.fraction * pw : entry.x;
      if (!showLabels) continue;
      ctx.textAlign = anchor?.textAlign ?? 'center';
      ctx.fillStyle = catLabelColor;
      // §21.2.2.71: format numeric-serial categories (e.g. dateAx) via the
      // category-axis numFmt; string categories pass through unchanged.
      const label = entry.label;
      if (!label) continue;
      const gap = categoryLabelOffsetPx(
        chart.catAxisFontSizeHpt != null
          ? categoryTickLabelGapPx(catAxFontPx)
          : 5,
        chart.catAxisLabelOffsetPercent,
      );
      const labelAxisY = categoryLabelsNextTo
        ? primaryCategoryAxisY
        : categorySides.labels ? py0 : py0 + ph;
      if (categoryLabelsAbove) ctx.textBaseline = 'bottom';
      drawRotatedCatLabel(ctx, label, tx, labelAxisY + (categoryLabelsAbove ? -gap : gap), rotRad, axisLabelLineHeightPx(catAxFontPx));
    }
  }

  // Secondary value axis (right edge) — drawn after the series + category labels
  // so it sits atop the plot, mirroring the bar renderer's ordering.
  if (sec && secScale) {
    const primaryLabelColor = chart.valAxisFontColor ? `#${chart.valAxisFontColor}` : '#555';
    drawSecondaryValueAxis(
      ctx, chart, sec, secScale, toYSecondary, r, px0, py0, pw, ph, ptToPx,
      secFontPx, secLabelBandW, primaryLabelColor,
      secondaryAxisIsPercent, undefined, secLabelMaxW,
    );
  }

  if (dataTableLayout) {
    drawChartDataTable(
      ctx, chart, dataTableLayout, px0, py0 + ph + dataTableGap, dataTableWidth, x + legLeftW, ptToPx,
    );
  }

  drawLegendForLayout(ctx, chart, leg, x, y, w, h, px0, py0, pw, ph, titleH + 2, ptToPx);
  drawAxisTitles(ctx, chart, x, y, w, h, px0, py0, pw, ph, legLeftW, legBottomH, catTitlePx, valTitlePx, false, valueRight ? x + w - legRightW : undefined);
}
