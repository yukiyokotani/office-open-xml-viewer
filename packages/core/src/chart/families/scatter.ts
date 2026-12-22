import { chartFormatSections } from '../chart-number-format';
// Classic scatter chart family.
import type { ChartDisplayUnits, ChartModel, ChartRect, ChartSeries } from '../../types/chart';

import {
  computeChartFrame,
  catAxisLabelBandH,
  chartLegendBands,
  chartAxisTitleBands,
  chartTextFontSizePx,
  categoryTickLabelGapPx,
  valueTickLabelGapPx,
} from '../layout.js';
import { planNumericValueAxis, finiteDataExtent } from '../axis-scale.js';
import type { NumericValueAxisPlan } from '../axis-scale.js';
import { axisLineWidthPx, resolveAxisLine } from '../axis-style.js';

import { indexChartPlotGroups } from '../plot-groups.js';

import { paintPlotAreaFrame } from '../plot-area-frame.js';

import { chartFontFamily, chartFontCss } from '../shared/fonts.js';
import { drawAxisTitles, fitValueLabelWidths } from '../shared/axis.js';
import { measuredLegendReserve, drawLegendForLayout } from '../shared/legend.js';
import { drawAxisTick, strokeAxisSegment, axisTickOutwardExtentPx, strokeValueGridlineH, valGridStroke, valMinorGridStroke, drawCatMajorGridlines, catGridStroke, catMinorGridStroke, valAxisReversed, catAxisReversed, drawValMajorGridlines, formatPrimaryValueAxisTick, formatAxisTickWithUnits, axisLabelPx, axisLabelAscentPx } from '../shared/axis.js';
import { forEachErrorBarEndpoint, drawSecondaryValueAxis } from '../shared/secondary-axis.js';
import type { SecondaryAxisScale } from '../shared/secondary-axis.js';
import { measuredCartesianTitleBand, drawChartTitleForLayout } from '../shared/title.js';
import { scatterXValue } from '../shared/scatter-geometry.js';
import type { BubbleGroupSettings } from '../shared/scatter-geometry.js';
import { drawScatterSeriesLayer, scatterSmoothCurveExtent } from '../shared/scatter-paint.js';
import { axisCrossingValue } from '../shared/line-decorations.js';
import { authoredExtraLinesHeight, axisLabelLineHeightPx, fillAuthoredText, measureAuthoredTextWidth } from '../chart-text-lines.js';

export function renderScatterChart(
  ctx: CanvasRenderingContext2D,
  chart: ChartModel,
  r: ChartRect,
  ptToPx: number,
  shapeRotationDeg = 0,
): void {
  const { x, y, w, h } = r;
  const entries = chart.series.map((series, index) => ({ series, index }));
  const plotGroupBySeries = indexChartPlotGroups(chart);
  const usesSecondaryX = ({ series, index }: (typeof entries)[number]): boolean =>
    plotGroupBySeries[index]?.categoryAxis === 'secondary'
      || (chart.plotGroups == null && series.useSecondaryAxis === true);
  const usesSecondaryY = ({ series, index }: (typeof entries)[number]): boolean =>
    plotGroupBySeries[index]?.valueAxis === 'secondary'
      || (chart.plotGroups == null && series.useSecondaryAxis === true);
  const primaryXEntries = entries.filter(entry => !usesSecondaryX(entry));
  const secondaryXEntries = entries.filter(usesSecondaryX);
  const primaryYEntries = entries.filter(entry => !usesSecondaryY(entry));
  const secondaryYEntries = entries.filter(usesSecondaryY);
  const primaryEntries = entries.filter(entry => !usesSecondaryX(entry) && !usesSecondaryY(entry));
  const secondaryEntries = entries.filter(entry => usesSecondaryX(entry) && usesSecondaryY(entry));
  const secondaryX = secondaryXEntries.length > 0 ? chart.secondaryCatAxis : null;
  const secondaryY = secondaryYEntries.length > 0 ? chart.secondaryValAxis : null;

  const numericXValues = (entries: Array<{ series: ChartSeries; index: number }>): number[] => {
    const values: number[] = [];
    for (const { series } of entries) {
      const cats = series.categories ?? chart.categories;
      for (const category of cats) {
        const value = parseFloat(category);
        if (Number.isFinite(value)) values.push(value);
      }
    }
    return values;
  };
  const allNumericX = numericXValues(entries);
  const useIndexX = allNumericX.length === 0;
  const textBubbleOrdinalMax = entries.length === 1
    && entries[0].series.bubbleXSourceIsString === true
    ? entries[0].series.values.length + 1
    : null;
  // The group scatterStyle the painter applies to a series (drawNumericEntries).
  const scatterStyleFor = (index: number): { style: string; isBubble: boolean } => {
    if (chart.plotGroups == null) {
      const isBubble = chart.chartType === 'bubble';
      return { isBubble, style: isBubble ? 'marker' : (chart.scatterStyle ?? 'marker') };
    }
    const group = plotGroupBySeries[index];
    const isBubble = group?.kind === 'bubble';
    return {
      isBubble,
      style: isBubble ? 'marker' : (group?.scatterStyle ?? chart.scatterStyle ?? 'marker'),
    };
  };
  // A smoothed series' automatic axes cover the curve it draws in both
  // coordinates (see smoothCurveExtent), in each axis's own log/linear space.
  const pairedExtents = (
    entries: Array<{ series: ChartSeries; index: number }>,
    xLogBase: number | null | undefined,
    yLogBase: number | null | undefined,
  ): { x: { min: number; max: number }; y: { min: number; max: number } } => {
    const xs: number[] = [];
    const ys: number[] = [];
    for (const { series, index: seriesIndex } of entries) {
      const cats = series.categories ?? chart.categories;
      const { style, isBubble } = scatterStyleFor(seriesIndex);
      const curve = scatterSmoothCurveExtent(
        chart, series, seriesIndex, cats, useIndexX, style, isBubble, xLogBase, yLogBase,
      );
      if (curve?.x) xs.push(...curve.x);
      if (curve?.y) ys.push(...curve.y);
      for (let index = 0; index < series.values.length; index++) {
        const yValue = series.values[index];
        if (yValue == null) continue;
        const xValue = scatterXValue(cats, index, useIndexX);
        if (xValue == null) continue;
        xs.push(xValue);
        ys.push(yValue);
      }
      forEachErrorBarEndpoint(
        series,
        'x',
        index => series.values[index] == null ? null : scatterXValue(cats, index, useIndexX),
        value => xs.push(value),
      );
      forEachErrorBarEndpoint(
        series,
        'y',
        index => {
          const xValue = scatterXValue(cats, index, useIndexX);
          return xValue == null ? null : series.values[index] ?? null;
        },
        value => ys.push(value),
      );
    }
    if (useIndexX && xs.length === 0) {
      let count = 0;
      for (const { series } of entries) count = Math.max(count, series.values.length);
      for (let index = 0; index < count; index++) xs.push(index);
    }
    return { x: finiteDataExtent(xs), y: finiteDataExtent(ys) };
  };
  const primaryExtent = {
    x: pairedExtents(
      primaryXEntries.length > 0 ? primaryXEntries : secondaryXEntries,
      chart.catAxisLogBase, chart.valAxisLogBase,
    ).x,
    y: pairedExtents(
      primaryYEntries.length > 0 ? primaryYEntries : secondaryYEntries,
      chart.catAxisLogBase, chart.valAxisLogBase,
    ).y,
  };
  const secondaryExtent = {
    x: pairedExtents(secondaryXEntries, secondaryX?.logBase, secondaryY?.logBase).x,
    y: pairedExtents(secondaryYEntries, secondaryX?.logBase, secondaryY?.logBase).y,
  };
  // Shared frame bands. Title + bottom axis-label bands follow PowerPoint's
  // chart auto-layout (font-proportional, pinned to the demo slide-5 line-chart
  // PDF); see cartesianTitleBand / catAxisLabelBandH in layout.ts. Scatter's X
  // axis is a numeric value axis, so the bottom band holds its single line of
  // X-value labels (sized like any value-axis label). Default 0.22 side-legend
  // reserve unchanged.
  const titleBand = measuredCartesianTitleBand(ctx, chart, w, h, ptToPx);
  const titleFontPx = titleBand.fontPx;
  const titleTopPad = titleBand.topPad;
  const xAxLabelFontPx = axisLabelPx(chart.catAxisFontSizeHpt, h, ptToPx);
  const yAxLabelFontPx = axisLabelPx(chart.valAxisFontSizeHpt, h, ptToPx);
  const leg = measuredLegendReserve(ctx, chart, w, h, ptToPx);
  const { legRightW, legLeftW, legTopH, legBottomH } = chartLegendBands(
    leg, chart.legendOverlay === true,
  );
  const axBands = chartAxisTitleBands(chart, w, h, ptToPx);
  const catTitlePx = axBands.catFontPx;
  const valTitlePx = axBands.valFontPx;
  const catTitleH = axBands.catBandH;
  const valTitleW = axBands.valBandW;

  // Title placement — manual layout overrides the auto position.
  drawChartTitleForLayout(ctx, chart, x, y, w, h, y + titleTopPad, titleFontPx);

  // Plot area placement: honor `<c:plotArea><c:manualLayout>` when present.
  // ECMA-376: layoutTarget="inner" (default) describes the inner plot rect
  // (no axes / labels); "outer" includes axes. For scatter we treat both
  // identically (the inner padding stays the same). The pad is pure arithmetic
  // and is ignored by computeChartFrame when the manual layout applies.
  const provisionalSecondaryY = secondaryY
    ? planNumericValueAxis({
        dataMin: secondaryExtent.y.min,
        dataMax: secondaryExtent.y.max,
        explicitMin: secondaryY.min,
        explicitMax: secondaryY.max,
        axisLenPt: Math.max(1, h * 0.7 / ptToPx),
        axisOrientation: 'vertical',
        majorUnit: secondaryY.majorUnit,
        minorUnit: secondaryY.minorUnit,
        needMinor: secondaryY.minorGridlines === true
          || (secondaryY.minorTickMark != null && secondaryY.minorTickMark !== 'none'),
        logBase: secondaryY.logBase,
        reversed: secondaryY.orientation === 'maxMin',
      })
    : null;
  let secondaryYLabelWidth = 0;
  let secondaryYLabelTextW = 0;
  // Set only by the overflow fallback below; labels are then elided to it.
  let secondaryYLabelMaxW: number | undefined;
  if (secondaryY && provisionalSecondaryY && !secondaryY.hidden && secondaryY.tickLabelPos !== 'none') {
    const previousFont = ctx.font;
    ctx.font = chartFontCss(
      chartTextFontSizePx(secondaryY.fontSizeHpt, ptToPx) ?? yAxLabelFontPx,
      chartFontFamily(chart, secondaryY.fontFace, 'minor'),
      secondaryY.fontBold ?? false,
      secondaryY.fontItalic ?? false,
    );
    for (const value of provisionalSecondaryY.majorTicks) {
      secondaryYLabelWidth = Math.max(
        secondaryYLabelWidth,
        measureAuthoredTextWidth(ctx, formatAxisTickWithUnits(value, secondaryY.formatCode, chart.date1904, secondaryY.displayUnits, chartFormatSections(secondaryY), chart.regionalFormat)),
      );
    }
    secondaryYLabelTextW = secondaryYLabelWidth;
    secondaryYLabelWidth += valueTickLabelGapPx(yAxLabelFontPx) + 4;
    ctx.font = previousFont;
  }
  const secondaryXLabelHeight = secondaryX && !secondaryX.hidden && secondaryX.tickLabelPos !== 'none'
    ? (chartTextFontSizePx(secondaryX.fontSizeHpt, ptToPx) ?? xAxLabelFontPx)
      + categoryTickLabelGapPx(xAxLabelFontPx) + 2
    : 0;
  // Value tick labels with authored breaks (a number format containing a line
  // feed) stack lines: Y labels are centred on their ticks (the top label
  // rises half its extra lines), bottom X labels hang downward and top
  // secondary X labels grow upward. Counted on provisional scales (the same
  // 70 % axis-length estimate as the secondary Y gutter); exactly 0 without
  // breaks.
  const provisionalPlan = (
    extent: { min: number; max: number },
    explicitMin: number | null | undefined,
    explicitMax: number | null | undefined,
    axisLenPx: number,
    axisOrientation: 'vertical' | 'horizontal',
    majorUnit: number | null | undefined,
    logBase: number | null | undefined,
    reversed: boolean,
  ) => planNumericValueAxis({
    dataMin: explicitMin ?? extent.min,
    dataMax: explicitMax ?? extent.max,
    explicitMin,
    explicitMax,
    axisLenPt: Math.max(1, axisLenPx * 0.7 / ptToPx),
    axisOrientation,
    majorUnit,
    minorUnit: null,
    needMinor: false,
    logBase,
    reversed,
  });
  const primaryYProvisional = provisionalPlan(
    primaryExtent.y, chart.valMin, chart.valMax, h, 'vertical',
    chart.valAxisMajorUnit, chart.valAxisLogBase, valAxisReversed(chart),
  );
  const primaryXProvisional = provisionalPlan(
    primaryExtent.x,
    chart.catAxisMin ?? (textBubbleOrdinalMax == null ? null : 0),
    chart.catAxisMax ?? textBubbleOrdinalMax,
    w, 'horizontal', chart.catAxisMajorUnit, chart.catAxisLogBase, catAxisReversed(chart),
  );
  // `nextTo` labels of an axis at the far edge (top, or right for the Y axis)
  // sit outside the plot when `crosses="max"` or a reversed opposite axis puts it
  // there; their band moves with them. An axis that lands there because zero is
  // the end of an all-negative range keeps its labels on the plot side. Excel
  // does both on category axes (control for `max`: #2368). An authored
  // `crossesAt` on a forward axis is not settled and keeps the plot side. A
  // visible secondary axis already owns that edge, so labels then stay as well.
  const crossesFarEdge = (
    plan: NumericValueAxisPlan,
    crossesAt: number | null | undefined,
    crosses: string | null | undefined,
  ): boolean =>
    plan.fraction(axisCrossingValue(crossesAt, crosses, plan.min, plan.max)) > 1 - 1e-9
    && (plan.fraction(plan.min) > 0.5 || (crosses === 'max' && crossesAt == null));
  const xLabelsAbove = !chart.catAxisHidden && (!secondaryX || secondaryX.hidden === true)
    && (chart.catAxisTickLabelPos ?? 'nextTo') === 'nextTo'
    && crossesFarEdge(primaryYProvisional, chart.catAxisCrossesAt, chart.catAxisCrosses);
  const yLabelsRight = !chart.valAxisHidden && (!secondaryY || secondaryY.hidden === true)
    && (chart.valAxisTickLabelPos ?? 'nextTo') === 'nextTo'
    && crossesFarEdge(primaryXProvisional, chart.valAxisCrossesAt, chart.valAxisCrosses);
  const primaryYLabelExtraH = chart.valAxisHidden || chart.valAxisTickLabelPos === 'none'
    ? 0
    : authoredExtraLinesHeight(
      primaryYProvisional.majorTicks.map(value => formatPrimaryValueAxisTick(chart, value, false)),
      axisLabelLineHeightPx(yAxLabelFontPx),
    );
  const secondaryYLabelExtraH = secondaryY && provisionalSecondaryY && !secondaryY.hidden
    && secondaryY.tickLabelPos !== 'none'
    ? authoredExtraLinesHeight(
      provisionalSecondaryY.majorTicks.map(value =>
        formatAxisTickWithUnits(value, secondaryY.formatCode, chart.date1904, secondaryY.displayUnits, chartFormatSections(secondaryY), chart.regionalFormat)),
      axisLabelLineHeightPx(chartTextFontSizePx(secondaryY.fontSizeHpt, ptToPx) ?? yAxLabelFontPx),
    )
    : 0;
  const primaryXLabelExtraH = chart.catAxisHidden || chart.catAxisTickLabelPos === 'none'
    ? 0
    : authoredExtraLinesHeight(
      primaryXProvisional.majorTicks.map(value => formatAxisTickWithUnits(value, chart.catAxisFormatCode, chart.date1904, chart.catAxisDisplayUnits, chartFormatSections(chart, 'catAxisFormat'), chart.regionalFormat)),
      axisLabelLineHeightPx(xAxLabelFontPx),
    );
  const secondaryXLabelExtraH = secondaryX && !secondaryX.hidden && secondaryX.tickLabelPos !== 'none'
    ? authoredExtraLinesHeight(
      provisionalPlan(
        secondaryExtent.x, secondaryX.min, secondaryX.max, w, 'horizontal',
        secondaryX.majorUnit, secondaryX.logBase, secondaryX.orientation === 'maxMin',
      ).majorTicks.map(value => formatAxisTickWithUnits(value, secondaryX.formatCode, chart.date1904, secondaryX.displayUnits, chartFormatSections(secondaryX), chart.regionalFormat)),
      axisLabelLineHeightPx(chartTextFontSizePx(secondaryX.fontSizeHpt, ptToPx) ?? xAxLabelFontPx),
    )
    : 0;
  // Primary X labels drawn at the high (top) plot edge grow upward, so their
  // extra lines belong to the top band rather than the bottom one.
  const primaryXLabelsHigh = chart.catAxisTickLabelPos === 'high' || xLabelsAbove;
  const valueLabelTopExtraH = Math.max(
    Math.max(primaryYLabelExtraH, secondaryYLabelExtraH) / 2,
    secondaryXLabelExtraH,
  ) + (primaryXLabelsHigh ? primaryXLabelExtraH : 0);
  const primaryXLabelBottomExtraH = primaryXLabelsHigh ? 0 : primaryXLabelExtraH;
  // Fixed gutter fractions: library policy, see ChartPad in layout.ts.
  const pad = {
    t: titleBand.bandH + legTopH + yAxLabelFontPx / 2 + 2 + secondaryXLabelHeight + valueLabelTopExtraH
      + (xLabelsAbove ? catAxisLabelBandH(xAxLabelFontPx) : 0),
    r: legRightW + (yLabelsRight ? w * 0.12 : w * 0.05) + secondaryYLabelWidth,
    b: (chart.catAxisHidden || xLabelsAbove ? h * 0.04 : catAxisLabelBandH(xAxLabelFontPx) + primaryXLabelBottomExtraH) + catTitleH + legBottomH,
    l: (chart.valAxisHidden || yLabelsRight ? w * 0.04 : w * 0.12) + valTitleW + legLeftW,
  };
  const frameParams = { titleBand, legendReserve: leg, pad, honorPlotAreaManualLayout: true };
  let scatterFrame = computeChartFrame(chart, x, y, w, h, ptToPx, frameParams);
  // Overflow fallback (see `fitValueLabelWidths`): only when the measured
  // secondary tick labels leave no plot. The band enters the right pad
  // linearly, so without label text the plot would be
  // `pw + secondaryYLabelTextW` wide.
  if (scatterFrame.plotRect.pw <= 0 && secondaryYLabelTextW > 0) {
    const [fittedW] = fitValueLabelWidths(
      [secondaryYLabelTextW], scatterFrame.plotRect.pw + secondaryYLabelTextW,
    );
    secondaryYLabelMaxW = fittedW;
    secondaryYLabelWidth -= secondaryYLabelTextW - fittedW;
    pad.r -= secondaryYLabelTextW - fittedW;
    scatterFrame = computeChartFrame(chart, x, y, w, h, ptToPx, frameParams);
  }
  const { px0, py0, pw, ph } = scatterFrame.plotRect;
  if (pw <= 0 || ph <= 0) return;

  paintPlotAreaFrame(ctx, chart, px0, py0, pw, ph, ptToPx, shapeRotationDeg);

  // X / Y data extents. Secondary-group points have their own independent
  // top/right value axes and therefore must not stretch the primary scales.
  let { min: xMin, max: xMax } = primaryExtent.x;
  let { min: yMin, max: yMax } = primaryExtent.y;
  // Apply explicit `<c:valAx><c:scaling><c:min/max>` and `<c:catAx>` scaling.
  // Omitted Y bounds, including point ranges, flow through the shared planner.
  if (chart.valMin != null) yMin = chart.valMin;
  if (chart.valMax != null) yMax = chart.valMax;
  const yNeedsMinor = chart.valAxisMinorGridlines === true
    || (chart.valAxisMinorTickMark != null && chart.valAxisMinorTickMark !== 'none');
  const yAxisPlan = planNumericValueAxis({
    dataMin: yMin,
    dataMax: yMax,
    explicitMin: chart.valMin,
    explicitMax: chart.valMax,
    axisLenPt: ph / ptToPx,
    axisOrientation: 'vertical',
    majorUnit: chart.valAxisMajorUnit,
    minorUnit: chart.valAxisMinorUnit,
    needMinor: yNeedsMinor,
    logBase: chart.valAxisLogBase,
    reversed: valAxisReversed(chart),
  });
  yMin = yAxisPlan.min;
  yMax = yAxisPlan.max;
  const xNeedsMinor = chart.catAxisMinorGridlines === true
    || (chart.catAxisMinorTickMark != null && chart.catAxisMinorTickMark !== 'none');
  const xAxisPlan = planNumericValueAxis({
    dataMin: xMin,
    dataMax: xMax,
    // Office gives a string-backed lone bubble series one empty ordinal slot
    // on each side (four points => 0..5). Authored axis bounds still win.
    explicitMin: chart.catAxisMin ?? (textBubbleOrdinalMax == null ? null : 0),
    explicitMax: chart.catAxisMax ?? textBubbleOrdinalMax,
    axisLenPt: pw / ptToPx,
    axisOrientation: 'horizontal',
    majorUnit: chart.catAxisMajorUnit,
    minorUnit: chart.catAxisMinorUnit,
    needMinor: xNeedsMinor,
    logBase: chart.catAxisLogBase,
    reversed: catAxisReversed(chart),
  });
  xMin = xAxisPlan.min;
  xMax = xAxisPlan.max;

  const secondaryXPlan = secondaryX
    ? planNumericValueAxis({
        dataMin: secondaryExtent.x.min,
        dataMax: secondaryExtent.x.max,
        explicitMin: secondaryX.min,
        explicitMax: secondaryX.max,
        axisLenPt: pw / ptToPx,
        axisOrientation: 'horizontal',
        majorUnit: secondaryX.majorUnit,
        minorUnit: secondaryX.minorUnit,
        needMinor: secondaryX.minorGridlines === true
          || (secondaryX.minorTickMark != null && secondaryX.minorTickMark !== 'none'),
        logBase: secondaryX.logBase,
        reversed: secondaryX.orientation === 'maxMin',
      })
    : null;
  const secondaryYPlan = secondaryY
    ? planNumericValueAxis({
        dataMin: secondaryExtent.y.min,
        dataMax: secondaryExtent.y.max,
        explicitMin: secondaryY.min,
        explicitMax: secondaryY.max,
        axisLenPt: ph / ptToPx,
        axisOrientation: 'vertical',
        majorUnit: secondaryY.majorUnit,
        minorUnit: secondaryY.minorUnit,
        needMinor: secondaryY.minorGridlines === true
          || (secondaryY.minorTickMark != null && secondaryY.minorTickMark !== 'none'),
        logBase: secondaryY.logBase,
        reversed: secondaryY.orientation === 'maxMin',
      })
    : null;

  const toX = (v: number) => px0 + xAxisPlan.fraction(v) * pw;
  const toY = (v: number) => py0 + ph - yAxisPlan.fraction(v) * ph;
  const toSecondaryX = (v: number) => px0 + (secondaryXPlan?.fraction(v) ?? 0) * pw;
  const toSecondaryY = (v: number) => py0 + ph - (secondaryYPlan?.fraction(v) ?? 0) * ph;
  const xStep = xAxisPlan.majorUnit;
  const yMajorTicks = yAxisPlan.majorTicks;
  const yMinorTicks = yAxisPlan.minorTicks;
  const xMajorTicks = xAxisPlan.majorTicks;
  const xMinorTicks = xAxisPlan.minorTicks;

  // Each scatter axis is a numeric value axis. Its crossing coordinate is a
  // VALUE of the opposite axis (§21.2.2.33 / §21.2.2.34), mapped through that
  // axis's scale and orientation: autoZero is zero, or the end of the range
  // nearest to zero; min/max follow a reversed axis to the other edge.
  const xAxisY = toY(axisCrossingValue(chart.catAxisCrossesAt, chart.catAxisCrosses, yMin, yMax));
  const yAxisX = toX(axisCrossingValue(chart.valAxisCrossesAt, chart.valAxisCrosses, xMin, xMax));

  // Y-axis gridlines + labels + major tick marks. Scatter has no baseline
  // special-case, so it strokes every gridline in the resolved color/width.
  const grid = valGridStroke(chart, ptToPx);
  if (!chart.valAxisHidden) {
    const yTickFontPx = chart.valAxisFontSizeHpt != null
      ? axisLabelPx(chart.valAxisFontSizeHpt, h, ptToPx)
      : Math.max(8, Math.min(11, ph / 20));
    const yLabelAscentPx = axisLabelAscentPx(ctx, chart, 'val', yAxLabelFontPx);
    const yTickGap = chart.valAxisFontSizeHpt != null
      ? valueTickLabelGapPx(yTickFontPx)
      : 4;
    ctx.font = chartFontCss(
      yTickFontPx,
      chartFontFamily(chart, chart.valAxisFontFace, 'minor'),
      chart.valAxisFontBold ?? false,
      chart.valAxisFontItalic ?? false,
    );
    const yAxisLineColor = chart.valAxisLineColor ? `#${chart.valAxisLineColor}` : undefined;
    const yAxisLineWidth = axisLineWidthPx(chart.valAxisLineWidthEmu, ptToPx);
    const yMajorTickOutset = chart.valAxisLineHidden
      ? 0
      : axisTickOutwardExtentPx(chart.valAxisMajorTickMark, 'major', yAxisLineWidth, ptToPx, yLabelAscentPx);
    if (chart.valAxisMinorGridlines) {
      const minorGrid = valMinorGridStroke(chart, ptToPx);
      for (const value of yMinorTicks) {
        strokeValueGridlineH(ctx, px0, pw, toY(value), false, minorGrid);
      }
    }
    for (const v of yMajorTicks) {
      const gy = toY(v);
      ctx.strokeStyle = grid.color; ctx.lineWidth = grid.width;
      if (drawValMajorGridlines(chart)) {
        const previousDash = grid.dash.length > 0 && ctx.getLineDash ? ctx.getLineDash() : [];
        if (grid.dash.length > 0) ctx.setLineDash(grid.dash);
        ctx.beginPath(); ctx.moveTo(px0, gy); ctx.lineTo(px0 + pw, gy); ctx.stroke();
        if (grid.dash.length > 0) ctx.setLineDash(previousDash);
      }
      if (chart.valAxisTickLabelPos !== 'none') {
        ctx.fillStyle = chart.valAxisFontColor ? `#${chart.valAxisFontColor}` : '#555';
        const labelPos = chart.valAxisTickLabelPos ?? 'nextTo';
        let labelX: number;
        if (labelPos === 'high') {
          ctx.textAlign = 'left'; labelX = px0 + pw + yTickGap;
        } else if (labelPos === 'low') {
          ctx.textAlign = 'right'; labelX = px0 - yTickGap;
        } else if (yLabelsRight) {
          ctx.textAlign = 'left'; labelX = yAxisX + yMajorTickOutset + yTickGap;
        } else {
          ctx.textAlign = 'right'; labelX = yAxisX - yMajorTickOutset - yTickGap;
        }
        ctx.textBaseline = 'middle';
        fillAuthoredText(ctx, formatPrimaryValueAxisTick(chart, v, false), labelX, gy, axisLabelLineHeightPx(yTickFontPx));
      }
      // Scatter keeps its own undefined colour default (→ drawAxisTick's '#888'),
      // so only the width formula is shared. `axisLineWidthPx`'s 1 px fallback is
      // equivalent to undefined here (drawAxisTick treats both as a hairline).
      drawAxisTick(ctx, chart.valAxisMajorTickMark, 'val', yAxisX, gy, yAxisLineColor, yAxisLineWidth, yLabelsRight, chart.valAxisLineHidden, 'major', ptToPx, chart.valAxisLineDash, yLabelAscentPx);
    }
    if (chart.valAxisMinorTickMark && chart.valAxisMinorTickMark !== 'none') {
      for (const value of yMinorTicks) {
        drawAxisTick(ctx, chart.valAxisMinorTickMark, 'val', yAxisX, toY(value), yAxisLineColor, yAxisLineWidth, yLabelsRight, chart.valAxisLineHidden, 'minor', ptToPx, chart.valAxisLineDash, yLabelAscentPx);
      }
    }
  }

  // A scatter chart's horizontal axis is represented by the shared category-
  // axis fields in the model even though OOXML stores it as a second valAx.
  // Its major gridlines therefore run vertically through each numeric X tick.
  if (!chart.catAxisHidden && drawCatMajorGridlines(chart) && xStep > 0) {
    const xGrid = catGridStroke(chart, ptToPx);
    ctx.strokeStyle = xGrid.color;
    ctx.lineWidth = xGrid.width;
    const previousDash = xGrid.dash.length > 0 && ctx.getLineDash ? ctx.getLineDash() : [];
    if (xGrid.dash.length > 0) ctx.setLineDash(xGrid.dash);
    for (const v of xMajorTicks) {
      const gx = toX(v);
      ctx.beginPath(); ctx.moveTo(gx, py0); ctx.lineTo(gx, py0 + ph); ctx.stroke();
    }
    if (xGrid.dash.length > 0) ctx.setLineDash(previousDash);
  }
  if (!chart.catAxisHidden && chart.catAxisMinorGridlines && xStep > 0) {
    const xGrid = catMinorGridStroke(chart, ptToPx);
    const previousDash = xGrid.dash.length > 0 && ctx.getLineDash ? ctx.getLineDash() : [];
    ctx.strokeStyle = xGrid.color;
    ctx.lineWidth = xGrid.width;
    if (xGrid.dash.length > 0) ctx.setLineDash(xGrid.dash);
    for (const value of xMinorTicks) {
      const gx = toX(value);
      ctx.beginPath(); ctx.moveTo(gx, py0); ctx.lineTo(gx, py0 + ph); ctx.stroke();
    }
    if (xGrid.dash.length > 0) ctx.setLineDash(previousDash);
  }

  // X-axis line (the timeline ruler in Gantt-style scatter charts depends
  // on this line's stroke). Tick labels are skipped when the category axis
  // is hidden via `<c:delete val="1"/>`. Office treats
  // `<c:catAx><c:spPr><a:ln><a:noFill>` as suppressing the rule and tick
  // marks. Color and weight come from
  // `<c:catAx><c:spPr><a:ln>` when present; default otherwise.
  if (!chart.catAxisHidden && !chart.catAxisLineHidden) {
    ctx.save();
    ctx.lineCap = 'butt';
    strokeAxisSegment(
      ctx, px0, xAxisY, px0 + pw, xAxisY,
      chart.catAxisLineColor ? `#${chart.catAxisLineColor}` : '#888',
      axisLineWidthPx(chart.catAxisLineWidthEmu, ptToPx), chart.catAxisLineDash,
    );
    ctx.restore();
  }
  if (!chart.valAxisHidden && !chart.valAxisLineHidden) {
    ctx.save();
    strokeAxisSegment(
      ctx, yAxisX, py0, yAxisX, py0 + ph,
      chart.valAxisLineColor ? `#${chart.valAxisLineColor}` : '#888',
      axisLineWidthPx(chart.valAxisLineWidthEmu, ptToPx), chart.valAxisLineDash,
    );
    ctx.restore();
  }

  // X-axis tick labels (catAxis), formatted via catAxisFormatCode (typically
  // a date code like "m/d/yyyy"). Skipped when catAxisHidden. Drawn just
  // at the authored high/low plot edge or next to the crossing axis. Major
  // tick marks remain attached to the axis rule so `<c:majorTickMark val="cross">` produces
  // the crossing ruler look that templates like the Vertex42 timeline
  // depend on.
  if (!chart.catAxisHidden) {
    const tickFontPx = chart.catAxisFontSizeHpt != null
      ? axisLabelPx(chart.catAxisFontSizeHpt, h, ptToPx)
      : Math.max(8, Math.min(11, ph / 20));
    const xLabelAscentPx = axisLabelAscentPx(ctx, chart, 'cat', xAxLabelFontPx);
    const tickGap = chart.catAxisFontSizeHpt != null
      ? categoryTickLabelGapPx(tickFontPx)
      : 4;
    ctx.font = chartFontCss(
      tickFontPx,
      chartFontFamily(chart, chart.catAxisFontFace, 'minor'),
      chart.catAxisFontBold ?? false,
      chart.catAxisFontItalic ?? false,
    );
    ctx.fillStyle = chart.catAxisFontColor ? `#${chart.catAxisFontColor}` : '#555';
    ctx.textAlign = 'center';
    const labelPos = chart.catAxisTickLabelPos ?? 'nextTo';
    const lineWidth = axisLineWidthPx(chart.catAxisLineWidthEmu, ptToPx);
    const xAxisLineColor = chart.catAxisLineColor ? `#${chart.catAxisLineColor}` : undefined;
    const tickOutset = chart.catAxisLineHidden
      ? 0
      : axisTickOutwardExtentPx(chart.catAxisMajorTickMark, 'major', lineWidth, ptToPx, xLabelAscentPx);
    const labelY = labelPos === 'low'
      ? py0 + ph + tickGap
      : labelPos === 'high' ? py0 - tickGap
        : xLabelsAbove ? xAxisY - tickOutset - tickGap : xAxisY + tickOutset + tickGap;
    ctx.textBaseline = labelPos === 'high' || xLabelsAbove ? 'bottom' : 'top';
    for (const v of xMajorTicks) {
      const gx = toX(v);
      if (labelPos !== 'none') {
        fillAuthoredText(
          ctx,
          formatAxisTickWithUnits(v, chart.catAxisFormatCode, chart.date1904, chart.catAxisDisplayUnits, chartFormatSections(chart, 'catAxisFormat'), chart.regionalFormat),
          gx, labelY, axisLabelLineHeightPx(tickFontPx),
        );
      }
      drawAxisTick(ctx, chart.catAxisMajorTickMark, 'cat', xAxisY, gx, xAxisLineColor, lineWidth, xLabelsAbove, chart.catAxisLineHidden, 'major', ptToPx, chart.catAxisLineDash, xLabelAscentPx);
    }
    if (chart.catAxisMinorTickMark && chart.catAxisMinorTickMark !== 'none') {
      for (const value of xMinorTicks) {
        drawAxisTick(ctx, chart.catAxisMinorTickMark, 'cat', xAxisY, toX(value), xAxisLineColor, lineWidth, xLabelsAbove, chart.catAxisLineHidden, 'minor', ptToPx, chart.catAxisLineDash, xLabelAscentPx);
      }
    }
  }

  // Office preserves scatter/bubble group order for overlapping geometry. A
  // group still paints its own line/error/marker/label phases, but the next
  // source group is composited after it. This differs from bar/area/line,
  // whose cross-family layering is application-defined and handled by their
  // dedicated combo path.
  const drawNumericEntries = (
    entries: Array<{ series: ChartSeries; index: number }>,
    isBubble: boolean,
    style: string,
    xMap: (value: number) => number,
    yMap: (value: number) => number,
    maximum: number,
    displayUnits?: ChartDisplayUnits | null,
    bubbleSettings?: BubbleGroupSettings,
  ): void => {
    if (entries.length === 0) return;
    drawScatterSeriesLayer(
      ctx, chart, entries, useIndexX, xMap, yMap, r,
      px0, py0, pw, ph, ptToPx, isBubble, style,
      { x, y, w, h }, maximum, displayUnits, shapeRotationDeg, bubbleSettings,
    );
  };
  if (chart.plotGroups == null) {
    const isBubble = chart.chartType === 'bubble';
    const style = isBubble ? 'marker' : (chart.scatterStyle ?? 'marker');
    drawNumericEntries(
      primaryEntries, isBubble, style, toX, toY,
      yAxisPlan.max, chart.valAxisDisplayUnits,
    );
    if (secondaryEntries.length > 0 && secondaryXPlan && secondaryYPlan) {
      drawNumericEntries(
        secondaryEntries, isBubble, style, toSecondaryX, toSecondaryY,
        secondaryYPlan.max, secondaryY?.displayUnits,
      );
    }
  } else {
    for (const group of chart.plotGroups) {
      if (group.kind !== 'scatter' && group.kind !== 'bubble') continue;
      const entries = chart.series
        .slice(group.seriesStart, group.seriesStart + group.seriesCount)
        .map((series, offset) => ({ series, index: group.seriesStart + offset }));
      if (entries.length === 0) continue;
      const isBubble = group.kind === 'bubble';
      const usesSecondaryX = group.categoryAxis === 'secondary';
      const usesSecondaryY = group.valueAxis === 'secondary';
      drawNumericEntries(
        entries, isBubble,
        isBubble ? 'marker' : (group.scatterStyle ?? chart.scatterStyle ?? 'marker'),
        usesSecondaryX ? toSecondaryX : toX,
        usesSecondaryY ? toSecondaryY : toY,
        usesSecondaryY && secondaryYPlan ? secondaryYPlan.max : yAxisPlan.max,
        usesSecondaryY ? secondaryY?.displayUnits : chart.valAxisDisplayUnits,
        isBubble ? {
          bubbleScale: group.bubbleScale ?? chart.bubbleScale,
          bubbleSizeRepresents: group.bubbleSizeRepresents ?? chart.bubbleSizeRepresents,
          showNegativeBubbles: group.showNegativeBubbles ?? chart.showNegativeBubbles,
        } : undefined,
      );
    }
  }

  // The second CT_ScatterChart group owns an independent top X and right Y
  // value-axis pair. Both axes use the same numeric planner and authored unit
  // formatting as the primary pair; only their screen edge differs.
  if (secondaryX && secondaryXPlan && !secondaryX.hidden) {
    const line = resolveAxisLine(secondaryX.lineColor, secondaryX.lineWidthEmu, ptToPx);
    if (!secondaryX.lineHidden) {
      strokeAxisSegment(
        ctx, px0, py0, px0 + pw, py0,
        line.color, line.width, secondaryX.lineDash,
      );
    }
    const fontPx = chartTextFontSizePx(secondaryX.fontSizeHpt, ptToPx) ?? xAxLabelFontPx;
    const labelAscentPx = axisLabelAscentPx(ctx, chart, secondaryX, fontPx);
    ctx.font = chartFontCss(
      fontPx,
      chartFontFamily(chart, secondaryX.fontFace, 'minor'),
      secondaryX.fontBold ?? false,
      secondaryX.fontItalic ?? false,
    );
    ctx.fillStyle = secondaryX.fontColor ? `#${secondaryX.fontColor}` : '#555';
    ctx.textAlign = 'center';
    ctx.textBaseline = 'bottom';
    const tickOutset = secondaryX.lineHidden
      ? 0
      : axisTickOutwardExtentPx(secondaryX.majorTickMark, 'major', line.width, ptToPx, labelAscentPx);
    for (const value of secondaryXPlan.majorTicks) {
      const sx = toSecondaryX(value);
      if (secondaryX.tickLabelPos !== 'none') {
        fillAuthoredText(
          ctx,
          formatAxisTickWithUnits(value, secondaryX.formatCode, chart.date1904, secondaryX.displayUnits, chartFormatSections(secondaryX), chart.regionalFormat),
          sx,
          py0 - tickOutset - categoryTickLabelGapPx(fontPx),
          axisLabelLineHeightPx(fontPx),
        );
      }
      drawAxisTick(
        ctx, secondaryX.majorTickMark, 'cat', py0, sx, line.color, line.width,
        true, secondaryX.lineHidden, 'major', ptToPx, secondaryX.lineDash, labelAscentPx,
      );
    }
    if (secondaryX.minorTickMark && secondaryX.minorTickMark !== 'none') {
      for (const value of secondaryXPlan.minorTicks) {
        drawAxisTick(
          ctx, secondaryX.minorTickMark, 'cat', py0, toSecondaryX(value), line.color,
          line.width, true, secondaryX.lineHidden, 'minor', ptToPx,
          secondaryX.lineDash, labelAscentPx,
        );
      }
    }
  }
  if (secondaryY && secondaryYPlan) {
    const scale: SecondaryAxisScale = {
      min: secondaryYPlan.min,
      max: secondaryYPlan.max,
      step: secondaryYPlan.majorUnit,
      majorLines: secondaryYPlan.majorTicks,
      minorTicks: secondaryYPlan.minorTicks,
      makeToY: () => toSecondaryY,
    };
    drawSecondaryValueAxis(
      ctx, chart, secondaryY, scale, toSecondaryY, r,
      px0, py0, pw, ph, ptToPx,
      chartTextFontSizePx(secondaryY.fontSizeHpt, ptToPx) ?? yAxLabelFontPx,
      secondaryYLabelWidth,
      chart.valAxisFontColor ? `#${chart.valAxisFontColor}` : '#555',
      undefined, undefined, secondaryYLabelMaxW,
    );
  }

  drawLegendForLayout(ctx, chart, leg, x, y, w, h, px0, py0, pw, ph, titleBand.bandH + 2, ptToPx);
  drawAxisTitles(ctx, chart, x, y, w, h, px0, py0, pw, ph, legLeftW, legBottomH, catTitlePx, valTitlePx);
}
