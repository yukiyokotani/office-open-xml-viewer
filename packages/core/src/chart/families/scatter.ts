import { chartFormatSections } from '../chart-number-format';
// Classic scatter chart family.
import type { ChartDisplayUnits, ChartModel, ChartRect, ChartSeries } from '../../types/chart';

import { axisTitleFontPx, computeChartFrame, chartLegendBands, chartTextFontSizePx } from '../layout.js';
import { planNumericValueAxis, finiteDataExtent } from '../axis-scale.js';
import type { HorizontalTickLabels, NumericValueAxisPlan } from '../axis-scale.js';
import { axisLineWidthPx, resolveAxisLine } from '../axis-style.js';

import { indexChartPlotGroups } from '../plot-groups.js';

import { paintPlotAreaFrame } from '../plot-area-frame.js';

import { chartFontFamily, chartFontCss } from '../shared/fonts.js';
import {
  axisLabelBox, drawAxisTitles, drawCategoryTickLabel, frameBetweenLabels, plotSideSpacePx, plotVerticalPads,
  primaryAxisTitleExtents, tickLabelBandPx, tickLabelGapPx, tickLabelReachPx, tickLabelWidthsPx,
} from '../shared/axis.js';
import { measuredLegendReserve, drawLegendForLayout } from '../shared/legend.js';
import { drawAxisTick, strokeAxisSegment, strokeValueGridlineH, valGridStroke, valMinorGridStroke, drawCatMajorGridlines, catGridStroke, catMinorGridStroke, valAxisReversed, catAxisReversed, drawValMajorGridlines, formatPrimaryValueAxisTick, formatAxisTickWithUnits, axisLabelPx, horizontalLabelRoomPx, horizontalTickLabels } from '../shared/axis.js';
import { forEachErrorBarEndpoint, drawSecondaryValueAxis, secondaryAxisSpace, secondaryLabelLinePt } from '../shared/secondary-axis.js';
import type { SecondaryAxisScale } from '../shared/secondary-axis.js';
import { drawChartTitleForLayout, officeTitleBand } from '../shared/title.js';
import { scatterXValue } from '../shared/scatter-geometry.js';
import type { BubbleGroupSettings } from '../shared/scatter-geometry.js';
import { drawScatterSeriesLayer, scatterSmoothCurveExtent } from '../shared/scatter-paint.js';
import { axisCrossingValue, farAxisSides } from '../shared/line-decorations.js';
import { authoredExtraLinesHeight, axisLabelLineHeightPx, fillAuthoredText } from '../chart-text-lines.js';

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
  // Shared frame bands, see officeTitleBand and OFFICE_AXIS_PT. Scatter's X
  // axis is a numeric value axis, so the bottom band holds its single line of
  // X-value labels (sized like any value-axis label).
  const titleBand = officeTitleBand(ctx, chart, w, h, ptToPx);
  const titleFontPx = titleBand.fontPx;
  const titleTopPad = titleBand.topPad;
  const xAxLabelFontPx = axisLabelPx(chart.catAxisFontSizeHpt, h, ptToPx);
  const yAxLabelFontPx = axisLabelPx(chart.valAxisFontSizeHpt, h, ptToPx);
  const leg = measuredLegendReserve(ctx, chart, w, h, ptToPx);
  const { legRightW, legLeftW, legTopH, legBottomH } = chartLegendBands(
    leg, chart.legendOverlay === true,
  );
  const xLabelBox = axisLabelBox(ctx, chart, 'cat');
  const yLabelBox = axisLabelBox(ctx, chart, 'val');
  const axisTitles = primaryAxisTitleExtents(ctx, chart, w, h, ptToPx);

  // Title placement — manual layout overrides the auto position.
  drawChartTitleForLayout(ctx, chart, x, y, w, h, y + titleTopPad, titleFontPx, titleBand.lines);

  const yLabelLineH = !chart.valAxisHidden && chart.valAxisTickLabelPos !== 'none' && yLabelBox
    ? yLabelBox.height * yAxLabelFontPx : 0;
  const xLabelBandH = !chart.catAxisHidden && chart.catAxisTickLabelPos !== 'none' && xLabelBox
    ? tickLabelBandPx(
      tickLabelGapPx(xLabelBox, xAxLabelFontPx, 'below', ptToPx, 0), xLabelBox.height * xAxLabelFontPx, ptToPx,
    ) : 0;
  const topH = titleBand.bandH + legTopH;
  // For the scales whose labels are measured below.
  const estimatedPads = plotVerticalPads(
    h, ptToPx, { bottom: { band: xLabelBandH, title: axisTitles.cat }, top: {}, lineH: yLabelLineH }, topH, legBottomH,
  );
  const phEst = h - estimatedPads.t - estimatedPads.b;

  // Plot area placement: honor `<c:plotArea><c:manualLayout>` when present.
  // ECMA-376: layoutTarget="inner" (default) describes the inner plot rect
  // (no axes / labels); "outer" includes axes. For scatter we treat both
  // identically (the inner padding stays the same). The pad is pure arithmetic
  // and is ignored by computeChartFrame when the manual layout applies.
  const secondaryYFontPx = chartTextFontSizePx(secondaryY?.fontSizeHpt, ptToPx) ?? yAxLabelFontPx;
  const secondaryYLinePt = secondaryLabelLinePt(ctx, chart, secondaryY, secondaryYFontPx, ptToPx);
  const provisionalSecondaryY = secondaryY
    ? planNumericValueAxis({
        dataMin: secondaryExtent.y.min,
        dataMax: secondaryExtent.y.max,
        explicitMin: secondaryY.min,
        explicitMax: secondaryY.max,
        axisLenPt: Math.max(1, phEst / ptToPx),
        axisOrientation: 'vertical',
        labelLinePt: secondaryYLinePt,
        majorUnit: secondaryY.majorUnit,
        minorUnit: secondaryY.minorUnit,
        needMinor: secondaryY.minorGridlines === true
          || (secondaryY.minorTickMark != null && secondaryY.minorTickMark !== 'none'),
        logBase: secondaryY.logBase,
        reversed: secondaryY.orientation === 'maxMin',
      })
    : null;
  const secondaryYSpace = secondaryAxisSpace(
    ctx, chart, secondaryY, secondaryY && provisionalSecondaryY && !secondaryY.hidden && secondaryY.tickLabelPos !== 'none'
      ? provisionalSecondaryY.majorTicks.map(value => formatAxisTickWithUnits(
        value, secondaryY.formatCode, chart.date1904, secondaryY.displayUnits, chartFormatSections(secondaryY),
        chart.regionalFormat,
      )) : [],
    secondaryYFontPx, w, ptToPx,
  );
  const secondaryXFontPx = chartTextFontSizePx(secondaryX?.fontSizeHpt, ptToPx) ?? xAxLabelFontPx;
  const secondaryXBox = secondaryX ? axisLabelBox(ctx, chart, secondaryX) : undefined;
  const secondaryXGapPx = tickLabelGapPx(secondaryXBox, secondaryXFontPx, 'below', ptToPx, 0);
  const secondaryXLabelBandH = secondaryX && secondaryXBox && !secondaryX.hidden && secondaryX.tickLabelPos !== 'none'
    ? tickLabelBandPx(secondaryXGapPx, secondaryXBox.height * secondaryXFontPx, ptToPx) : 0;
  const formatXTick = (value: number): string => formatAxisTickWithUnits(value, chart.catAxisFormatCode, chart.date1904,
    chart.catAxisDisplayUnits, chartFormatSections(chart, 'catAxisFormat'), chart.regionalFormat);
  const formatSecondaryXTick = (value: number): string => secondaryX
    ? formatAxisTickWithUnits(value, secondaryX.formatCode, chart.date1904,
      secondaryX.displayUnits, chartFormatSections(secondaryX), chart.regionalFormat) : '';
  const xLabelRoomPx = horizontalLabelRoomPx(w - legLeftW - legRightW, ptToPx, [axisTitles.val, secondaryYSpace.title]);
  const xTickLabels = xLabelBandH > 0
    ? horizontalTickLabels(ctx, chart, 'cat', xAxLabelFontPx, ptToPx, xLabelRoomPx, formatXTick) : undefined;
  const secondaryXTickLabels = secondaryX && secondaryXLabelBandH > 0
    ? horizontalTickLabels(ctx, chart, secondaryX, secondaryXFontPx, ptToPx, xLabelRoomPx, formatSecondaryXTick) : undefined;
  // Value tick labels with authored breaks (a number format containing a line
  // feed) stack lines: Y labels are centred on their ticks (the top label
  // rises half its extra lines), bottom X labels hang downward and top
  // secondary X labels grow upward. Counted on provisional scales (a horizontal
  // axis is about 70 % of the chart long); exactly 0 without breaks.
  const provisionalPlan = (
    extent: { min: number; max: number },
    explicitMin: number | null | undefined,
    explicitMax: number | null | undefined,
    axisLenPx: number,
    axisOrientation: 'vertical' | 'horizontal',
    majorUnit: number | null | undefined,
    logBase: number | null | undefined,
    reversed: boolean,
    xTickLabels?: HorizontalTickLabels,
  ) => planNumericValueAxis({
    dataMin: explicitMin ?? extent.min,
    dataMax: explicitMax ?? extent.max,
    explicitMin,
    explicitMax,
    axisLenPt: Math.max(1, axisLenPx / ptToPx),
    axisOrientation,
    labelLinePt: axisOrientation === 'vertical' ? yLabelLineH / ptToPx : xTickLabels,
    majorUnit,
    minorUnit: null,
    needMinor: false,
    logBase,
    reversed,
  });
  const primaryYProvisional = provisionalPlan(
    primaryExtent.y, chart.valMin, chart.valMax, phEst, 'vertical',
    chart.valAxisMajorUnit, chart.valAxisLogBase, valAxisReversed(chart),
  );
  const primaryXProvisional = provisionalPlan(
    primaryExtent.x,
    chart.catAxisMin ?? (textBubbleOrdinalMax == null ? null : 0),
    chart.catAxisMax ?? textBubbleOrdinalMax,
    w * 0.7, 'horizontal', chart.catAxisMajorUnit, chart.catAxisLogBase, catAxisReversed(chart),
    xTickLabels,
  );
  // The label band moves with labels at the far edge (top, or right for the Y
  // axis). A visible secondary axis already owns that edge, so an axis there
  // keeps its ticks and nextTo labels on the plot side.
  const farSides = (
    hidden: boolean,
    secondary: ChartModel['secondaryValAxis'],
    crossed: NumericValueAxisPlan,
    crossesAt: number | null | undefined,
    crosses: string | null | undefined,
    labelPos: string | null | undefined,
  ) => {
    if (hidden) return { axis: false, labels: false };
    const far = farAxisSides(crossed, crossed.fraction, crossesAt, crosses, labelPos);
    if (!secondary || secondary.hidden === true) return far;
    return { axis: false, labels: far.labels && (labelPos ?? 'nextTo') !== 'nextTo' };
  };
  const { axis: xAxisFar, labels: xLabelsAbove } = farSides(
    chart.catAxisHidden, secondaryX, primaryYProvisional,
    chart.catAxisCrossesAt, chart.catAxisCrosses, chart.catAxisTickLabelPos,
  );
  const { axis: yAxisFar, labels: yLabelsRight } = farSides(
    chart.valAxisHidden, secondaryY, primaryXProvisional,
    chart.valAxisCrossesAt, chart.valAxisCrosses, chart.valAxisTickLabelPos,
  );
  const yLabels = yLabelLineH > 0
    ? primaryYProvisional.majorTicks.map(value => formatPrimaryValueAxisTick(chart, value, false)) : [];
  const xLabels = xLabelBandH > 0
    ? primaryXProvisional.majorTicks.map(formatXTick)
    : [];
  const primaryYLabelExtraH = authoredExtraLinesHeight(yLabels, axisLabelLineHeightPx(yAxLabelFontPx));
  const primaryXLabelExtraH = authoredExtraLinesHeight(xLabels, axisLabelLineHeightPx(xAxLabelFontPx));
  const secondaryXLabelExtraH = secondaryX && !secondaryX.hidden && secondaryX.tickLabelPos !== 'none'
    ? authoredExtraLinesHeight(
      provisionalPlan(
        secondaryExtent.x, secondaryX.min, secondaryX.max, w * 0.7, 'horizontal',
        secondaryX.majorUnit, secondaryX.logBase, secondaryX.orientation === 'maxMin', secondaryXTickLabels,
      ).majorTicks.map(formatSecondaryXTick),
      axisLabelLineHeightPx(secondaryXFontPx),
    )
    : 0;
  // Primary X labels drawn above the top plot edge grow upward, so their
  // extra lines belong to the top band rather than the bottom one.
  const valueLabelTopExtraH = Math.max(
    Math.max(primaryYLabelExtraH, secondaryYSpace.extraLinesH) / 2,
    secondaryXLabelExtraH,
  ) + (xLabelsAbove ? primaryXLabelExtraH : 0);
  const primaryXLabelBottomExtraH = xLabelsAbove ? 0 : primaryXLabelExtraH;
  // Labels next to an axis inside the plot need less room outside it.
  const inside = (
    crossed: NumericValueAxisPlan, crossesAt: number | null | undefined, crosses: string | null | undefined,
    labelPos: string | null | undefined, logBase: number | null | undefined,
  ): number => (labelPos ?? 'nextTo') === 'nextTo'
    ? crossed.fraction(axisCrossingValue(crossesAt, crosses, crossed.min, crossed.max, logBase)) : 0;
  const vertical = plotVerticalPads(h, ptToPx, {
    bottom: {
      band: xLabelsAbove ? 0 : xLabelBandH, title: axisTitles.cat,
      inside: inside(primaryYProvisional, chart.catAxisCrossesAt, chart.catAxisCrosses, chart.catAxisTickLabelPos, chart.valAxisLogBase),
    },
    top: { band: secondaryXLabelBandH + (xLabelsAbove ? xLabelBandH : 0) },
    lineH: yLabelLineH,
  }, topH, primaryXLabelBottomExtraH + legBottomH);
  const reach = xLabelBandH > 0 ? tickLabelReachPx(
    ctx, chart, 'cat', xAxLabelFontPx, [0, xLabels.length - 1].flatMap(index => xLabels[index] == null
      ? [] : [[primaryXProvisional.fraction(primaryXProvisional.majorTicks[index]), xLabels[index]] as const]), w,
  ) : undefined;
  const yLabelGapPx = tickLabelGapPx(yLabelBox, yAxLabelFontPx, 'beside', ptToPx, 0);
  const {
    frame: scatterFrame, valLabelMaxW: yLabelMaxW, secLabelW: secondaryYLabelW, secLabelMaxW: secondaryYLabelMaxW,
  } = frameBetweenLabels(
    [Math.max(0, ...tickLabelWidthsPx(ctx, chart, 'val', yAxLabelFontPx, yLabels)), secondaryYSpace.textW],
    chart.plotAreaManualLayout != null,
    (yLabelW, secondaryW) => {
      const band = yLabels.length > 0 ? tickLabelBandPx(yLabelGapPx, yLabelW, ptToPx) : 0;
      const secondaryBand = secondaryYSpace.gapW > 0 ? secondaryW + secondaryYSpace.gapW : 0;
      const [left, right] = plotSideSpacePx(w, ptToPx, [
        {
          band: yLabelsRight ? 0 : band, title: axisTitles.val,
          inside: inside(primaryXProvisional, chart.valAxisCrossesAt, chart.valAxisCrosses, chart.valAxisTickLabelPos, chart.catAxisLogBase),
        },
        { band: secondaryBand + (yLabelsRight ? band : 0), title: secondaryYSpace.title },
      ], { reach });
      return computeChartFrame(chart, x, y, w, h, ptToPx, {
        titleBand, legendReserve: leg, honorPlotAreaManualLayout: true,
        pad: {
          t: vertical.t + valueLabelTopExtraH, b: vertical.b,
          l: legLeftW + left.labels + left.title, r: legRightW + right.labels + right.title,
        },
      });
    },
  );
  const { px0, py0, pw, ph } = scatterFrame.plotRect;
  if (pw <= 0 || ph <= 0) {
    drawLegendForLayout(ctx, chart, leg, x, y, w, h, px0, py0, pw, ph, titleBand.bandH + 2, ptToPx);
    return;
  }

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
    labelLinePt: yLabelLineH / ptToPx,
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
    labelLinePt: xTickLabels,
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
        labelLinePt: secondaryXTickLabels,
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
        labelLinePt: secondaryYLinePt,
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
  // axis's scale and orientation; min/max follow a reversed axis to the other
  // edge.
  const xAxisY = toY(axisCrossingValue(chart.catAxisCrossesAt, chart.catAxisCrosses, yMin, yMax, chart.valAxisLogBase));
  const yAxisX = toX(axisCrossingValue(chart.valAxisCrossesAt, chart.valAxisCrosses, xMin, xMax, chart.catAxisLogBase));

  // Y-axis gridlines + labels + major tick marks. Scatter has no baseline
  // special-case, so it strokes every gridline in the resolved color/width.
  const grid = valGridStroke(chart, ptToPx);
  if (!chart.valAxisHidden) {
    const yTickFontPx = chart.valAxisFontSizeHpt != null
      ? axisLabelPx(chart.valAxisFontSizeHpt, h, ptToPx)
      : Math.max(8, Math.min(11, ph / 20));
    const yLabelAscentPx = yLabelBox && yLabelBox.ascent * yAxLabelFontPx;
    const yTickGap = tickLabelGapPx(yLabelBox, yTickFontPx, 'beside', ptToPx, 0);
    ctx.font = chartFontCss(
      yTickFontPx,
      chartFontFamily(chart, chart.valAxisFontFace, 'minor'),
      chart.valAxisFontBold ?? false,
      chart.valAxisFontItalic ?? false,
    );
    const yAxisLineColor = chart.valAxisLineColor ? `#${chart.valAxisLineColor}` : undefined;
    const yAxisLineWidth = axisLineWidthPx(chart.valAxisLineWidthEmu, ptToPx);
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
        const nextTo = (chart.valAxisTickLabelPos ?? 'nextTo') === 'nextTo';
        ctx.textAlign = yLabelsRight ? 'left' : 'right';
        const labelX = yLabelsRight ? px0 + pw + yTickGap : (nextTo ? yAxisX : px0) - yTickGap;
        ctx.textBaseline = 'middle';
        fillAuthoredText(ctx, formatPrimaryValueAxisTick(chart, v, false), labelX, gy, axisLabelLineHeightPx(yTickFontPx), yLabelMaxW);
      }
      // Scatter keeps its own undefined colour default (→ drawAxisTick's '#888'),
      // so only the width formula is shared. `axisLineWidthPx`'s 1 px fallback is
      // equivalent to undefined here (drawAxisTick treats both as a hairline).
      drawAxisTick(ctx, chart.valAxisMajorTickMark, 'val', yAxisX, gy, yAxisLineColor, yAxisLineWidth, yAxisFar, chart.valAxisLineHidden, 'major', ptToPx, chart.valAxisLineDash, yLabelAscentPx);
    }
    if (chart.valAxisMinorTickMark && chart.valAxisMinorTickMark !== 'none') {
      for (const value of yMinorTicks) {
        drawAxisTick(ctx, chart.valAxisMinorTickMark, 'val', yAxisX, toY(value), yAxisLineColor, yAxisLineWidth, yAxisFar, chart.valAxisLineHidden, 'minor', ptToPx, chart.valAxisLineDash, yLabelAscentPx);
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
    const xLabelAscentPx = xLabelBox && xLabelBox.ascent * xAxLabelFontPx;
    const tickGap = tickLabelGapPx(xLabelBox, tickFontPx, 'below', ptToPx, 0);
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
    const labelRuleY = xLabelsAbove ? py0 : labelPos === 'nextTo' ? xAxisY : py0 + ph;
    for (const v of xMajorTicks) {
      const gx = toX(v);
      if (labelPos !== 'none') {
        drawCategoryTickLabel(
          ctx,
          formatXTick(v),
          gx, labelRuleY, tickGap, xLabelsAbove, 0, xLabelBox, tickFontPx,
        );
      }
      drawAxisTick(ctx, chart.catAxisMajorTickMark, 'cat', xAxisY, gx, xAxisLineColor, lineWidth, xAxisFar, chart.catAxisLineHidden, 'major', ptToPx, chart.catAxisLineDash, xLabelAscentPx);
    }
    if (chart.catAxisMinorTickMark && chart.catAxisMinorTickMark !== 'none') {
      for (const value of xMinorTicks) {
        drawAxisTick(ctx, chart.catAxisMinorTickMark, 'cat', xAxisY, toX(value), xAxisLineColor, lineWidth, xAxisFar, chart.catAxisLineHidden, 'minor', ptToPx, chart.catAxisLineDash, xLabelAscentPx);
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
    range: { min: number; max: number },
    displayUnits?: ChartDisplayUnits | null,
    bubbleSettings?: BubbleGroupSettings,
  ): void => {
    if (entries.length === 0) return;
    drawScatterSeriesLayer(
      ctx, chart, entries, useIndexX, xMap, yMap, r,
      px0, py0, pw, ph, ptToPx, isBubble, style,
      { x, y, w, h }, range, displayUnits, shapeRotationDeg, bubbleSettings,
    );
  };
  if (chart.plotGroups == null) {
    const isBubble = chart.chartType === 'bubble';
    const style = isBubble ? 'marker' : (chart.scatterStyle ?? 'marker');
    drawNumericEntries(
      primaryEntries, isBubble, style, toX, toY,
      yAxisPlan, chart.valAxisDisplayUnits,
    );
    if (secondaryEntries.length > 0 && secondaryXPlan && secondaryYPlan) {
      drawNumericEntries(
        secondaryEntries, isBubble, style, toSecondaryX, toSecondaryY,
        secondaryYPlan, secondaryY?.displayUnits,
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
        usesSecondaryY && secondaryYPlan ? secondaryYPlan : yAxisPlan,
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
    const fontPx = secondaryXFontPx;
    const labelAscentPx = secondaryXBox && secondaryXBox.ascent * fontPx;
    ctx.font = chartFontCss(
      fontPx,
      chartFontFamily(chart, secondaryX.fontFace, 'minor'),
      secondaryX.fontBold ?? false,
      secondaryX.fontItalic ?? false,
    );
    ctx.fillStyle = secondaryX.fontColor ? `#${secondaryX.fontColor}` : '#555';
    ctx.textAlign = 'center';
    for (const value of secondaryXPlan.majorTicks) {
      const sx = toSecondaryX(value);
      if (secondaryX.tickLabelPos !== 'none') {
        drawCategoryTickLabel(
          ctx,
          formatSecondaryXTick(value),
          sx, py0, secondaryXGapPx, true, 0, secondaryXBox, fontPx,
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
      extent: [secondaryYPlan.min, secondaryYPlan.max],
      majorLines: secondaryYPlan.majorTicks,
      minorTicks: secondaryYPlan.minorTicks,
      makeToY: () => toSecondaryY,
    };
    drawSecondaryValueAxis(
      ctx, chart, secondaryY, scale, toSecondaryY, r,
      px0, py0, pw, ph, ptToPx,
      secondaryYFontPx,
      secondaryYSpace.gapW > 0 ? secondaryYLabelW + secondaryYSpace.gapW : 0,
      chart.valAxisFontColor ? `#${chart.valAxisFontColor}` : '#555',
      undefined, undefined, secondaryYLabelMaxW,
    );
  }

  drawLegendForLayout(ctx, chart, leg, x, y, w, h, px0, py0, pw, ph, titleBand.bandH + 2, ptToPx);
  drawAxisTitles(ctx, chart, x, y, w, h, px0, py0, pw, ph, legLeftW, legBottomH, axisTitleFontPx(chart.catAxisTitleFontSizeHpt, ptToPx),
    axisTitleFontPx(chart.valAxisTitleFontSizeHpt, ptToPx), false, undefined, axisTitles);
}
