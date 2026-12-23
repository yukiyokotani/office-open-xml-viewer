// Automatic plot rectangle of the classic line, area and stock charts.
import type { ChartModel, ChartRect } from '../../types/chart';
import { authoredExtraLinesHeight, axisLabelLineHeightPx } from '../chart-text-lines.js';
import {
  AXIS_OUTER_TEXT_MARGIN_PT, catAxisLabelBandH, categoryTickLabelGapPx, chartAxisTitleBands,
  chartLegendBands, chartManualOuterAxisInsets, computeChartFrame, plotBottomPadPx, plotRightPad, valueTickLabelGapPx,
} from '../layout.js';
import type { ChartLegendReserve, ChartPad, ChartTitleBand } from '../layout.js';
import {
  axisLabelBox, axisLabelPx, catLabelsVisible, chartDateAxisPlan, categoryLabelDepth, categoryLabelReachPx, formatPrimaryValueAxisTick, frameBetweenLabels,
  fitTurnedLabelInsets, moveOuterAxisInsets, plotSideSpacePx, plotVerticalPads, primaryAxisTitleExtents, tickLabelBandPx, tickLabelGapPx, turnedLabelHangs,
  tickLabelWidthsPx, valueAxisPlacement, type ValueAxisPlan,
} from './axis.js';
import {
  chartDataTableBaseHeight, chartDataTableGap, chartDataTableHeaderWidth, chartDataTableSharesCategoryAxis, chartHasDataTable,
} from './data-table.js';
import { categoryAxisCrossingValue, farAxisSides } from './line-decorations.js';
import { dateLabelFraction, type SecondaryAxisSpace } from './secondary-axis.js';

/** What the axes, titles, legend and data table leave for the plot. The plot
 *  height sets the value scales, whose labels set its width, so the caller plans
 *  them for `heightPx` and then asks for the `frame`. The ChartEx Pareto line,
 *  whose layout is unmeasured, keeps the older bands. `unsizedGapsPx` are the
 *  gaps of value and category labels without a size in an authored outer layout. */
export function categoryPlotSpace(
  ctx: CanvasRenderingContext2D, chart: ChartModel, { x, y, w, h }: ChartRect, ptToPx: number,
  titleBand: ChartTitleBand, leg: ChartLegendReserve | null,
  cats: readonly string[], catsNumeric: boolean | undefined, unsizedGapsPx: readonly [number, number],
) {
  const { legRightW, legLeftW, legTopH, legBottomH } = chartLegendBands(leg, chart.legendOverlay === true);
  const catFontPx = axisLabelPx(chart.catAxisFontSizeHpt, h, ptToPx);
  const valFontPx = axisLabelPx(chart.valAxisFontSizeHpt, h, ptToPx);
  const catBox = axisLabelBox(ctx, chart, 'cat');
  const valBox = axisLabelBox(ctx, chart, 'val');
  const chartExGaps = [
    chart.valAxisFontSizeHpt != null ? valueTickLabelGapPx(valFontPx) : unsizedGapsPx[0],
    chart.catAxisFontSizeHpt != null ? categoryTickLabelGapPx(catFontPx) : unsizedGapsPx[1],
  ];
  const catLabelGapPx = tickLabelGapPx(
    catBox, catFontPx, 'below', ptToPx, chartExGaps[1], chart.catAxisLabelOffsetPercent,
  );
  const titleBands = chartAxisTitleBands(chart, w, h, ptToPx);
  const axisTitles = valBox && primaryAxisTitleExtents(ctx, chart, ptToPx);
  const hasDataTable = chartHasDataTable(chart);
  const tableOwnsCategoryLabels = hasDataTable && chartDataTableSharesCategoryAxis(chart);
  const dataTableBaseH = chartDataTableBaseHeight(chart, ptToPx);
  const dataTableHeaderW = chartDataTableHeaderWidth(ctx, chart, ptToPx);
  const showsValueLabels = !chart.valAxisHidden && chart.valAxisTickLabelPos !== 'none';
  const showsCategoryLabels = !chart.catAxisHidden && !tableOwnsCategoryLabels && catLabelsVisible(chart);

  const topH = titleBand.bandH + legTopH;
  const turned = showsCategoryLabels && catBox ? categoryLabelDepth(
    ctx, chart, cats, catsNumeric, catFontPx, catBox.height * catFontPx,
    h - topH - legBottomH - (axisTitles?.cat ?? 0), w,
    axisPx => chartDateAxisPlan(chart, cats, undefined, dateLabelFraction(ctx, chart, cats, catFontPx, axisPx)),
  ) : undefined;
  const categoryBandH = turned ? tickLabelBandPx(catLabelGapPx, turned.depth, ptToPx) : 0;
  const dataTableGap = chartDataTableGap(chart, catFontPx, categoryBandH);

  const bottomH = dataTableBaseH + dataTableGap + legBottomH;
  const verticalPads = (labelsAt: number, labelsAbove: boolean): { t: number; b: number } => {
    if (!catBox || !valBox || !axisTitles) {
      const t = topH + valFontPx / 2 + 2;
      return { t, b: plotBottomPadPx(
        h, t, catAxisLabelBandH(catFontPx, chart.catAxisLabelOffsetPercent), titleBands.catBandH + bottomH, ptToPx,
      ) };
    }
    return plotVerticalPads(h, ptToPx, {
      bottom: { band: labelsAbove || hasDataTable ? 0 : categoryBandH, inside: labelsAt, title: axisTitles.cat, table: hasDataTable },
      top: { band: labelsAbove ? categoryBandH : 0 },
      lineH: showsValueLabels ? valBox.height * valFontPx : 0,
    }, topH, bottomH);
  };
  const estimated = verticalPads(0, false);

  return {
    legRightW, legLeftW, legBottomH, catFontPx, valFontPx, catBox, valBox,
    catLabelAscentPx: catBox && catBox.ascent * catFontPx, valLabelAscentPx: valBox && valBox.ascent * valFontPx,
    catLabelGapPx, valLabelGapPx: tickLabelGapPx(valBox, valFontPx, 'beside', ptToPx, chartExGaps[0]),
    catTitlePx: titleBands.catFontPx, valTitlePx: titleBands.valFontPx, axisTitles,
    hasDataTable, tableOwnsCategoryLabels, dataTableGap, dataTableBaseH,
    heightPx: h - estimated.t - estimated.b + (turned?.extraPx ?? 0) + (axisTitles?.catExtraH ?? 0),
    /** Height that turned labels and further title lines take from an automatic
     *  plot, not from its scale. */
    unscaledPx: chart.plotAreaManualLayout ? 0 : (turned?.extraPx ?? 0) + (axisTitles?.catExtraH ?? 0),
    valLabelLinePt: showsValueLabels && valBox ? valBox.height * valFontPx / ptToPx : undefined,
    /** Longest text of a turned category label, whose room an inner layout authors. */
    turnedLabelMaxPx: chart.plotAreaManualLayout?.layoutTarget === 'inner' ? undefined : turned?.maxWidthPx,
    /** `edges`: the axes and their labels stand at the left and bottom edge of the
     *  plot whatever the file says. `drawnFontPx` is the size of the painted
     *  value labels. */
    frame(plan: ValueAxisPlan, percent: boolean, sec: SecondaryAxisSpace, {
      edges = false, drawnFontPx = valFontPx,
    } = {}) {
      const valueAxis = edges ? { axis: 0, labels: 0, labelsFar: false } : valueAxisPlacement(chart, cats);
      const valueRight = valueAxis.labels === 1 && valueAxis.labelsFar;
      const categorySides = farAxisSides(
        plan, plan.frac, chart.catAxisCrossesAt, chart.catAxisCrosses, chart.catAxisTickLabelPos,
      );
      const categoryLabelsAbove = !edges && categorySides.labels && !chart.catAxisHidden && !tableOwnsCategoryLabels;
      const vertical = verticalPads(
        !edges && (chart.catAxisTickLabelPos ?? 'nextTo') === 'nextTo'
          ? plan.frac(categoryAxisCrossingValue(chart, plan.min, plan.max, percent)) : 0,
        categoryLabelsAbove,
      );
      const labels = showsValueLabels ? plan.majorLines.map(value => formatPrimaryValueAxisTick(chart, value, percent)) : [];
      // Value tick labels with authored breaks (a number format containing a
      // line feed) are centred on their ticks, so the top label rises half its
      // extra lines above the single-line reserve. Exactly 0 without breaks.
      const topExtraH = Math.max(
        authoredExtraLinesHeight(labels, axisLabelLineHeightPx(drawnFontPx)), sec.extraLinesH,
      ) / 2;
      const reach = catBox && showsCategoryLabels ? categoryLabelReachPx(ctx, chart, cats, catsNumeric, catFontPx, w) : undefined;
      const hangs = turned && turnedLabelHangs(ctx, chart, cats, catsNumeric, catFontPx, {
        above: categoryLabelsAbove, maxWidthPx: turned.maxWidthPx, datePlans: turned.datePlans,
      });
      const valGapPx = tickLabelGapPx(valBox, drawnFontPx, 'beside', ptToPx, chartExGaps[0]);
      const side = (width: number): { band: number; inside: number } => ({
        band: showsValueLabels ? tickLabelBandPx(valGapPx, width, ptToPx) : 0,
        inside: valueAxis.labelsFar ? 1 - valueAxis.labels : valueAxis.labels,
      });
      const fitted = frameBetweenLabels(
        [Math.max(0, ...tickLabelWidthsPx(ctx, chart, 'val', drawnFontPx, labels)), sec.textW],
        chart.plotAreaManualLayout?.layoutTarget === 'inner',
        (valueW, secondaryW) => {
          const secBandW = sec.gapW > 0 ? secondaryW + sec.gapW : 0;
          const edgePx = catBox ? tickLabelBandPx(0, 0, ptToPx) : 0;
          const pad: ChartPad = {
            t: vertical.t + topExtraH, b: vertical.b,
            // The 100 % tick of the ChartEx Pareto needs more than the estimate.
            l: legLeftW + Math.max(valFontPx * 2.2, valueW) + 10 + titleBands.valBandW,
            r: legRightW + plotRightPad(leg, chart.legendOverlay === true, w * 0.05) + secBandW + sec.titleW,
          };
          if (axisTitles) {
            const [left, right] = plotSideSpacePx(w, ptToPx, [
              { ...(valueAxis.labelsFar ? {} : side(valueW)), title: valueRight ? 0 : axisTitles.val },
              valueAxis.labelsFar ? { ...side(valueW), title: valueRight ? axisTitles.val : 0 }
                : { band: secBandW, title: sec.title },
            ], { reach, hangs, hangSize: w - legLeftW - legRightW });
            pad.l = legLeftW + Math.max(left.labels + left.title, dataTableHeaderW);
            pad.r = legRightW + right.labels + right.title;
          }
          const manualOuterInsets = chartManualOuterAxisInsets({
            valAxisHidden: chart.valAxisHidden,
            catAxisHidden: chart.catAxisHidden,
            valLabelWidth: valueW,
            valLabelFontPx: drawnFontPx,
            catLabelFontPx: turned?.depth ?? catFontPx * (catBox?.height ?? 1),
            valLabelGapPx: valGapPx,
            catLabelGapPx,
            outerTextMarginPx: AXIS_OUTER_TEXT_MARGIN_PT * ptToPx,
            valTitleBandW: titleBands.valBandW,
            catTitleBandH: titleBands.catBandH,
            // Without the margin outside the labels.
            secondaryBandW: Math.max(0, secBandW + sec.titleW - edgePx),
            valLabelExtraTopPx: topExtraH,
          });
          moveOuterAxisInsets(manualOuterInsets, valueRight, categoryLabelsAbove, titleBands.catBandH);
          if (hangs) fitTurnedLabelInsets(manualOuterInsets, hangs, (chart.plotAreaManualLayout?.w ?? 1) * w);
          return computeChartFrame(chart, x, y, w, h, ptToPx, {
            titleBand, legendReserve: leg, pad, honorPlotAreaManualLayout: true,
            manualOuterInsets: edges && !(hangs && hangs.length > 0) ? undefined : manualOuterInsets,
          });
        },
      );
      const secLabelBandW = sec.gapW > 0 ? fitted.secLabelW + sec.gapW : 0;
      return {
        ...fitted.frame.plotRect, valLabelMaxW: fitted.valLabelMaxW, secLabelMaxW: fitted.secLabelMaxW, secLabelBandW,
        // Without the margin outside the labels.
        secondaryW: Math.max(0, secLabelBandW + sec.titleW - tickLabelBandPx(0, 0, ptToPx)),
        valueAxis, valueRight, categorySides, categoryLabelsAbove,
      };
    },
  };
}
