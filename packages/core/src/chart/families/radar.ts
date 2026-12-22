// Classic radar chart family.
import type { ChartModel, ChartRect } from '../../types/chart';

import { classicDataPointFillDecision } from '../classic-data-point-style.js';

import { chartStyleEffectOwner, paintChartStyleEffects } from '../style-effects.js';

import {
  effectiveMarkerSymbol,
  hasVisiblePointMarkerOverride,
  markersSuppressedByChartStyle,
  markerFillColorFor,
  markerFillPaintFor,
} from '../marker-style.js';

import { computeChartFrame } from '../layout.js';
import { automaticRadarMajorUnit, planNumericValueAxis } from '../axis-scale.js';
import { axisLineWidthPx, resolveAxisLine } from '../axis-style.js';
import { chartFormatSections, formatCategoryLabelText } from '../chart-number-format.js';
import {
  authoredTextLines, axisLabelLineHeightPx, fillAuthoredText, fillSideLabelLines, measureAuthoredTextWidth,
} from '../chart-text-lines.js';
import { categoryLabelOffsetPx } from '../category-spacing.js';

import { chartDataPointStyleRole, chartSeriesVariesByPoint } from '../effective-style.js';

import { paintPlotAreaFrame } from '../plot-area-frame.js';

import { hexToRgba } from '../../shape/paint.js';

import { chartColor, indexPointOverrides, applyClassicStyleLine, paintClassicVaryingLineSegments, chartExSeriesFormatIndex } from '../shared/palette.js';
import type { IndexedLinePoint } from '../shared/palette.js';
import { chartFontFamily, chartFontCss } from '../shared/fonts.js';
import { measuredLegendReserve, drawLegendForLayout } from '../shared/legend.js';
import { drawAxisTick, valGridStroke, valMinorGridStroke, valAxisReversed, drawValMajorGridlines, formatPrimaryValueAxisTick, axisLabelPx, axisLabelAscentPx, catLabelsVisible, wrapMeasuredText } from '../shared/axis.js';
import { drawChartTitleForLayout } from '../shared/title.js';
import { chartCategories, chartCategoriesNumeric } from '../category-spacing.js';
import { drawChartMarker } from '../shared/markers.js';
import { clamp } from '../shared/geometry.js';
import { paintClassicDataPointPath } from '../shared/chartex-style.js';

/** The part of the plot width (of the chart width under a manual layout) that
 * a category label beside the ring may always take. Word gives such labels
 * about a fifth of the chart in its PDFs of radar charts 82 mm wide. */
const RADAR_LABEL_WIDTH_FRACTION = 0.2;

// ═══════════════════════════════════════════════════════════════════════════
// Radar / Spider chart
// ═══════════════════════════════════════════════════════════════════════════
export function renderRadarChart(
  ctx: CanvasRenderingContext2D,
  chart: ChartModel,
  r: ChartRect,
  ptToPx: number,
  shapeRotationDeg = 0,
): void {
  const { x, y, w, h } = r;
  const cats = chartCategories(chart);
  const catsNumeric = chartCategoriesNumeric(chart);
  const n = cats.length; if (n < 3) return;

  // Shared frame (radial form). Radar uses title pads 0.035 / 0.035 and the
  // default 0.22 side-legend reserve (unlike pie's 0.28). Params keep pixels
  // unchanged.
  const leg = measuredLegendReserve(ctx, chart, w, h, ptToPx);
  const frame = computeChartFrame(chart, x, y, w, h, ptToPx, {
    titleTopPadFrac: 0.035,
    titleBottomPadFrac: 0.035,
    legendReserve: leg,
    radialGapFrac: 0.02,
    honorPlotAreaManualLayout: true,
  });
  const titleFontPx = frame.title.fontPx;
  drawChartTitleForLayout(ctx, chart, x, y, w, h, y + frame.title.topPad, titleFontPx);

  const { px0: plotLeft, py0: plotTop, pw, ph } = frame.plotRect;
  // A title band grown by authored lines can exhaust a small frame; paint no
  // plot into a non-positive rectangle, as the cartesian families do.
  if (!(pw > 0) || !(ph > 0)) {
    drawLegendForLayout(ctx, chart, leg, x, y, w, h, plotLeft, plotTop, pw, ph, frame.title.bandH + 2, ptToPx);
    return;
  }
  paintPlotAreaFrame(
    ctx, chart, plotLeft, plotTop, pw, ph, ptToPx, shapeRotationDeg,
  );
  const cx2 = frame.center.cx;
  const cy2 = frame.center.cy;
  // An explicitly sized `layoutTarget="inner"` rectangle defines the data
  // region itself (ECMA-376 §21.2.2.88), so the outer radar ring is the
  // largest circle inscribed in it. Automatic, position-only, and outer
  // layouts keep the existing label reserve.
  const manualLayout = chart.plotAreaManualLayout;
  const hasExplicitInnerSize = manualLayout?.layoutTarget === 'inner'
    && manualLayout.w != null
    && manualLayout.h != null
    && Number.isFinite(manualLayout.w)
    && Number.isFinite(manualLayout.h)
    && frame.plotAreaManualLayoutApplied;
  // Automatic radar radius (38 % of the plot): library policy (#11).
  const automaticRadius = Math.min(pw, ph) * 0.38;

  const radarCatFontPx = chart.catAxisFontSizeHpt != null
    ? axisLabelPx(chart.catAxisFontSizeHpt, h, ptToPx)
    : Math.max(8, Math.min(11, (hasExplicitInnerSize ? Math.min(pw, ph) / 2 : automaticRadius) * 0.2));
  const radarCatFont = chartFontCss(
    radarCatFontPx,
    chartFontFamily(chart, chart.catAxisFontFace, 'minor'),
    chart.catAxisFontBold ?? false,
    chart.catAxisFontItalic ?? false,
  );
  const angle0 = -Math.PI / 2;
  const spoke  = (i: number) => angle0 + (i / n) * Math.PI * 2;
  const radialLabelOffset = categoryLabelOffsetPx(12, chart.catAxisLabelOffsetPercent);
  // Spoke labels are drawn outside the ring, in the room up to the side of the
  // plot, or of the chart where a manual layout places the plot: such a plot
  // rectangle need not leave any room for them (an `inner` one is the ring).
  const labelLeftX = frame.plotAreaManualLayoutApplied ? x : plotLeft;
  const labelRightX = frame.plotAreaManualLayoutApplied ? x + w : plotLeft + pw;
  const minLabelWidthPx = (labelRightX - labelLeftX) * RADAR_LABEL_WIDTH_FRACTION;
  const radarLabels = chart.catAxisHidden || !catLabelsVisible(chart)
    ? []
    // §21.2.2.71: format numeric-serial categories via the category-axis
    // numFmt; string spoke labels pass through unchanged.
    : cats.map(cat => formatCategoryLabelText((cat ?? '').toString(), chart.catAxisFormatCode, chart.date1904, chartFormatSections(chart, 'catAxisFormat'), catsNumeric, chart.regionalFormat));
  // An automatic ring gives way to the words beside it, as in Word, down to
  // that label width and at most to half its radius.
  let rd = hasExplicitInnerSize ? Math.min(pw, ph) / 2 : automaticRadius;
  if (!frame.plotAreaManualLayoutApplied && pw / 2 - rd - radialLabelOffset < minLabelWidthPx) {
    ctx.font = radarCatFont;
    radarLabels.forEach((label, i) => {
      const reach = Math.abs(Math.cos(spoke(i)));
      if (reach <= 0.1) return;
      const wordPx = Math.max(...label.text.split(/\s+/).map(word => ctx.measureText(word).width));
      rd = Math.min(rd, (pw / 2 - Math.min(wordPx, minLabelWidthPx)) / reach - radialLabelOffset);
    });
    rd = Math.max(rd, automaticRadius / 2);
  }

  let dataMin = Infinity;
  let dataMax = -Infinity;
  for (const s of chart.series) for (const v of s.values) {
    if (v == null) continue;
    dataMin = Math.min(dataMin, v);
    dataMax = Math.max(dataMax, v);
  }
  if (!isFinite(dataMin)) { dataMin = 0; dataMax = 1; }
  if (dataMax === 0) dataMax = 1;
  const needsMinorTicks = chart.valAxisMinorTickMark != null
    && chart.valAxisMinorTickMark !== 'none';
  // An explicit `<c:valAx><c:majorUnit>` (§21.2.2.103) overrides the automatic
  // ring step. Omission uses the radar-specific radial density observed across
  // small/ordinary/large boundary charts, then the shared bounded planner.
  const radarLog = chart.valAxisLogBase != null
    && Number.isFinite(chart.valAxisLogBase)
    && chart.valAxisLogBase >= 2;
  const radarMajorUnit = chart.valAxisMajorUnit ?? (radarLog
    ? null
    : automaticRadarMajorUnit(
        chart.valMin ?? dataMin,
        chart.valMax ?? dataMax,
        rd / ptToPx,
      ));
  const radarAxisPlan = planNumericValueAxis({
    dataMin,
    dataMax,
    explicitMin: chart.valMin,
    explicitMax: chart.valMax,
    axisLenPt: rd / ptToPx,
    axisOrientation: 'vertical',
    majorUnit: radarMajorUnit,
    minorUnit: chart.valAxisMinorUnit,
    needMinor: chart.valAxisMinorGridlines === true || needsMinorTicks,
    logBase: chart.valAxisLogBase,
    reversed: valAxisReversed(chart),
  });
  const radarFrac = (value: number): number => clamp(radarAxisPlan.fraction(value), 0, 1);

  // Rings sit on the value-axis MAJOR ticks — i.e. at value `ri * step`, whose
  // radius is proportional to the value (`v / axMax`). Deriving the radius from
  // the value (not `ri / rings`) keeps the rings on the major-unit multiples
  // even when `axMax` is not an exact multiple of `step` (e.g. an explicit
  // `<c:majorUnit>` §21.2.2.103 that doesn't divide the auto-rounded max).
  const ringValues = radarAxisPlan.majorTicks.filter(value => radarFrac(value) > 0);
  const strokeRing = (value: number): void => {
    const rr = radarFrac(value) * rd;
    ctx.beginPath();
    for (let i = 0; i < n; i++) {
      const a = spoke(i);
      const px = cx2 + Math.cos(a) * rr; const py = cy2 + Math.sin(a) * rr;
      if (i === 0) ctx.moveTo(px, py); else ctx.lineTo(px, py);
    }
    ctx.closePath(); ctx.stroke();
  };
  if (chart.valAxisMinorGridlines) {
    const minorGrid = valMinorGridStroke(chart, ptToPx);
    ctx.strokeStyle = minorGrid.color;
    ctx.lineWidth = minorGrid.width;
    const previousDash = minorGrid.dash.length > 0 && ctx.getLineDash ? ctx.getLineDash() : [];
    if (minorGrid.dash.length > 0) ctx.setLineDash(minorGrid.dash);
    for (const value of radarAxisPlan.minorTicks) strokeRing(value);
    if (minorGrid.dash.length > 0) ctx.setLineDash(previousDash);
  }
  if (!chart.valAxisHidden && drawValMajorGridlines(chart)) {
    const majorGrid = valGridStroke(chart, ptToPx);
    ctx.strokeStyle = majorGrid.color;
    ctx.lineWidth = majorGrid.width;
    const previousDash = majorGrid.dash.length > 0 && ctx.getLineDash ? ctx.getLineDash() : [];
    if (majorGrid.dash.length > 0) ctx.setLineDash(majorGrid.dash);
    for (const ringValue of ringValues) strokeRing(ringValue);
    if (majorGrid.dash.length > 0) ctx.setLineDash(previousDash);
  }

  // The spokes are the line of the value axis: Office draws none where the axis
  // has `<a:ln><a:noFill/>` (Windows Excel and PowerPoint PDFs).
  ctx.strokeStyle = '#bbb'; ctx.lineWidth = 0.5;
  if (!chart.valAxisLineHidden) for (let i = 0; i < n; i++) {
    const a = spoke(i);
    ctx.beginPath(); ctx.moveTo(cx2, cy2);
    ctx.lineTo(cx2 + Math.cos(a) * rd, cy2 + Math.sin(a) * rd); ctx.stroke();
  }

  // Radial tick labels on the top (12 o'clock) spoke — Excel places the value
  // axis there for radar charts, from the axis minimum at the center outwards
  // (Windows Excel and PowerPoint PDFs show the 0). Respect
  // <c:valAx><c:delete val="1"/> when the caller hides the axis.
  if (!chart.valAxisHidden) {
    const valAxPx = axisLabelPx(chart.valAxisFontSizeHpt, h, ptToPx);
    const valLabelAscentPx = axisLabelAscentPx(ctx, chart, 'val', valAxPx);
    ctx.font = chartFontCss(
      valAxPx,
      chartFontFamily(chart, chart.valAxisFontFace, 'minor'),
      chart.valAxisFontBold ?? false,
      chart.valAxisFontItalic ?? false,
    );
    ctx.fillStyle = chart.valAxisFontColor ? `#${chart.valAxisFontColor}` : '#555';
    ctx.textAlign = 'right';
    ctx.textBaseline = 'middle';
    for (const v of radarAxisPlan.majorTicks) {
      const rr = radarFrac(v) * rd;
      const y = cy2 - rr;
      const valAxisLine = resolveAxisLine(chart.valAxisLineColor, chart.valAxisLineWidthEmu, ptToPx);
      if (rr > 0) drawAxisTick(
        ctx, chart.valAxisMajorTickMark, 'val', cx2, y,
        valAxisLine.color, valAxisLine.width, false, chart.valAxisLineHidden, 'major', ptToPx,
        chart.valAxisLineDash, valLabelAscentPx,
      );
      if (chart.valAxisTickLabelPos !== 'none') {
        fillAuthoredText(ctx, formatPrimaryValueAxisTick(chart, v, false), cx2 - 3, y, axisLabelLineHeightPx(valAxPx));
      }
    }
    if (needsMinorTicks) {
      const valAxisLine = resolveAxisLine(chart.valAxisLineColor, chart.valAxisLineWidthEmu, ptToPx);
      for (const value of radarAxisPlan.minorTicks) {
        drawAxisTick(
          ctx,
          chart.valAxisMinorTickMark,
          'val',
          cx2,
          cy2 - radarFrac(value) * rd,
          valAxisLine.color,
          valAxisLine.width,
          false,
          chart.valAxisLineHidden,
          'minor',
          ptToPx,
          chart.valAxisLineDash, valLabelAscentPx,
        );
      }
    }
  }

  ctx.font = radarCatFont;
  ctx.fillStyle = chart.catAxisFontColor ? `#${chart.catAxisFontColor}` : '#444';
  // Spoke labels radiate from just outside the ring. A label longer than its
  // room wraps there and loses no text: a Word PDF of radar charts 82 mm wide
  // wraps the same labels. Left/right-aligned labels extend toward one side
  // and are centred on the height of their vertex; centered (top/bottom)
  // labels straddle the anchor, so they have twice the smaller side, and
  // further lines grow away from the ring. Where the ring leaves no room (a
  // plot at the side of the chart), the label keeps the minimum width and
  // moves inwards, over the ring, instead of standing one letter per line.
  const radarCatLineHeightPx = axisLabelLineHeightPx(radarCatFontPx);
  radarLabels.forEach((label, i) => {
    const a = spoke(i);
    const lx = cx2 + Math.cos(a) * (rd + radialLabelOffset);
    const ly = cy2 + Math.sin(a) * (rd + radialLabelOffset);
    // `lblAlgn="ctr"` (§21.2.2.90), which Office writes on every category axis,
    // keeps a label outside its vertex instead of centring it on the anchor
    // (Windows Excel, PowerPoint and Word PDFs). `l` and `r` are unmeasured.
    const authoredAlignment = chart.catAxisLabelAlignment;
    const side = authoredAlignment === 'l'
      ? 'left'
      : authoredAlignment === 'r'
        ? 'right'
        : Math.cos(a) < -0.1 ? 'right' : Math.cos(a) > 0.1 ? 'left' : 'center';
    const maxPx = Math.max(1, minLabelWidthPx,
      side === 'right' ? lx - labelLeftX
        : side === 'left' ? labelRightX - lx
          : 2 * Math.min(labelRightX - lx, lx - labelLeftX));
    const lines = measureAuthoredTextWidth(ctx, label.text) <= maxPx
      ? authoredTextLines(label.text)
      : wrapMeasuredText(ctx, label, maxPx);
    const blockPx = Math.max(...lines.map(line => ctx.measureText(line).width));
    const beforeAnchorPx = side === 'right' ? blockPx : side === 'left' ? 0 : blockPx / 2;
    const anchorX = Math.max(
      labelLeftX + beforeAnchorPx,
      Math.min(lx, labelRightX - (blockPx - beforeAnchorPx)),
    );
    const outward = side === 'center'
      ? Math.sign(Math.sin(a)) * (lines.length - 1) * radarCatLineHeightPx / 2
      : 0;
    fillSideLabelLines(ctx, lines, anchorX, ly + outward, side, radarCatLineHeightPx);
  });

  // ECMA-376 §21.2.3.10 c:radarStyle — "filled" closes the polygon with a
  // translucent area fill; "standard" / "marker" (and default) draw the
  // line only. Markers come from per-series `<c:marker>` (which can
  // override the chart-type style by setting `<c:symbol val="none"/>`);
  // A chart may set radarStyle="marker" while every series carries
  // `<c:marker><c:symbol val="none"/>`, in which case Office draws
  // lines only — no dots.
  const filled = markersSuppressedByChartStyle(
    'radar', chart.chartType, chart.scatterStyle, chart.radarStyle,
  );
  // Marker radius fallback: library policy, unmeasured.
  const markerRadius = Math.max(2, rd * 0.025);
  for (let si = 0; si < chart.series.length; si++) {
    const s = chart.series[si];
    const color = chartColor(si, s);
    const styleIndex = chartExSeriesFormatIndex(s, si);
    // Build the per-spoke point list, leaving holes where the series has
    // no value (`<c:val>` ptCount > pts implies missing indices), so Office draws an open polyline
    // from idx 1 to idx 10 without bridging back through the top spoke).
    const pts: Array<[number, number] | null> = [];
    for (let i = 0; i < n; i++) {
      const v = s.values[i];
      if (v == null) { pts.push(null); continue; }
      const frac = radarFrac(v);
      const a = spoke(i);
      pts.push([cx2 + Math.cos(a) * rd * frac, cy2 + Math.sin(a) * rd * frac]);
    }

    const allPresent = pts.every(p => p != null);
    const indexedRuns: IndexedLinePoint[][] = [];
    let indexedRun: IndexedLinePoint[] = [];
    for (let pointIndex = 0; pointIndex < pts.length; pointIndex++) {
      const point = pts[pointIndex];
      if (point == null) {
        if (indexedRun.length > 0) indexedRuns.push(indexedRun);
        indexedRun = [];
      } else {
        indexedRun.push({ x: point[0], y: point[1], index: pointIndex });
      }
    }
    if (indexedRun.length > 0) indexedRuns.push(indexedRun);
    const radarBounds = { x: plotLeft, y: plotTop, w: pw, h: ph };
    const paintRadarSeries = (target: CanvasRenderingContext2D): void => {
      const previousDash = target.getLineDash ? target.getLineDash() : [];
      const previousCap = target.lineCap;
      const previousJoin = target.lineJoin;
      target.beginPath();
      let pen = false;
      for (const pt of pts) {
        if (pt == null) { pen = false; continue; }
        if (!pen) { target.moveTo(pt[0], pt[1]); pen = true; }
        else { target.lineTo(pt[0], pt[1]); }
      }
      if (allPresent) target.closePath();
      if (filled && allPresent) {
        const fillDecision = classicDataPointFillDecision(chart, s, undefined, styleIndex);
        paintClassicDataPointPath(
          target, fillDecision, radarBounds, hexToRgba(color, 0.25),
          ptToPx, shapeRotationDeg,
        );
      }
      if (applyClassicStyleLine(
        target, chart, 'dataPointLine', s, undefined, styleIndex, color,
        2, ptToPx, radarBounds, shapeRotationDeg,
      )) target.stroke();
      target.setLineDash(previousDash);
      target.lineCap = previousCap;
      target.lineJoin = previousJoin;
    };
    if (chartSeriesVariesByPoint(chart, si)) {
      if (filled && allPresent) {
        const firstPoint = indexPointOverrides(s.dataPointOverrides).get(0);
        const paintRadarFill = (target: CanvasRenderingContext2D): void => {
          const fillDecision = classicDataPointFillDecision(chart, s, firstPoint, 0, 0);
          if (fillDecision === null) return;
          target.beginPath();
          for (let index = 0; index < pts.length; index++) {
            const point = pts[index] as [number, number];
            if (index === 0) target.moveTo(point[0], point[1]);
            else target.lineTo(point[0], point[1]);
          }
          target.closePath();
          paintClassicDataPointPath(
            target, fillDecision, radarBounds, hexToRgba(color, 0.25),
            ptToPx, shapeRotationDeg,
          );
        };
        paintChartStyleEffects(
          ctx,
          chartStyleEffectOwner(firstPoint?.chartexStyle, s.chartexStyle),
          chartDataPointStyleRole(chart, 'dataPoint', si),
          0,
          radarBounds,
          ptToPx,
          paintRadarFill,
          0,
        );
      }
      paintClassicVaryingLineSegments(
        ctx, chart, s, indexedRuns, false, allPresent, color, 2,
        ptToPx, radarBounds, shapeRotationDeg,
      );
    } else {
      paintChartStyleEffects(
        ctx,
        chartStyleEffectOwner(s.chartexStyle),
        chart.chartStyleRoles?.[filled ? 'dataPoint' : 'dataPointLine'],
        styleIndex,
        radarBounds,
        ptToPx,
        paintRadarSeries,
      );
    }

    // Markers: honor the per-series marker_symbol. When the series
    // explicitly carries `<c:marker><c:symbol val="none"/>`, the parser
    // sets showMarker=false — respect that even for radarStyle="marker"
    // charts (the chart-level style is the default; series overrides win).
    const seriesMarkersVisible = !filled && s.showMarker !== false && s.markerSymbol !== 'none';
    if (!filled && (seriesMarkersVisible || hasVisiblePointMarkerOverride(s))) {
      const pointOverrides = indexPointOverrides(s.dataPointOverrides);
      for (let pointIndex = 0; pointIndex < pts.length; pointIndex++) {
        const pt = pts[pointIndex];
        if (pt == null) continue;
        const point = pointOverrides.get(pointIndex);
        const symbol = effectiveMarkerSymbol(s, point, 'circle', seriesMarkersVisible);
        if (symbol === 'none') continue;
        const size = point?.markerSize ?? s.markerSize ?? Math.max(4, markerRadius * 2 / ptToPx);
        const fill = markerFillColorFor(s, point, pointIndex, color);
        const line = point?.markerLine ?? s.markerLine ?? null;
        const lineWidth = point?.markerLineWidthEmu ?? s.markerLineWidthEmu;
        drawChartMarker(
          ctx, chart, s, point, pointIndex, pt[0], pt[1], symbol, size, fill, line, ptToPx,
          lineWidth != null ? axisLineWidthPx(lineWidth, ptToPx) : 1,
          markerFillPaintFor(s, point, pointIndex), shapeRotationDeg,
        );
      }
    }
  }

  drawLegendForLayout(
    ctx, chart, leg,
    x, y, w, h,
    plotLeft, plotTop, pw, ph, frame.title.bandH + 2,
    ptToPx,
  );
}
