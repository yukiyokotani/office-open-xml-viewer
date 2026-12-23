// Classic radar chart family.
import { categoryNameLabel, categoryTickLabeler } from '../category-tick-label.js';
import type { ChartModel, ChartRect, ChartSeries } from '../../types/chart';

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
import { planNumericValueAxis } from '../axis-scale.js';
import { axisLineWidthPx, resolveAxisLine } from '../axis-style.js';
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
import { createDataLabelLegendKeyResolver, measuredLegendReserve, drawLegendForLayout } from '../shared/legend.js';
import { dataLabelWithinAxis, drawCategoryDataLabels } from '../shared/data-labels.js';
import { drawAxisTick, valGridStroke, valMinorGridStroke, valAxisReversed, drawValMajorGridlines, formatPrimaryValueAxisTick, hasPlaceOnAxis, axisLabelPx, axisLabelAscentPx, axisLabelBox, OFFSET_AXIS_PADDING, catLabelsVisible, wrapMeasuredText, drawCatMajorGridlines, catGridStroke } from '../shared/axis.js';
import { drawChartTitleForLayout, officeTitleBand } from '../shared/title.js';
import { chartCategories, chartCategoriesNumeric } from '../category-spacing.js';
import { elideToWidth } from '../text-elide.js';
import { drawChartMarker } from '../shared/markers.js';
import { clamp, dashPatternForPreset, paintWithin } from '../shared/geometry.js';
import { paintClassicDataPointPath } from '../shared/chartex-style.js';

/** The part of the width of the chart that a line of a category label may always
 * take under a manual layout (PDFs of Word for Windows). */
const RADAR_LABEL_WIDTH_FRACTION = 0.228;

/**
 * Space between the outer ring and the sides of an authored outer plot area
 * besides the category labels: these pt, and a quarter of a line of label text.
 * `bare` is the space of a chart without labels. ECMA-376 leaves the automatic
 * layout to the application (§21.2.2.88). Measured in PDFs of Word for Windows,
 * charts 100 to 360 pt wide and 90 to 360 pt high with labels of 8 to 20 pt.
 */
const RADAR_SPACE_PT = { side: 3.3, end: 1, bare: 6.2 };
/** The automatic plot area stands this far inside the room beside title and
 * legend (the same PDFs). */
const RADAR_AUTOMATIC_MARGIN_PT = 4.8;
/** The labels leave the ring half of the height between center and margin, less
 * these pt (the same PDFs). */
const RADAR_HALF_RING_PT = 0.7;
/** From a vertex to its category label, along the spoke. */
const RADAR_LABEL_GAP_PT = 3.5;
/** The center of a data label stands this part of the radius of the ring outside
 * its point, along the spoke, whatever the size of text, marker and label: a
 * radar chart has no `<c:dLblPos>` ([MS-OI29500] on §21.2.2.48). Measured in PDFs
 * of Word, PowerPoint and Excel for Windows. */
const RADAR_DATA_LABEL_OFFSET = 0.2;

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
  const categoryLabelAt = categoryTickLabeler(chart, cats, catsNumeric);
  // Two categories stand on one line, the second below the centre (PDF export
  // from Word).
  const n = cats.length; if (n === 0) return;

  // Shared frame (radial form).
  const leg = measuredLegendReserve(ctx, chart, w, h, ptToPx);
  const titleBand = officeTitleBand(ctx, chart, w, h, ptToPx);
  const frame = computeChartFrame(chart, x, y, w, h, ptToPx, {
    titleBand,
    legendReserve: leg,
    radialGapFrac: 0,
    honorPlotAreaManualLayout: true,
  });
  drawChartTitleForLayout(ctx, chart, x, y, w, h, y + titleBand.topPad, titleBand.fontPx, titleBand.lines);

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
  // A manual layout without a size moves the automatic ring.
  const authoredSize = frame.plotAreaManualLayoutApplied
    && (manualLayout?.w ?? 0) > 0 && (manualLayout?.h ?? 0) > 0;
  const halfPlot = Math.min(pw, ph) / 2;
  const margin = authoredSize ? 0 : RADAR_AUTOMATIC_MARGIN_PT * ptToPx;

  const radarCatFontPx = chart.catAxisFontSizeHpt != null
    ? axisLabelPx(chart.catAxisFontSizeHpt, h, ptToPx)
    : Math.max(8, Math.min(11, halfPlot * (hasExplicitInnerSize ? 0.2 : 0.152)));
  const radarCatFont = chartFontCss(
    radarCatFontPx,
    chartFontFamily(chart, chart.catAxisFontFace, 'minor'),
    chart.catAxisFontBold ?? false,
    chart.catAxisFontItalic ?? false,
  );
  const angle0 = -Math.PI / 2;
  const spoke  = (i: number) => angle0 + (i / n) * Math.PI * 2;
  const radialLabelOffset = categoryLabelOffsetPx(RADAR_LABEL_GAP_PT * ptToPx, chart.catAxisLabelOffsetPercent);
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
    : cats.map((_, index) => categoryLabelAt(index));
  const radarCatLineHeightPx = axisLabelLineHeightPx(radarCatFontPx);
  const radarCatLinePx = (axisLabelBox(ctx, chart, 'cat')?.height ?? 1) * radarCatFontPx;
  const labelLines = (label: (typeof radarLabels)[number], maxPx: number): string[] => (
    measureAuthoredTextWidth(ctx, label.text) <= maxPx
      ? authoredTextLines(label.text)
      : wrapMeasuredText(ctx, label, maxPx)
  );
  const linesWidth = (lines: readonly string[]): number => (
    Math.max(0, ...lines.map(line => ctx.measureText(line).width))
  );
  // Word ends the last line that has room with an ellipsis, after a whole word
  // where the line has one.
  const cutLines = (lines: string[], count: number, maxPx: number): string[] => {
    if (lines.length <= count) return lines;
    let last = lines[count - 1].trimEnd();
    while (/\s/.test(last) && ctx.measureText(`${last}\u2026`).width > maxPx) last = last.replace(/\s+\S*$/, '');
    return [...lines.slice(0, count - 1), elideToWidth(ctx, `${last}\u2026`, maxPx)];
  };
  ctx.font = radarCatFont;
  let outerLines: string[][] | null = null;
  let rd = halfPlot;
  if (!hasExplicitInnerSize) {
    let side = RADAR_SPACE_PT.bare * ptToPx;
    let end = side;
    const roomX = pw / 2 - margin;
    const roomY = ph / 2 - margin;
    let ringY = roomY - end;
    if (radarLabels.length > 0) {
      const extra = radarCatLinePx / 4 + radialLabelOffset - RADAR_LABEL_GAP_PT * ptToPx;
      side = RADAR_SPACE_PT.side * ptToPx + extra;
      end = RADAR_SPACE_PT.end * ptToPx + extra;
      // How Word for Windows shares the room, from PDFs of 240 radar charts,
      // 100 to 360 pt wide and 90 to 260 pt high, with 3 to 12 categories. A
      // label may take half of the width beside the center. The height of the
      // ring is chosen first, for labels of two thirds of that width; where
      // their lines leave it less than half of the room, for one line: the other
      // lines of a top or bottom label then run over the title or out of the
      // chart, in Word too.
      const labelPx = (roomX - (authoredSize ? ptToPx : side)) / 2 + 0.15 * ptToPx;
      const lineCount = radarLabels.reduce(
        (count, label) => Math.max(count, labelLines(label, labelPx * 4 / 3).length), 1);
      const half = roomY / 2 - RADAR_HALF_RING_PT * ptToPx;
      ringY = roomY - end - lineCount * radarCatLinePx;
      if (ringY < half) ringY = Math.max(half, roomY - end - radarCatLinePx);
      // The labels of one side share the height of the ring. Word's lines are up
      // to 3 % higher than ascent and descent, by a line gap that a canvas does
      // not give.
      const maxLines = Math.max(1, Math.floor(4 * ringY / (n * radarCatLinePx) - 0.08));
      outerLines = radarLabels.map(label => cutLines(labelLines(label, labelPx), maxLines, labelPx));
      side += outerLines.reduce((widest, lines) => Math.max(widest, linesWidth(lines)), 0);
    }
    rd = Math.max(Math.min(roomX - side, ringY), 0);
  }

  let dataMin = Infinity;
  let dataMax = -Infinity;
  // Zero and less have no place on a logarithmic axis: no point, line or label
  // (PowerPoint control exports).
  const placed = (value: number | null | undefined): value is number =>
    value != null && hasPlaceOnAxis(value, chart.valAxisLogBase, false);
  for (const s of chart.series) for (const v of s.values) {
    if (!placed(v)) continue;
    dataMin = Math.min(dataMin, v);
    dataMax = Math.max(dataMax, v);
  }
  if (!isFinite(dataMin)) { dataMin = 0; dataMax = 1; }
  if (dataMax === 0) dataMax = 1;
  const needsMinorTicks = chart.valAxisMinorTickMark != null
    && chart.valAxisMinorTickMark !== 'none';
  const valAxPx = axisLabelPx(chart.valAxisFontSizeHpt, h, ptToPx);
  const valLinePt = (axisLabelBox(ctx, chart, 'val')?.height ?? 1) * valAxPx / ptToPx;
  // The rule for the major unit of the cartesian axes, on half of the plot area
  // instead of the spoke: in the PDFs long category names shorten the ring but
  // not the unit. Each interval needs its line and 1 pt, and all of them 3.5 pt
  // more; the shared rule asks for 12. Without labels Word takes a unit for
  // five rings.
  const showsValues = !chart.valAxisHidden && chart.valAxisTickLabelPos !== 'none';
  const intervalPt = valLinePt + 1;
  const unitLengthPt = showsValues ? (halfPlot - margin) / ptToPx + 8.5 : 5 * intervalPt + 12;
  const radarAxisPlan = planNumericValueAxis({
    dataMin,
    dataMax,
    explicitMin: chart.valMin,
    explicitMax: chart.valMax,
    axisLenPt: unitLengthPt,
    axisOrientation: 'vertical',
    labelLinePt: intervalPt,
    offsetPadding: OFFSET_AXIS_PADDING,
    outerPadding: 0,
    majorUnit: chart.valAxisMajorUnit,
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
  if (drawValMajorGridlines(chart)) {
    const majorGrid = valGridStroke(chart, ptToPx);
    ctx.strokeStyle = majorGrid.color;
    ctx.lineWidth = majorGrid.width;
    const previousDash = majorGrid.dash.length > 0 && ctx.getLineDash ? ctx.getLineDash() : [];
    if (majorGrid.dash.length > 0) ctx.setLineDash(majorGrid.dash);
    for (const ringValue of ringValues) strokeRing(ringValue);
    if (majorGrid.dash.length > 0) ctx.setLineDash(previousDash);
  }

  // The spokes are the major gridlines of the category axis, and over them the
  // line of the value axis, which stands with its tick marks on every spoke
  // (Windows Word and Excel PDFs).
  const strokeSpokes = ({ color, width }: { color: string; width: number }, dash: number[]): void => {
    ctx.strokeStyle = color;
    ctx.lineWidth = width;
    ctx.setLineDash(dash);
    for (let i = 0; i < n; i++) {
      const a = spoke(i);
      ctx.beginPath(); ctx.moveTo(cx2, cy2);
      ctx.lineTo(cx2 + Math.cos(a) * rd, cy2 + Math.sin(a) * rd); ctx.stroke();
    }
    ctx.setLineDash([]);
  };
  if (drawCatMajorGridlines(chart)) {
    const grid = catGridStroke(chart, ptToPx);
    strokeSpokes(grid, grid.dash);
  }

  // Radial tick labels on the top (12 o'clock) spoke — Excel places the value
  // axis there for radar charts, from the axis minimum at the center outwards
  // (Windows Excel and PowerPoint PDFs show the 0). Respect
  // <c:valAx><c:delete val="1"/> when the caller hides the axis.
  if (!chart.valAxisHidden) {
    const valLabelAscentPx = axisLabelAscentPx(ctx, chart, 'val', valAxPx);
    if (!chart.valAxisLineHidden) {
      const line = resolveAxisLine(chart.valAxisLineColor, chart.valAxisLineWidthEmu, ptToPx);
      strokeSpokes(line, dashPatternForPreset(chart.valAxisLineDash ?? undefined, line.width));
      for (let i = 0; i < n; i++) {
        ctx.save();
        ctx.translate(cx2, cy2);
        ctx.rotate((i / n) * Math.PI * 2);
        for (const [mode, level, values] of [
          [chart.valAxisMajorTickMark, 'major', radarAxisPlan.majorTicks],
          [chart.valAxisMinorTickMark, 'minor', needsMinorTicks ? radarAxisPlan.minorTicks : []],
        ] as const) for (const value of values) {
          if (radarFrac(value) > 0) drawAxisTick(
            ctx, mode, 'val', 0, -radarFrac(value) * rd, line.color, line.width, false, false, level, ptToPx,
            chart.valAxisLineDash, valLabelAscentPx,
          );
        }
        ctx.restore();
      }
    }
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
      if (chart.valAxisTickLabelPos !== 'none') {
        fillAuthoredText(ctx, formatPrimaryValueAxisTick(chart, v, false), cx2 - valLinePt * ptToPx, y, axisLabelLineHeightPx(valAxPx));
      }
    }
  }

  ctx.font = radarCatFont;
  ctx.fillStyle = chart.catAxisFontColor ? `#${chart.catAxisFontColor}` : '#444';
  // Spoke labels radiate from just outside the ring. A label longer than its
  // room wraps there. Left/right-aligned labels extend toward one side and are
  // centred on the height of their vertex; centered (top/bottom) labels stand
  // beyond it, with twice the smaller side for each line. Where the ring leaves
  // no room (a plot at the side of the chart), the label keeps the minimum width
  // and moves inwards, over the ring, instead of standing one letter per line.
  // Word cuts the labels at the edge of the chart.
  paintWithin(ctx, r, () => radarLabels.forEach((label, i) => {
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
    const lines = outerLines?.[i] ?? labelLines(label, Math.max(1, minLabelWidthPx,
      side === 'right' ? lx - labelLeftX
        : side === 'left' ? labelRightX - lx
          : 2 * Math.min(labelRightX - lx, lx - labelLeftX)));
    const blockPx = linesWidth(lines);
    const beforeAnchorPx = side === 'right' ? blockPx : side === 'left' ? 0 : blockPx / 2;
    const anchorX = Math.max(
      labelLeftX + beforeAnchorPx,
      Math.min(lx, labelRightX - (blockPx - beforeAnchorPx)),
    );
    const outward = side === 'center'
      ? Math.sign(Math.sin(a)) * (radarCatLinePx + (lines.length - 1) * radarCatLineHeightPx) / 2
      : 0;
    fillSideLabelLines(ctx, lines, anchorX, ly + outward, side, radarCatLineHeightPx);
  }));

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
    let beyondRing = false;
    for (let i = 0; i < n; i++) {
      const v = s.values[i];
      // An area keeps its corner for a value without a place on a logarithmic
      // axis, at the center (PowerPoint control export chart-review-2).
      if (!placed(v)) { pts.push(filled && v != null ? [cx2, cy2] : null); continue; }
      // A value below an authored minimum stands on the opposite side of the
      // center, as its label does (PowerPoint control export chart-review).
      const frac = radarAxisPlan.fraction(v);
      if (Math.abs(frac) > 1 + 1e-9) beyondRing = true;
      const a = spoke(i);
      pts.push([cx2 + Math.cos(a) * rd * frac, cy2 + Math.sin(a) * rd * frac]);
    }

    // Word and PowerPoint draw values above the maximum at their distance and cut
    // the series at the square around the ring.
    if (beyondRing) {
      ctx.save();
      ctx.beginPath();
      ctx.rect(cx2 - rd, cy2 - rd, 2 * rd, 2 * rd);
      ctx.clip();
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
    // The last spoke is beside the first one: a hole elsewhere leaves the line
    // between them (Word control exports of a gap and of a logarithmic axis).
    if (indexedRuns.length > 1 && pts[0] != null && pts[pts.length - 1] != null) {
      indexedRuns[0] = [...indexedRuns.pop()!, ...indexedRuns[0]];
    }
    const radarBounds = { x: plotLeft, y: plotTop, w: pw, h: ph };
    const paintRadarSeries = (target: CanvasRenderingContext2D): void => {
      const previousDash = target.getLineDash ? target.getLineDash() : [];
      const previousCap = target.lineCap;
      const previousJoin = target.lineJoin;
      target.beginPath();
      for (const run of indexedRuns) {
        run.forEach(({ x, y }, index) => (index === 0 ? target.moveTo(x, y) : target.lineTo(x, y)));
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
    if (beyondRing) ctx.restore();
  }

  const dataLabelLegendKey = createDataLabelLegendKeyResolver(chart, ptToPx);
  chart.series.forEach((s, si) => {
    const ownLabels = s.seriesDataLabels != null || (s.dataLabelOverrides?.length ?? 0) > 0;
    if (!ownLabels && !chart.showDataLabels) return;
    const labelled: ChartSeries = {
      ...s,
      values: s.values.map(value => placed(value) ? value : null),
      seriesDataLabels: {
        showVal: !ownLabels, showCatName: false, showSerName: false, showPercent: false,
        ...(ownLabels ? s.seriesDataLabels : {
          formatCode: chart.dataLabelFormatCode ?? s.valFormatCode ?? undefined,
          fontSizeHpt: chart.dataLabelFontSizeHpt ?? undefined,
          fontColor: chart.dataLabelFontColor ?? undefined,
          fontBold: chart.dataLabelFontBold ?? undefined,
        }),
        position: undefined,
        separator: s.seriesDataLabels?.separator ?? ', ',
      },
      dataLabelOverrides: s.dataLabelOverrides?.map(label => ({ ...label, position: undefined })),
    };
    const value = (i: number): number => s.values[i] ?? 0;
    const distance = (i: number): number => (radarAxisPlan.fraction(value(i)) + RADAR_DATA_LABEL_OFFSET) * rd;
    drawCategoryDataLabels(
      ctx, labelled, cats, n,
      i => cx2 + Math.cos(spoke(i)) * distance(i),
      (_value, i) => cy2 + Math.sin(spoke(i)) * distance(i),
      value, ph, ptToPx, chart.date1904 ?? false, false,
      chartFontFamily(chart, chart.dataLabelFontFace, 'minor'), 'ctr', r, r, undefined, undefined,
      face => chartFontFamily(chart, face, 'minor'),
      chart.valAxisDisplayUnits,
      i => dataLabelLegendKey(si, i),
      plotted => dataLabelWithinAxis(chart, plotted, radarAxisPlan),
      shapeRotationDeg, catsNumeric, chart.regionalFormat,
      i => categoryNameLabel(chart, s, cats, i, catsNumeric),
    );
  });

  drawLegendForLayout(
    ctx, chart, leg,
    x, y, w, h,
    plotLeft, plotTop, pw, ph, frame.title.bandH + 2,
    ptToPx,
  );
}
