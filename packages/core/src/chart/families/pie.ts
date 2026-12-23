// Classic pie chart family.
import type {
  ChartDataLabelOverride,
  ChartDataPointOverride,
  ChartLabelBox,
  ChartModel,
  ChartRect,
  ChartSeries,
  ChartSeriesDataLabels,
} from '../../types/chart';

import { classicDataPointFillDecision } from '../classic-data-point-style.js';

import { chartStyleEffectOwner, paintChartStyleEffects } from '../style-effects.js';
import { mergeChartLabelBoxes, paintChartLabelBox } from '../label-box.js';

import {
  dataLabelCanvasTextAlign,
  dataLabelIsDeleted,
  dataLabelInsets,
  effectiveDataLabelTextStyle,
  fitStyledDataLabelLines,
  rotatedDataLabelSize,
  type DataLabelTextStyle,
} from '../data-label-style.js';

import { computeChartFrame, chartTextFontSizePx, plotAreaSizeAuthored, type ChartFrame } from '../layout.js';

import { planOfPieSecondaryIndices } from '../of-pie.js';

import {
  paintRichDataLabelBlock,
  resolveRichDataLabelBlock,
  type RichDataLabelBlock,
} from '../rich-data-label.js';
import { effectiveDataLabelLabel, labelCategoryFirst, sliceValueFormat } from '../data-label-content.js';

import { chartDataPointStyleRole, chartSeriesSourceIndex } from '../effective-style.js';
import { chartStyleLineDecision } from '../style-paint.js';

import { paintPlotAreaFrame } from '../plot-area-frame.js';
import { chartFormatSections, localizedCategoryText } from '../chart-number-format.js';
import { sharedCategoriesNumeric } from '../category-spacing.js';

import { resolveDataLabelPlacement, type DataLabelRect } from '../data-label-layout.js';

import { EMU_PER_PT } from '../../units.js';

import { indexPointOverrides, pieSliceColor, piePointStyleIndex, applyClassicStyleLine } from '../shared/palette.js';
import { chartFontFamily } from '../shared/fonts.js';
import { drawLegendSwatch, createDataLabelLegendKeyResolver, LEGEND_SWATCH_TEXT_GAP, legendSwatchWidths, legendSwatchHeight, measuredLegendReserve, drawLegendForLayout } from '../shared/legend.js';
import type { DataLabelLegendKey } from '../shared/legend.js';
import { drawChartTitleForLayout, officeTitleBand } from '../shared/title.js';
import { customRichDataLabelOptions, dataLabelHasContent, drawBoundedDataLabelText } from '../shared/data-labels.js';
import { applyDecorationLineStyle, chartStyleRoleLine, chartStyleRoleLeaderLine } from '../shared/style-roles.js';
import { dashPatternForPreset } from '../shared/geometry.js';
import { paintClassicDataPointPath, paintClassicDataPointRect } from '../shared/chartex-style.js';

// ═══════════════════════════════════════════════════════════════════════════
// Pie / Doughnut — supports dataPointColors (per slice).
// ═══════════════════════════════════════════════════════════════════════════

/** Provenance of the category list a pie paints: the series' own non-empty
 * list, else the chart's, as `renderPieChart` chooses it. */
function pieCategoriesNumeric(chart: ChartModel, series: ChartSeries): boolean | undefined {
  return series.categories && series.categories.length > 0
    ? series.categoriesNumeric
    : sharedCategoriesNumeric(chart.categoriesNumeric, series);
}

/**
 * Office's automatic circle keeps this distance in pt to the chart edges, the
 * title band and the legend band. Labels that may stand outside the pie, or on a
 * ring, first take an eighth of the room, whatever their size; one label placed
 * inside keeps the full room. ECMA-376 leaves the automatic layout to the
 * application (§21.2.2.88). Measured in PDFs of Word, PowerPoint and Excel,
 * charts 160 to 600 pt wide and 108 to 360 pt high.
 */
const PIE_MARGIN_PT = 11;
const PIE_LABEL_SHARE = 1 / 8;

/** The plot area of a pie: the circle, or both plots of a pie of pie, touches
 *  its sides. An authored size (§21.2.2.88) is this area itself. */
function piePlotArea(
  chart: ChartModel, frame: ChartFrame, rings: readonly ChartSeries[], ptToPx: number,
): ChartRect {
  const { px0, py0, pw, ph } = frame.plotRect;
  if (plotAreaSizeAuthored(chart, frame)) return { x: px0, y: py0, w: pw, h: ph };
  const positions = rings.flatMap(series => {
    const overrides = indexPointOverrides(series.dataLabelOverrides);
    return series.values.flatMap((_, idx) => {
      const override = overrides.get(idx);
      // A legend key alone is no label.
      return dataLabelHasContent(chart, series, idx, { idx, text: '', ...override, showLegendKey: false })
        ? [override?.position ?? series.seriesDataLabels?.position] : [];
    });
  });
  const share = positions.length > 0 && positions.every(p => p !== 'ctr' && p !== 'inEnd')
    ? PIE_LABEL_SHARE : 0;
  const dx = pw * share / 2 + PIE_MARGIN_PT * ptToPx;
  const dy = ph * share / 2 + PIE_MARGIN_PT * ptToPx;
  return { x: px0 + dx, y: py0 + dy, w: pw - 2 * dx, h: ph - 2 * dy };
}

interface OfPiePoint {
  sourceIndex: number;
  value: number;
}

/** ECMA-376 §21.2.2.126 pie-of-pie / bar-of-pie. Source point identity stays
 * attached to every detail item; only the primary plot receives one aggregate
 * slice. */
export function renderOfPieChart(
  ctx: CanvasRenderingContext2D,
  chart: ChartModel,
  r: ChartRect,
  ptToPx: number,
  shapeRotationDeg = 0,
): void {
  const source = chart.series[0];
  if (!source) return;
  const secondarySet = planOfPieSecondaryIndices(chart.ofPie, source.values);
  if (secondarySet == null || secondarySet.size === 0) {
    renderPieChart(
      ctx, { ...chart, chartType: 'pie' }, r, false, ptToPx, shapeRotationDeg,
    );
    return;
  }
  const primary: OfPiePoint[] = [];
  const secondary: OfPiePoint[] = [];
  for (let sourceIndex = 0; sourceIndex < source.values.length; sourceIndex++) {
    const sourceValue = source.values[sourceIndex];
    const value = sourceValue == null ? 0 : Math.abs(sourceValue);
    if (!(value > 0) || !Number.isFinite(value)) continue;
    (secondarySet.has(sourceIndex) ? secondary : primary).push({ sourceIndex, value });
  }
  if (secondary.length === 0) {
    renderPieChart(
      ctx, { ...chart, chartType: 'pie' }, r, false, ptToPx, shapeRotationDeg,
    );
    return;
  }

  const legendChart: ChartModel = { ...chart, chartType: 'pie' };
  const legend = measuredLegendReserve(ctx, legendChart, r.w, r.h, ptToPx);
  const titleBand = officeTitleBand(ctx, chart, r.w, r.h, ptToPx);
  const frame = computeChartFrame(chart, r.x, r.y, r.w, r.h, ptToPx, {
    titleBand,
    legendReserve: legend,
    radialGapFrac: 0,
    honorPlotAreaManualLayout: true,
  });
  drawChartTitleForLayout(
    ctx, chart, r.x, r.y, r.w, r.h,
    r.y + titleBand.topPad, titleBand.fontPx, titleBand.lines,
  );
  const { px0, py0, pw, ph } = frame.plotRect;
  const area = piePlotArea(chart, frame, [source], ptToPx);
  if (!(area.w > 0) || !(area.h > 0)) {
    drawLegendForLayout(
      ctx, legendChart, legend, r.x, r.y, r.w, r.h, px0, py0, pw, ph, frame.title.bandH + 2, ptToPx,
    );
    return;
  }
  paintPlotAreaFrame(ctx, chart, area.x, area.y, area.w, area.h, ptToPx, shapeRotationDeg);
  const options = chart.ofPie;
  const sizeRatio = Math.max(0.05, Math.min(2, (options?.secondPieSizePercent ?? 75) / 100));
  const isBar = options?.type === 'bar';
  // The split, secondPieSize and gapWidth follow §21.2.2.126 ofPieChart. The
  // rest was read from PowerPoint control exports: gapWidth is a percentage of
  // the primary radius, halved for bar-of-pie; the bar is one secondary radius
  // wide and starts right after the gap; the whole group is centred.
  const gapUnits = Math.max(0, options?.gapWidthPercent ?? 100) / (isBar ? 200 : 100);
  const detailUnits = isBar ? sizeRatio : 2 * sizeRatio;
  const groupUnits = 2 + gapUnits + detailUnits;
  const mainRadius = Math.min(area.h / 2 / Math.max(1, sizeRatio), area.w / groupUnits);
  const detailRadius = mainRadius * sizeRatio;
  if (!(mainRadius > 0) || !(detailRadius > 0)) return;
  const mainCx = px0 + (pw - groupUnits * mainRadius) / 2 + mainRadius;
  const detailLeft = mainCx + (1 + gapUnits) * mainRadius;
  const cy = py0 + ph / 2;
  const sumOf = (points: OfPiePoint[]): number =>
    points.reduce((sum, point) => sum + point.value, 0);
  const secondaryTotal = sumOf(secondary);
  const pointOverrides = indexPointOverrides(source.dataPointOverrides);
  // The aggregate ("Other") slice is a point of its own, one past the last
  // source point: borrowing a secondary point's paint would make the legend
  // name the wrong category.
  const aggregateIndex = source.values.length;
  // It is centred at 3 o'clock, facing the second plot. Both pies run
  // clockwise from its lower edge.
  const startAngle = Math.PI * secondaryTotal / (sumOf(primary) + secondaryTotal);

  if (options?.seriesLines ?? true) {
    ctx.save();
    const resolvedSeriesLine = chartStyleRoleLine(
      chart,
      options?.seriesLineStyle ?? {},
      'seriesLine',
    );
    if (applyDecorationLineStyle(ctx, {
      ...resolvedSeriesLine,
      color: resolvedSeriesLine.color ?? '808080',
    }, ptToPx)) {
      // Each connector runs from an outer corner of the aggregate slice to the
      // bar's near corner, or along the tangent to the second pie. Office
      // paints connectors beneath the slices. No control covers an aggregate
      // over half the pie: its connectors start at the top and bottom of the
      // pie, so none shows on the far side.
      const fromAngle = Math.min(startAngle, Math.PI / 2);
      const fromX = mainCx + Math.cos(fromAngle) * mainRadius;
      const fromDy = Math.sin(fromAngle) * mainRadius;
      let toX = detailLeft;
      let toDy = detailRadius;
      if (!isBar) {
        const dx = detailLeft + detailRadius - fromX;
        const distance = Math.hypot(dx, fromDy);
        const reach = Math.sqrt(Math.max(0, distance ** 2 - detailRadius ** 2));
        const angle = Math.asin(Math.min(1, detailRadius / distance))
          - Math.atan2(fromDy, dx);
        toX = fromX + Math.cos(angle) * reach;
        toDy = fromDy + Math.sin(angle) * reach;
      }
      for (const side of [-1, 1]) {
        ctx.beginPath();
        ctx.moveTo(fromX, cy + side * fromDy);
        ctx.lineTo(toX, cy + side * toDy);
        ctx.stroke();
      }
    }
    ctx.restore();
  }

  const paintPoint = (
    sourceIndex: number,
    bounds: ChartRect,
    slice?: { start: number; end: number },
  ): void => {
    const pointOverride = pointOverrides.get(sourceIndex);
    const styleIndex = piePointStyleIndex(chart, source, 0, sourceIndex);
    const fallbackColor = pieSliceColor(sourceIndex, source, chart.varyColors !== false, 0);
    const fillDecision = classicDataPointFillDecision(
      chart, source, pointOverride, styleIndex, sourceIndex,
    );
    paintChartStyleEffects(
      ctx,
      chartStyleEffectOwner(pointOverride?.chartexStyle, source.chartexStyle),
      chartDataPointStyleRole(chart, 'dataPoint', 0),
      styleIndex,
      bounds,
      ptToPx,
      target => {
        if (slice) {
          const radius = bounds.w / 2;
          const cx = bounds.x + radius;
          target.beginPath();
          target.moveTo(cx, cy);
          target.arc(cx, cy, radius, slice.start, slice.end);
          target.closePath();
          paintClassicDataPointPath(
            target, fillDecision, bounds, fallbackColor, ptToPx, shapeRotationDeg,
          );
        } else {
          paintClassicDataPointRect(
            target, fillDecision, bounds, fallbackColor, ptToPx, shapeRotationDeg,
          );
          target.beginPath();
          target.rect(bounds.x, bounds.y, bounds.w, bounds.h);
        }
        paintClassicPiePointOutline(
          target, chart, source, pointOverride, styleIndex,
          '#FFFFFF', ptToPx, bounds, shapeRotationDeg,
        );
      },
    );
  };
  const drawPie = (points: OfPiePoint[], cx: number, radius: number): void => {
    const total = sumOf(points);
    let angle = startAngle;
    for (const point of points) {
      const end = angle + point.value / total * Math.PI * 2;
      paintPoint(
        point.sourceIndex,
        { x: cx - radius, y: cy - radius, w: radius * 2, h: radius * 2 },
        { start: angle, end },
      );
      angle = end;
    }
  };

  drawPie(
    [...primary, { sourceIndex: aggregateIndex, value: secondaryTotal }], mainCx, mainRadius,
  );
  if (isBar) {
    let top = cy - detailRadius;
    for (const point of secondary) {
      const h = 2 * detailRadius * point.value / secondaryTotal;
      paintPoint(point.sourceIndex, { x: detailLeft, y: top, w: detailRadius, h });
      top += h;
    }
  } else {
    drawPie(secondary, detailLeft + detailRadius, detailRadius);
  }
  if (legend) {
    drawLegendForLayout(
      ctx, legendChart, legend,
      r.x, r.y, r.w, r.h, px0, py0, pw, ph, frame.title.bandH + 2, ptToPx,
    );
  }
}

export function renderPieChart(
  ctx: CanvasRenderingContext2D,
  chart: ChartModel,
  r: ChartRect,
  isDoughnut: boolean,
  ptToPx: number,
  shapeRotationDeg = 0,
): void {
  const { x, y, w, h } = r;
  const s = chart.series[0]; if (!s) return;
  const cats = (s.categories && s.categories.length > 0) ? s.categories : chart.categories;
  const catsNumeric = pieCategoriesNumeric(chart, s);
  // Concentric rings. A doughnut plots every series, the first one innermost:
  // Word, PowerPoint and Excel follow the order of the c:ser elements, whatever
  // c:order says. ECMA-376 §21.2.2.50 states no order. A pie plots only the
  // first series. OpenDocument has the one way to turn the order round: a
  // reversed x axis, which is the radius (LibreOffice).
  const ringsReversed = isDoughnut && chart.catAxisOrientation === 'maxMin';
  const rings = isDoughnut ? [...chart.series] : [s];
  if (ringsReversed) rings.reverse();
  if (!rings.some(series => series.values.some(Boolean))) return;
  const outermost = rings.length - 1;
  const seriesLegend = isDoughnut
    && chart.varyColors === false
    && chart.series.length > 1;
  const legendChart: ChartModel = seriesLegend
    ? chart
    : { ...chart, series: [{ ...s, categories: cats, categoriesNumeric: catsNumeric }, ...(isDoughnut ? chart.series.slice(1) : [])] };

  // Shared frame (radial form). The h*0.02 gap below the title/legend before
  // centring is the shared radial gap.
  const pieLeg = measuredLegendReserve(ctx, legendChart, w, h, ptToPx);
  const titleBand = officeTitleBand(ctx, chart, w, h, ptToPx);
  const frame = computeChartFrame(chart, x, y, w, h, ptToPx, {
    titleBand,
    legendReserve: pieLeg,
    radialGapFrac: 0,
    honorPlotAreaManualLayout: true,
  });
  const titleH = titleBand.bandH;
  drawChartTitleForLayout(ctx, chart, x, y, w, h, y + titleBand.topPad, titleBand.fontPx, titleBand.lines);

  const { px0: plotLeft, py0: plotTop, pw, ph } = frame.plotRect;
  const pointOverridesBySeries = new Map(
    rings.map(series => [series, indexPointOverrides(series.dataPointOverrides)] as const),
  );
  const area = piePlotArea(chart, frame, rings, ptToPx);
  const plotR = Math.min(area.w, area.h) / 2;
  // Pulling out the whole series shrinks the circle, pulling out one point does
  // not (the same PDFs). Only the outermost ring can be pulled out.
  const outerR = plotR / (1 + (rings[outermost].explosion ?? 0) / 100);
  // Title and legend can exhaust a small frame; paint no plot then, as the
  // cartesian families do.
  if (!(outerR > 0)) {
    drawLegendForLayout(ctx, legendChart, pieLeg, x, y, w, h, plotLeft, plotTop, pw, ph, titleH + 2, ptToPx);
    return;
  }
  const cx2 = frame.center.cx;
  const cy2 = frame.center.cy;
  paintPlotAreaFrame(
    ctx, chart, cx2 - plotR, cy2 - plotR, plotR * 2, plotR * 2, ptToPx, shapeRotationDeg,
  );

  // §21.2.2.52 firstSliceAng: the first slice begins `firstSliceAngle` degrees
  // clockwise from 12 o'clock. Canvas 0 rad points right (+x) and its angles
  // grow clockwise (y-down), so 12 o'clock is −90°. Default 0 keeps the
  // historical −90° start (byte-stable for files without the element).
  // Slices that run counter-clockwise start a turn later: no angle is less than −90°.
  const startAngle = -Math.PI / 2 + ((chart.firstSliceAngle ?? 0) * Math.PI) / 180
    + (chart.counterClockwise ? Math.PI * 2 : 0);

  // §21.2.2.60 holeSize (doughnut only): hole diameter as 1–90% of the outer
  // diameter. The ECMA schema default is 10%, but a real doughnut always writes
  // an explicit holeSize (Office emits 50–75%); 50% is the historical inner
  // radius, so an absent holeSize keeps the prior look (byte-stable). Pie has
  // no hole (innerR = 0).
  const holePct = isDoughnut ? Math.max(1, Math.min(90, chart.holeSize ?? 50)) : 0;

  // The band from the hole radius to the outer radius is split evenly across
  // the rings. A ring without a value keeps its band empty.
  const innerR = outerR * (holePct / 100);
  const ringBand = (outerR - innerR) / rings.length;

  // Explosion offset for slice `i` of series `ser`: move the slice out from the
  // center along its mid-angle by `explosion`% of the outer radius. §21.2.2.61
  // only defines `explosion` as an unbounded `xsd:unsignedInt` "amount the data
  // point shall be moved from the center of the pie" — the 0-100-as-percent
  // interpretation is a de-facto Office convention (the Point Explosion UI
  // slider), not a spec-mandated range (see `ChartDataPointOverride.explosion`
  // in types/chart.ts). Absent / zero explosion → no offset (byte-stable).
  // Office takes the largest whole percentage up to it that leaves the corners
  // of the slice, the middle of its arc and the right, bottom and left of the
  // circle in the chart. It does not look at the top of the circle inside a
  // slice across 12 o'clock (72 slices in a PDF of PowerPoint).
  const explodeOffset = (ser: ChartSeries, i: number, mid: number, slice: number): number => {
    const e = pointOverridesBySeries.get(ser)?.get(i)?.explosion ?? ser.explosion ?? 0;
    if (!(e > 0)) return 0;
    const top = -Math.PI / 2;
    const start = top + ((mid - slice / 2 - top) % (2 * Math.PI));
    const dx = Math.cos(mid);
    const dy = Math.sin(mid);
    const roomX = dx > 0 ? x + w - cx2 : cx2 - x;
    const roomY = dy > 0 ? y + h - cy2 : cy2 - y;
    let limit = e;
    for (const a of [
      start, mid, start + slice,
      ...[0, Math.PI / 2, Math.PI].filter(q => q > start && q < start + slice),
    ]) {
      if (Math.abs(dx) > 1e-9) {
        limit = Math.min(limit, (roomX / outerR - Math.cos(a) * Math.sign(dx)) / Math.abs(dx) * 100);
      }
      if (Math.abs(dy) > 1e-9) {
        limit = Math.min(limit, (roomY / outerR - Math.sin(a) * Math.sign(dy)) / Math.abs(dy) * 100);
      }
    }
    return Math.max(0, limit < e ? Math.floor(limit) : e) / 100 * outerR;
  };

  // The legacy `showDataLabels` percent label (drawn INLINE per slice, exactly
  // as before) is used only for a series that has no rich
  // `<c:dLbls>` definition; the rich labels are drawn in a separate pass after
  // all slices. Keeping the legacy path inline preserves the historical
  // draw-call order for a plain pie/doughnut (byte-stable).
  // A point-level dLbl is independently authored and must not depend on a
  // series dLbls default existing. Even a delete-only override participates in
  // rich dispatch so the legacy chart-wide percent path cannot resurrect it.
  const hasRichLabels = (series: ChartSeries): boolean =>
    series.seriesDataLabels != null || (series.dataLabelOverrides?.length ?? 0) > 0;
  const labelFont = (series: ChartSeries): string => chartFontFamily(
    chart, series.seriesDataLabels?.fontFace ?? chart.dataLabelFontFace, 'minor',
  );
  const richLabelPasses: Array<() => void> = [];

  for (let ring = 0; ring < rings.length; ring++) {
    const rs = rings[ring];
    const rVals = rs.values.map(v => Math.abs(v ?? 0));
    const rTotal = rVals.reduce((a, b) => a + b, 0);
    if (rTotal === 0) continue;
    const rInner = innerR + ring * ringBand;
    const rOuter = ring === outermost ? outerR : rInner + ringBand;
    const seriesIndex = ringsReversed ? outermost - ring : ring;
    const richLabels = hasRichLabels(rs);
    const legacyLabels = chart.showDataLabels && !richLabels;
    const sliceOffsets: number[] = [];

    let angle = startAngle;
    for (let i = 0; i < rVals.length; i++) {
      const slice = (rVals[i] / rTotal) * Math.PI * 2;
      // A zero-valued wedge has no path area, label, or angular advance. Skip
      // before resolving structured paint/effects so empty points cannot force
      // thousands of gradient stops, image tiles, or auxiliary rasters.
      if (!(slice > 0)) continue;
      // `angle` is the clockwise start of the slice while it is drawn.
      if (chart.counterClockwise) angle -= slice;
      const styleIndex = piePointStyleIndex(chart, rs, seriesIndex, i);
      const color = pieSliceColor(i, rs, chart.varyColors !== false, seriesIndex);
      const point = pointOverridesBySeries.get(rs)?.get(i);
      const midAngle = angle + slice / 2;
      const off = ring === outermost ? explodeOffset(rs, i, midAngle, slice) : 0;
      sliceOffsets[i] = off;
      const ox = off > 0 ? Math.cos(midAngle) * off : 0;
      const oy = off > 0 ? Math.sin(midAngle) * off : 0;
      const fillDecision = classicDataPointFillDecision(chart, rs, point, styleIndex, i);
      const sliceBounds = {
        x: cx2 + ox - rOuter,
        y: cy2 + oy - rOuter,
        w: rOuter * 2,
        h: rOuter * 2,
      };
      const paintSlice = (target: CanvasRenderingContext2D): void => {
        target.beginPath();
        if (rInner > 0.01) {
          // Annular slice (doughnut ring): outer arc CW, inner arc CCW.
          target.arc(cx2 + ox, cy2 + oy, rOuter, angle, angle + slice);
          target.arc(cx2 + ox, cy2 + oy, rInner, angle + slice, angle, true);
        } else {
          // Solid wedge (pie, or the innermost pie-like ring).
          target.moveTo(cx2 + ox, cy2 + oy);
          target.arc(cx2 + ox, cy2 + oy, rOuter, angle, angle + slice);
        }
        target.closePath();
        paintClassicDataPointPath(
          target, fillDecision, sliceBounds, color, ptToPx, shapeRotationDeg,
        );
        paintClassicPiePointOutline(
          target, chart, rs, point, styleIndex, color, ptToPx, sliceBounds, shapeRotationDeg,
        );
      };
      paintChartStyleEffects(
        ctx,
        chartStyleEffectOwner(point?.chartexStyle, rs.chartexStyle),
        chartDataPointStyleRole(chart, 'dataPoint', chartSeriesSourceIndex(chart, rs)),
        styleIndex,
        sliceBounds,
        ptToPx,
        paintSlice,
      );

      // Legacy percent label, drawn inline (byte-stable).
      if (legacyLabels && slice > 0.15) {
        const labelR = isDoughnut ? (rInner + rOuter) / 2 : outerR * 0.6;
        const lx2 = cx2 + ox + Math.cos(midAngle) * labelR;
        const ly2 = cy2 + oy + Math.sin(midAngle) * labelR;
        const pct2 = Math.round((rVals[i] / rTotal) * 100);
        const lsz = Math.max(8, outerR * 0.1);
        ctx.font = `bold ${lsz}px ${labelFont(rs)}`;
        ctx.fillStyle = '#fff'; ctx.textAlign = 'center'; ctx.textBaseline = 'middle';
        ctx.fillText(`${pct2}%`, lx2, ly2);
      }

      if (!chart.counterClockwise) angle += slice;
    }

    // Rich data labels (`<c:dLbls>`: showVal / showCatName / showSerName /
    // showPercent + dLblPos, §21.2.2.35). Every ring has its own ones; they are
    // drawn after all slices of all rings.
    if (richLabels) {
      const bands = frame.legendBands;
      const labelRoom = {
        x: x + bands.legLeftW,
        y: y + titleH + bands.legTopH,
        w: w - bands.legLeftW - bands.legRightW,
        h: h - titleH - bands.legTopH - bands.legBottomH,
      };
      const richDef: ChartSeriesDataLabels = rs.seriesDataLabels ?? {
        showVal: false,
        showCatName: false,
        showSerName: false,
        showPercent: false,
      };
      const rCats = rs.categories && rs.categories.length > 0 ? rs.categories : chart.categories;
      richLabelPasses.push(() => drawPieRichLabels(
        ctx, chart, richDef, rs, rCats, rVals, rTotal,
        cx2, cy2, rOuter, rInner, startAngle, labelFont(rs), ptToPx,
        plotLeft, plotTop, pw, ph,
        x, y, w, h,
        sliceOffsets,
        shapeRotationDeg,
        labelRoom,
        outerR,
      ));
    }
  }
  for (const paintLabels of richLabelPasses) paintLabels();

  if (pieLeg) {
    // Varying pie/doughnut legends are category-driven and match each slice.
    // An explicitly non-varying multi-series doughnut is series-driven instead
    // and identifies its solid-colour rings, matching Excel-produced output.
    drawLegendForLayout(
      ctx, legendChart, pieLeg,
      x, y, w, h, plotLeft, plotTop, pw, ph, titleH + 2,
      ptToPx,
    );
  }
}

/** Draw the rich data labels of a pie or of one doughnut ring from a series-level
 *  `<c:dLbls>` (§21.2.2.35: showVal / showCatName / showSerName / showPercent +
 *  dLblPos). Only called when such a definition exists; the plain percent-label
 *  path stays inline in the slice loop (byte-stable). `font` is the pre-resolved
 *  data-label CSS font-family.
 *
 *  When the `<c:dLbls>` carries a callout-box shape (`<c:spPr>` → `def.labelBox`,
 *  §21.2.2.197) the labels are drawn Word-style: each is a boxed callout placed
 *  OUTSIDE its slice at the slice mid-angle, with adjacent boxes pushed apart to
 *  avoid overlap (`bestFit`), and a leader line back to the rim for any box that
 *  ends up far from its slice. Plain `outEnd` labels use the same outside-rim
 *  invariant without painting a box; the inside positions retain their radial
 *  layout. */
function drawPieRichLabels(
  ctx: CanvasRenderingContext2D,
  chart: ChartModel,
  def: ChartSeriesDataLabels,
  s: ChartSeries,
  cats: string[],
  vals: number[],
  total: number,
  cx2: number, cy2: number,
  outerR: number, innerR: number,
  startAngle: number,
  font: string,
  ptToPx: number,
  plotX: number, plotY: number, plotW: number, plotH: number,
  chartX: number, chartY: number, chartW: number, chartH: number,
  sliceOffsets: readonly number[],
  shapeRotationDeg: number,
  room: DataLabelRect,
  /** Radius of the whole circle: `outerR` is the one of this ring. */
  circleR: number,
): void {
  const overrides = s.dataLabelOverrides ?? [];
  const overridesByIndex = indexPointOverrides(overrides);
  const dataLabelLegendKey = createDataLabelLegendKeyResolver(
    { ...chart, series: [{ ...s, categories: cats, categoriesNumeric: pieCategoriesNumeric(chart, s) }] },
    ptToPx,
  );
  const calloutIndices = new Set<number>();
  for (let index = 0; index < vals.length; index++) {
    if (s.sourceHidden?.[index] === true) continue;
    const override = overridesByIndex.get(index);
    if (dataLabelIsDeleted(def, override)) continue;
    const labelBox = mergeChartLabelBoxes(override?.labelBox, def.labelBox);
    // A border-only label shape is an outline around the ordinary radial
    // label; it does not opt into Word's filled boxed-callout layout. Treating
    // any visible border as a callout invented leaders for Excel bestFit pie
    // labels even though the authored labels remain on their slices.
    const hasVisibleCalloutFill = labelBox?.fillHidden !== true
      && (labelBox?.fill != null || labelBox?.fillPaint != null);
    // An inner ring has no room outside of its slices.
    if (hasVisibleCalloutFill && outerR === circleR && (override?.position ?? def.position ?? 'bestFit') === 'bestFit') {
      calloutIndices.add(index);
    }
  }
  // Boxed labels have their own paint/collision pass, but only those points are
  // dispatched to it. A per-point spPr must not turn every sibling into a
  // callout or change the sibling's authored radial position.
  if (calloutIndices.size > 0) {
    drawPieCalloutLabels(
      ctx, chart, def, s, cats, vals, total, cx2, cy2, outerR, startAngle,
      font, ptToPx, plotX, plotW, plotY, plotH, chartX, chartY, chartW, chartH,
      calloutIndices, overridesByIndex, dataLabelLegendKey, shapeRotationDeg,
    );
  }

  const placed = new Map<number, DataLabelRect>();
  let angle = startAngle;
  for (let i = 0; i < vals.length; i++) {
    const slice = (vals[i] / total) * Math.PI * 2;
    const sweep = chart.counterClockwise ? -slice : slice;
    const midAngle = angle + sweep / 2;
    angle += sweep;
    if (!(slice > 0)) continue;
    if (s.sourceHidden?.[i] === true) continue;
    if (calloutIndices.has(i)) continue;
    // A per-point `<c:dLbl idx>` (§21.2.2.47) overrides the series-level
    // `<c:dLbls>` (§21.2.2.49) for this one slice. Its show-flags, font color /
    // size / bold, and position each fall back to the series default when the
    // point declares none. A point may set `showCatName=0 showPercent=1` plus
    // white text while the series default is
    // `showCatName=1` black — so honoring the per-point flags is what makes the
    // labels render as white percent-only (matching PowerPoint / the PDF).
    const ov = overridesByIndex.get(i);
    // A genuinely deleted label (`<c:delete val="1">`, §21.2.2.43) is skipped.
    // A style/flag-only `<c:dLbl>` (no `<c:tx>`) is NOT a delete. Such slices
    // can carry `text: ""` with white/percent-only flag overrides, so we
    // key off the explicit `deleted` flag, never the empty text.
    if (dataLabelIsDeleted(def, ov)) continue;
    const showCatName = ov?.showCatName ?? def.showCatName;
    const showSerName = ov?.showSerName ?? def.showSerName;
    const showVal     = ov?.showVal ?? def.showVal;
    const showPercent = ov?.showPercent ?? def.showPercent;
    const showLegendKey = ov?.showLegendKey ?? def.showLegendKey ?? false;
    // §21.2.2.35 label composition. A per-point custom `<c:tx>` (non-empty
    // override text) wins outright; otherwise compose from the resolved flags.
    // Positioning is handled below (§21.2.2.48 `dLblPos`). Percent is the
    // slice's share of the total.
    const label = effectiveDataLabelLabel({
      regionalFormat: chart.regionalFormat,
      customText: ov?.text,
      showCategory: showCatName,
      showSeries: showSerName,
      showValue: showVal,
      showPercent,
      category: localizedCategoryText((cats[i] ?? '').toString(), pieCategoriesNumeric(chart, s), chart.regionalFormat),
      seriesName: s.name,
      sourceValue: vals[i],
      percentRatio: vals[i] / total,
      ...sliceValueFormat(showPercent, ov, def, s.valFormatCode),
      percentFormatCode: ov?.formatCode ?? def.percentFormatCode ?? def.formatCode ?? '0%',
      percentFormatSections: ov?.formatCode != null ? null : chartFormatSections(def, 'percentFormat'),
      date1904: chart.date1904 ?? false,
      separator: ov?.separator ?? def.separator,
      categoryFirst: labelCategoryFirst(def),
      slice: true,
    });
    const legendKey = showLegendKey ? dataLabelLegendKey(0, i) : undefined;
    const text = label.text;
    if (!text && !legendKey) continue;
    // A doughnut has no position (§21.2.2.48); Office centers its labels on the
    // ring, also where they are wider.
    const pos = innerR > 0.01 ? 'ctr' : ov?.position ?? def.position ?? 'bestFit';
    const sizeHpt = ov?.fontSizeHpt ?? def.fontSizeHpt;
    const sizePx = chartTextFontSizePx(sizeHpt, ptToPx) ?? Math.max(8, circleR * 0.1);
    const bold = ov?.fontBold ?? def.fontBold;
    const fontColor = ov?.fontColor ?? def.fontColor;
    const labelFont = (ov?.fontFace ?? def.fontFace)
      ? chartFontFamily(chart, ov?.fontFace ?? def.fontFace, 'minor')
      : font;
    const textStyle = effectiveDataLabelTextStyle(ov, def, outerR);
    const rich = customRichDataLabelOptions(
      chart, ov, ptToPx, labelFont, bold ?? false, textStyle,
    );
    // The label belongs to the painted slice, including its explosion.
    const explosion = sliceOffsets[i] ?? 0;
    const middle = explosion + (innerR + outerR) / 2;
    const chartBounds = { x: chartX, y: chartY, w: chartW, h: chartH };
    ctx.font = `${textStyle.fontItalic ? 'italic ' : ''}${bold ? 'bold ' : ''}${sizePx}px ${labelFont}`;
    drawBoundedDataLabelText(
      ctx,
      label,
      pos === 'ctr'
        ? {
            kind: 'point', x: cx2 + Math.cos(midAngle) * middle, y: cy2 + Math.sin(midAngle) * middle,
            position: 'ctr', office: true,
          }
        : {
            kind: 'slice', x: cx2, y: cy2, radius: outerR, angle: midAngle, sweep: slice, explosion,
            position: pos, placed, room, office: true,
          },
      chartBounds,
      sizePx,
      fontColor ? `#${fontColor}` : pos === 'ctr' || pos === 'inEnd' ? '#fff' : '#333',
      ov?.manualLayout,
      chartBounds,
      rich,
      legendKey,
      textStyle,
      ptToPx,
      mergeChartLabelBoxes(ov?.labelBox, def.labelBox),
      shapeRotationDeg,
    );
  }
}

/** One laid-out pie callout label: its wrapped text lines, box rectangle, the
 *  rim anchor point on its slice, and the resolved per-point style. */
interface PieCalloutLabel {
  lines: string[];
  rich?: RichDataLabelBlock;
  legendKey?: DataLabelLegendKey;
  lineHeight: number;
  /** Slice mid-angle (canvas radians) — the leader-line target direction. */
  midAngle: number;
  /** Rim anchor point (on the outer arc at `midAngle`). */
  rimX: number;
  rimY: number;
  /** Half-height of the text block (px) — box grows symmetrically around cy. */
  boxW: number;
  boxH: number;
  unrotatedW: number;
  unrotatedH: number;
  /** Box centre (mutated by the collision pass). */
  cxBox: number;
  cyBox: number;
  /** true when the label sits on the left half (box hangs to the left). */
  leftSide: boolean;
  fontColor: string;
  box?: ChartLabelBox;
  fontPx: number;
  bold: boolean;
  font: string;
  textStyle: DataLabelTextStyle;
  ptToPx: number;
  /** Explicit per-point manual layout is never moved by the auto collision pass. */
  manualClip?: DataLabelRect;
}

/** Word-style boxed pie/doughnut callout labels (`bestFit`). Each label is a
 *  filled+bordered rectangle placed just outside its slice at the slice
 *  mid-angle; adjacent boxes on the same side are pushed vertically apart so
 *  they do not overlap, and a leader line is drawn back to the rim for any box
 *  whose gap from the rim exceeds a small threshold. Style (box fill/border,
 *  leader colour/width, per-point font colour and box overrides) all comes from
 *  the parsed model — no empirical constants beyond the layout paddings, which
 *  are geometry (not spec values). */
function drawPieCalloutLabels(
  ctx: CanvasRenderingContext2D,
  chart: ChartModel,
  def: ChartSeriesDataLabels,
  s: ChartSeries,
  cats: string[],
  vals: number[],
  total: number,
  cx2: number, cy2: number,
  outerR: number,
  startAngle: number,
  font: string,
  ptToPx: number,
  boundsX: number, boundsW: number, boundsY: number, boundsH: number,
  chartX: number, chartY: number, chartW: number, chartH: number,
  indices: ReadonlySet<number>,
  overridesByIndex: ReadonlyMap<number, ChartDataLabelOverride>,
  dataLabelLegendKey: ReturnType<typeof createDataLabelLegendKeyResolver>,
  shapeRotationDeg: number,
): void {
  const findOverride = (i: number): ChartDataLabelOverride | undefined =>
    overridesByIndex.get(i);

  // Base font size: series default (hpt → px) or a radius-relative fallback.
  const baseFontPx = chartTextFontSizePx(def.fontSizeHpt, ptToPx)
    ?? Math.max(9, outerR * 0.09);

  const seriesBox = def.labelBox;

  // ── Build each label: wrapped lines + measured box + rim anchor ──────────
  const labels: PieCalloutLabel[] = [];
  let angle = startAngle;
  for (let i = 0; i < vals.length; i++) {
    const slice = (vals[i] / total) * Math.PI * 2;
    const sweep = chart.counterClockwise ? -slice : slice;
    const midAngle = angle + sweep / 2;
    angle += sweep;
    if (slice <= 0) continue;
    if (!indices.has(i)) continue;

    const ov = findOverride(i);
    // A genuine `<c:delete val="1"/>` (§21.2.2.43) skips the label; a per-point
    // *styling / flag* override is NOT a delete even though
    // it also has `text === ""` — key off the explicit `deleted` flag.
    if (dataLabelIsDeleted(def, ov)) continue;

    // §21.2.2.35 composition, with per-point `<c:dLbl>` show-flags (§21.2.2.47)
    // overriding the series defaults for this slice.
    const showCatName = ov?.showCatName ?? def.showCatName;
    const showSerName = ov?.showSerName ?? def.showSerName;
    const showVal     = ov?.showVal ?? def.showVal;
    const showPercent = ov?.showPercent ?? def.showPercent;
    const showLegendKey = ov?.showLegendKey ?? def.showLegendKey ?? false;
    // Per-point overrides (font colour/size/bold + box), else series defaults.
    const fontPx = chartTextFontSizePx(ov?.fontSizeHpt, ptToPx) ?? baseFontPx;
    const bold = ov?.fontBold ?? def.fontBold ?? false;
    const labelFont = (ov?.fontFace ?? def.fontFace)
      ? chartFontFamily(chart, ov?.fontFace ?? def.fontFace, 'minor')
      : font;
    const fontColor = ov?.fontColor ? `#${ov.fontColor}` : (def.fontColor ? `#${def.fontColor}` : '#000');
    const box = mergeChartLabelBoxes(ov?.labelBox, seriesBox);

    const label = effectiveDataLabelLabel({
      regionalFormat: chart.regionalFormat,
      customText: ov?.text,
      showCategory: showCatName,
      showSeries: showSerName,
      showValue: showVal,
      showPercent,
      category: localizedCategoryText((cats[i] ?? '').toString(), pieCategoriesNumeric(chart, s), chart.regionalFormat),
      seriesName: s.name,
      sourceValue: vals[i],
      percentRatio: vals[i] / total,
      ...sliceValueFormat(showPercent, ov, def, s.valFormatCode),
      percentFormatCode: ov?.formatCode ?? def.percentFormatCode ?? def.formatCode ?? '0%',
      percentFormatSections: ov?.formatCode != null ? null : chartFormatSections(def, 'percentFormat'),
      date1904: chart.date1904 ?? false,
      separator: ov?.separator ?? def.separator,
      categoryFirst: labelCategoryFirst(def),
      slice: true,
    });
    const legendKey = showLegendKey ? dataLabelLegendKey(0, i) : undefined;
    const text = label.text;
    if (!text && !legendKey) continue;
    const textStyle = effectiveDataLabelTextStyle(ov, def);
    const richOptions = customRichDataLabelOptions(
      chart, ov, ptToPx, labelFont, bold, textStyle,
    );

    const authoredInsets = textStyle.textBodyAuthored === true
      || textStyle.textLInsEmu != null || textStyle.textTInsEmu != null
      || textStyle.textRInsEmu != null || textStyle.textBInsEmu != null;
    const bodyInsets = dataLabelInsets(textStyle, ptToPx);
    const padLeft = authoredInsets ? bodyInsets.left : Math.max(4, fontPx * 0.45);
    const padRight = authoredInsets ? bodyInsets.right : Math.max(4, fontPx * 0.45);
    const padTop = authoredInsets ? bodyInsets.top : Math.max(2, fontPx * 0.28);
    const padBottom = authoredInsets ? bodyInsets.bottom : Math.max(2, fontPx * 0.28);
    const lineGap = fontPx * 0.22;
    const lineH = fontPx + lineGap;
    ctx.font = `${textStyle.fontItalic ? 'italic ' : ''}${bold ? 'bold ' : ''}${fontPx}px ${labelFont}`;
    const rich = richOptions
      ? resolveRichDataLabelBlock(ctx, richOptions, fontPx, fontColor)
      : null;
    if (richOptions && !rich) continue;
    let lines = rich ? [] : fitStyledDataLabelLines(
      label,
      Math.max(0, boundsW - padLeft - padRight),
      Math.max(0, boundsH - padTop - padBottom),
      lineH,
      value => ctx.measureText(value).width,
      textStyle,
    );
    if (!rich && lines.length === 0 && !legendKey) continue;
    let textW = rich?.width ?? 0;
    if (!rich) for (const ln of lines) textW = Math.max(textW, ctx.measureText(ln).width);
    const keyW = legendKey
      ? (legendSwatchWidths([legendKey.entry], fontPx, ptToPx)[0] ?? 0)
      : 0;
    const keyH = legendKey ? legendSwatchHeight(legendKey.entry, fontPx, ptToPx) : 0;
    const keyGap = legendKey && text ? LEGEND_SWATCH_TEXT_GAP : 0;
    let unrotatedW = keyW + keyGap + textW + padLeft + padRight;
    let unrotatedH = Math.max(
      keyH, rich?.height ?? (lines.length > 0 ? lines.length * lineH - lineGap : 0),
    ) + padTop + padBottom;
    let rotated = rotatedDataLabelSize(
      unrotatedW, unrotatedH, textStyle.textRotation, textStyle.textVerticalMode,
    );
    let boxW = Math.min(rotated.w, boundsW);
    let boxH = Math.max(keyH, rich?.height ?? (lines.length > 0 ? lines.length * lineH - lineGap : 0));
    boxH = Math.min(rotated.h, boundsH);

    const rimX = cx2 + Math.cos(midAngle) * outerR;
    const rimY = cy2 + Math.sin(midAngle) * outerR;
    let leftSide = Math.cos(midAngle) < 0;

    // Initial box centre: outside the rim along the mid-angle. The gap scales
    // with the box so small slices get pulled further out (Word `bestFit`).
    const outGap = Math.max(boxW, boxH) * 0.55 + outerR * 0.06;
    let cxBox = rimX + Math.cos(midAngle) * outGap;
    let cyBox = rimY + Math.sin(midAngle) * outGap;
    let manualClip: DataLabelRect | undefined;
    if (ov?.manualLayout) {
      const manual = resolveDataLabelPlacement(
        { kind: 'point', x: cxBox, y: cyBox, position: 'ctr' },
        { x: boundsX, y: boundsY, w: boundsW, h: boundsH },
        { w: boxW, h: boxH },
        fontPx,
        ov.manualLayout,
        { x: chartX, y: chartY, w: chartW, h: chartH },
      );
      if (!manual) continue;
      boxW = manual.rect.w;
      boxH = manual.rect.h;
      unrotatedW = boxW;
      unrotatedH = boxH;
      if (!rich) {
        lines = fitStyledDataLabelLines(
          label,
          Math.max(0, boxW - padLeft - padRight - keyW - keyGap),
          Math.max(0, boxH - padTop - padBottom),
          lineH,
          value => ctx.measureText(value).width,
          textStyle,
        );
        if (lines.length === 0 && !legendKey) continue;
      }
      cxBox = manual.rect.x + manual.rect.w / 2;
      cyBox = manual.rect.y + manual.rect.h / 2;
      leftSide = cxBox < cx2;
      manualClip = manual.clip;
    }

    labels.push({
      lines, rich: rich ?? undefined, legendKey, lineHeight: lineH, midAngle, rimX, rimY,
      boxW, boxH, unrotatedW, unrotatedH, cxBox, cyBox,
      leftSide, fontColor, box, fontPx, bold, font: labelFont, textStyle, ptToPx,
      manualClip,
    });
  }

  // ── Collision pass (bestFit): split into left/right columns and push boxes
  //    apart vertically so their rectangles do not overlap. Word lays labels
  //    out radially then de-overlaps; this greedy top-down separation +
  //    within-bounds fit-back is a faithful, deterministic approximation (no
  //    sample-specific tuning). ──
  const topLimit = boundsY + 2;
  const bottomLimit = boundsY + boundsH - 2;
  const band = bottomLimit - topLimit;
  const separate = (col: PieCalloutLabel[]): void => {
    if (col.length === 0) return;
    col.sort((a, b) => a.cyBox - b.cyBox);
    // Total height the boxes need when stacked edge-to-edge with a 3px gap
    // between them: the sum of box heights plus the inter-box gaps.
    let stackH = 0;
    for (const l of col) stackH += l.boxH;
    stackH += (col.length - 1) * 3;

    if (stackH > band) {
      // More label than plot: the boxes cannot all fit with the full 3px gaps
      // inside the plot rect. Distribute them so the FIRST box top sits at
      // topLimit and the LAST box bottom sits at bottomLimit, spacing the
      // in-between boxes by an equal step. This keeps the whole column WITHIN
      // [topLimit, bottomLimit] — never spilling past the bottom — which is the
      // overflow #767 guarded against. When the boxes are short enough to fit
      // (sumBoxH ≤ band) the step is a positive gap (no overlap); only a genuine
      // over-pack (sumBoxH > band, i.e. more labels than the plot can hold)
      // forces the boxes to touch/slightly overlap rather than escape the frame.
      const sumBoxH = col.reduce((a, l) => a + l.boxH, 0);
      const n = col.length;
      if (n === 1) {
        col[0].cyBox = Math.min(Math.max(col[0].cyBox, topLimit + col[0].boxH / 2), bottomLimit - col[0].boxH / 2);
        return;
      }
      // Equal gap so first-top = topLimit and last-bottom = bottomLimit:
      //   topLimit + ΣboxH + (n−1)·gap = bottomLimit  ⇒  gap = (band − ΣboxH)/(n−1)
      const gap = (band - sumBoxH) / (n - 1); // may be negative when over-packed
      let cursor = topLimit;
      for (const l of col) {
        l.cyBox = cursor + l.boxH / 2;
        cursor += l.boxH + gap;
      }
      return;
    }

    // Fits: push each box below the previous one by at least their combined half
    // heights (+ a small gap) so rectangles never overlap.
    for (let k = 1; k < col.length; k++) {
      const prev = col[k - 1];
      const cur = col[k];
      const minGap = (prev.boxH + cur.boxH) / 2 + 3;
      if (cur.cyBox - prev.cyBox < minGap) cur.cyBox = prev.cyBox + minGap;
    }
    // The overlap push above is one-directional (boxes only move DOWN), so a
    // bottom-heavy initial layout can now overrun EITHER bound. Because we are
    // in the fits case (stackH ≤ band) the rigid column is shorter than the
    // band, so a single slide brings BOTH ends inside [topLimit, bottomLimit] at
    // once. Slide up by any bottom overflow, then — symmetrically — down by any
    // top underflow. Sliding the whole column down cannot re-cross the bottom
    // because the column fits, so this two-step slide is a true round-trip
    // clamp (the earlier code capped the down-slide against a bottom "room" that
    // the prior up-slide had already zeroed, so a top underflow of ~100px was
    // left uncorrected — #767 was asymmetric, guarding only the bottom edge).
    const bottomOverflow = (col[col.length - 1].cyBox + col[col.length - 1].boxH / 2) - bottomLimit;
    if (bottomOverflow > 0) for (const l of col) l.cyBox -= bottomOverflow;
    const topUnderflow = topLimit - (col[0].cyBox - col[0].boxH / 2);
    if (topUnderflow > 0) for (const l of col) l.cyBox += topUnderflow;
  };
  separate(labels.filter(l => !l.manualClip && !l.leftSide));
  separate(labels.filter(l => !l.manualClip && l.leftSide));

  // Final round-trip clamp (both edges): guarantee no box escapes the plot rect
  // vertically, independent of which separate() branch ran. In the fits case the
  // symmetric slide above already lands every box inside [topLimit, bottomLimit];
  // in the over-packed case the equal-step distribution pins the first top to
  // topLimit and last bottom to bottomLimit. This per-box clamp is therefore a
  // no-op on the current paths, but makes the "no box leaves the frame at either
  // end" invariant explicit and robust to future layout changes. Clamp top FIRST
  // then bottom so a box taller than the band (degenerate) pins to the TOP edge
  // rather than escaping upward.
  for (const l of labels) {
    if (l.manualClip) continue;
    l.cyBox = Math.max(topLimit + l.boxH / 2, l.cyBox);
    l.cyBox = Math.min(bottomLimit - l.boxH / 2, l.cyBox);
  }

  // Horizontal clamp: keep each box fully inside the chart rect.
  const leftLimit = boundsX + 2;
  const rightLimit = boundsX + boundsW - 2;
  for (const l of labels) {
    if (l.manualClip) continue;
    const half = l.boxW / 2;
    if (l.cxBox - half < leftLimit) l.cxBox = leftLimit + half;
    if (l.cxBox + half > rightLimit) l.cxBox = rightLimit - half;
  }

  // ── Draw leader lines first (under the boxes), then boxes + text ─────────
  ctx.save();
  ctx.beginPath();
  ctx.rect(boundsX, boundsY, boundsW, boundsH);
  ctx.clip();
  const leader = chartStyleRoleLeaderLine(chart, def);
  const leaderColor = leader.color ? `#${leader.color}` : '#a6a6a6';
  const leaderPx = leader.widthEmu
    ? Math.max(0.5, (leader.widthEmu / EMU_PER_PT) * ptToPx)
    : 1;
  ctx.setLineDash(dashPatternForPreset(leader.dash ?? undefined, leaderPx));

  for (const l of labels) {
    // The box edge nearest the pie centre — where a leader line should meet.
    const edgeX = l.cxBox + (l.leftSide ? l.boxW / 2 : -l.boxW / 2);
    const edgeY = l.cyBox;
    // Distance from the box's inner edge to its slice rim. When the box abuts
    // the slice the leader is redundant; draw one only past a small threshold.
    const dx = edgeX - l.rimX;
    const dy = edgeY - l.rimY;
    const dist = Math.hypot(dx, dy);
    if (def.showLeaderLines && leader.hidden !== true
      && (leader.paintAuthored !== true || leader.color != null)
      && dist > l.fontPx * 0.9) {
      ctx.beginPath();
      ctx.moveTo(l.rimX, l.rimY);
      ctx.lineTo(edgeX, edgeY);
      ctx.strokeStyle = leaderColor;
      ctx.lineWidth = leaderPx;
      ctx.stroke();
    }
  }

  for (const l of labels) {
    if (l.manualClip) {
      ctx.save();
      ctx.beginPath();
      ctx.rect(l.manualClip.x, l.manualClip.y, l.manualClip.w, l.manualClip.h);
      ctx.clip();
    }
    const bx = l.cxBox - l.boxW / 2;
    const by = l.cyBox - l.boxH / 2;
    // Box fill + border (§21.2.2.197 spPr). Fill may carry an 8-digit RGBA hex
    // (e.g. a 90%-opacity white) — valid canvas fillStyle.
    paintChartLabelBox(
      ctx, l.box, { x: bx, y: by, w: l.boxW, h: l.boxH }, ptToPx,
      shapeRotationDeg,
    );
    const authoredInsets = l.textStyle.textBodyAuthored === true
      || l.textStyle.textLInsEmu != null || l.textStyle.textTInsEmu != null
      || l.textStyle.textRInsEmu != null || l.textStyle.textBInsEmu != null;
    const bodyInsets = dataLabelInsets(l.textStyle, l.ptToPx);
    const padLeft = authoredInsets ? bodyInsets.left : Math.max(4, l.fontPx * 0.45);
    const padRight = authoredInsets ? bodyInsets.right : Math.max(4, l.fontPx * 0.45);
    const padTop = authoredInsets ? bodyInsets.top : Math.max(2, l.fontPx * 0.28);
    const padBottom = authoredInsets ? bodyInsets.bottom : Math.max(2, l.fontPx * 0.28);
    const rotated = rotatedDataLabelSize(
      l.unrotatedW, l.unrotatedH,
      l.textStyle.textRotation, l.textStyle.textVerticalMode,
    );
    const contentCx = l.cxBox + (padLeft - padRight) / 2;
    const contentCy = l.cyBox + (padTop - padBottom) / 2;
    const innerLeft = bx + padLeft;
    const innerRight = bx + l.boxW - padRight;
    const innerWidth = Math.max(0, innerRight - innerLeft);
    const paintAlign = dataLabelCanvasTextAlign(l.textStyle, 'center');
    const alignedX = paintAlign === 'left' ? innerLeft
      : paintAlign === 'right' ? innerRight : contentCx;
    const anchoredCenterY = (contentHeight: number): number =>
      (l.textStyle.textVerticalAnchor
        ?? (l.textStyle.textBodyAuthored === true ? 't' : 'ctr')) === 't'
        ? by + padTop + contentHeight / 2
        : (l.textStyle.textVerticalAnchor
          ?? (l.textStyle.textBodyAuthored === true ? 't' : 'ctr')) === 'b'
          ? by + l.boxH - padBottom - contentHeight / 2
          : contentCy;
    const alignedGroupLeft = (contentWidth: number): number =>
      paintAlign === 'left' ? innerLeft
        : paintAlign === 'right' ? innerRight - contentWidth
          : contentCx - contentWidth / 2;
    ctx.save();
    ctx.beginPath();
    ctx.rect(bx, by, l.boxW, l.boxH);
    ctx.clip();
    if (rotated.radians !== 0) {
      ctx.translate(l.cxBox, l.cyBox);
      ctx.rotate(rotated.radians);
      ctx.translate(-l.cxBox, -l.cyBox);
    }
    // Text: centred, stacked lines. A custom rich body uses the same bounded
    // inline block that measured the box, keeping measurement and paint exact.
    if (!l.legendKey) {
      const textHeight = l.rich?.height
        ?? Math.max(0, l.lines.length * l.lineHeight - (l.lineHeight - l.fontPx));
      const textCenterY = anchoredCenterY(textHeight);
      if (l.rich) {
        paintRichDataLabelBlock(
          ctx, l.rich, alignedX, textCenterY, paintAlign, 'middle', innerWidth,
        );
        ctx.restore();
        if (l.manualClip) ctx.restore();
        continue;
      }
      ctx.font = `${l.textStyle.fontItalic ? 'italic ' : ''}${l.bold ? 'bold ' : ''}${l.fontPx}px ${l.font}`;
      ctx.fillStyle = l.fontColor;
      ctx.textAlign = paintAlign;
      ctx.textBaseline = 'middle';
      const lineGap = l.lineHeight - l.fontPx;
      const baselineShift = (l.textStyle.fontBaseline ?? 0) * l.fontPx;
      const blockTop = textCenterY
        - (l.lines.length * l.lineHeight - lineGap) / 2 + l.fontPx / 2 - baselineShift;
      if (!(l.textStyle.fontPaintAuthored === true
        && (l.textStyle.fontHidden === true || l.textStyle.fontColor == null))) {
        for (let li = 0; li < l.lines.length; li++) {
          ctx.fillText(l.lines[li], alignedX, blockTop + li * l.lineHeight);
        }
      }
      ctx.restore();
      if (l.manualClip) ctx.restore();
      continue;
    }
    const keyWidth = l.legendKey
      ? (legendSwatchWidths([l.legendKey.entry], l.fontPx, l.legendKey.ptToPx)[0] ?? 0)
      : 0;
    const keyHeight = l.legendKey
      ? legendSwatchHeight(l.legendKey.entry, l.fontPx, l.legendKey.ptToPx)
      : 0;
    const keyGap = l.legendKey && (l.rich || l.lines.length > 0) ? LEGEND_SWATCH_TEXT_GAP : 0;
    const textWidth = l.rich?.width ?? l.lines.reduce(
      (width, line) => Math.max(width, ctx.measureText(line).width), 0,
    );
    const groupWidth = keyWidth + keyGap + textWidth;
    const groupHeight = Math.max(
      keyHeight,
      l.rich?.height ?? Math.max(0, l.lines.length * l.lineHeight - (l.lineHeight - l.fontPx)),
    );
    const groupCenterY = anchoredCenterY(groupHeight);
    const contentLeft = alignedGroupLeft(groupWidth);
    if (l.legendKey) {
      drawLegendSwatch(
        ctx,
        l.legendKey.entry.swatchStyle,
        l.legendKey.entry.color,
        contentLeft,
        groupCenterY - keyHeight / 2,
        keyWidth,
        keyHeight,
        l.legendKey.entry.marker,
        l.legendKey.entry.fillPaint,
        l.legendKey.entry.outlinePaint,
        l.legendKey.entry.outlineColor,
        l.legendKey.entry.outlineWidthEmu,
        l.legendKey.entry.outlineDash,
        l.legendKey.entry.outlineCustomDash,
        l.legendKey.entry.outlineCap,
        l.legendKey.entry.outlineJoin,
        l.legendKey.ptToPx,
        l.legendKey.shapeRotationDeg,
        l.legendKey.entry.directEffect,
        l.legendKey.entry.fallbackEffect,
        l.legendKey.entry.directEffectIndex,
        l.legendKey.entry.fallbackEffectIndex,
      );
    }
    if (l.rich) {
      paintRichDataLabelBlock(
        ctx, l.rich, contentLeft + keyWidth + keyGap, groupCenterY, 'left', 'middle',
        textWidth,
      );
      ctx.restore();
      if (l.manualClip) ctx.restore();
      continue;
    }
    ctx.font = `${l.textStyle.fontItalic ? 'italic ' : ''}${l.bold ? 'bold ' : ''}${l.fontPx}px ${l.font}`;
    ctx.fillStyle = l.fontColor;
    ctx.textAlign = 'left';
    ctx.textBaseline = 'middle';
    const lineGap = l.lineHeight - l.fontPx;
    const baselineShift = (l.textStyle.fontBaseline ?? 0) * l.fontPx;
    const blockTop = groupCenterY
      - (l.lines.length * l.lineHeight - lineGap) / 2 + l.fontPx / 2 - baselineShift;
    if (!(l.textStyle.fontPaintAuthored === true
      && (l.textStyle.fontHidden === true || l.textStyle.fontColor == null))) {
      for (let li = 0; li < l.lines.length; li++) {
        ctx.fillText(l.lines[li], contentLeft + keyWidth + keyGap, blockTop + li * l.lineHeight);
      }
    }
    ctx.restore();
    if (l.manualClip) ctx.restore();
  }
  ctx.restore();
}

function paintClassicPiePointOutline(
  ctx: CanvasRenderingContext2D,
  chart: ChartModel,
  series: ChartSeries,
  point: ChartDataPointOverride | undefined,
  styleIndex: number,
  fallbackColor: string,
  ptToPx: number,
  bounds: ChartRect,
  shapeRotationDeg: number,
): void {
  const pointStyle = point?.chartexStyle;
  const sourceSeriesIndex = chartSeriesSourceIndex(chart, series);
  const linkedPointStyle = chartDataPointStyleRole(
    chart, 'dataPoint', sourceSeriesIndex >= 0 ? sourceSeriesIndex : styleIndex,
  );
  const seriesStyle = series.chartexStyle;
  const pointOwnsPaint = chartStyleLineDecision(pointStyle, point?.idx ?? styleIndex) !== undefined
    || point?.lineHidden === true || point?.lineColor != null;
  const seriesOwnsPaint = chartStyleLineDecision(seriesStyle, styleIndex) !== undefined
    || series.lineHidden === true || series.lineColor != null;
  const linkedOwnsPaint = chartStyleLineDecision(linkedPointStyle, styleIndex) !== undefined;
  // A programmatically constructed legacy ChartModel may carry neither a
  // numeric/linked style role nor direct line formatting. Preserve that public
  // contract's historical no-outline semantic; parsed OOXML always supplies
  // the numeric dataPoint role, including its explicit Table 5 No Line cases.
  if (!pointOwnsPaint && !seriesOwnsPaint && !linkedOwnsPaint) return;
  ctx.save();
  if (applyClassicStyleLine(
    ctx,
    chart,
    'dataPoint',
    series,
    point,
    styleIndex,
    fallbackColor,
    Math.max(.5, ptToPx * .75),
    ptToPx,
    bounds,
    shapeRotationDeg,
    false,
  )) ctx.stroke();
  ctx.restore();
}
