// Classic chart line decorations helpers.
import type { ChartModel, ChartSeries, ChartStockUpDownBarStyle } from '../../types/chart';
import { axisLineWidthPx } from '../axis-style.js';
import { classicDataPointLineStyle } from '../classic-data-point-style.js';
import { paintChartStyleEffects } from '../style-effects.js';
import { valueAxisUnitInRendererSpace } from './axis.js';
import { paintClassicDataPointRect } from './chartex-style.js';
import { clamp, dashPatternForPreset } from './geometry.js';
import { applyDecorationLineStyle, chartStyleRoleBarPaint, chartStyleRoleLine, drawDropLineEnvelopes } from './style-roles.js';


export function drawUpDownBars(
  ctx: CanvasRenderingContext2D,
  startValueAt: (index: number) => number | null,
  endValueAt: (index: number) => number | null,
  pointCount: number,
  toX: (index: number) => number,
  toYStart: (value: number) => number,
  toYEnd: (value: number) => number,
  slotWidth: number,
  style: ChartStockUpDownBarStyle,
  ptToPx: number,
  automaticPaint?: {
    lineColor: string;
    lineWidthEmu: number;
    upFillColor: string;
    downFillColor: string;
  },
  shapeRotationDeg = 0,
): void {
  const gapPercent = Number.isFinite(style.gapWidthPercent) && style.gapWidthPercent >= 0
    ? style.gapWidthPercent
    : 150;
  const barWidth = Math.max(0, slotWidth / (1 + gapPercent / 100));
  for (let index = 0; index < pointCount; index++) {
    const start = startValueAt(index);
    const end = endValueAt(index);
    if (start == null || end == null || !Number.isFinite(start) || !Number.isFinite(end)) continue;
    const startY = toYStart(start);
    const endY = toYEnd(end);
    const barHeight = Math.abs(endY - startY);
    if (!(barWidth > 0) || !(barHeight > 0) || !Number.isFinite(barHeight)) continue;
    const paint = end >= start ? style.up : style.down;
    const fillOwned = paint.fillPaintAuthored === true
      || paint.fill != null || paint.fillColor != null || paint.fillHidden === true;
    const automaticFill = fillOwned
      ? undefined
      : end >= start ? automaticPaint?.upFillColor : automaticPaint?.downFillColor;
    const fillColor = paint.fillColor ?? automaticFill;
    const barX = toX(index) - barWidth / 2;
    const barY = Math.min(startY, endY);
    const lineOwned = paint.linePaintAuthored === true
      || paint.lineColor != null || paint.lineHidden === true;
    const lineColor = paint.lineColor ?? (lineOwned ? undefined : automaticPaint?.lineColor);
    const lineWidthEmu = paint.lineWidthEmu
      ?? (lineOwned ? undefined : automaticPaint?.lineWidthEmu);
    const paintBar = (target: CanvasRenderingContext2D): void => {
      if (!paint.fillHidden && (paint.fill != null || fillColor != null)) {
        paintClassicDataPointRect(
          target,
          paint.fill ?? (fillColor ? { fillType: 'solid', color: fillColor } : null),
          { x: barX, y: barY, w: barWidth, h: barHeight },
          fillColor ? `#${fillColor}` : 'rgba(0,0,0,0)',
          ptToPx,
          shapeRotationDeg,
        );
      }
      if (!paint.lineHidden
        && (paint.linePaintAuthored !== true || lineColor != null) && (
        lineColor != null || lineWidthEmu != null
      )) {
        const previousDash = target.getLineDash();
        const previousCap = target.lineCap;
        const previousJoin = target.lineJoin;
        target.strokeStyle = `#${lineColor ?? '000000'}`;
        target.lineWidth = lineWidthEmu != null
          ? axisLineWidthPx(lineWidthEmu, ptToPx)
          : Math.max(1, 0.75 * ptToPx);
        target.setLineDash(dashPatternForPreset(paint.lineDash ?? undefined, target.lineWidth, paint.lineCap));
        target.lineCap = paint.lineCap === 'rnd'
          ? 'round' : paint.lineCap === 'sq' ? 'square' : 'butt';
        target.lineJoin = paint.lineJoin === 'round' || paint.lineJoin === 'bevel'
          ? paint.lineJoin : 'miter';
        target.strokeRect(barX, barY, barWidth, barHeight);
        target.setLineDash(previousDash);
        target.lineCap = previousCap;
        target.lineJoin = previousJoin;
      }
    };
    paintChartStyleEffects(
      ctx,
      paint.style,
      undefined,
      index,
      { x: barX, y: barY, w: barWidth, h: barHeight },
      ptToPx,
      paintBar,
    );
  }
}


/** The series of the line group that a decoration belongs to. */
function decoratedSeries(chart: ChartModel, groupIndex: number): ChartSeries[] {
  const members = chart.series.filter(series => series.lineGroupIndex === groupIndex);
  // Hand-authored callers predating line-group provenance still represent a
  // single ordinary line group as the whole series list.
  return members.length === 0 && groupIndex === 0
    && ['line', 'stackedLine', 'stackedLinePct'].includes(chart.chartType)
    ? chart.series.filter(series => series.seriesType == null || series.seriesType === 'line')
    : members;
}


/** Whether the markers of a line series lie above the up/down bars of its group.
 * The bars cover the line of a series and the markers on it; the markers of a
 * series without a line lie above them (Excel control export, each series on its
 * own). */
export function markersAboveUpDownBars(
  chart: ChartModel, series: ChartSeries, styleIndex: number,
): boolean {
  return chart.lineGroupDecorations?.some(({ groupIndex, upDownBars }) => {
    if (upDownBars == null) return false;
    const members = decoratedSeries(chart, groupIndex);
    // A group of one series has no bars.
    return members.length >= 2
      && members.some(member => member.lineGroupIndex === series.lineGroupIndex);
  }) === true
    && classicDataPointLineStyle(chart, 'dataPointLine', series, undefined, styleIndex).paint === null;
}


export function drawLineGroupDecorations(
  ctx: CanvasRenderingContext2D,
  chart: ChartModel,
  pointCount: number,
  toX: (index: number) => number,
  yMapFor: (series: ChartSeries) => (value: number) => number,
  categoryAxisYFor: (series: ChartSeries) => number,
  valueFor: (series: ChartSeries, index: number) => number | null,
  slotWidth: number,
  ptToPx: number,
  shapeRotationDeg: number,
  phase: 'background' | 'foreground',
): void {
  for (const decoration of chart.lineGroupDecorations ?? []) {
    const members = decoratedSeries(chart, decoration.groupIndex);
    if (members.length === 0) continue;

    if (phase === 'foreground' && decoration.upDownBars && members.length >= 2) {
      const first = members[0];
      const last = members[members.length - 1];
      // Empty upBars/downBars take the numeric chart-style role in every
      // style, 2 included: PowerPoint paints explicit style 2 in the greys of
      // an omitted style (control export for issue #2332).
      const upDownBars = {
        ...decoration.upDownBars,
        up: chartStyleRoleBarPaint(chart, decoration.upDownBars.up, 'upBar'),
        down: chartStyleRoleBarPaint(chart, decoration.upDownBars.down, 'downBar'),
      };
      drawUpDownBars(
        ctx, index => valueFor(first, index), index => valueFor(last, index), pointCount, toX,
        yMapFor(first), yMapFor(last), slotWidth, upDownBars, ptToPx,
        undefined, shapeRotationDeg,
      );
    }

    if (phase === 'foreground') continue;

    const dropLineStyle = decoration.dropLines
      ? chartStyleRoleLine(chart, decoration.dropLines, 'dropLine')
      : null;
    if (dropLineStyle && applyDecorationLineStyle(ctx, dropLineStyle, ptToPx)) {
      // Office paints one envelope per category, not one line per series. The
      // envelope includes the effective category-axis crossing and every
      // plotted point in the owning line group. This is observable in vector
      // output for both ordinary and interior crossings; painting per-series
      // segments produces coincident seams and the wrong visible endpoints.
      drawDropLineEnvelopes(
        ctx, members, pointCount, toX, yMapFor, categoryAxisYFor, valueFor,
      );
    }

    const hiLowLineStyle = decoration.hiLowLines
      ? chartStyleRoleLine(chart, decoration.hiLowLines, 'hiLoLine')
      : null;
    if (hiLowLineStyle && members.length >= 2
      && applyDecorationLineStyle(ctx, hiLowLineStyle, ptToPx)) {
      const toY = yMapFor(members[0]);
      for (let index = 0; index < pointCount; index++) {
        let low = Infinity;
        let high = -Infinity;
        for (const series of members) {
          const value = valueFor(series, index);
          if (value == null || !Number.isFinite(value)) continue;
          low = Math.min(low, value);
          high = Math.max(high, value);
        }
        if (!Number.isFinite(low) || !Number.isFinite(high)) continue;
        ctx.beginPath();
        ctx.moveTo(toX(index), toY(low));
        ctx.lineTo(toX(index), toY(high));
        ctx.stroke();
      }
    }
  }
}


export function axisCrossingValue(
  crossesAt: number | null | undefined,
  crosses: string | null | undefined,
  min: number,
  max: number,
  logBase?: number | null,
): number {
  if (crossesAt != null && Number.isFinite(crossesAt)) {
    return clamp(crossesAt, min, max);
  }
  if (crosses === 'max') return max;
  if (crosses === 'min') return min;
  // autoZero (§21.2.2.33): zero, or the end of the range nearest to it. A
  // logarithmic axis has no zero; PowerPoint crosses it at 1 (10^0) instead.
  return clamp(logBase != null && logBase >= 2 ? 1 : 0, min, max);
}


/** Value where the category axis of the first or the second axis pair crosses its
 *  value axis. Bars and unstacked areas also start from it, and so does the first
 *  area of a stack; stacked columns keep zero, stacked horizontal bars by inference
 *  (PowerPoint control exports of both pairs).
 *  `percentStacked` geometry is in percentage points, `crossesAt` in ratios. */
export function categoryAxisCrossingValue(
  chart: ChartModel, min: number, max: number, percentStacked: boolean, secondary = false,
): number {
  const [crossesAt, crosses, logBase] = secondary
    ? [chart.secondaryCatAxis?.crossesAt, chart.secondaryCatAxis?.crosses, chart.secondaryValAxis?.logBase]
    : [chart.catAxisCrossesAt, chart.catAxisCrosses, chart.valAxisLogBase];
  return axisCrossingValue(
    valueAxisUnitInRendererSpace(crossesAt, percentStacked),
    // No control covers a logarithmic percentStacked axis; it keeps its minimum.
    crosses, min, max, percentStacked ? null : logBase,
  );
}


/** Which side of the plot an axis and its tick labels are on, given the
 *  resolved scale of the axis it crosses. `far` is the top edge for a
 *  horizontal axis and the right edge for a vertical one.
 *
 *  - The axis is far when `crosses="max"` or a reversed crossed axis puts it
 *    there. An axis that lands there because zero is the end of an all-negative
 *    range keeps its ticks and nextTo labels on the plot side (PowerPoint
 *    control exports). An authored `crossesAt` at the maximum of a forward axis
 *    is not settled and keeps the plot side.
 *  - `low` / `high` labels sit at the low / high VALUE end of the crossed axis,
 *    so reversing that axis exchanges their edges (PowerPoint control exports
 *    for scatter; inferred for the category labels of the other families).
 *    nextTo labels are far with the axis. An axis inside the plot is not far;
 *    the caller places its labels, and horizontal bars leave the category
 *    labels at the left edge then. */
export function farAxisSides(
  crossed: { min: number; max: number },
  fraction: (value: number) => number,
  crossesAt: number | null | undefined,
  crosses: string | null | undefined,
  tickLabelPos: string | null | undefined,
): { axis: boolean; labels: boolean } {
  const reversed = fraction(crossed.min) > 0.5;
  const axis = fraction(axisCrossingValue(crossesAt, crosses, crossed.min, crossed.max)) > 1 - 1e-9
    && (reversed || (crosses === 'max' && crossesAt == null));
  return {
    axis,
    labels: tickLabelPos === 'high' ? !reversed
      : tickLabelPos === 'low' ? reversed
        : tickLabelPos !== 'none' && axis,
  };
}
