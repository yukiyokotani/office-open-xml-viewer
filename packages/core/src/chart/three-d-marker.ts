// Markers of 3-D line series.
import type {
  ChartDataPointOverride,
  ChartExElementStyle,
  ChartModel,
  ChartSeries,
} from '../types/chart.js';
import type { Fill } from '../types/common.js';
import { paintChartImageFill } from './image-fill.js';
import { markerFillColorFor } from './marker-style.js';
import { EMU_PER_PT, PT_TO_PX } from '../units.js';
import { resolveNativeFill as resolveFill } from '../shape/paint.js';
import {
  chartStyleDirectFillDecision,
  chartStyleDirectLineDecision,
  chartStyleFillCascade,
  chartStyleLineDecision,
} from './style-paint.js';
import { drawingmlLineDashArray } from '../draw/dash.js';
import { chartStyleEffectOwner, paintChartStyleEffects } from './style-effects.js';
import {
  chartDataPointStyleRole,
  chartStyleDashChoice,
  rawLinkedChartStyleRole,
} from './effective-style.js';
import { canvasLineJoin } from '../draw/line-join';
import type { Point } from './three-d-faces.js';

export function paintThreeDMarker(
  ctx: CanvasRenderingContext2D,
  point: Point,
  symbol: string,
  size: number,
  fill: string,
  line: string,
  lineWidth: number,
  fillPaint: Fill | null | undefined = undefined,
  shapeRotationDeg = 0,
  ptToPx = PT_TO_PX,
  effectDirect: ChartExElementStyle | null | undefined = undefined,
  effectFallback: ChartExElementStyle | null | undefined = undefined,
  effectIndex = 0,
  effectFallbackIndex = effectIndex,
  linePaint: Fill | null | undefined = undefined,
  lineDash: string | null | undefined = undefined,
  lineCustomDash: ChartModel['plotAreaLineCustomDash'] = undefined,
  lineCap: string | null | undefined = undefined,
  lineJoin: string | null | undefined = undefined,
): void {
  if (!(size > 0) || !Number.isFinite(point.x) || !Number.isFinite(point.y)) return;
  const radius = size / 2;
  if (effectDirect !== undefined || effectFallback !== undefined) {
    paintChartStyleEffects(
      ctx,
      effectDirect,
      effectFallback,
      effectIndex,
      { x: point.x - radius, y: point.y - radius, w: size, h: size },
      ptToPx,
      target => paintThreeDMarker(
        target, point, symbol, size, fill, line, lineWidth,
        fillPaint, shapeRotationDeg, ptToPx,
        undefined, undefined, 0, 0,
        linePaint, lineDash, lineCustomDash, lineCap, lineJoin,
      ),
      effectFallbackIndex,
    );
    return;
  }
  ctx.beginPath();
  const resolvedLinePaint = linePaint === undefined
    ? line
    : linePaint == null
      ? null
      : linePaint.fillType === 'solid'
        ? `#${linePaint.color}`
        : resolveFill(
            linePaint, ctx, point.x - radius, point.y - radius, size, size, shapeRotationDeg,
          );
  if (resolvedLinePaint) {
    ctx.strokeStyle = resolvedLinePaint;
    ctx.lineWidth = lineWidth;
    ctx.setLineDash(drawingmlLineDashArray(lineCustomDash, lineDash, lineWidth, lineCap));
    ctx.lineCap = lineCap === 'rnd' ? 'round' : lineCap === 'sq' ? 'square' : 'butt';
    ctx.lineJoin = canvasLineJoin(lineJoin);
  }
  switch (symbol) {
    case 'square':
      ctx.rect(point.x - radius, point.y - radius, size, size);
      break;
    case 'diamond':
      ctx.moveTo(point.x, point.y - radius);
      ctx.lineTo(point.x + radius, point.y);
      ctx.lineTo(point.x, point.y + radius);
      ctx.lineTo(point.x - radius, point.y);
      ctx.closePath();
      break;
    case 'triangle':
      ctx.moveTo(point.x, point.y - radius);
      ctx.lineTo(point.x + radius, point.y + radius);
      ctx.lineTo(point.x - radius, point.y + radius);
      ctx.closePath();
      break;
    case 'x':
    case 'star':
    case 'plus': {
      const diagonal = symbol !== 'plus';
      ctx.moveTo(point.x - radius, point.y + (diagonal ? -radius : 0));
      ctx.lineTo(point.x + radius, point.y + (diagonal ? radius : 0));
      ctx.moveTo(point.x + (diagonal ? -radius : 0), point.y + radius);
      ctx.lineTo(point.x + (diagonal ? radius : 0), point.y - radius);
      if (symbol === 'star') { ctx.moveTo(point.x, point.y - radius); ctx.lineTo(point.x, point.y + radius); }
      if (resolvedLinePaint) ctx.stroke();
      return;
    }
    case 'dash':
      // ECMA-376 ST_MarkerStyle `dash` is the same filled short rectangle in
      // the 2-D and optional 3-D paths; unlike x/plus it consumes fill paint.
      ctx.rect(point.x - radius, point.y - size * 0.1, size, size * 0.2);
      break;
    case 'star5': {
      for (let index = 0; index < 10; index++) {
        const angle = -Math.PI / 2 + index * Math.PI / 5;
        const r = index % 2 === 0 ? radius : radius * 0.4;
        const x = point.x + Math.cos(angle) * r;
        const y = point.y + Math.sin(angle) * r;
        index ? ctx.lineTo(x, y) : ctx.moveTo(x, y);
      }
      ctx.closePath();
      break;
    }
    case 'dot':
      // ECMA-376 §21.2.3.27: width=1/2 and height=1/5 of marker size.
      ctx.ellipse(point.x, point.y, size * 0.25, size * 0.1, 0, 0, Math.PI * 2);
      break;
    case 'picture': {
      if (fillPaint?.fillType === 'image') {
        paintChartImageFill(
          ctx, fillPaint, point.x - radius, point.y - radius, size, size, ptToPx,
          shapeRotationDeg,
        );
      }
      if (resolvedLinePaint) ctx.strokeRect(point.x - radius, point.y - radius, size, size);
      return;
    }
    default:
      ctx.arc(point.x, point.y, radius, 0, Math.PI * 2);
      break;
  }
  const imageFill = fillPaint?.fillType === 'image' ? fillPaint : undefined;
  const resolved = imageFill ? null : fillPaint === undefined
    ? (fill === 'transparent' ? null : fill)
    : fillPaint == null
      ? null
      : resolveFill(
          fillPaint, ctx, point.x - radius, point.y - radius, size, size, shapeRotationDeg,
        );
  if (resolved != null) {
    ctx.fillStyle = resolved;
    ctx.fill();
  } else if (imageFill) {
    ctx.save();
    ctx.clip();
    paintChartImageFill(
      ctx, imageFill, point.x - radius, point.y - radius, size, size, ptToPx,
      shapeRotationDeg,
    );
    ctx.restore();
  }
  if (resolvedLinePaint) ctx.stroke();
}

interface ThreeDMarkerPaint {
  fill: string;
  fillPaint: Fill | null | undefined;
  line: string;
  linePaint: Fill | null | undefined;
  lineWidth: number;
  lineDash: string | null | undefined;
  lineCustomDash: ChartModel['plotAreaLineCustomDash'];
  lineCap: string | null | undefined;
  lineJoin: string | null | undefined;
  effectDirect: ChartExElementStyle | null | undefined;
  effectFallback: ChartExElementStyle | null | undefined;
  effectIndex: number;
  effectFallbackIndex: number;
}

/** Resolve a marker once for the 3-D plot and its legend key. Direct point and
 * series marker formatting remain authoritative; the effective linked-over-
 * numeric marker role supplies only omitted components. */
export function threeDMarkerPaint(
  chart: ChartModel,
  series: ChartSeries,
  point: ChartDataPointOverride | undefined,
  pointIndex: number,
  seriesIndex: number,
  fallbackColor: string,
  ptToPx: number,
): ThreeDMarkerPaint {
  const linked = chartDataPointStyleRole(chart, 'dataPointMarker', seriesIndex);
  const rawLinked = rawLinkedChartStyleRole(chart, 'dataPointMarker');
  const seriesStyleIndex = series.chartexFormatIdx ?? seriesIndex;
  const pointStyleFill = chartStyleDirectFillDecision(
    point?.markerStyle, rawLinked, pointIndex,
  );
  const seriesStyleFill = chartStyleDirectFillDecision(
    series.markerStyle, rawLinked, seriesStyleIndex,
  );
  const pointFillAuthored = pointStyleFill !== undefined
    || point?.markerFillPaint !== undefined || point?.markerFill != null
    || point?.color != null
    || point?.markerFillPaintAuthored === true && point.markerStyle?.fillHidden !== true;
  const seriesFillAuthored = seriesStyleFill !== undefined
    || series.markerFillPaint !== undefined || series.markerFill != null
    || series.markerFillPaintAuthored === true && series.markerStyle?.fillHidden !== true;
  const linkedFill = chartStyleFillCascade(linked, rawLinked, seriesStyleIndex);
  const fillDecision = pointFillAuthored
    ? pointStyleFill ?? point?.markerFillPaint
    : seriesFillAuthored
      ? seriesStyleFill ?? series.markerFillPaint
      : linkedFill;
  let fill = markerFillColorFor(series, point, pointIndex, fallbackColor);
  let fillPaint = fillDecision;
  if (fillDecision?.fillType === 'solid') {
    fill = fillDecision.color;
    fillPaint = undefined;
  } else if (fillDecision === null) fill = '00000000';

  const pointLine = chartStyleDirectLineDecision(
    point?.markerStyle, rawLinked, pointIndex,
  );
  const seriesLine = chartStyleDirectLineDecision(
    series.markerStyle, rawLinked, seriesStyleIndex,
  );
  const pointLineAuthored = pointLine !== undefined || point?.markerLine != null
    || point?.markerLinePaintAuthored === true && point.markerStyle?.lineHidden !== true;
  const seriesLineAuthored = seriesLine !== undefined || series.markerLine != null
    || series.markerLinePaintAuthored === true && series.markerStyle?.lineHidden !== true;
  const linkedLine = chartStyleLineDecision(linked, seriesStyleIndex);
  const linePaint = pointLineAuthored
    ? pointLine ?? (point?.markerLinePaintAuthored === true ? null : undefined)
    : seriesLineAuthored
      ? seriesLine ?? (series.markerLinePaintAuthored === true ? null : undefined)
      : linkedLine;
  let line = point?.markerLine ?? series.markerLine ?? series.lineColor ?? fallbackColor;
  let effectiveLinePaint = linePaint;
  if (linePaint?.fillType === 'solid') {
    line = linePaint.color;
    effectiveLinePaint = undefined;
  } else if (linePaint === null) line = '00000000';
  const geometry = point?.markerStyle ?? series.markerStyle ?? linked;
  const dash = chartStyleDashChoice(point?.markerStyle, series.markerStyle, linked);
  return {
    fill,
    fillPaint,
    line,
    linePaint: effectiveLinePaint,
    lineWidth: (point?.markerLineWidthEmu ?? series.markerLineWidthEmu
      ?? geometry?.lineWidthEmu) != null
      ? Math.max(0.25, (point?.markerLineWidthEmu ?? series.markerLineWidthEmu
        ?? geometry?.lineWidthEmu ?? 0) / EMU_PER_PT * ptToPx)
      : Math.max(0.75, ptToPx),
    lineDash: dash?.lineDash,
    lineCustomDash: dash?.lineCustomDash,
    lineCap: geometry?.lineCap,
    lineJoin: geometry?.lineJoin,
    effectDirect: chartStyleEffectOwner(
      point?.markerStyle, point?.chartexStyle, series.markerStyle,
    ),
    effectFallback: linked,
    effectIndex: point?.markerStyle || point?.chartexStyle ? pointIndex : seriesStyleIndex,
    effectFallbackIndex: seriesStyleIndex,
  };
}
