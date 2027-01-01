// The resolved fill, outline and effect paint of one 3-D data point.
import type { ChartDataPointOverride, ChartModel, ChartSeries } from '../types/chart.js';
import type { Fill } from '../types/common.js';
import { chartThreeDDatumFillDecision } from './three-d-datum-style.js';
import {
  chartStyleDirectLineDecision,
  chartStyleDirectNoLineDecision,
  chartStyleLineCascade,
} from './style-paint.js';
import {
  chartDataPointStyleRole,
  chartSeriesVariesByPoint,
  chartStyleDashChoice,
  rawLinkedChartStyleRole,
} from './effective-style.js';
import { canvasLineJoin } from '../draw/line-join';

export const PALETTE = ['4472C4', 'ED7D31', '70AD47', 'A5A5A5', 'FFC000', '5B9BD5'] as const;

export const colorFor = (index: number, series?: ChartSeries): string =>
  `#${series?.color ?? PALETTE[index % PALETTE.length]}`;

export interface ThreeDDatumPaint {
  color: string;
  fill: Fill | null | undefined;
  lineColor: string | null;
  lineFill: Fill | null | undefined;
  lineWidthEmu: number | null | undefined;
  lineDash: string | null | undefined;
  lineCustomDash: ChartModel['plotAreaLineCustomDash'];
  lineCap: CanvasLineCap;
  lineJoin: CanvasLineJoin;
}

function solidOrStructured(
  decision: Fill | null | undefined,
  fallbackColor: string,
): { color: string; fill: Fill | null | undefined } {
  if (decision?.fillType === 'solid') {
    return { color: `#${decision.color}`, fill: undefined };
  }
  return { color: fallbackColor, fill: decision };
}

/** Resolve one classic 3-D datum without materializing per-face style state.
 * Direct point > direct series > linked dataPoint3D > automatic. Solid colors
 * continue through the bounded automatic material; structured recipes are
 * resolved once for the complete datum after projection. */
export function threeDDatumPaint(
  chart: ChartModel,
  series: ChartSeries,
  point: ChartDataPointOverride | undefined,
  pointIndex: number,
  seriesIndex: number,
  includePointColor = true,
): ThreeDDatumPaint {
  // `ChartSeries.color` and `dataPointColors` are effective legacy colors:
  // the parser may materialize the automatic accent palette there. Keep them
  // as the final automatic fallback so an authored/linked 3-D paint recipe can
  // still own the mark. Direct spPr provenance is carried by chartexStyle.
  const automaticColor = includePointColor && series.dataPointColors?.[pointIndex]
    ? `#${series.dataPointColors[pointIndex]}`
    : colorFor(seriesIndex, series);
  // Chart Style palettes normally advance by series. Pie slices, and the
  // single-series bar case explicitly carrying varyColors, advance by point.
  // Keep this independent from `pointIndex`: that index still selects direct
  // dPt formatting, while linked/series roles describe the owning series.
  const styleIndex = chartSeriesVariesByPoint(chart, seriesIndex)
    ? pointIndex
    : series.chartexFormatIdx ?? seriesIndex;
  const family = series.seriesType ?? chart.chartType;
  const lineRibbonFamily = family === 'line'
    || family === 'stackedLine'
    || family === 'stackedLinePct';
  const linkedDataPointStyle = chartDataPointStyleRole(chart, 'dataPoint3D', seriesIndex);
  const rawLinkedDataPointStyle = rawLinkedChartStyleRole(chart, 'dataPoint3D');
  let fill: Fill | null | undefined;
  let color = automaticColor;
  const fillDecision = chartThreeDDatumFillDecision(
    chart, series, point, pointIndex, seriesIndex,
  );
  if (fillDecision !== undefined) ({ color, fill } = solidOrStructured(fillDecision, color));

  let lineFill: Fill | null | undefined;
  let lineColor: string | null = null;
  let pointLine = chartStyleDirectLineDecision(
    point?.chartexStyle, rawLinkedDataPointStyle, pointIndex,
  );
  if (pointLine === undefined && point?.lineHidden === true) {
    pointLine = chartStyleDirectNoLineDecision(rawLinkedDataPointStyle);
  }
  if (pointLine !== undefined) {
    if (pointLine?.fillType === 'solid') lineColor = `#${pointLine.color}`;
    else lineFill = pointLine;
  }
  else if (point?.lineColor) lineColor = `#${point.lineColor}`;
  else {
    let seriesLine = chartStyleDirectLineDecision(
      series.chartexStyle, rawLinkedDataPointStyle, styleIndex,
    );
    if (seriesLine === undefined && series.lineHidden === true) {
      seriesLine = chartStyleDirectNoLineDecision(rawLinkedDataPointStyle);
    }
    if (seriesLine !== undefined) {
      if (seriesLine?.fillType === 'solid') lineColor = `#${seriesLine.color}`;
      else lineFill = seriesLine;
    }
    else if (series.lineColor) lineColor = `#${series.lineColor}`;
    else if (lineRibbonFamily) {
      // ECMA-376 §21.2.3.46 Table 1 classifies every 3-D chart mark under
      // "Fills for Data Points (3-D)". A Line3D ribbon is therefore painted
      // by dataPoint3D's fill component; its Table 5 No Line suppresses only
      // the solid's outline, not the ribbon itself. Direct c:ser/c:dPt line
      // formatting above still owns the segment and can explicitly hide it.
      lineFill = fill === null ? null : fill;
    } else {
      const linkedLine = chartStyleLineCascade(
        linkedDataPointStyle, rawLinkedDataPointStyle, styleIndex,
        point?.chartexStyle, series.chartexStyle,
      );
      if (linkedLine !== undefined) {
        if (linkedLine?.fillType === 'solid') lineColor = `#${linkedLine.color}`;
        else lineFill = linkedLine;
      }
    }
  }
  const linkedGeometry = lineRibbonFamily ? undefined : linkedDataPointStyle;
  const lineCapValue = point?.chartexStyle?.lineCap
    ?? series.chartexStyle?.lineCap ?? linkedGeometry?.lineCap;
  const lineJoinValue = point?.chartexStyle?.lineJoin
    ?? series.chartexStyle?.lineJoin ?? linkedGeometry?.lineJoin;
  const pointDash = point?.lineDash != null
    ? { lineDash: point.lineDash, lineDashAuthored: true }
    : point?.chartexStyle;
  const dash = chartStyleDashChoice(pointDash, series.chartexStyle, linkedGeometry);
  return {
    color,
    fill,
    lineColor,
    lineFill,
    lineWidthEmu: point?.lineWidthEmu ?? point?.chartexStyle?.lineWidthEmu
      ?? series.lineWidthEmu ?? series.chartexStyle?.lineWidthEmu
      ?? linkedGeometry?.lineWidthEmu,
    lineDash: dash?.lineDash,
    lineCustomDash: dash?.lineCustomDash,
    lineCap: lineCapValue === 'rnd' ? 'round' : lineCapValue === 'sq' ? 'square' : 'butt',
    lineJoin: canvasLineJoin(lineJoinValue),
  };
}

/** A 3-D line dPt owns only the incoming segment's line component. Shape fill
 * remains irrelevant to Excel's line ribbon, and area dPt paint is not applied
 * to the series body. Keep this predicate narrow so color-only fill overrides
 * do not split or recolor line geometry. */
export function threeDPointOwnsLineSegment(
  point: ChartDataPointOverride | undefined,
): boolean {
  if (!point) return false;
  const style = point.chartexStyle;
  return point.lineHidden != null
    || point.lineColor != null
    || point.lineWidthEmu != null
    || point.lineDash != null
    || style?.linePaintAuthored === true
    || style?.lineHidden != null
    || style?.lineNoStyle === true
    || style?.lineColors?.some(color => color != null) === true
    || style?.linePaints?.some(paint => paint != null) === true
    || style?.lineWidthEmu != null
    || style?.lineDash != null
    || style?.lineCustomDash != null
    || style?.lineCap != null
    || style?.lineJoin != null;
}
