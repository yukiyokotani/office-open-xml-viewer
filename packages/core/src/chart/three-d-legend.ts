// The legend of a 3-D chart.
import type {
  ChartDataPointOverride,
  ChartLegendEntryOverride,
  ChartModel,
  ChartRect,
  ChartSeries,
} from '../types/chart.js';
import { threeDDatumStyleIndex } from './three-d-datum-style.js';
import { EMU_PER_PT } from '../units.js';
import { clusteredBarsRunUp } from './shared/axis.js';
import { localizedCategoryText } from './chart-number-format.js';
import { chartTextFontSizePx } from './layout.js';
import { sharedCategoriesNumeric } from './category-spacing.js';
import { paintLegendFrame } from './legend-frame.js';
import { layoutClassicLegend, paintLegendCells } from './shared/legend-cells.js';
import { resolveNativeFill as resolveFill } from '../shape/paint.js';
import { drawingmlLineDashArray } from '../draw/dash.js';
import { chartStyleEffectOwner, paintChartStyleEffects } from './style-effects.js';
import { chartDataPointStyleRole } from './effective-style.js';
import { colorFor, threeDDatumPaint } from './three-d-datum-paint.js';
import { paintThreeDMarker, threeDMarkerPaint } from './three-d-marker.js';
import { elementFontFamily } from './three-d-text-font.js';

interface ThreeDLegendTextStyle {
  fontPx: number;
  font: string;
  color: string;
}

export interface ThreeDLegend {
  layout: ReturnType<typeof layoutClassicLegend>;
  /** Its place in the chart, moved from `layout.box` by an authored layout. */
  bounds: ChartRect;
  styles: ThreeDLegendTextStyle[];
}

export function threeDLegendOverrideMap(chart: ChartModel): Map<number, ChartLegendEntryOverride> {
  const overrides = new Map<number, ChartLegendEntryOverride>();
  for (const override of chart.legendEntries ?? []) overrides.set(override.idx, override);
  return overrides;
}

export function threeDLegendTextStyle(
  chart: ChartModel,
  override: ChartLegendEntryOverride | undefined,
  ptToPx: number,
): ThreeDLegendTextStyle {
  const fontPx = chartTextFontSizePx(
    override?.fontSizeHpt ?? chart.legendFontSizeHpt,
    ptToPx,
  ) ?? 9 * ptToPx;
  const face = override?.fontFace ?? chart.legendFontFace;
  const bold = override?.fontBold ?? chart.legendFontBold ?? false;
  const italic = override?.fontItalic ?? chart.legendFontItalic ?? false;
  return {
    fontPx,
    font: `${italic ? 'italic ' : ''}${bold ? 'bold ' : ''}${fontPx}px ${elementFontFamily(chart, face)}`,
    color: override?.fontColor
      ? `#${override.fontColor}`
      : chart.legendFontColor ? `#${chart.legendFontColor}` : '#595959',
  };
}

/** The category list a 3-D pie legend paints (the first series' own
 * non-empty list, else the chart's), with the provenance of that list. */
export function threeDPieLegendCategories(chart: ChartModel): readonly string[] {
  const first = chart.series[0];
  const own = first?.categories?.length ? first.categories : null;
  const list = own ?? chart.categories;
  const numeric = own
    ? first?.categoriesNumeric
    : sharedCategoriesNumeric(chart.categoriesNumeric, first);
  return numeric === true ? list.map(label => localizedCategoryText(label, true, chart.regionalFormat)) : list;
}

function paintThreeDDatumLegendSwatch(
  ctx: CanvasRenderingContext2D,
  chart: ChartModel,
  series: ChartSeries,
  point: ChartDataPointOverride | undefined,
  pointIndex: number,
  seriesIndex: number,
  x: number,
  y: number,
  key: number,
  ptToPx: number,
  shapeRotationDeg: number,
  pointOwned: boolean,
): void {
  const paint = threeDDatumPaint(
    chart, series, point, pointIndex, seriesIndex, pointOwned,
  );
  const styleIndex = threeDDatumStyleIndex(chart, series, pointIndex, seriesIndex);
  const bounds = { x, y: y - key / 2, w: key, h: key };
  const body = (target: CanvasRenderingContext2D): void => {
    if (paint.fill !== null) {
      const resolved = paint.fill === undefined
        ? paint.color
        : paint.fill.fillType === 'image'
          ? null // Legend picture swatches are intentionally fail-closed.
          : resolveFill(paint.fill, target, bounds.x, bounds.y, bounds.w, bounds.h,
              shapeRotationDeg);
      if (resolved) {
        target.fillStyle = resolved;
        target.fillRect(bounds.x, bounds.y, bounds.w, bounds.h);
      }
    }
    const linePaint = paint.lineFill === undefined
      ? paint.lineColor
      : paint.lineFill == null || paint.lineFill.fillType === 'image'
        ? null
        : resolveFill(paint.lineFill, target, bounds.x, bounds.y, bounds.w, bounds.h,
            shapeRotationDeg);
    if (!linePaint) return;
    target.strokeStyle = linePaint;
    target.lineWidth = paint.lineWidthEmu != null
      ? Math.max(0.25, paint.lineWidthEmu / EMU_PER_PT * ptToPx) : 0.75 * ptToPx;
    target.setLineDash(drawingmlLineDashArray(
      paint.lineCustomDash, paint.lineDash, target.lineWidth, paint.lineCap,
    ));
    target.lineCap = paint.lineCap;
    target.lineJoin = paint.lineJoin;
    target.strokeRect(bounds.x, bounds.y, bounds.w, bounds.h);
    target.setLineDash([]);
  };
  const directEffect = chartStyleEffectOwner(point?.chartexStyle, series.chartexStyle);
  paintChartStyleEffects(
    ctx,
    directEffect,
    chartDataPointStyleRole(chart, 'dataPoint3D', seriesIndex),
    directEffect === point?.chartexStyle ? pointIndex : styleIndex,
    bounds,
    ptToPx,
    body,
    styleIndex,
  );
}

function paintThreeDLineLegendKey(
  ctx: CanvasRenderingContext2D,
  chart: ChartModel,
  series: ChartSeries,
  seriesIndex: number,
  color: string,
  x: number,
  y: number,
  key: number,
  ptToPx: number,
  shapeRotationDeg: number,
): void {
  const datum = threeDDatumPaint(
    chart, series, undefined, seriesIndex, seriesIndex, false,
  );
  const datumFill = datum.lineFill === undefined
    ? datum.lineColor != null
      ? ({ fillType: 'solid', color: datum.lineColor.replace(/^#/, '') } as const)
      : datum.fill
    : datum.lineFill;
  if (datumFill !== null) {
    const lineWidth = datum.lineWidthEmu != null
      ? Math.max(0.5, datum.lineWidthEmu / EMU_PER_PT * ptToPx)
      : Math.max(1, 2 * ptToPx);
    const keyBounds = { x, y: y - lineWidth / 2, w: key, h: lineWidth };
    const resolved = datumFill === undefined
      ? datum.color
      : datumFill.fillType === 'image'
        ? null
        : datumFill.fillType === 'solid'
          ? `#${datumFill.color}`
        : resolveFill(datumFill, ctx, x, y - lineWidth / 2, key, lineWidth,
            shapeRotationDeg);
    if (resolved) {
      const paintLine = (target: CanvasRenderingContext2D): void => {
        target.beginPath();
        target.moveTo(x, y);
        target.lineTo(x + key, y);
        target.strokeStyle = target === ctx ? resolved : datumFill === undefined
          ? datum.color
          : datumFill.fillType === 'image'
            ? 'rgba(0,0,0,0)'
            : datumFill.fillType === 'solid'
              ? `#${datumFill.color}`
            : resolveFill(
                datumFill, target, x, y - lineWidth / 2, key, lineWidth,
                shapeRotationDeg,
              ) ?? 'rgba(0,0,0,0)';
        target.lineWidth = lineWidth;
        target.setLineDash(drawingmlLineDashArray(
          datum.lineCustomDash, datum.lineDash, lineWidth, datum.lineCap,
        ));
        target.lineCap = datum.lineCap;
        target.stroke();
        target.setLineDash([]);
      };
      const styleIndex = threeDDatumStyleIndex(chart, series, seriesIndex, seriesIndex);
      paintChartStyleEffects(
        ctx,
        chartStyleEffectOwner(series.chartexStyle),
        chartDataPointStyleRole(chart, 'dataPoint3D', seriesIndex),
        styleIndex,
        keyBounds,
        ptToPx,
        paintLine,
        styleIndex,
      );
    }
  }
  if (series.showMarker !== true || series.markerSymbol === 'none') return;
  const symbol = series.markerSymbol ?? 'circle';
  const marker = threeDMarkerPaint(
    chart, series, undefined, seriesIndex, seriesIndex, color.replace(/^#/, ''), ptToPx,
  );
  paintThreeDMarker(
    ctx,
    { x: x + key / 2, y },
    symbol,
    Math.min(key, Math.max(2, (series.markerSize ?? 5) * ptToPx)),
    marker.fill === '00000000' ? 'transparent' : `#${marker.fill.replace(/^#/, '')}`,
    marker.line === '00000000' ? 'rgba(0,0,0,0)' : `#${marker.line.replace(/^#/, '')}`,
    marker.lineWidth,
    marker.fillPaint,
    shapeRotationDeg,
    ptToPx,
    marker.effectDirect,
    marker.effectFallback,
    marker.effectIndex,
    marker.effectFallbackIndex,
    marker.linePaint,
    marker.lineDash,
    marker.lineCustomDash,
    marker.lineCap,
    marker.lineJoin,
  );
}

export function simpleLegend(
  ctx: CanvasRenderingContext2D,
  chart: ChartModel,
  legend: ThreeDLegend | null,
  ptToPx: number,
  categoryDriven = false,
  shapeRotationDeg = 0,
): void {
  if (!legend) return;
  const { bounds, layout, styles } = legend;
  paintLegendFrame(ctx, chart, bounds, ptToPx, shapeRotationDeg);
  const indexedPoints = new Map<number, ChartDataPointOverride>(
    chart.series[0]?.dataPointOverrides?.map(override => [override.idx, override]) ?? [],
  );
  const rawEntries = categoryDriven
    ? threeDPieLegendCategories(chart)
      .map((label, index) => {
        const authored = chart.series[0]?.dataPointColors?.[index];
        return {
          label,
          color: authored === '00000000'
            ? 'transparent'
            : authored ? `#${authored}` : colorFor(index),
          series: chart.series[0],
          point: indexedPoints.get(index),
          sourceIndex: index,
          seriesIndex: 0,
        };
      })
    : chart.series.map((series, index) => ({
      label: series.name || `Series ${index + 1}`,
      color: colorFor(index, series),
      series,
      point: undefined,
      sourceIndex: index,
      seriesIndex: index,
    }));
  const legendOverrides = threeDLegendOverrideMap(chart);
  const entries = rawEntries.filter(entry =>
    legendOverrides.get(entry.sourceIndex)?.deleted !== true
  );
  if (clusteredBarsRunUp(chart)) entries.reverse();
  ctx.textAlign = 'left';
  ctx.textBaseline = 'middle';
  const paintKey = (index: number, x: number, y: number, size: number): void => {
    const { series, point, sourceIndex, seriesIndex, color } = entries[index];
    if (!series) return;
    if (!categoryDriven && chart.chartType.toLowerCase().includes('line')) {
      paintThreeDLineLegendKey(ctx, chart, series, seriesIndex, color, x, y, size, ptToPx, shapeRotationDeg);
    } else {
      paintThreeDDatumLegendSwatch(
        ctx, chart, series, point, sourceIndex, seriesIndex, x, y, size, ptToPx, shapeRotationDeg, categoryDriven,
      );
    }
  };
  paintLegendCells(ctx, layout, bounds.x - layout.box.x, bounds.y - layout.box.y, (index, x, y) => {
    paintKey(index, x, y, layout.keyW);
    ctx.font = styles[index].font;
    ctx.fillStyle = styles[index].color;
  });
}
