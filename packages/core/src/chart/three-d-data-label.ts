// Data labels of 3-D charts.
import { categoryNameLabel } from './category-tick-label.js';
import type {
  ChartDataLabelOverride,
  ChartDisplayUnits,
  ChartModel,
  ChartRect,
  ChartSeries,
} from '../types/chart.js';
import { dataLabelIsDeleted } from './data-label-style.js';
import { EMU_PER_PT } from '../units.js';
import { setPresetLineDash } from './shared/geometry.js';
import { chartFormatSections } from './chart-number-format.js';
import type { ChartLabelSource } from './chart-number-format.js';
import { chartTextFontSizePx } from './layout.js';
import { resolveDataLabelPlacement } from './data-label-layout.js';
import { paintRichDataLabelBlock, resolveRichDataLabelBlock } from './rich-data-label.js';
import {
  effectiveDataLabelLabel,
  labelCategoryFirst,
  sliceValueFormat,
} from './data-label-content.js';
import { mergeChartLabelBoxes, paintChartLabelBox } from './label-box.js';
import {
  anchoredDataLabelPoint,
  dataLabelCanvasTextAlign,
  dataLabelInsets,
  effectiveDataLabelTextStyle,
  fitStyledDataLabelLines,
  rotatedDataLabelSize,
  transformDataLabelText,
} from './data-label-style.js';
import { sharedCategoriesNumeric } from './category-spacing.js';
import type { Point } from './three-d-faces.js';
import { chartFontFamily } from './three-d-text-font.js';

/** A 3-D point label's category: the series' own entry, else the chart's,
 * else the generated index, with the provenance of the list that supplied it. */
export function threeDPointCategory(chart: ChartModel, series: ChartSeries, index: number): ChartLabelSource {
  if (series.categories?.[index] != null) {
    return categoryNameLabel(chart, series, series.categories, index, series.categoriesNumeric);
  }
  return chart.categories[index] != null
    ? categoryNameLabel(
      chart, series, chart.categories, index, sharedCategoriesNumeric(chart.categoriesNumeric, series),
    )
    : `${index + 1}`;
}

/** The number formats of a label; {@link sliceValueFormat} beside a percentage. */
export function threeDLabelFormats(
  chart: ChartModel, series: ChartSeries, override: ChartDataLabelOverride | undefined, besidePercent: boolean,
) {
  const defaults = series.seriesDataLabels;
  return {
    ...sliceValueFormat(besidePercent, override, defaults,
      besidePercent ? series.valFormatCode : chart.dataLabelFormatCode ?? series.valFormatCode),
    percentFormatCode: override?.formatCode
      ?? defaults?.percentFormatCode ?? defaults?.formatCode ?? chart.dataLabelFormatCode ?? '0%',
    percentFormatSections: override?.formatCode != null ? null : chartFormatSections(defaults, 'percentFormat'),
  };
}

export function drawThreeDDataLabel(
  ctx: CanvasRenderingContext2D,
  chart: ChartModel,
  series: ChartSeries,
  seriesIndex: number,
  categoryIndex: number,
  value: number,
  anchor: Point,
  bounds: ChartRect,
  ptToPx: number,
  markerGap = 0,
  percentValue?: number,
  resolvedOverride?: ChartDataLabelOverride,
  defaultPosition = 't',
  leaderAnchor: Point = anchor,
  leaderLineEligible = true,
  valueDisplayUnits?: ChartDisplayUnits | null,
  axisMaximum?: number,
  plottedValueForAxis = value,
  shapeRotationDeg = 0,
): void {
  // Callers resolve indexed overrides through their per-series Map before the
  // paint loop. Falling back to Array.find here would quietly reintroduce
  // quadratic work for a fully-authored maximum-size public model.
  const override = resolvedOverride;
  const defaults = series.seriesDataLabels;
  if (dataLabelIsDeleted(defaults, override)) return;
  // No control covers 3-D charts, so they keep hiding these labels unless the
  // file shows them, also where 2-D charts show them by default.
  if (chart.showDataLabelsOverMax !== true
    && axisMaximum != null
    && Number.isFinite(axisMaximum)
    && plottedValueForAxis > axisMaximum) return;
  const showVal = override?.showVal ?? defaults?.showVal ?? chart.showDataLabels;
  const showCat = override?.showCatName ?? defaults?.showCatName ?? false;
  const showSeries = override?.showSerName ?? defaults?.showSerName ?? false;
  const showPercent = override?.showPercent ?? defaults?.showPercent ?? false;
  const explicitText = override?.text;
  const label = effectiveDataLabelLabel({
    regionalFormat: chart.regionalFormat,
    customText: explicitText,
    showCategory: showCat,
    showSeries,
    showValue: showVal,
    showPercent,
    category: threeDPointCategory(chart, series, categoryIndex),
    seriesName: series.name || `Series ${seriesIndex + 1}`,
    sourceValue: value,
    valueDivisor: valueDisplayUnits?.divisor,
    percentRatio: percentValue != null && Number.isFinite(percentValue) ? percentValue : undefined,
    ...threeDLabelFormats(chart, series, override, showPercent && percentValue != null),
    date1904: chart.date1904,
    separator: override?.separator ?? defaults?.separator,
    categoryFirst: labelCategoryFirst(defaults),
    slice: chart.chartType === 'pie',
  });
  const text = label.text;
  if (!text) return;
  const fontPx = chartTextFontSizePx(
    override?.fontSizeHpt ?? defaults?.fontSizeHpt ?? chart.dataLabelFontSizeHpt,
    ptToPx,
  ) ?? 9 * ptToPx;
  const bold = override?.fontBold ?? defaults?.fontBold ?? chart.dataLabelFontBold ?? false;
  const textStyle = effectiveDataLabelTextStyle(override, defaults);
  const fallbackFamily = chartFontFamily(
    chart, override?.fontFace ?? defaults?.fontFace ?? chart.dataLabelFontFace,
  );
  ctx.font = `${textStyle.fontItalic ? 'italic ' : ''}${bold ? 'bold ' : ''}${fontPx}px ${fallbackFamily}`;
  const fallbackColor = `#${override?.fontColor ?? defaults?.fontColor
    ?? series.labelColor ?? chart.dataLabelFontColor ?? '111111'}`;
  const rich = explicitText && override?.richRuns?.length
    ? resolveRichDataLabelBlock(ctx, {
      runs: override.richRuns,
      ptToPx,
      fontFamily: fallbackFamily,
      fallbackBold: bold,
      fallbackItalic: textStyle.fontItalic,
      fallbackBaseline: textStyle.fontBaseline,
      fallbackColorHidden: textStyle.fontPaintAuthored === true
        && (textStyle.fontHidden === true || textStyle.fontColor == null),
      fontFamilyForFace: face => chartFontFamily(chart, face),
    }, fontPx, fallbackColor)
    : null;
  const lines = rich ? [] : fitStyledDataLabelLines(
    label,
    Math.max(fontPx, bounds.w * 0.45),
    Math.max(fontPx * 1.2, bounds.h * 0.35),
    fontPx * 1.2,
    value => ctx.measureText(value).width,
    textStyle,
  );
  if (!rich && !lines.length) return;
  const textWidth = rich?.width ?? Math.max(...lines.map(line => ctx.measureText(line).width));
  const textHeight = rich?.height ?? lines.length * fontPx * 1.2;
  const insets = dataLabelInsets(textStyle, ptToPx);
  const rotated = rotatedDataLabelSize(
    textWidth + insets.left + insets.right,
    textHeight + insets.top + insets.bottom,
    textStyle.textRotation,
    textStyle.textVerticalMode,
  );
  const placement = resolveDataLabelPlacement(
    {
      kind: 'point', x: anchor.x, y: anchor.y,
      position: override?.position ?? defaults?.position ?? chart.dataLabelPosition ?? defaultPosition,
      markerGap,
    },
    bounds,
    { w: rotated.w, h: rotated.h },
    fontPx,
    override?.manualLayout,
    bounds,
  );
  if (!placement) return;
  const labelBox = mergeChartLabelBoxes(override?.labelBox, defaults?.labelBox);
  if (defaults?.showLeaderLines && defaults.leaderLineHidden !== true && leaderLineEligible) {
    ctx.beginPath();
    ctx.moveTo(leaderAnchor.x, leaderAnchor.y);
    ctx.lineTo(
      Math.max(placement.rect.x, Math.min(leaderAnchor.x, placement.rect.x + placement.rect.w)),
      Math.max(placement.rect.y, Math.min(leaderAnchor.y, placement.rect.y + placement.rect.h)),
    );
    ctx.strokeStyle = `#${defaults.leaderLineColor ?? '808080'}`;
    ctx.lineWidth = defaults.leaderLineWidthEmu != null
      ? Math.max(0.25, defaults.leaderLineWidthEmu / EMU_PER_PT * ptToPx)
      : 0.75 * ptToPx;
    setPresetLineDash(ctx, defaults.leaderLineDash, defaults.leaderLineStyle?.lineCap);
    ctx.stroke();
  }
  paintChartLabelBox(ctx, labelBox, placement.rect, ptToPx, shapeRotationDeg);
  ctx.save();
  ctx.beginPath();
  ctx.rect(placement.clip.x, placement.clip.y, placement.clip.w, placement.clip.h);
  ctx.clip();
  const paintAlign = dataLabelCanvasTextAlign(textStyle, placement.textAlign);
  const anchored = anchoredDataLabelPoint(
    placement.x, placement.y, placement.rect,
    textHeight + insets.top + insets.bottom, textStyle, override?.manualLayout != null,
    paintAlign, placement.textAlign,
    textWidth + insets.left + insets.right, rotated.radians,
  );
  const transformed = transformDataLabelText(
    ctx, anchored.x, anchored.y, rotated.radians, paintAlign,
    placement.textBaseline, insets,
  );
  if (rich) {
    paintRichDataLabelBlock(
      ctx, rich, transformed.x, transformed.y, paintAlign, placement.textBaseline,
      override?.manualLayout
        ? Math.max(0, placement.rect.w - insets.left - insets.right) : rich.width,
    );
    ctx.restore();
    return;
  }
  if (!(textStyle.fontPaintAuthored === true
    && (textStyle.fontHidden === true || textStyle.fontColor == null))) {
    ctx.fillStyle = fallbackColor;
    ctx.textAlign = paintAlign;
    ctx.textBaseline = 'middle';
    const lineHeight = fontPx * 1.2;
    const baselineShift = (textStyle.fontBaseline ?? 0) * fontPx;
    const firstY = transformed.y - (lines.length - 1) * lineHeight / 2 - baselineShift;
    lines.forEach((line, index) => ctx.fillText(line, transformed.x, firstY + index * lineHeight));
  }
  ctx.restore();
}

export function wantsThreeDDataLabel(
  chart: ChartModel,
  series: ChartSeries,
  override: ChartDataLabelOverride | undefined,
): boolean {
  const defaults = series.seriesDataLabels;
  if (dataLabelIsDeleted(defaults, override)) return false;
  if (override?.text) return true;
  return (override?.showVal ?? defaults?.showVal ?? chart.showDataLabels)
    || (override?.showCatName ?? defaults?.showCatName ?? false)
    || (override?.showSerName ?? defaults?.showSerName ?? false)
    || (override?.showPercent ?? defaults?.showPercent ?? false);
}
