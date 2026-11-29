import { formatChartValLabel, joinLabelText, labelSourceText } from './chart-number-format.js';
import type { ChartFormatSections, ChartLabelSource, ChartLabelText } from './chart-number-format.js';

export interface EffectiveDataLabelTextOptions {
  customText?: string | null;
  showCategory?: boolean;
  showSeries?: boolean;
  showValue?: boolean;
  showPercent?: boolean;
  showBubbleSize?: boolean;
  /** The category text; a formatted one keeps its held positions. */
  category?: ChartLabelSource;
  seriesName?: string;
  sourceValue?: number;
  /** Effective divisor of the value axis associated with this label. Office
   * applies `<c:dispUnits>` to generated `showVal` text while leaving the
   * source value and value-to-pixel geometry unchanged. */
  valueDivisor?: number | null;
  percentRatio?: number;
  bubbleSize?: number;
  formatCode?: string | null;
  /** Section metadata for value and bubble-size text. */
  formatSections?: ChartFormatSections;
  percentFormatCode?: string | null;
  /** Section metadata for percentage text. */
  percentFormatSections?: ChartFormatSections;
  date1904?: boolean;
  regionalFormat?: string;
  separator?: string | null;
  defaultSeparator?: string;
}

/** Compose authored data-label content independently from family geometry. */
export function effectiveDataLabelText(options: EffectiveDataLabelTextOptions): string {
  return effectiveDataLabelLabel(options).text;
}

/** {@link effectiveDataLabelText} with the positions of the group separators
 * its number formats generated, for the bounded wrapper (`fitDataLabelLines`). */
export function effectiveDataLabelLabel(options: EffectiveDataLabelTextOptions): ChartLabelText {
  if (options.customText) return { text: options.customText, heldBreaks: [] };
  const parts: ChartLabelSource[] = [];
  if (options.showCategory && options.category && labelSourceText(options.category)) parts.push(options.category);
  if (options.showSeries && options.seriesName) parts.push(options.seriesName);
  if (options.showValue && options.sourceValue != null) {
    const divisor = options.valueDivisor != null
      && Number.isFinite(options.valueDivisor)
      && options.valueDivisor > 0
      ? options.valueDivisor
      : 1;
    parts.push(formatChartValLabel(
      options.sourceValue / divisor, options.formatCode ?? null, options.date1904,
      options.formatSections,
      options.regionalFormat,
    ));
  }
  if (options.showPercent && options.percentRatio != null) {
    parts.push(formatChartValLabel(
      options.percentRatio,
      options.percentFormatCode ?? options.formatCode ?? '0%',
      options.date1904,
      options.percentFormatCode != null ? options.percentFormatSections : null,
      options.regionalFormat,
    ));
  }
  if (options.showBubbleSize && options.bubbleSize != null) {
    parts.push(formatChartValLabel(
      options.bubbleSize, options.formatCode ?? null, options.date1904,
      options.formatSections,
      options.regionalFormat,
    ));
  }
  const separator = options.separator ?? options.defaultSeparator ?? ' ';
  const joined: ChartLabelSource[] = [];
  for (const part of parts) {
    if (labelSourceText(part) === '') continue;
    if (joined.length > 0) joined.push(separator);
    joined.push(part);
  }
  return joinLabelText(joined);
}
