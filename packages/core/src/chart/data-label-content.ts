import { formatChartValLabel, joinLabelText, labelSourceText } from './chart-number-format.js';
import type { ChartLabelSource, ChartLabelText } from './chart-number-format.js';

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
  /** Section divisors of `formatCode` (an OpenDocument display factor), for
   *  the value and bubble-size text; the percentage has its own format. */
  formatDivisors?: readonly number[] | null;
  percentFormatCode?: string | null;
  /** Section divisors of `percentFormatCode`. */
  percentFormatDivisors?: readonly number[] | null;
  date1904?: boolean;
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
      options.formatDivisors,
    ));
  }
  if (options.showPercent && options.percentRatio != null) {
    parts.push(formatChartValLabel(
      options.percentRatio,
      options.percentFormatCode ?? options.formatCode ?? '0%',
      options.date1904,
      options.percentFormatCode != null ? options.percentFormatDivisors : null,
    ));
  }
  if (options.showBubbleSize && options.bubbleSize != null) {
    parts.push(formatChartValLabel(
      options.bubbleSize, options.formatCode ?? null, options.date1904,
      options.formatDivisors,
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
