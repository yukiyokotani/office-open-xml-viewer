import { chartFormatSections, formatChartValLabel, joinLabelText, labelSourceText } from './chart-number-format.js';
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
  /** The category name stands before the series name. */
  categoryFirst?: boolean;
  /** The label of a pie or doughnut slice. */
  slice?: boolean;
}

/** The internal {@link EffectiveDataLabelTextOptions.categoryFirst} of a model. */
export function labelCategoryFirst(labels: object | null | undefined): boolean {
  return (labels as { __categoryFirst?: boolean } | null | undefined)?.__categoryFirst === true;
}

interface LabelFormat { formatCode?: string | null; percentFormatCode?: string | null }

/** The number format of the value in the label of a slice. Beside a percentage the
 * format of the label is that of the percentage alone: in PDFs of Word, PowerPoint
 * and Excel a value of 4 with the format `0"x"` reads "4, 0x". The value then takes
 * the format of its source; the controls have only General there. OpenDocument gives
 * the percentage a format of its own, and the value keeps the one of the label. */
export function sliceValueFormat(
  showPercent: boolean | undefined,
  point: LabelFormat | undefined,
  labels: LabelFormat | null | undefined,
  source: string | null | undefined,
): { formatCode: string | null; formatSections: ChartFormatSections | null } {
  if (showPercent && labels?.percentFormatCode == null) {
    return { formatCode: source ?? null, formatSections: null };
  }
  return {
    formatCode: point?.formatCode ?? labels?.formatCode ?? source ?? null,
    formatSections: point?.formatCode != null ? null : chartFormatSections(labels) ?? null,
  };
}

/** Compose authored data-label content independently from family geometry. The
 * parts stand in the order of PDFs of Word, PowerPoint and Excel for Windows,
 * the same for every kind of 2-D chart. Without a separator in the file the
 * default of §21.2.2.166 applies: a comma, or a line break between category
 * name and percentage alone in a pie. Office takes the default from its region
 * and language ([MS-OI29500], note on that section); the file does not tell
 * which, and a Japanese Office writes ", ". */
export function effectiveDataLabelText(options: EffectiveDataLabelTextOptions): string {
  return effectiveDataLabelLabel(options).text;
}

/** {@link effectiveDataLabelText} with the positions of the group separators
 * its number formats generated, for the bounded wrapper (`fitDataLabelLines`). */
export function effectiveDataLabelLabel(options: EffectiveDataLabelTextOptions): ChartLabelText {
  if (options.customText) return { text: options.customText, heldBreaks: [] };
  const parts: ChartLabelSource[] = [];
  if (options.showSeries && options.seriesName && !options.categoryFirst) parts.push(options.seriesName);
  if (options.showCategory && options.category && labelSourceText(options.category)) parts.push(options.category);
  if (options.showSeries && options.seriesName && options.categoryFirst) parts.push(options.seriesName);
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
  const separator = options.separator ?? (
    options.slice && options.showCategory && options.showPercent && !options.showSeries && !options.showValue ? '\n' : ', '
  );
  const joined: ChartLabelSource[] = [];
  for (const part of parts) {
    if (labelSourceText(part) === '') continue;
    if (joined.length > 0) joined.push(separator);
    joined.push(part);
  }
  return joinLabelText(joined);
}
