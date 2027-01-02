import type { ChartAxisNumberFormat, ChartModel, ChartSeries, SecondaryValueAxis } from '../types/chart';
import { splitFormatSections } from '../excel-number-format.js';
import { chartFormatSections, formatCategoryLabelText } from './chart-number-format.js';
import type { ChartFormatSections, ChartLabelText } from './chart-number-format.js';
import { categoryNumericAt } from './derived-category-labels.js';

/** The number format of a category axis, wherever the model keeps it. */
interface CategoryAxisFormat {
  code: string | null | undefined;
  authored: ChartAxisNumberFormat | null | undefined;
  sections: ChartFormatSections | undefined;
  date: boolean | null | undefined;
  autoType: boolean | null | undefined;
}

export function primaryCategoryAxisFormat(chart: ChartModel): CategoryAxisFormat {
  return {
    code: chart.catAxisFormatCode,
    authored: chart.catAxisNumberFormat,
    sections: chartFormatSections(chart, 'catAxisFormat'),
    date: chart.catAxisIsDate,
    autoType: chart.catAxisAutoType,
  };
}

/** The per-point source formats (`c:pt@formatCode`) of the labels
 * in `categories`: those of the series that holds this list, or else of the
 * first series that shares the chart's list. A point the list leaves out has
 * the format of the whole source.
 *
 * Null where one code serves the whole axis: it is not linked to its source
 * (§21.2.2.121 `sourceLinked`, true where omitted), or it is a date axis.
 * Office writes every label of a date axis in the format of the source, also
 * where it chose that axis itself because all categories are dates (control
 * category-formats, charts c16, c18 and c25; their first points have no other
 * format than the source). Of a source in General the points keep their formats
 * here, so that dates stay dates where each label stands for a point (3-D
 * charts, XLS). The ticks that a 2-D date axis generates are no points: they
 * have the axis code. */
export function linkedPointFormatCodes(
  chart: ChartModel,
  categories: readonly string[],
  axis: CategoryAxisFormat,
): readonly string[] | null {
  if (axis.authored == null || axis.authored.sourceLinked === false) return null;
  if (!chart.series.some(series => series.catFormatCodes?.length)) return null;
  const owner = chart.series.find(series => series.categories === categories)
    ?? (categories === chart.categories
      ? chart.series.find(({ categories: own }) => own == null
        || own.length === categories.length && own.every((label, index) => label === categories[index]))
      : undefined);
  const codes = owner?.catFormatCodes?.map(code => code ?? owner.catFormatCode ?? 'General') ?? null;
  if (!codes || !owner?.catFormatCode || !sourceFormatCode(owner.catFormatCode)) return codes;
  return axis.date === true || axis.autoType === true && areDates(categories, codes) ? null : codes;
}

/** The source format of each category where Office sets the axis up as a date
 * axis: a `c:dateAx`, or `c:auto` over nothing but dates, whose source is not
 * General. Null for any other axis. */
export function dateAxisSourceFormatCodes(chart: ChartModel, categories: readonly string[]): readonly string[] | null {
  const source = chart.series.find(series => series.catFormatCode)?.catFormatCode;
  if (!source || !sourceFormatCode(source)) return null;
  const points = chart.series.find(series => series.catFormatCodes?.length)?.catFormatCodes;
  const codes = categories.map((_, index) => points?.[index] ?? source);
  return chart.catAxisIsDate === true || chart.catAxisAutoType === true && areDates(categories, codes) ? codes : null;
}

/** Whether the application makes a date axis of an automatic category axis:
 * every category of the first series that is not blank is a number in a format
 * with a day, a month or a year. A time alone, General or a text makes none,
 * nor does the format of the axis (Word, PowerPoint and Excel control exports
 * of auto-date-r1). */
export function categoriesAreDates(chart: ChartModel): boolean {
  const { catFormatCode: source, catFormatCodes: points } = chart.series[0] ?? {};
  return areDates(chart.categories, chart.categories.map((_, index) => points?.[index] ?? source ?? ''));
}

function areDates(categories: readonly string[], codes: readonly string[]): boolean {
  const dateCodes = new Set<string>();
  for (const [index, category] of categories.entries()) {
    if (category.trim() === '') continue;
    const code = codes[index];
    if (!Number.isFinite(Number(category)) || !code) return false;
    if (dateCodes.has(code)) continue;
    const fields = splitFormatSections(code)[0].replace(/"[^"]*"|[\\_*].|\[[^\]]*\]/g, '');
    // Beside hours or seconds a short m counts minutes.
    if (!/[dy]|m{3}|a{3}/i.test(fields) && !(/m/i.test(fields) && !/[hs]/i.test(fields))) return false;
    dateCodes.add(code);
  }
  return dateCodes.size > 0;
}

/**
 * The tick labels of a category axis, by index into `categories`. On an axis
 * linked to its source each point takes its own source format; the axis code
 * stands for a source whose points do not differ. Excel does so for the cells
 * of an .xls chart (control `xls-stored-format`: labels in the date formats of
 * their own cells, not in that of the first cell). A generated date-axis tick
 * is no point and keeps the axis code.
 */
export function categoryTickLabeler(
  chart: ChartModel,
  categories: readonly string[],
  /** `categoriesNumeric` of `categories`. */
  numeric: boolean | undefined,
  format: CategoryAxisFormat = primaryCategoryAxisFormat(chart),
): (index: number, raw?: string) => ChartLabelText {
  const codes = linkedPointFormatCodes(chart, categories, format);
  return (index, raw = (categories[index] ?? '').toString()) => {
    const own = codes?.[index];
    return formatCategoryLabelText(
      raw,
      own ? sourceFormatCode(own) : format.code,
      chart.date1904,
      own ? undefined : format.sections,
      categoryNumericAt(categories, numeric, index),
      chart.regionalFormat,
    );
  };
}

/** {@link categoryTickLabeler} for a secondary category axis. */
export function secondaryCategoryTickLabeler(
  chart: ChartModel,
  axis: SecondaryValueAxis,
  categories: readonly string[],
  numeric: boolean | undefined,
): ReturnType<typeof categoryTickLabeler> {
  return categoryTickLabeler(chart, categories, numeric, {
    code: axis.formatCode, authored: axis.numberFormat, sections: chartFormatSections(axis),
    date: axis.dateAxis, autoType: axis.autoType,
  });
}

/**
 * The category name in a point's data label, whose text `list` supplies. Where
 * the category axis is linked to its source the name has the source format of
 * the point (control category-formats, chart c20: a column chart on a category
 * axis; a date axis is taken to be the same). Elsewhere it is the cached text: what Office
 * writes for another axis, or a chart without one, was not observed.
 */
export function categoryNameLabel(
  chart: ChartModel,
  series: ChartSeries,
  list: readonly string[],
  index: number,
  /** Provenance of this label ({@link categoryNumericAt}). */
  numeric: boolean | undefined,
): ChartLabelText {
  const raw = list[index] ?? '';
  const authored = series.useSecondaryAxis === true && chart.secondaryCatAxis
    ? chart.secondaryCatAxis.numberFormat : chart.catAxisNumberFormat;
  const linked = authored != null && authored.sourceLinked !== false;
  // The text of the axis may come from the list of another series. The parser
  // keeps the list of the first series on the chart alone.
  const source = !linked ? undefined
    : series.categories == null || series.categories[index] === raw ? series
      : chart.series.find(entry => (entry.categories ?? chart.categories)[index] === raw);
  const code = source ? source.catFormatCodes?.[index] ?? source.catFormatCode : null;
  return formatCategoryLabelText(
    raw, code ? sourceFormatCode(code) : null, chart.date1904, undefined, numeric, chart.regionalFormat,
  );
}

/** `code`, or null for General: the label is then the cached text, as where
 * the parsers drop a General source format. */
export function sourceFormatCode(code: string): string | null {
  return code === 'General' ? null : code;
}
