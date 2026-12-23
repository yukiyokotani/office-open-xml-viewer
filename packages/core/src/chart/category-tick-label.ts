import type { ChartAxisNumberFormat, ChartModel, SecondaryValueAxis } from '../types/chart';
import { chartFormatSections, formatCategoryLabelText } from './chart-number-format.js';
import type { ChartFormatSections, ChartLabelText } from './chart-number-format.js';
import { categoryNumericAt } from './derived-category-labels.js';

/** The number format of a category axis, wherever the model keeps it. */
interface CategoryAxisFormat {
  code: string | null | undefined;
  authored: ChartAxisNumberFormat | null | undefined;
  sections: ChartFormatSections | undefined;
}

function primaryAxisFormat(chart: ChartModel): CategoryAxisFormat {
  return {
    code: chart.catAxisFormatCode,
    authored: chart.catAxisNumberFormat,
    sections: chartFormatSections(chart, 'catAxisFormat'),
  };
}

/** The per-point source formats (`c:pt@formatCode`) of the labels
 * in `categories`: those of the series that holds this list, or else of the
 * first series that shares the chart's list. Null for an axis that is not
 * linked to its source (§21.2.2.121 `sourceLinked`, true where omitted). A
 * point the list leaves out has the format of the whole source. */
export function linkedPointFormatCodes(
  chart: ChartModel,
  categories: readonly string[],
  authored: ChartAxisNumberFormat | null | undefined,
): readonly string[] | null {
  if (authored == null || authored.sourceLinked === false) return null;
  if (!chart.series.some(series => series.catFormatCodes?.length)) return null;
  const owner = chart.series.find(series => series.categories === categories)
    ?? (categories === chart.categories
      ? chart.series.find(({ categories: own }) => own == null
        || own.length === categories.length && own.every((label, index) => label === categories[index]))
      : undefined);
  return owner?.catFormatCodes?.map(code => code ?? owner.catFormatCode ?? 'General') ?? null;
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
  format: CategoryAxisFormat = primaryAxisFormat(chart),
): (index: number, raw?: string) => ChartLabelText {
  const codes = linkedPointFormatCodes(chart, categories, format.authored);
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
  });
}

/** `code`, or null for General: the label is then the cached text, as where
 * the parsers drop a General source format. */
export function sourceFormatCode(code: string): string | null {
  return code === 'General' ? null : code;
}
