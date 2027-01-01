import type { ChartModel, SecondaryValueAxis } from '../../types/chart.js';
import { AXIS_PAIR_PITCH_PT, OFFICE_AXIS_PT, type PlotSideAxis } from '../shared/axis.js';

/** What the painter of one axis pair tells the painter of the other. */
export interface BarPairMeasure {
  /** Range of the plotted values, before the limits of the axis. */
  extent?: [number, number];
  /** Width of the category labels and title. */
  categoryW: number;
  sides: Record<'left' | 'right' | 'top' | 'bottom', PlotSideAxis>;
  /** How far the end labels of the value axis pass the plot. */
  reach: readonly [number, number];
  /** Labels and titles inside an authored outer plot area. */
  outer: { t: number; r: number; b: number; l: number };
  rect?: { px0: number; py0: number; pw: number; ph: number };
}

/** Horizontal bars on two axis pairs are painted as two charts in one plot.
 * The bar painter pauses between its layers so that the two can alternate. */
export interface BarPairPart {
  whole: ChartModel;
  second: boolean;
  /** A deleted value axis leaves its bars to the range of the other one. */
  sharedScale: boolean;
  /** Both pairs show category labels. */
  bothCategories: boolean;
  own: BarPairMeasure;
  other: BarPairMeasure;
}

type FlatAxis = 'cat' | 'val';

const capitalized = (name: string): string => name[0].toUpperCase() + name.slice(1);

/** The primary-axis fields of a model that hold the properties of `axis`. */
function flatAxisFields(prefix: FlatAxis, axis: SecondaryValueAxis): Record<string, unknown> {
  return {
    ...Object.fromEntries(Object.entries(axis).map(([key, value]) => [
      prefix === 'val' && (key === 'min' || key === 'max') ? `val${capitalized(key)}`
        : `${prefix}Axis${capitalized(key.replace(/^majorGridline(?!s$|Style$)/, 'gridline'))}`,
      value,
    ])),
    [`${prefix}AxisMajorGridlines`]: axis.majorGridlines === true,
    ...(axis.hidden && { [`${prefix}AxisTitle`]: null }),
  };
}

/** What the pairs share; a reversed axis turns its own bars only (Word exports). */
const SCALE_FIELDS = [
  'valMin', 'valMax', 'valAxisMajorUnit', 'valAxisMinorUnit', 'valAxisLogBase',
  'valAxisFontSizeHpt',
] as const;

/** The chart of each axis pair, with its pair as the primary one. */
export function splitHorizontalBarPairs(chart: ChartModel): [ChartModel, ChartModel] {
  const value = chart.secondaryValAxis!;
  // Groups that share one category axis show it once.
  const category = chart.plotGroups?.some(group => group.categoryAxis === 'secondary') ? chart.secondaryCatAxis : null;
  const part = (secondary: boolean): ChartModel => {
    const plotGroups: NonNullable<ChartModel['plotGroups']> = [];
    const series: ChartModel['series'] = [];
    for (const group of chart.plotGroups ?? []) {
      if ((group.valueAxis === 'secondary') !== secondary) continue;
      // Neither pair holds the only series of the chart: its points do not vary.
      plotGroups.push({ ...group, varyColors: false, seriesStart: series.length, categoryAxis: 'primary', valueAxis: 'primary' });
      series.push(...chart.series.slice(group.seriesStart, group.seriesStart + group.seriesCount));
    }
    const owner = series.find(entry => entry.categories?.length);
    return {
      ...chart, series, plotGroups, secondaryValAxis: undefined, secondaryCatAxis: undefined,
      // Those of the whole chart may belong to the other pair.
      barGapWidth: series[0]?.barGroupGapWidth, barOverlap: series[0]?.barGroupOverlap,
      ...(owner && { categories: owner.categories!, categoriesNumeric: owner.categoriesNumeric }),
    };
  };
  const first = part(false);
  const replaced = category ? /^(val|cat)(Axis|Min$|Max$)/ : /^val(Axis|Min$|Max$)/;
  const second = Object.fromEntries(
    Object.entries(part(true)).filter(([key]) => !replaced.test(key)),
  ) as Partial<ChartModel> as ChartModel;
  Object.assign(second, category
    ? flatAxisFields('cat', category)
    : { catAxisHidden: true, catAxisTitle: null, catAxisMajorGridlines: false, catAxisCrosses: null, catAxisCrossesAt: null });
  Object.assign(second, flatAxisFields('val', value), { catAxisCrossBetween: value.crossBetween ?? 'between' });
  second.dataTable = null;
  if (value.hidden || chart.valAxisHidden) {
    const [from, to] = value.hidden ? [first, second] : [second, first];
    for (const key of SCALE_FIELDS) Object.assign(to, { [key]: from[key] });
  }
  return [first, second];
}

const emptyMeasure = (): BarPairMeasure => ({
  categoryW: 0, sides: { left: {}, right: {}, top: {}, bottom: {} }, reach: [0, 0], outer: { t: 0, r: 0, b: 0, l: 0 },
});

/** Alternate the layers of the two painters: the second pair lies over the first
 * one, and the gridlines of both lie under all bars. */
export function paintHorizontalBarPairs(
  chart: ChartModel, painter: (part: ChartModel, pair: BarPairPart) => Iterator<void>,
): void {
  const parts = splitHorizontalBarPairs(chart);
  const measures = [emptyMeasure(), emptyMeasure()];
  const sharedScale = chart.valAxisHidden || chart.secondaryValAxis?.hidden === true;
  const bothCategories = parts.every(part => !part.catAxisHidden && part.catAxisTickLabelPos !== 'none');
  const [first, second] = parts.map((part, index) => painter(part, {
    whole: chart, second: index === 1, sharedScale, bothCategories, own: measures[index], other: measures[1 - index],
  }));
  // The ranges, then the layout: the first pair places the plot around the
  // labels and titles of both.
  for (const step of [first, second, second, first]) step.next();
  for (let layer = 0; layer < 3; layer++) { first.next(); second.next(); }
}

const atEdge = (side: PlotSideAxis): boolean => (side.band ?? 0) > 0 && !side.inside;

/** Distance between the rules of two axes whose labels stand on one side of the
 * plot: the second axis stands outside the labels of the first one. */
export function axisPairPitchPx(first: PlotSideAxis, second: PlotSideAxis, ptToPx: number): number {
  return atEdge(first) && atEdge(second)
    ? first.band! + (AXIS_PAIR_PITCH_PT - OFFICE_AXIS_PT.edge) * ptToPx : 0;
}

/** Width a title takes from the title of the first pair on the same side. */
export function axisPairTitlePx(second: PlotSideAxis, ptToPx: number): number {
  return second.title ? second.title + OFFICE_AXIS_PT.title * ptToPx : 0;
}

/** The labels and titles of both pairs on one side of the plot. */
export function joinedPlotSide(
  first: PlotSideAxis, second: PlotSideAxis, size: number, ptToPx: number,
): PlotSideAxis {
  const pitch = axisPairPitchPx(first, second, ptToPx);
  const beside = ({ band = 0, inside = 0 }: PlotSideAxis): number => Math.max(0, band - inside * size * 0.7);
  return {
    band: pitch > 0 ? pitch + second.band! : Math.max(beside(first), beside(second)),
    title: first.title ? first.title + axisPairTitlePx(second, ptToPx) : second.title,
    table: first.table || second.table,
  };
}
