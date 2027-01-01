// The preflight that bounds the paint work of a whole 3-D chart, and the
// percent-stacked category scales it shares with the cartesian renderer.
import type { ChartModel } from '../types/chart.js';
import type { Fill } from '../types/common.js';
import { markerPaintComponents } from './marker-style.js';
import { chartThreeDSurfacePaint } from './style-paint.js';
import {
  MAX_CHART_PAINT_COMPONENTS,
  MAX_CHART_PAINT_RECIPE_COMPONENTS,
} from './resource-limits.js';
import { threeDDatumPaint, threeDPointOwnsLineSegment } from './three-d-datum-paint.js';

const MAX_THREE_D_PAINT_RECIPE_COMPONENTS = MAX_CHART_PAINT_RECIPE_COMPONENTS;
const MAX_THREE_D_PAINT_COMPONENTS = MAX_CHART_PAINT_COMPONENTS;

function threeDPaintsWithinBudget<T>(
  items: readonly T[],
  fillFor: (item: T) => Fill | null | undefined,
  lineFor: (item: T) => Fill | null | undefined,
): boolean {
  let total = 0;
  for (const item of items) {
    for (const recipe of [fillFor(item), lineFor(item)]) {
      if (recipe == null) continue;
      const components = markerPaintComponents(recipe);
      if ((recipe.fillType === 'gradient'
          && components > MAX_THREE_D_PAINT_RECIPE_COMPONENTS)
        || components > MAX_THREE_D_PAINT_COMPONENTS - total) return false;
      total += components;
    }
  }
  return true;
}

interface ThreeDPercentCategoryScale {
  maxMagnitude: number;
  scaledTotal: number;
}

/** Plan percent denominators once per category in O(series × categories).
 * Dividing by the category maximum first keeps finite Number.MAX_VALUE inputs
 * proportional without overflowing their absolute-value sum. */
export function planThreeDPercentCategoryScales(
  chart: ChartModel,
  categoryCount: number,
): ThreeDPercentCategoryScale[] {
  const scales = Array.from({ length: categoryCount }, () => ({
    maxMagnitude: 0,
    scaledTotal: 0,
  }));
  for (const series of chart.series) {
    for (let index = 0; index < categoryCount; index++) {
      const candidate = series.values[index];
      if (candidate != null && Number.isFinite(candidate)) {
        scales[index].maxMagnitude = Math.max(
          scales[index].maxMagnitude,
          Math.abs(candidate),
        );
      }
    }
  }
  for (const series of chart.series) {
    for (let index = 0; index < categoryCount; index++) {
      const candidate = series.values[index];
      const maxMagnitude = scales[index].maxMagnitude;
      if (candidate != null && Number.isFinite(candidate) && maxMagnitude > 0) {
        scales[index].scaledTotal += Math.abs(candidate) / maxMagnitude;
      }
    }
  }
  return scales;
}

/** Convert one value into the plotted percent-stack domain from the bounded
 * category plan shared by preflight, extent planning, and geometry paint. */
export function threeDPlottedValue(
  chart: ChartModel,
  seriesIndex: number,
  categoryIndex: number,
  percentScales: readonly ThreeDPercentCategoryScale[] | undefined,
): number {
  const raw = chart.series[seriesIndex]?.values[categoryIndex] ?? 0;
  if (!Number.isFinite(raw)) return 0;
  if (!percentScales) return raw;
  const { maxMagnitude, scaledTotal } = percentScales[categoryIndex]
    ?? { maxMagnitude: 0, scaledTotal: 0 };
  if (!(maxMagnitude > 0)) return 0;
  return scaledTotal > 0 ? raw / maxMagnitude / scaledTotal * 100 : 0;
}

export function threeDSafeAdd(left: number, right: number): number {
  const sum = left + right;
  if (Number.isFinite(sum)) return sum;
  return right < 0 ? -Number.MAX_VALUE : Number.MAX_VALUE;
}

/** Preflight every structured recipe that the selected optional 3-D family
 * can consume before title, plot, wall, or datum paint begins. This keeps a
 * public model or linked style with an oversized gradient atomic instead of
 * leaving a partially painted chart behind. */
export function threeDChartPaintsWithinBudget(chart: ChartModel): boolean {
  const paints: Array<{
    fill: Fill | null | undefined;
    line: Fill | null | undefined;
  }> = [];
  for (const [surface, role] of [
    [chart.threeD?.floor, 'floor'],
    [chart.threeD?.sideWall, 'wall'],
    [chart.threeD?.backWall, 'wall'],
  ] as const) {
    const paint = chartThreeDSurfacePaint(chart, surface, role);
    paints.push({ fill: paint.fill, line: paint.line });
  }

  if (chart.chartType === 'pie') {
    const series = chart.series[0];
    if (series) {
      const overrides = new Map(
        series.dataPointOverrides?.map(point => [point.idx, point]) ?? [],
      );
      for (let index = 0; index < series.values.length; index++) {
        const value = series.values[index];
        if (value == null || !Number.isFinite(value) || Math.abs(value) <= 0) continue;
        const paint = threeDDatumPaint(chart, series, overrides.get(index), index, 0);
        paints.push({ fill: paint.fill, line: paint.lineFill });
      }
    }
  } else {
    const bars = chart.chartType === 'clusteredBar'
      || chart.chartType === 'clusteredBarH'
      || chart.chartType.startsWith('stackedBar');
    if (bars) {
      const stacked = chart.chartType.startsWith('stacked');
      const percent = chart.chartType.endsWith('Pct');
      const zeroBlanks = stacked || chart.dispBlanksAs === 'zero';
      const logarithmic = chart.valAxisLogBase != null
        && Number.isFinite(chart.valAxisLogBase) && chart.valAxisLogBase >= 2;
      const categoryCount = Math.max(
        1,
        chart.categories.length,
        ...chart.series.map(series => Math.max(
          series.values.length,
          series.categories?.length ?? 0,
        )),
      );
      const percentScales = percent
        ? planThreeDPercentCategoryScales(chart, categoryCount)
        : undefined;
      const visibleInterval = (base: number, end: number): boolean => {
        if (base === end) return false;
        const lower = Math.min(base, end);
        const upper = Math.max(base, end);
        const min = chart.valMin;
        const max = chart.valMax;
        if (min != null && Number.isFinite(min) && upper <= min) return false;
        if (max != null && Number.isFinite(max) && lower >= max) return false;
        return !logarithmic || upper > 0;
      };
      const positiveBase = new Array(categoryCount).fill(0) as number[];
      const negativeBase = new Array(categoryCount).fill(0) as number[];
      for (let seriesIndex = 0; seriesIndex < chart.series.length; seriesIndex++) {
        const series = chart.series[seriesIndex];
        const overrides = new Map(
          series.dataPointOverrides?.map(point => [point.idx, point]) ?? [],
        );
        for (let index = 0; index < categoryCount; index++) {
          const value = series.values[index];
          const visible = value != null && Number.isFinite(value)
            && (!logarithmic || value > 0)
            || (value == null && zeroBlanks);
          if (!visible) continue;
          const plottedValue = threeDPlottedValue(chart, seriesIndex, index, percentScales);
          const base = stacked
            ? (plottedValue >= 0 ? positiveBase[index] : negativeBase[index])
            : 0;
          const end = threeDSafeAdd(base, plottedValue);
          if (stacked) {
            if (plottedValue >= 0) positiveBase[index] = end;
            else negativeBase[index] = end;
          }
          if (!visibleInterval(base, end)) continue;
          const paint = threeDDatumPaint(
            chart, series, overrides.get(index), index, seriesIndex,
          );
          paints.push({ fill: paint.fill, line: paint.lineFill });
        }
      }
    } else {
      const area = chart.chartType.toLowerCase().includes('area');
      const stacked = chart.chartType.startsWith('stacked');
      const percent = chart.chartType.endsWith('Pct');
      const zeroBlanks = stacked || chart.dispBlanksAs === 'zero';
      const logarithmic = chart.valAxisLogBase != null
        && Number.isFinite(chart.valAxisLogBase) && chart.valAxisLogBase >= 2;
      const categoryCount = Math.max(
        chart.categories.length,
        ...chart.series.map(series => Math.max(
          series.categories?.length ?? 0,
          series.values.length,
        )),
      );
      const percentScales = percent
        ? planThreeDPercentCategoryScales(chart, categoryCount)
        : undefined;
      const stackedUpper = chart.series.map(() => new Array<number>(categoryCount).fill(0));
      if (stacked) {
        const positive = new Array<number>(categoryCount).fill(0);
        const negative = new Array<number>(categoryCount).fill(0);
        for (let seriesIndex = 0; seriesIndex < chart.series.length; seriesIndex++) {
          for (let index = 0; index < categoryCount; index++) {
            const value = threeDPlottedValue(chart, seriesIndex, index, percentScales);
            const base = value >= 0 ? positive[index] : negative[index];
            const end = threeDSafeAdd(base, value);
            stackedUpper[seriesIndex][index] = end;
            if (value >= 0) positive[index] = end;
            else negative[index] = end;
          }
        }
      }
      for (let seriesIndex = 0; seriesIndex < chart.series.length; seriesIndex++) {
        const series = chart.series[seriesIndex];
        const overrides = new Map(
          series.dataPointOverrides?.map(point => [point.idx, point]) ?? [],
        );
        const pointCount = categoryCount;
        let runLength = 0;
        let previousValue: number | null = null;
        let hasGeometry = false;
        let defaultLinePaintUsed = false;
        for (let index = 0; index < pointCount; index++) {
          const value = series.values[index];
          const visible = value != null && Number.isFinite(value)
            && (!logarithmic || value > 0)
            || (value == null && zeroBlanks);
          if (visible) {
            runLength++;
            const currentValue = stacked
              ? stackedUpper[seriesIndex][index]
              : threeDPlottedValue(chart, seriesIndex, index, percentScales);
            const lower = previousValue == null ? currentValue : Math.min(previousValue, currentValue);
            const upper = previousValue == null ? currentValue : Math.max(previousValue, currentValue);
            const outsideAuthoredAxis = chart.valMin != null && Number.isFinite(chart.valMin)
              && upper <= chart.valMin
              || chart.valMax != null && Number.isFinite(chart.valMax) && lower >= chart.valMax;
            if (runLength >= 2 && (area || series.smooth === true || !outsideAuthoredAxis)) {
              hasGeometry = true;
              if (area) break;
              const point = overrides.get(index);
              if (threeDPointOwnsLineSegment(point)) {
                const paint = threeDDatumPaint(chart, series, point, index, seriesIndex);
                paints.push({ fill: undefined, line: paint.lineFill });
              } else {
                defaultLinePaintUsed = true;
              }
            }
            previousValue = currentValue;
          } else if ((chart.dispBlanksAs ?? 'gap') === 'gap') {
            runLength = 0;
            previousValue = null;
          }
        }
        if (!hasGeometry) continue;
        const paint = threeDDatumPaint(chart, series, undefined, seriesIndex, seriesIndex);
        if (area) paints.push({ fill: paint.fill, line: paint.lineFill });
        else if (defaultLinePaintUsed) paints.push({ fill: undefined, line: paint.lineFill });
      }
    }
  }
  return threeDPaintsWithinBudget(paints, paint => paint.fill, paint => paint.line);
}
