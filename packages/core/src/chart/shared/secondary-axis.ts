// Classic chart secondary axis helpers.
import { secondaryCategoryTickLabeler } from '../category-tick-label.js';
import type { ChartModel, ChartRect, ChartSeries, SecondaryValueAxis } from '../../types/chart';
import { excelSerialToUtcDate } from '../../excel-date.js';
import { categorySlotFraction, categorySlots } from '../category-slots.js';
import { resolveAxisLine } from '../axis-style.js';
import { automaticPercentMajorUnit, planNumericValueAxis } from '../axis-scale.js';
import { axisTitleBreakThicknessPx, axisTitleFontPx, categoryTickLabelGapPx, chartTextFontSizePx } from '../layout.js';
import { chartModelIsChartEx, rawLinkedChartStyleRole } from '../effective-style.js';
import { categoryLabelAnchorFraction, categoryLabelOffsetPx } from '../category-spacing.js';
import { authoredExtraLinesHeight, axisLabelLineHeightPx, fillAuthoredText, measureAuthoredTextWidth } from '../chart-text-lines.js';
import { chartFormatSections, formatCategoryLabel } from '../chart-number-format.js';
import { OFFSET_AXIS_PADDING, catLabelRotationRad, axisLabelAscentPx, axisLabelBox, axisLabelPx, axisTitleBandPx, axisTitleCentreFromPlotPx, axisTitleExtentPx, drawAxisTick, drawAxisTitle, formatAxisTickWithUnits, hasPlaceOnAxis, percentAxisFormatCode, secondaryMajorGridStroke, secondaryMinorGridStroke, strokeAxisSegment, strokeValueGridlineH, tickLabelBandPx, tickLabelGapPx, tickLabelWidthsPx, valueAxisUnitInRendererSpace, type ValueAxisPlan } from './axis.js';
import { chartFontCss, chartFontFamily } from './fonts.js';
import { effectiveLinkedLabelBox } from './style-roles.js';


/** Resolved secondary value-axis scale (combo charts). `min`/`max`/`step` are
 *  the "nice" bounds + major unit; `makeToY(py0, ph)` builds the value→pixel
 *  mapping once the final plot rect is known (the scale is computed BEFORE the
 *  pad/gutter math from an estimated plot height, so the mapping factory is
 *  split out). See {@link computeSecondaryAxis}. */
export interface SecondaryAxisScale {
  min: number;
  max: number;
  step: number;
  /** What the axis has to cover, before rounding; nothing without values. */
  extent: readonly number[];
  majorLines: number[];
  minorTicks: number[];
  makeToY: (py0: number, ph: number) => (v: number) => number;
}


/** Axis share one automatic date label needs: its width when horizontal, its
 * line height when it is rotated or stacked along a vertical axis. `rotation`
 * is the angle the family paints. */
export function dateLabelFraction(
  ctx: CanvasRenderingContext2D,
  chart: ChartModel,
  categories: readonly string[],
  fontPx: number,
  axisPx: number,
  vertical = false,
  rotation = catLabelRotationRad(chart),
): number | null {
  if (chart.catAxisIsDate !== true || !(axisPx > 0)) return null;
  const lineHeight = axisLabelLineHeightPx(fontPx);
  if (vertical) return lineHeight / axisPx;
  const first = Number(categories[0]);
  if (!Number.isFinite(first)) return null;
  const previousFont = ctx.font;
  ctx.font = chartFontCss(
    fontPx, chartFontFamily(chart, chart.catAxisFontFace, 'minor'),
    chart.catAxisFontBold ?? false, chart.catAxisFontItalic ?? false,
  );
  let width = 0;
  // Month and weekday names differ in width, so the sample is one two-digit day
  // of every month: twelve steps of 31 days also visit every weekday.
  const start = first - excelSerialToUtcDate(first, chart.date1904 === true).getUTCDate() + 20;
  for (let month = 0; month < 12; month++) {
    width = Math.max(width, measureAuthoredTextWidth(ctx, formatCategoryLabel(
      String(start + month * 31), chart.catAxisFormatCode, chart.date1904,
      chartFormatSections(chart, 'catAxisFormat'), true, chart.regionalFormat,
    )));
  }
  ctx.font = previousFont;
  const sin = Math.abs(Math.sin(rotation));
  // Excel turns labels that have less room than 1.19 (exports of
  // date-intervals-r2) to 1.23 times (-r3) their width.
  const room = 1.21 * width;
  return (sin > 0 ? Math.min(room, lineHeight / sin) : room) / axisPx;
}


/** Visit the authored error-bar endpoint values on one numeric axis. The
 * parser has already expanded percentage/fixed/custom forms into per-point
 * positive magnitudes, so scale planning only needs the same plus/minus gates
 * used by paint. */
export function forEachErrorBarEndpoint(
  series: ChartSeries,
  direction: 'x' | 'y',
  baseAt: (index: number) => number | null,
  visit: (value: number) => void,
): void {
  for (const errorBars of series.errBars ?? []) {
    if (errorBars.dir !== direction) continue;
    const drawPlus = errorBars.barType === 'plus' || errorBars.barType === 'both';
    const drawMinus = errorBars.barType === 'minus' || errorBars.barType === 'both';
    const count = Math.max(series.values.length, errorBars.plus.length, errorBars.minus.length);
    for (let index = 0; index < count; index++) {
      const base = baseAt(index);
      if (base == null || !Number.isFinite(base)) continue;
      const plus = errorBars.plus[index];
      const minus = errorBars.minus[index];
      if (drawPlus && plus != null && Number.isFinite(plus)) visit(base + plus);
      if (drawMinus && minus != null && Number.isFinite(minus)) visit(base - minus);
    }
  }
}


/** Line height in pt of the tick labels of a secondary axis that shows them. */
export function secondaryLabelLinePt(
  ctx: CanvasRenderingContext2D, chart: ChartModel, sec: SecondaryValueAxis | null | undefined,
  fontPx: number, ptToPx: number,
): number | undefined {
  const box = sec && !sec.hidden && sec.tickLabelPos !== 'none' ? axisLabelBox(ctx, chart, sec) : undefined;
  return box && box.height * fontPx / ptToPx;
}

/** Compute the INDEPENDENT scale of a secondary value axis from the series that
 *  opt into it (`useSecondaryAxis === true`). Shared by every axis family that
 *  supports a secondary axis (bar-combo line series, and plain line / area
 *  series): the axis has its own bounded automatic plan, with an explicit
 *  `<c:scaling><c:min/max>` (`sec.min`/`sec.max`) overriding. Returns
 *  null when no `SecondaryValueAxis` was parsed OR no series opts into it — the
 *  caller then keeps the single-axis path unchanged.
 *
 *  `plotHeightPt` is the estimated plot height in points (the axis is the
 *  vertical right edge, so its length drives the auto major unit). `getValues`
 *  yields each opted-in series' raw values. `extraValues` are further plotted
 *  extents on this axis (a smoothed curve's overshoot). `labelLinePt` is the
 *  {@link secondaryLabelLinePt} of the axis.
 *
 *  `scatter`: only scatter series are on this axis, which then leaves less room
 *  below its values than beside categories (PowerPoint control export
 *  chart-review: 98 to 112 for points, 94 to 112 for a line).
 *
 *  Empty secondary data keeps the neutral 0..1 fallback. */
export function computeSecondaryAxis(
  sec: SecondaryValueAxis | null,
  seriesForSecondary: ChartSeries[],
  plotHeightPt: number,
  errorBarDirection: 'x' | 'y' = 'y',
  percentStacked = false,
  includeZero = false,
  isSecondary: (series: ChartSeries, index: number) => boolean = series =>
    series.useSecondaryAxis === true,
  valueAt: (series: ChartSeries, pointIndex: number, seriesIndex: number) => number | null =
    () => null,
  extraValues: Iterable<number> = [],
  labelLinePt?: number,
  scatter = false,
): SecondaryAxisScale | null {
  if (!sec) return null;
  let dMin = Infinity;
  let dMax = -Infinity;
  const include = (value: number): void => {
    if (!Number.isFinite(value) || !hasPlaceOnAxis(value, sec.logBase, percentStacked)) return;
    dMin = Math.min(dMin, value);
    dMax = Math.max(dMax, value);
  };
  if (includeZero) include(0);
  for (let seriesIndex = 0; seriesIndex < seriesForSecondary.length; seriesIndex++) {
    const s = seriesForSecondary[seriesIndex];
    if (!isSecondary(s, seriesIndex)) continue;
    for (let pointIndex = 0; pointIndex < s.values.length; pointIndex++) {
      const value = valueAt(s, pointIndex, seriesIndex) ?? s.values[pointIndex];
      if (value != null) include(value);
    }
    forEachErrorBarEndpoint(
      s,
      errorBarDirection,
      pointIndex => valueAt(s, pointIndex, seriesIndex) ?? s.values[pointIndex] ?? null,
      include,
    );
  }
  let extraMin = Infinity;
  let extraMax = -Infinity;
  for (const value of extraValues) {
    if (!Number.isFinite(value)) continue;
    extraMin = Math.min(extraMin, value);
    extraMax = Math.max(extraMax, value);
  }
  // Plotted geometry beyond the points, e.g. a smoothed curve's overshoot. A
  // percentStacked axis snaps a bound the curve crosses outward to the
  // automatic percent unit of the widened range, as planValueAxis does.
  if (!percentStacked) {
    include(extraMin);
    include(extraMax);
  }
  const empty = !Number.isFinite(Math.min(dMin, extraMin));
  if (!Number.isFinite(dMin) || !Number.isFinite(dMax)) {
    dMin = 0;
    dMax = percentStacked && sec.logBase == null ? 100 : 1;
  }
  let majorUnit = valueAxisUnitInRendererSpace(sec.majorUnit, percentStacked);
  let explicitMin = valueAxisUnitInRendererSpace(sec.min, percentStacked);
  let explicitMax = valueAxisUnitInRendererSpace(sec.max, percentStacked);
  const isLog = sec.logBase != null && Number.isFinite(sec.logBase) && sec.logBase >= 2;
  // The percent rule of planValueAxis: 0..100 (or down to -100) without numeric
  // headroom. Any other automatic bound (a curve crossing 100, an error bar, a
  // mixed-sign stack) snaps outward to the percent unit.
  if (percentStacked && !isLog) {
    // Summed shares miss 100 by a few ulps; that must not add a unit.
    const settle = (value: number): number => Math.round(value * 1e6) / 1e6;
    const lo = explicitMin ?? settle(Math.min(dMin, extraMin, 0));
    let hi = explicitMax ?? settle(Math.max(dMax, extraMax, 0));
    if (explicitMax == null && hi <= lo) hi = 100;
    const unit = majorUnit != null && Number.isFinite(majorUnit) && majorUnit > 0
      ? majorUnit
      : automaticPercentMajorUnit(lo, hi, 'vertical', plotHeightPt, labelLinePt);
    explicitMin ??= lo === -100 ? lo : Math.floor(lo / unit) * unit;
    explicitMax ??= hi === 100 ? hi : Math.ceil(hi / unit) * unit;
    majorUnit = unit;
  }
  // An explicit `<c:valAx><c:majorUnit>` on the secondary axis (§21.2.2.103)
  // overrides the auto step, mirroring the primary axis. null ⇒ auto.
  const numeric = planNumericValueAxis({
    dataMin: dMin,
    dataMax: dMax,
    explicitMin,
    explicitMax,
    axisLenPt: plotHeightPt,
    axisOrientation: 'vertical',
    labelLinePt,
    offsetPadding: scatter ? undefined : OFFSET_AXIS_PADDING,
    majorUnit,
    minorUnit: valueAxisUnitInRendererSpace(sec.minorUnit, percentStacked),
    needMinor: sec.minorGridlines === true
      || (sec.minorTickMark != null && sec.minorTickMark !== 'none'),
    logBase: sec.logBase,
    reversed: sec.orientation === 'maxMin',
  });
  const { min, max, majorUnit: step } = numeric;
  return {
    min,
    max,
    step,
    extent: empty ? [] : [Math.min(dMin, extraMin), Math.max(dMax, extraMax)],
    majorLines: numeric.majorTicks,
    minorTicks: numeric.minorTicks,
    makeToY: (py0: number, ph: number) => (v: number): number =>
      py0 + ph - numeric.fraction(v) * ph,
  };
}


type ValueRange = readonly [number, number];

/** The scales of the two value axes of a chart. A deleted one (`<c:delete>`,
 * §21.2.2.40) has no scale of its own: both groups then share one, over the values
 * of both, with the bounds and units of the axis that is shown or else of the
 * first one. Each keeps its direction, and an axis that only hides its labels
 * keeps its scale. Word, PowerPoint and Excel exports of 22 charts agree.
 * In Word a second group without values adds nothing, a first one its range 0 to 1.
 *
 * `data` is what the first axis covers, and `percentExtent` what a percent one draws
 * beyond its stacks (see planValueAxis). The other group widens the latter there, so
 * that the bound is a whole unit. `also` is what the second axis covers besides.
 * Percent groups run in percentage points here, but share a scale as ratios: 80
 * beside them is 8000%. */
export function planValueAxisPair(
  chart: ChartModel, sec: SecondaryValueAxis | null, data: ValueRange, percentExtent: ValueRange,
  [firstPercent, secondPercent]: readonly [boolean, boolean],
  planFirst: (chart: ChartModel, data: ValueRange, percentExtent: ValueRange) => ValueAxisPlan,
  planSecond: (sec: SecondaryValueAxis | null, also: readonly number[]) => SecondaryAxisScale | null,
): [ValueAxisPlan, SecondaryAxisScale | null] {
  if (!sec || !(sec.hidden || chart.valAxisHidden) || chartModelIsChartEx(chart)) return [planFirst(chart, data, percentExtent), planSecond(sec, [])];
  const [first, second] = [firstPercent ? 100 : 1, secondPercent ? 100 : 1];
  if (sec.hidden) {
    const other = planSecond({ ...sec, logBase: chart.valAxisLogBase }, [])!;
    const also = other.extent.map(value => value * first / second);
    const wider = ([low, high]: ValueRange): ValueRange => [Math.min(low, ...also), Math.max(high, ...also)];
    const plan = firstPercent && chart.valAxisLogBase == null
      ? planFirst(chart, data, wider(percentExtent)) : planFirst(chart, wider(data), percentExtent);
    return [plan, planSecond({
      ...sec, min: plan.min / first, max: plan.max / first, majorUnit: plan.step / first, logBase: chart.valAxisLogBase,
    }, [])];
  }
  const scale = planSecond(sec, (firstPercent ? [...data, ...percentExtent] : data).map(value => value * second / first))!;
  return [planFirst({
    ...chart, valMin: scale.min / second, valMax: scale.max / second, valAxisMajorUnit: scale.step / second, valAxisLogBase: sec.logBase,
  }, data, percentExtent), scale];
}

/** Tick text of a secondary value axis, for the painter and for every caller
 * that measures its gutter. Mirrors `formatPrimaryValueAxisTick`: a
 * percent-stacked scale runs in percentage points and reads `0%` by default. */
export function formatSecondaryValueAxisTick(
  chart: ChartModel,
  sec: SecondaryValueAxis,
  value: number,
  percentStacked = false,
): string {
  return formatAxisTickWithUnits(
    percentStacked ? value / 100 : value,
    percentStacked ? percentAxisFormatCode(sec.formatCode, sec.numberFormat) : sec.formatCode ?? null,
    chart.date1904,
    sec.displayUnits,
    chartFormatSections(sec),
    chart.regionalFormat,
  );
}

/** Paint secondary-axis gridlines below chart data. Axis rules, ticks and
 * labels remain in {@link drawSecondaryValueAxis}, which is intentionally
 * called after the series. Keeping these layers separate prevents translucent
 * fills and bars from being incorrectly overpainted by right-axis grids. */
export function drawSecondaryValueGridlines(
  ctx: CanvasRenderingContext2D,
  sec: SecondaryValueAxis,
  secScale: SecondaryAxisScale,
  toYSecondary: (v: number) => number,
  px0: number,
  pw: number,
  ptToPx: number,
): void {
  if (sec.hidden) return;
  ctx.save();
  if (sec.minorGridlines) {
    const grid = secondaryMinorGridStroke(sec, ptToPx);
    for (const value of secScale.minorTicks) {
      strokeValueGridlineH(ctx, px0, pw, toYSecondary(value), false, grid);
    }
  }
  if (sec.majorGridlines) {
    const grid = secondaryMajorGridStroke(sec, ptToPx);
    for (const value of secScale.majorLines) {
      strokeValueGridlineH(ctx, px0, pw, toYSecondary(value), false, grid);
    }
  }
  ctx.restore();
}


/** Draw a secondary value axis on the requested edge of the plot: its rule,
 *  tick marks + labels, and rotated title. Its scale is INDEPENDENT of the
 *  primary axis (its own "nice" major unit; NOT aligned to the primary
 *  gridlines) — PowerPoint places these marks independently. Shared by the
 *  bar, line and area families so no combo path can retain a divergent rule,
 *  tick, label, or title policy.
 *  Callers pass:
 *  - `secScale`   the resolved scale (from {@link computeSecondaryAxis}),
 *  - `toYSecondary` the value→pixel map (`secScale.makeToY(py0, ph)`),
 *  - `secFontPx` / `secLabelBandW` the tick-label font size + reserved gutter
 *    width (from {@link secondaryAxisSpace}, so the title clears the labels),
 *  - `primaryLabelColor` the fallback tick-label color when the axis specifies
 *    none (the primary value-axis label color). ChartEx may put this axis on
 *    the left when its series comes first.
 *  - `labelMaxW` the fitted label width when `fitValueLabelWidths` (shared/axis.ts)
 *    narrowed the band; labels wider than it are elided. */
export function drawSecondaryValueAxis(
  ctx: CanvasRenderingContext2D,
  chart: ChartModel,
  sec: SecondaryValueAxis,
  secScale: SecondaryAxisScale,
  toYSecondary: (v: number) => number,
  chartRect: ChartRect,
  px0: number, py0: number, pw: number, ph: number,
  ptToPx: number,
  secFontPx: number,
  secLabelBandW: number,
  primaryLabelColor: string,
  percentStacked = false,
  side: 'left' | 'right' = 'right',
  labelMaxW?: number,
): void {
  const axX = side === 'left' ? px0 : px0 + pw;
  const labelBox = axisLabelBox(ctx, chart, sec);
  const labelAscentPx = labelBox && labelBox.ascent * axisLabelPx(sec.fontSizeHpt, chartRect.h, ptToPx);
  const { color: secLineColor, width: secLineW } = resolveAxisLine(sec.lineColor, sec.lineWidthEmu, ptToPx);
  if (!sec.lineHidden) {
    strokeAxisSegment(ctx, axX, py0, axX, py0 + ph, secLineColor, secLineW, sec.lineDash);
  }
  if (!sec.hidden) {
    ctx.font = `${sec.fontItalic ? 'italic ' : ''}${sec.fontBold ? 'bold ' : ''}${secFontPx}px ${chartFontFamily(chart, sec.fontFace, 'minor')}`;
    ctx.fillStyle = sec.fontColor ? `#${sec.fontColor}` : primaryLabelColor;
    ctx.textAlign = side === 'left' ? 'right' : 'left';
    ctx.textBaseline = 'middle';
    const labelGap = tickLabelGapPx(labelBox, secFontPx, 'beside', ptToPx, CHARTEX_LABEL_GAP_PX);
    for (const sval of secScale.majorLines) {
      const gy = toYSecondary(sval);
      // Same tick geometry as the left axis, mirrored to the right edge.
      drawAxisTick(ctx, sec.majorTickMark, 'val', axX, gy, secLineColor, secLineW, side === 'right', sec.lineHidden, 'major', ptToPx, sec.lineDash, labelAscentPx);
      if (sec.tickLabelPos !== 'none') {
        fillAuthoredText(
          ctx,
          formatSecondaryValueAxisTick(chart, sec, sval, percentStacked),
          side === 'left' ? axX - labelGap : axX + labelGap,
          gy,
          axisLabelLineHeightPx(secFontPx),
          labelMaxW,
        );
      }
    }
    if (sec.minorTickMark && sec.minorTickMark !== 'none') {
      for (const value of secScale.minorTicks) {
        drawAxisTick(ctx, sec.minorTickMark, 'val', axX, toYSecondary(value), secLineColor, secLineW, side === 'right', sec.lineHidden, 'minor', ptToPx, sec.lineDash, labelAscentPx);
      }
    }
  }
  if (sec.title) {
    drawSecondaryAxisTitle(
      ctx, chart, sec, chartRect, px0, py0, pw, ph, secLabelBandW, ptToPx,
      side,
    );
  }
}


/** Gap of the secondary tick labels of ChartEx charts, unmeasured. */
const CHARTEX_LABEL_GAP_PX = 14;

/** Draw a secondary value-axis title. Both the duplicated combo-bar path and
 *  the shared line/area path use this helper, so the fixed 10pt
 *  fallback and +90° reading direction cannot drift. */
function drawSecondaryAxisTitle(
  ctx: CanvasRenderingContext2D,
  chart: ChartModel,
  sec: SecondaryValueAxis,
  chartRect: ChartRect,
  px0: number, py0: number, pw: number, ph: number,
  secLabelBandW: number,
  ptToPx: number,
  side: 'left' | 'right' = 'right',
): void {
  if (!sec.title) return;
  const fontSizePx = axisTitleFontPx(sec.titleFontSizeHpt, ptToPx);
  const color = sec.titleFontColor
    ? `#${sec.titleFontColor}`
    : (sec.fontColor ? `#${sec.fontColor}` : '#555');
  const centre = chartModelIsChartEx(chart)
    // A multi-line block's centre moves outward by half its extra thickness
    // (reserved by `secondaryAxisSpace`).
    ? secLabelBandW + fontSizePx * 0.6 + axisTitleBreakThicknessPx(
      sec.title, fontSizePx, side, sec.titleRotation, sec.titleVerticalMode,
    ) / 2
    : axisTitleCentreFromPlotPx(secLabelBandW, secondaryAxisTitleExtentPx(ctx, chart, sec, chartRect.w, ptToPx), ptToPx);
  drawAxisTitle(
    ctx,
    sec.title,
    side === 'left' ? px0 - centre : px0 + pw + centre,
    py0 + ph / 2,
    side,
    fontSizePx,
    sec.titleFontBold ?? true,
    sec.titleFontItalic ?? false,
    color,
    ph,
    chartFontFamily(chart, sec.titleFontFace, 'major'),
    sec.titleRotation,
    sec.titleVerticalMode,
    sec.titleManualLayout,
    chartRect,
    effectiveLinkedLabelBox(
      chart,
      sec.titleStyle ? { style: sec.titleStyle } : undefined,
      chart.chartStyleRoles?.axisTitle,
      rawLinkedChartStyleRole(chart, 'axisTitle'),
      true,
    ),
    ptToPx,
  );
}


/** The paired value axis owns crossBetween (ECMA-376 §21.2.2.32).
 * Excel control, #2368: between divides the plot by the secondary category
 * count (matching the bar centers when the counts match). midCat puts the
 * line points on the ticks, including both plot edges for multiple points. */
export function secondaryCategoryScale(
  count: number,
  axis: SecondaryValueAxis,
  valueAxis: SecondaryValueAxis,
  chart: ChartModel,
) {
  const between = (valueAxis.crossBetween ?? 'between') === 'between';
  const slots = categorySlots(chart, count, between);
  const reversed = axis.orientation === 'maxMin';
  const center = (index: number): number => categorySlotFraction(slots, index, between, reversed);
  // Ticks start where the first category does, half a slot before its centre
  // under `between` (see `catGridlineFractions`).
  const tick = (index: number): number => center(index - (between ? 0.5 : 0));
  return {
    count,
    labelCount: slots.count,
    slotCount: between ? slots.count : Math.max(1, slots.count - 1),
    tickCount: count === 0 ? 0 : slots.count - slots.before + (between ? 1 : 0),
    center,
    tick,
    // Match the primary category axis: minor ticks divide major intervals.
    minorTick: (index: number) => (tick(index) + tick(index + 1)) / 2,
    label: (index: number) =>
      categoryLabelAnchorFraction(slots.before + index, slots.count, between, reversed, axis.labelAlignment),
  };
}

export function secondaryCategoryLabelSide(
  tickLabelPos: string | null | undefined,
  crossing: number,
  scale: Pick<SecondaryAxisScale, 'min' | 'max'>,
  valueAxisReversed: boolean,
): 'top' | 'bottom' | 'inside' {
  // Excel control, #2368: high/low follow the paired value axis orientation
  // (§21.2.3.47). nextTo uses the side of the crossing itself.
  if (tickLabelPos === 'high' || (tickLabelPos !== 'low' && crossing === scale.max)) {
    return valueAxisReversed ? 'bottom' : 'top';
  }
  if (tickLabelPos === 'low' || crossing === scale.min) {
    return valueAxisReversed ? 'top' : 'bottom';
  }
  return 'inside';
}

/** Draw the horizontal secondary category axis and its resolved text bands. */
export function drawSecondaryCategoryAxis(
  ctx: CanvasRenderingContext2D,
  chart: ChartModel,
  axis: SecondaryValueAxis,
  categories: readonly string[],
  chartRect: ChartRect,
  px0: number,
  pw: number,
  ptToPx: number,
  layout: {
    scale: ReturnType<typeof secondaryCategoryScale>;
    axisY: number;
    ticksAbove: boolean;
    labelY: number;
    labelSide: ReturnType<typeof secondaryCategoryLabelSide>;
    labelTickClearance: number;
    titleAnchorY: number;
    titleAbove: boolean;
    titleMaxPx?: number;
  },
  /** Provenance of `categories` (`categoriesNumeric` of that list). */
  categoriesNumeric?: boolean,
): void {
  if (axis.hidden || categories.length === 0) return;
  const { scale, axisY, labelY, labelSide, labelTickClearance, titleAnchorY } = layout;
  const fontPx = chartTextFontSizePx(axis.fontSizeHpt, ptToPx) ?? 9 * ptToPx;
  const labelAscentPx = axisLabelAscentPx(ctx, chart, axis, fontPx);
  // Excel control, #2368: nextTo labels are above a top-edge rule and
  // below both an interior rule and a bottom rule.
  const labelsBelow = labelSide !== 'top';
  const { color, width } = resolveAxisLine(axis.lineColor, axis.lineWidthEmu, ptToPx);
  if (!axis.lineHidden) {
    strokeAxisSegment(ctx, px0, axisY, px0 + pw, axisY, color, width, axis.lineDash);
  }
  const labelSkip = Math.max(1, Math.floor(axis.tickLabelSkip ?? 1));
  const markSkip = Math.max(1, Math.floor(axis.tickMarkSkip ?? 1));
  if (!axis.lineHidden && axis.majorTickMark !== 'none') {
    for (let index = 0; index < scale.tickCount; index += markSkip) {
      drawAxisTick(
        ctx, axis.majorTickMark, 'cat', axisY, px0 + scale.tick(index) * pw,
        color, width, layout.ticksAbove, axis.lineHidden, 'major', ptToPx, axis.lineDash, labelAscentPx,
      );
    }
  }
  if (!axis.lineHidden && axis.dateAxis !== true && axis.minorTickMark && axis.minorTickMark !== 'none') {
    for (let index = 0; index + 1 < scale.tickCount; index++) {
      drawAxisTick(
        ctx, axis.minorTickMark, 'cat', axisY, px0 + scale.minorTick(index) * pw,
        color, width, layout.ticksAbove, axis.lineHidden, 'minor', ptToPx, axis.lineDash, labelAscentPx,
      );
    }
  }
  if (axis.tickLabelPos !== 'none') {
    ctx.font = chartFontCss(
      fontPx,
      chartFontFamily(chart, axis.fontFace, 'minor'),
      axis.fontBold ?? false,
      axis.fontItalic ?? false,
    );
    ctx.fillStyle = axis.fontColor ? `#${axis.fontColor}` : '#555';
    ctx.textBaseline = labelsBelow ? 'top' : 'bottom';
    const budget = Math.max(1, pw / scale.labelCount - 4);
    const labelGap = Math.max(
      labelTickClearance,
      categoryLabelOffsetPx(categoryTickLabelGapPx(fontPx), axis.labelOffsetPercent),
    );
    const labelAt = secondaryCategoryTickLabeler(chart, axis, categories, categoriesNumeric);
    for (let index = 0; index < scale.count; index += labelSkip) {
      const anchor = scale.label(index);
      ctx.textAlign = anchor.textAlign;
      fillAuthoredText(
        ctx,
        labelAt(index).text,
        px0 + anchor.fraction * pw,
        labelY + (labelsBelow ? labelGap : -labelGap),
        axisLabelLineHeightPx(fontPx),
        budget,
      );
    }
  }
  if (axis.title) {
    const titleFontPx = axisTitleFontPx(axis.titleFontSizeHpt, ptToPx);
    drawAxisTitle(
      ctx,
      axis.title,
      px0 + pw / 2,
      titleAnchorY + (layout.titleAbove ? -1 : 1) * (titleFontPx / 2 + 2
        + axisTitleBreakThicknessPx(
          axis.title, titleFontPx, 'horizontal', axis.titleRotation, axis.titleVerticalMode,
        ) / 2),
      'horizontal',
      titleFontPx,
      axis.titleFontBold ?? true,
      axis.titleFontItalic ?? false,
      axis.titleFontColor ? `#${axis.titleFontColor}` : '#555',
      Math.min(pw, layout.titleMaxPx ?? Infinity),
      chartFontFamily(chart, axis.titleFontFace, 'major'),
      axis.titleRotation,
      axis.titleVerticalMode,
      axis.titleManualLayout,
      chartRect,
      effectiveLinkedLabelBox(
        chart,
        axis.titleStyle ? { style: axis.titleStyle } : undefined,
        chart.chartStyleRoles?.axisTitle,
        rawLinkedChartStyleRole(chart, 'axisTitle'),
        true,
      ),
      ptToPx,
    );
  }
}


/** Extra height that authored breaks add to the secondary category label band. */
export function secondaryCategoryLabelExtraH(
  categories: readonly string[],
  axis: SecondaryValueAxis,
  chart: ChartModel,
  fontPx: number,
  categoriesNumeric?: boolean,
): number {
  if (axis.tickLabelPos === 'none') return 0;
  const labelSkip = Math.max(1, Math.floor(axis.tickLabelSkip ?? 1));
  const labels: string[] = [];
  const labelAt = secondaryCategoryTickLabeler(chart, axis, categories, categoriesNumeric);
  for (let index = 0; index < categories.length; index += labelSkip) {
    labels.push(labelAt(index).text);
  }
  return authoredExtraLinesHeight(labels, axisLabelLineHeightPx(fontPx));
}


function secondaryAxisTitleExtentPx(
  ctx: CanvasRenderingContext2D, chart: ChartModel, sec: SecondaryValueAxis, chartW: number, ptToPx: number,
): number {
  return axisTitleExtentPx(ctx, chart, {
    text: sec.title, sizeHpt: sec.titleFontSizeHpt, face: sec.titleFontFace, bold: sec.titleFontBold,
    italic: sec.titleFontItalic, rotation: sec.titleRotation, verticalMode: sec.titleVerticalMode,
  }, 'right', chartW, ptToPx);
}

/** Space of a secondary value axis beside an automatic plot. */
export interface SecondaryAxisSpace {
  /** Width of the widest label and what it needs besides, 0 without labels. */
  textW: number;
  gapW: number;
  /** Extent of the title of a classic chart, and the complete width it takes. */
  title: number;
  titleW: number;
  /** Height that authored breaks add to the label with the most lines. */
  extraLinesH: number;
}

/** Measured with the font of the axis; `labels` is empty where it shows none. */
export function secondaryAxisSpace(
  ctx: CanvasRenderingContext2D, chart: ChartModel, sec: SecondaryValueAxis | null | undefined,
  labels: readonly string[], fontPx: number, chartW: number, ptToPx: number,
): SecondaryAxisSpace {
  if (!sec) return { textW: 0, gapW: 0, title: 0, titleW: 0, extraLinesH: 0 };
  const box = axisLabelBox(ctx, chart, sec);
  const gap = tickLabelGapPx(box, fontPx, 'beside', ptToPx, CHARTEX_LABEL_GAP_PX);
  const titlePx = axisTitleFontPx(sec.titleFontSizeHpt, ptToPx);
  const title = box ? secondaryAxisTitleExtentPx(ctx, chart, sec, chartW, ptToPx) : 0;
  return {
    textW: Math.max(0, ...tickLabelWidthsPx(ctx, chart, sec, fontPx, labels)),
    gapW: labels.length === 0 ? 0 : box ? tickLabelBandPx(gap, 0, ptToPx) : gap + 4,
    extraLinesH: authoredExtraLinesHeight(labels, axisLabelLineHeightPx(fontPx)),
    title,
    titleW: !sec.title ? 0 : box ? axisTitleBandPx(title, ptToPx) : titlePx + 8 + axisTitleBreakThicknessPx(
      sec.title, titlePx, 'right', sec.titleRotation, sec.titleVerticalMode,
    ),
  };
}
