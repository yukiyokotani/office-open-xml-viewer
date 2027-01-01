// Excel-style "nice" value-axis scaling. Pure math (no canvas), extracted so it
// can be unit-tested and reused independently of the chart renderer.

export interface FiniteDataExtent {
  min: number;
  max: number;
}

/**
 * Bounded-stack finite min/max reduction for chart caches and public models.
 * Avoids `Math.min(...values)` / `Math.max(...values)`, whose argument expansion
 * can throw for otherwise valid large OOXML caches.
 */
export function finiteDataExtent(
  values: Iterable<number | null | undefined>,
  fallback: FiniteDataExtent = { min: 0, max: 1 },
): FiniteDataExtent {
  let min = Number.POSITIVE_INFINITY;
  let max = Number.NEGATIVE_INFINITY;
  for (const value of values) {
    if (value == null || !Number.isFinite(value)) continue;
    if (value < min) min = value;
    if (value > max) max = value;
  }
  return Number.isFinite(min) && Number.isFinite(max) ? { min, max } : fallback;
}

/** A round major-unit step that yields roughly `targetSteps` gridlines across
 *  `range` (1 / 2 / 5 × 10ⁿ — Excel's default ladder). */
export function niceStep(range: number, targetSteps = 5): number {
  if (range === 0) return 1;
  const raw = range / targetSteps;
  const mag = Math.pow(10, Math.floor(Math.log10(raw)));
  const normed = raw / mag;
  const nice = normed < 1.5 ? 1 : normed < 3.5 ? 2 : normed < 7.5 ? 5 : 10;
  return nice * mag;
}

/**
 * The first step of the 1/2/5 ladder from `unit` on that leaves a line of tick
 * label text for each interval of a vertical axis and 12 pt, or the first one
 * that is not smaller than the range. (Word on charts 30 to 72 pt high: 95 to
 * 103 gives 80, 100, 120, and 1 to 3 gives 0, 5.)
 *
 * `fixed` bounds stay where they are, with a last interval that may be shorter
 * and still counts; others move out to the unit.
 *
 * ECMA-376 leaves an omitted `<c:majorUnit>` (§21.2.2.103) to the application.
 * Measured in PDFs of Word for Windows: 465 of 472 automatic axes, 13 to 398 pt
 * long with labels of 8 to 28 pt in eight fonts, follow this rule, and so do
 * percent-stacked axes and axes with authored bounds. Five of the other seven
 * are low plots above a category axis title, where Word leaves one step more.
 * PowerPoint and Excel choose the same units in the 35 charts compared. In three
 * PowerPoint charts 134 pt high, with values on both sides of zero and category
 * labels at `low` or `high`, the unit is one step finer.
 *
 * On a horizontal axis each interval takes 4.19 times the text size, in a room that
 * does not depend on the labels of the other axis or on an authored place of the
 * plot ({@link HorizontalTickLabels.roomPt}). It also holds the widest label, on the
 * axis as drawn. Fitted to 240 different bar, scatter and bubble charts in PDFs of
 * Word, PowerPoint and Excel for Windows, with text of 6 to 24 pt; it gives the unit
 * of 231 of them. Office takes the next finer unit in five of the others and the next
 * coarser in three. In the last one, 120 pt wide with values up to 3,000,000, Word
 * ends the axis at 4,000,000.
 */
function unitWithLabelRoom(
  unit: number, lo: number, hi: number, axisLenPt: number | undefined,
  labels: number | HorizontalTickLabels, fixed = false, fromMax = false,
): number {
  const room = typeof labels === 'number' ? axisLenPt : labels.roomPt;
  if (room == null || !isFinite(room)) return unit;
  const intervalsOf = (step: number): number => (
    fixed
      ? Math.ceil(spanQuotient(lo, hi, step) - 1e-9)
      : Math.ceil(hi / step - 1e-9) - Math.floor(lo / step + 1e-9)
  );
  const lacksRoom = (step: number): boolean => {
    const intervals = intervalsOf(step);
    if (typeof labels === 'number') return intervals * labels + 12 > room;
    const first = !fixed ? Math.floor(lo / step + 1e-9) * step : fromMax ? hi - intervals * step : lo;
    const width = labels.widthPt(indexedTicks(first, first + intervals * step, step, 'skip'));
    return intervals * 4.19 * labels.fontPt > room || intervals * width > (axisLenPt ?? room);
  };
  while (unit < hi - lo && lacksRoom(unit)) {
    const next = ceilingNiceStep(unit * 1.5);
    if (!(next > unit)) break;
    unit = next;
  }
  return unit;
}

/** Tick labels of a horizontal axis: their text size and the width of the widest
 * label of some ticks. */
export interface HorizontalTickLabels {
  fontPt: number;
  /** The width of the chart without its margins, its legend at a side and the
   * titles of the vertical axes. */
  roomPt: number;
  widthPt: (values: readonly number[]) => number;
}

/**
 * Automatic percent-stacked major unit in percentage-point data space.
 * OOXML does not define the omitted unit.  The 48-case boundary corpus found
 * two stable density classes:
 *
 * - horizontal value axes: five positive intervals, or four signed intervals;
 * - vertical value axes: ten intervals, or the compact density below 120pt.
 *
 * With labels, both take ten intervals or as many as {@link unitWithLabelRoom}
 * allows.
 *
 * The result stays on the shared 1/2/5 ceiling ladder. Authored majorUnit is
 * resolved by the caller and always wins over this compatibility default.
 */
export function automaticPercentMajorUnit(
  min: number,
  max: number,
  orientation: 'vertical' | 'horizontal',
  axisLenPt?: number,
  labelLinePt?: number | HorizontalTickLabels,
): number {
  const lo = Number.isFinite(min) ? min : 0;
  const hi = Number.isFinite(max) ? max : 100;
  const span = hi > lo ? hi - lo : 100;
  if (labelLinePt && hi > lo) {
    const unit = unitWithLabelRoom(ceilingNiceStep(span / 10), lo, hi, axisLenPt, labelLinePt);
    // The full stacks of both signs are 200 long. A longer range holds other values,
    // e.g. those of a group on a deleted axis: 0% to 8000% by 1000% in Word.
    return span > 200 ? unit : Math.min(100, unit);
  }
  const signed = lo < 0 && hi > 0;
  const compact = orientation === 'horizontal'
    || axisLenPt == null
    || !Number.isFinite(axisLenPt)
    || axisLenPt < 120;
  const intervals = compact ? (signed ? 4 : 5) : 10;
  return ceilingNiceStep(hi > lo ? spanQuotient(lo, hi, intervals) : span / intervals);
}

/** Automatic major unit for classic Surface value bands.
 *
 * OOXML leaves an omitted major unit application-defined. The Surface
 * boundary corpus (ordinary/tall, compact, scaled and 90-degree contour
 * views) isolates the Office choice to the chart-frame projection of the
 * value direction: one interval per roughly 28pt, with a five-interval
 * compact/edge-on floor. This is intentionally measured before title/legend
 * reserves; using the final plot rect coarsens the verified ordinary S1/S4
 * boundaries. The result remains on the shared ceiling 1/2/5 ladder and an
 * authored majorUnit still wins at the caller.
 */
export function automaticSurfaceMajorUnit(
  min: number,
  max: number,
  projectedValueAxisLenPt?: number,
): number {
  const lo = Number.isFinite(min) ? min : 0;
  const hi = Number.isFinite(max) ? max : 1;
  const span = hi > lo ? hi - lo : 1;
  const intervals = projectedValueAxisLenPt != null
    && Number.isFinite(projectedValueAxisLenPt)
    && projectedValueAxisLenPt > 0
    ? Math.max(5, Math.round(projectedValueAxisLenPt / 28))
    : 5;
  return ceilingNiceStep(span / intervals);
}

/** Hard allocation/paint bound for each numeric-axis tick layer. */
export const MAX_AXIS_TICKS = 512;

export interface LinearValueAxisOptions {
  dataMin: number;
  dataMax: number;
  explicitMin?: number | null;
  explicitMax?: number | null;
  axisLenPt?: number;
  /** Physical direction of the numeric axis. Omitted keeps the legacy policy. */
  axisOrientation?: 'vertical' | 'horizontal';
  /** Height of one line of tick labels on a vertical axis with labels, or the
   *  labels of a horizontal one. */
  labelLinePt?: number | HorizontalTickLabels;
  /** Share of the range of the values that an axis which does not reach zero
   *  goes beyond them toward zero. By default both ends take `outerPadding`. */
  offsetPadding?: number;
  /** Share of the range that an automatic axis goes beyond the values
   *  elsewhere; 5 % by default. */
  outerPadding?: number;
  /** An automatic end does not follow an authored other end. For the axes whose
   *  Office rule is not measured (ChartEx, surface and 3-D charts). */
  independentEnds?: boolean;
  majorUnit?: number | null;
  minorUnit?: number | null;
  /** Minor positions are needed by either minor ticks or minor gridlines. */
  needMinor?: boolean;
}

export interface LinearValueAxisPlan {
  min: number;
  max: number;
  majorUnit: number;
  minorUnit: number | null;
  majorTicks: number[];
  minorTicks: number[];
}

/** Smallest 1/2/5 × 10ⁿ step at least as large as `raw`. */
export function ceilingNiceStep(raw: number): number {
  if (!(raw > 0) || !isFinite(raw)) return 1;
  const exponent = Math.floor(Math.log10(raw));
  const magnitude = Math.pow(10, exponent);
  if (!(magnitude > 0) || !isFinite(magnitude)) return raw;
  const normalized = raw / magnitude;
  const factor = normalized <= 1
    ? 1
    : normalized <= 2 ? 2 : normalized <= 5 ? 5 : 10;
  return Math.min(Number.MAX_VALUE, factor * magnitude);
}

function finiteBound(value: number | null | undefined): number | null {
  return value != null && isFinite(value) ? value : null;
}

function positiveUnit(value: number | null | undefined): number | null {
  return value != null && isFinite(value) && value > 0 ? value : null;
}

/** Compute `(max - min) / divisor` without first materializing an overflowing
 * span. Dividing the endpoints before subtraction keeps opposite-sign finite
 * bounds usable all the way through Number.MAX_VALUE. */
function spanQuotient(min: number, max: number, divisor: number): number {
  const directSpan = max - min;
  const quotient = isFinite(directSpan)
    ? directSpan / divisor
    : max / divisor - min / divisor;
  if (quotient > 0 && isFinite(quotient)) return quotient;
  // A positive subnormal span may underflow when divided. The smallest
  // representable positive step is the only meaningful density input; using a
  // huge fallback would invert the scale (unit much larger than its range).
  if (directSpan > 0 && isFinite(directSpan)) return Number.MIN_VALUE;
  return Number.MAX_VALUE;
}

function tickCount(min: number, max: number, unit: number): number {
  if (!isFinite(min) || !isFinite(max) || !(max >= min) || !(unit > 0) || !isFinite(unit)) return 0;
  const span = max - min;
  const intervals = isFinite(span) ? span / unit : max / unit - min / unit;
  if (!isFinite(intervals) || intervals > Number.MAX_SAFE_INTEGER) return Number.POSITIVE_INFINITY;
  return Math.max(1, Math.floor(intervals + 1e-9) + 1);
}

/**
 * Generate axis positions from integer indices. The count is checked before
 * allocation; explicit hostile units are either truncated (major) or skipped
 * (minor) instead of creating an unbounded render loop.
 */
function indexedTicks(
  min: number,
  max: number,
  unit: number,
  overflow: 'truncate' | 'skip',
  excludeMajorUnit?: number,
): number[] {
  const expected = tickCount(min, max, unit);
  if (expected === 0 || (expected > MAX_AXIS_TICKS && overflow === 'skip')) return [];
  const count = Math.min(expected, MAX_AXIS_TICKS);
  const values: number[] = [];
  const span = max - min;
  const epsilon = Math.max(
    Math.abs(unit),
    isFinite(span) ? Math.abs(span) : Math.max(Math.abs(min), Math.abs(max)),
  ) * 1e-9;
  let previousValue = Number.NEGATIVE_INFINITY;
  for (let index = 0; index < count; index++) {
    const offset = index * unit;
    let value = min + offset;
    // On an opposite-sign near-limit axis, `index * unit` can overflow even
    // though the final translated tick is finite. Retry only that exceptional
    // path in unit coordinates; ordinary values retain their exact old math.
    if (!isFinite(offset) || !isFinite(value) || (index > 0 && !(value > previousValue))) {
      value = (min / unit + index) * unit;
    }
    if (!isFinite(value) || value > max + epsilon) break;
    if (index > 0 && !(value > previousValue)) break;
    previousValue = value;
    if (excludeMajorUnit != null) {
      if (value >= max - epsilon) break;
      const delta = value - min;
      const multiple = isFinite(delta)
        ? delta / excludeMajorUnit
        : value / excludeMajorUnit - min / excludeMajorUnit;
      if (isFinite(multiple) && Math.abs(multiple - Math.round(multiple)) <= 1e-8) continue;
    }
    values.push(value);
  }
  return values;
}

/**
 * Shared, bounded compatibility planner for an automatic linear value axis.
 * OOXML defines authored bounds/units but deliberately leaves omitted values
 * to the consuming application; this compact policy supplies those defaults.
 */
export function planLinearValueAxis(options: LinearValueAxisOptions): LinearValueAxisPlan {
  let dataMin = isFinite(options.dataMin) ? options.dataMin : 0;
  let dataMax = isFinite(options.dataMax) ? options.dataMax : 1;
  if (dataMin > dataMax) [dataMin, dataMax] = [dataMax, dataMin];

  const explicitMin = finiteBound(options.explicitMin);
  const explicitMax = finiteBound(options.explicitMax);
  // One authored end, measured in PDFs of Word for Windows (47 charts): it
  // first cuts the values. Where nothing is left, the axis is as long as the
  // distance of this end from zero, or 1. The unit and the ticks count from it.
  const oneEnd = !options.independentEnds && (explicitMin == null) !== (explicitMax == null);
  let outside = false;
  if (oneEnd) {
    const end = (explicitMin ?? explicitMax) as number;
    const cut = explicitMin != null ? Math.max : Math.min;
    dataMin = cut(dataMin, end);
    dataMax = cut(dataMax, end);
    outside = dataMin === end && dataMax === end;
    if (outside && explicitMin != null) dataMax = Math.min(Number.MAX_VALUE, end + (Math.abs(end) || 1));
    else if (outside) dataMin = Math.max(-Number.MAX_VALUE, end - (Math.abs(end) || 1));
  }

  let autoMin: number;
  let autoMax: number;
  let autoMajor: number;
  if (dataMin === 0 && dataMax === 0 && !oneEnd) {
    autoMin = 0;
    autoMax = 1;
    autoMajor = 0.1;
  } else {
    // A non-zero point range expands toward zero before applying the ordinary
    // symmetric padding policy.
    if (dataMin === dataMax) {
      dataMin = Math.min(0, dataMin);
      dataMax = Math.max(0, dataMax);
    }
    const anchorPositiveAtZero = dataMin >= 0
      && (dataMin === 0 || dataMax > 1.2 * dataMin);
    const anchorNegativeAtZero = dataMax <= 0
      && (dataMax === 0 || Math.abs(dataMin) > 1.2 * Math.abs(dataMax));
    // An authored end between zero and the values takes the place of zero:
    // from 50, values up to 96 end at 100, not at 110 (Word, 9 charts).
    const paddedMin = anchorPositiveAtZero ? Math.max(0, oneEnd && explicitMin || 0) : dataMin;
    const paddedMax = anchorNegativeAtZero ? Math.min(0, oneEnd && explicitMax || 0) : dataMax;
    const span = paddedMax - paddedMin;
    const share = options.outerPadding ?? 0.05;
    const padding = isFinite(span)
      ? span * share
      : paddedMax * share - paddedMin * share;
    let lo = anchorPositiveAtZero ? 0 : dataMin - padding;
    let hi = anchorNegativeAtZero ? 0 : dataMax + padding;
    if (options.offsetPadding != null && isFinite(span) && lo !== 0 && hi !== 0 && dataMin * dataMax > 0) {
      // The other end takes its share of the range that this makes.
      const toZero = span * options.offsetPadding;
      const outer = (span + toZero) * share;
      lo = dataMin - (dataMin > 0 ? toZero : outer);
      hi = dataMax + (dataMin > 0 ? outer : toZero);
    }
    // Observed Office rule (not in ECMA-376 §21.2.2.107/108/160): the strict
    // 1.2 zero-pin boundary, the 1/2/5 ladder and the 5 % padding come from
    // an Office corpus of 6,354 fully automatic finite linear value axes
    // (#1236 / #1246). In that corpus, 24 outputs for tiny offsets were
    // unstable and are deliberately not emulated; the tiny-offset test checks
    // bounded finite ticks, not an Office match.
    // The 1.2 boundary is intentionally strict: equality remains offset.
    // Once an endpoint is zero-anchored, padding is computed from that same
    // effective span. This keeps identical automatic axes family-invariant
    // and sign-mirrored instead of retaining the pre-anchor offset range.
    // The broad automatic-axis corpus (6,354 finite line-axis cases) selected
    // the 1/2/5 ladder from roughly ten intervals.  Using the plot length here
    // made ordinary vertical charts collapse to only three or four labelled
    // intervals (for example 0..600 by 200 instead of 0..600 by 100).  Physical
    // size matters for low charts, below, and for the separately observed
    // explicit-bounds rule; the fully automatic compact policy is otherwise one
    // shared ten-interval rule across chart families.
    if (outside) [lo, hi] = [dataMin, dataMax];
    const from = explicitMin ?? lo;
    const to = explicitMax ?? hi;
    // Without labels to fit, the unit of the padded range also holds beside an
    // authored end.
    const tenth = spanQuotient(from, to, 10);
    autoMajor = ceilingNiceStep(
      oneEnd && options.labelLinePt ? tenth
        : Math.max(hi / 10 - lo / 10, oneEnd ? tenth * (outside ? 1 + share : 1) : 0),
    );
    if (options.labelLinePt && positiveUnit(options.majorUnit) == null && to > from) {
      autoMajor = unitWithLabelRoom(
        ceilingNiceStep(tenth), from, to, options.axisLenPt, options.labelLinePt, oneEnd, explicitMin == null,
      );
    }
    // The tolerance keeps an end that is a multiple of the unit but for the
    // rounding of the padding: 0.95 - 0.5 * 0.02 is 0.94, not 0.935.
    autoMin = Math.floor(lo / autoMajor + 1e-9) * autoMajor;
    autoMax = Math.ceil(hi / autoMajor - 1e-9) * autoMajor + 0; // no negative zero
    if (oneEnd) {
      const unit = positiveUnit(options.majorUnit) ?? autoMajor;
      const length = Math.ceil(spanQuotient(from, to, unit) - 1e-9) * unit;
      autoMin = explicitMin ?? to - length;
      autoMax = explicitMax ?? from + length;
      if (Math.abs(autoMin) < unit * 1e-9) autoMin = 0;
    }
    // Large offsets can erase sub-ULP padding/rounding. Keep a finite range
    // containing the data without inventing special offset heuristics.
    if (!isFinite(autoMin) || !isFinite(autoMax) || !(autoMax > autoMin)) {
      autoMin = Math.min(dataMin, 0);
      autoMax = Math.max(dataMax, autoMin + autoMajor);
    }
  }

  const authoredMajor = positiveUnit(options.majorUnit);
  // When only a major unit is authored, Excel keeps automatic bounds aligned
  // to that unit.  The previous coarser automatic unit happened to mask this
  // rule for common values; make it explicit now that auto density is finer.
  const min = explicitMin ?? (authoredMajor == null || oneEnd
    ? autoMin
    : Math.floor(autoMin / authoredMajor) * authoredMajor);
  const max = explicitMax ?? (authoredMajor == null || oneEnd
    ? autoMax
    : Math.ceil(autoMax / authoredMajor) * authoredMajor);
  let automaticMajor = autoMajor;
  // OOXML defines authored min/max and majorUnit, but not the unit chosen when
  // both bounds are present and majorUnit is omitted. A bounded corpus across
  // column, stacked-column, line, area, scatter-Y, and combo axes found that
  // axes choose from the authored span, not the interior data range. The
  // vertical fit below matched all 231 measured vertical rows; it remains for
  // axes that do not give their labels. Horizontal axes without labels form a
  // second density class: a ceiling-ladder step at roughly one interval per 38pt
  // matched all 66 measured bar/scatter-X rows, including the 1600 boundary and
  // the compact-chart controls. Keeping both observations here avoids
  // family-local axis paths.
  if (
    authoredMajor == null
    && explicitMin != null
    && explicitMax != null
    && explicitMax > explicitMin
  ) {
    if (options.axisOrientation && options.labelLinePt) {
      automaticMajor = unitWithLabelRoom(
        ceilingNiceStep(spanQuotient(explicitMin, explicitMax, 10)),
        explicitMin, explicitMax, options.axisLenPt, options.labelLinePt, true,
      );
    } else if (options.axisOrientation === 'horizontal') {
      const axisTarget = options.axisLenPt != null
        && isFinite(options.axisLenPt)
        && options.axisLenPt > 0
        ? Math.max(5, Math.round(options.axisLenPt / 38))
        : 8;
      automaticMajor = ceilingNiceStep(
        spanQuotient(explicitMin, explicitMax, axisTarget),
      );
    } else if (options.axisOrientation === 'vertical') {
      const axisTarget = options.axisLenPt != null
        && isFinite(options.axisLenPt)
        && options.axisLenPt > 0
        ? Math.max(5, Math.round(options.axisLenPt / 28))
        : 7;
      automaticMajor = Math.max(
        ceilingNiceStep(spanQuotient(explicitMin, explicitMax, 10)),
        Math.min(
          Number.MAX_VALUE,
          niceStep(spanQuotient(explicitMin, explicitMax, axisTarget), 1),
        ),
      );
    }
  }
  let majorUnit = authoredMajor ?? automaticMajor;
  // An automatic unit may be coarsened to keep explicit wide bounds safe.
  if (authoredMajor == null && tickCount(min, max, majorUnit) > MAX_AXIS_TICKS) {
    majorUnit = ceilingNiceStep(max / (MAX_AXIS_TICKS - 1) - min / (MAX_AXIS_TICKS - 1));
  }
  const authoredMinor = positiveUnit(options.minorUnit);
  // A fully automatic minor plan must cover the entire axis. Since each major
  // interval contains five minor intervals, coarsen the automatic major unit
  // up front instead of returning only the first MAX_AXIS_TICKS positions.
  if (options.needMinor && authoredMajor == null && authoredMinor == null) {
    const maxMajorIntervals = Math.floor((MAX_AXIS_TICKS - 1) / 5);
    if (tickCount(min, max, majorUnit / 5) > MAX_AXIS_TICKS) {
      majorUnit = ceilingNiceStep(max / maxMajorIntervals - min / maxMajorIntervals);
    }
  }
  const automaticMinor = majorUnit / 5;
  const minorUnit = options.needMinor
    ? (authoredMinor ?? (automaticMinor > 0 && isFinite(automaticMinor) ? automaticMinor : majorUnit))
    : null;

  const majorTicks = indexedTicks(min, max, majorUnit, authoredMajor == null ? 'skip' : 'truncate');
  const minorTicks = minorUnit == null
    ? []
    : indexedTicks(min, max, minorUnit, 'skip', majorUnit);
  return { min, max, majorUnit, minorUnit, majorTicks, minorTicks };
}

export function valueAxisScale(
  dataMin: number, dataMax: number,
  explicitMin?: number | null, explicitMax?: number | null,
  axisLenPt?: number,
  majorUnit?: number | null,
): { min: number; max: number; step: number } {
  const plan = planLinearValueAxis({
    dataMin, dataMax, explicitMin, explicitMax, axisLenPt, majorUnit,
  });
  return { min: plan.min, max: plan.max, step: plan.majorUnit };
}

/** Options for {@link axisFraction}: a logarithmic base and/or a reversed
 *  (`maxMin`) orientation. Both default off, in which case the fraction is the
 *  plain linear `(v - min) / (max - min)` — byte-identical to the renderers'
 *  historical inline math. */
export interface AxisFractionOpts {
  /** `<c:scaling><c:logBase val>` (ECMA-376 §21.2.2.98). When set (>= 2) the
   *  value maps in log space. min/max must be positive. */
  logBase?: number | null;
  /** `<c:scaling><c:orientation val="maxMin">` — reverse the axis. */
  reversed?: boolean;
}

/** Map a value to its 0..1 position along an axis spanning `min`..`max`.
 *
 *  This is the single shared primitive the per-chart-type renderers build their
 *  `toY` / `valX` closures on: a caller does `py0 + ph - axisFraction(v, min,
 *  max) * ph`. With no options it returns exactly `(v - min) / (max - min)`, so
 *  a linear, normally-oriented axis is byte-stable. A log base maps in log space
 *  (gridlines fall on powers of the base); `reversed` flips the fraction for a
 *  `maxMin` orientation. A degenerate zero range yields 0 (no NaN/∞). */
export function axisFraction(
  v: number, min: number, max: number, opts?: AxisFractionOpts,
): number {
  let frac: number;
  const logBase = opts?.logBase;
  if (logBase != null && isFinite(logBase) && logBase >= 2 && min > 0 && max > 0) {
    const lo = Math.log(min);
    const hi = Math.log(max);
    const denom = hi - lo;
    frac = denom === 0 ? 0 : (Math.log(Math.max(v, Number.MIN_VALUE)) - lo) / denom;
  } else {
    const denom = max - min;
    if (denom === 0) {
      frac = 0;
    } else if (Number.isFinite(denom) && Number.isFinite(v - min)) {
      // Keep the ordinary path byte-stable for normal chart ranges.
      frac = (v - min) / denom;
    } else {
      // Finite opposite-sign bounds can overflow both subtractions even
      // though their mathematical ratio is representable. Normalize before
      // subtracting so no renderer receives Infinity/Infinity → NaN.
      const scale = Math.max(Math.abs(v), Math.abs(min), Math.abs(max));
      const scaledDenom = max / scale - min / scale;
      frac = scaledDenom === 0 ? 0 : (v / scale - min / scale) / scaledDenom;
    }
  }
  return opts?.reversed ? 1 - frac : frac;
}

/** Logarithmic value-axis bounds + gridline decades. Snaps `dataMin` down and
 *  `dataMax` up to whole powers of `base` (Excel's log-axis behavior) and lists
 *  every power-of-base gridline in `[min, max]`. An automatic range always
 *  contains 1 (base^0), above and below the data alike: PowerPoint control
 *  exports with line, column, area and scatter charts and with base 2 and 10.
 *  Explicit `<c:scaling><c:min / max>` override the snapped bounds; the other
 *  end then keeps the automatic rule, at least up to the next power beyond the
 *  explicit one (control exports). A non-positive `dataMin` (log undefined at
 *  <= 0) floors to the base's lowest decade at or below the smallest positive
 *  datum, defaulting to `base^0 = 1` when there is none. */
export function logAxisScale(
  dataMin: number, dataMax: number, base: number,
  explicitMin?: number | null, explicitMax?: number | null,
): { min: number; max: number; lines: number[] } {
  const b = isFinite(base) && base >= 2 ? base : 10;
  const logB = (x: number): number => Math.log(x) / Math.log(b);
  const posMax = dataMax > 0 ? dataMax : 1;
  // Floor the min to a decade; clamp a non-positive min up to the smallest
  // decade that is still <= the positive max.
  const rawMin = dataMin > 0 ? dataMin : posMax;
  let minExp = Math.min(0, Math.floor(logB(rawMin)));
  let maxExp = Math.max(0, minExp + 1, Math.ceil(logB(posMax)));
  if (explicitMin != null && explicitMin > 0) maxExp = Math.max(maxExp, Math.floor(logB(explicitMin) + 1e-9) + 1);
  if (explicitMax != null && explicitMax > 0) minExp = Math.min(minExp, Math.ceil(logB(explicitMax) - 1e-9) - 1);
  const finitePow = (exponent: number): number => {
    const value = Math.pow(b, exponent);
    if (value === 0) return Number.MIN_VALUE;
    return isFinite(value) ? value : Number.MAX_VALUE;
  };
  const min = explicitMin != null ? explicitMin : finitePow(minExp);
  const max = explicitMax != null ? explicitMax : finitePow(maxExp);
  const lines: number[] = [];
  const startExp = Math.ceil(logB(min) - 1e-9);
  const endExp = Math.floor(logB(max) + 1e-9);
  if (!isFinite(startExp) || !isFinite(endExp) || endExp < startExp) return { min, max, lines };
  const expected = endExp - startExp + 1;
  const stride = Math.max(1, Math.ceil((expected - 1) / (MAX_AXIS_TICKS - 1)));
  const count = Math.min(MAX_AXIS_TICKS, Math.floor((expected - 1) / stride) + 1);
  for (let index = 0; index < count; index++) {
    const value = finitePow(startExp + index * stride);
    if (value >= min && value <= max && (lines.length === 0 || value > lines[lines.length - 1])) {
      lines.push(value);
    }
  }
  const endValue = finitePow(endExp);
  if (lines.length < MAX_AXIS_TICKS && endValue >= min && endValue <= max
    && endValue > (lines[lines.length - 1] ?? 0)) lines.push(endValue);
  return { min, max, lines };
}

export interface NumericValueAxisOptions extends LinearValueAxisOptions {
  /** `<c:scaling><c:logBase>`; omission keeps the linear planner. */
  logBase?: number | null;
  /** `<c:scaling><c:orientation val="maxMin">`. */
  reversed?: boolean;
}

export interface NumericValueAxisPlan extends LinearValueAxisPlan {
  /** Shared value→axis fraction for linear/logarithmic and normal/reversed axes. */
  fraction: (value: number) => number;
}

/** Shared numeric-axis entry point used by primary, secondary and scatter X/Y
 * axes. It keeps the bounded linear planner and logarithmic decade planner
 * behind one model contract so a chart family cannot silently drop log/reverse. */
export function planNumericValueAxis(options: NumericValueAxisOptions): NumericValueAxisPlan {
  const logBase = options.logBase;
  if (logBase != null && Number.isFinite(logBase) && logBase >= 2) {
    const { min, max, lines } = logAxisScale(
      options.dataMin,
      options.dataMax,
      logBase,
      finiteBound(options.explicitMin),
      finiteBound(options.explicitMax),
    );
    return {
      min,
      max,
      majorUnit: lines.length > 1 ? lines[1] - lines[0] : max - min,
      minorUnit: null,
      majorTicks: lines,
      minorTicks: [],
      fraction: value => axisFraction(value, min, max, {
        logBase,
        reversed: options.reversed,
      }),
    };
  }
  const linear = planLinearValueAxis(options);
  return {
    ...linear,
    fraction: value => axisFraction(value, linear.min, linear.max, {
      reversed: options.reversed,
    }),
  };
}

/** A fitted trendline as a list of `(x, y)` points in DATA space (x = the
 *  point's category index / x-value, y = the fitted value). The renderer maps
 *  these through the chart's category→pixel and value→pixel transforms. Empty
 *  when the type is unsupported or there is too little data to fit. */
export interface TrendlinePoints { xs: number[]; ys: number[] }

/** Least-squares coefficients and coefficient of determination for a linear
 * trendline. This is kept separate from the sampled line points because
 * `<c:dispEq>` / `<c:dispRSqr>` expose the fitted values as chart text. */
export interface LinearTrendlineStats {
  slope: number;
  intercept: number;
  /** NaN for values that are all alike: Office shows #N/A. */
  rSquared: number;
}

export function linearTrendlineStats(
  xs: readonly number[],
  ys: readonly number[],
  forcedIntercept?: number | null,
): LinearTrendlineStats | null {
  const n = Math.min(xs.length, ys.length);
  if (n < 2) return null;
  let sx = 0, sy = 0, sxx = 0, sxy = 0;
  for (let i = 0; i < n; i++) {
    sx += xs[i]; sy += ys[i]; sxx += xs[i] * xs[i]; sxy += xs[i] * ys[i];
  }
  let slope: number;
  let intercept: number;
  if (forcedIntercept != null && isFinite(forcedIntercept)) {
    slope = sxx === 0 ? 0 : (sxy - forcedIntercept * sx) / sxx;
    intercept = forcedIntercept;
  } else {
    // Centred, so that years or dates leave no rounding of their own size.
    const meanX = sx / n;
    const meanY = sy / n;
    let spread = 0, shared = 0, reach = 0, size = 0;
    for (let i = 0; i < n; i++) {
      const dx = xs[i] - meanX;
      spread += dx * dx;
      shared += dx * (ys[i] - meanY);
      reach = Math.max(reach, Math.abs(dx));
      size = Math.max(size, Math.abs(ys[i]));
    }
    slope = spread === 0 ? 0 : shared / spread;
    // The label would show a slope that is only rounding, as 5E-17.
    if (Math.abs(slope) * reach <= size * 1e-12) slope = 0;
    intercept = meanY - slope * meanX;
  }
  // Office measures a line forced through 0 against 0, not the mean (control
  // chart-2332-trendlabels). For another intercept it gives the squared
  // correlation of the values with the line, that of the free line (chart-review).
  if (forcedIntercept && isFinite(forcedIntercept)) {
    return { slope, intercept, rSquared: linearTrendlineStats(xs, ys)!.rSquared };
  }
  const mean = forcedIntercept === 0 ? 0 : sy / n;
  const alike = ys.every(y => y === ys[0]);
  let residual = 0;
  let total = 0;
  for (let i = 0; i < n; i++) {
    const error = ys[i] - (slope * xs[i] + intercept);
    residual += error * error;
    const centered = ys[i] - mean;
    total += centered * centered;
  }
  const rSquared = alike ? Number.NaN : 1 - residual / total;
  return { slope, intercept, rSquared };
}

/** A nonlinear trendline: `y = b·e^(a·x)`, `y = a·ln(x) + b`, `y = b·x^a` with
 * the coefficients [b, a], or a polynomial with one coefficient per power. */
export interface TrendlineCurve {
  coefficients: number[];
  /** NaN for values that are all alike, as for a line, and for a curve that comes
   * out flat. */
  rSquared: number;
  evaluate: (x: number) => number;
  minX: number;
  maxX: number;
}

/** Fit an exponential, logarithmic, power or polynomial trendline. R² is the
 * squared correlation of the values with the curve, also for the types that are
 * fitted in logarithms. A forced `intercept` applies to exponentials and
 * polynomials. An exponential has no fit beside a value of zero (all from the
 * PowerPoint control chart-2332-trend3; inferred for powers and negative
 * values). Points without a logarithm of x are omitted. Polynomials of order 2
 * to 6 use a scaled Vandermonde matrix, centred without a forced intercept,
 * solved by modified Gram-Schmidt rather than unstable normal equations. */
export function fitTrendlineCurve(
  xs: readonly number[], ys: readonly number[], type: string, order?: number | null, intercept?: number | null,
): TrendlineCurve | null {
  const transformed: Array<{ x: number; y: number }> = [];
  for (let index = 0; index < Math.min(xs.length, ys.length); index++) {
    const x = xs[index];
    const y = ys[index];
    if (!Number.isFinite(x) || !Number.isFinite(y)) continue;
    if ((type === 'log' || type === 'power') && x <= 0) continue;
    if ((type === 'exp' || type === 'power') && y <= 0) return null;
    transformed.push({ x, y });
  }
  if (transformed.length < 2) return null;

  let minX = Number.POSITIVE_INFINITY;
  let maxX = Number.NEGATIVE_INFINITY;
  for (const point of transformed) {
    minX = Math.min(minX, point.x);
    maxX = Math.max(maxX, point.x);
  }
  if (!Number.isFinite(minX) || !Number.isFinite(maxX) || maxX <= minX) return null;
  const withFit = (coefficients: number[], evaluate: (x: number) => number): TrendlineCurve => {
    const mean = (value: (point: { x: number; y: number }) => number): number =>
      transformed.reduce((sum, point) => sum + value(point) / transformed.length, 0);
    const meanY = mean(point => point.y);
    const meanFit = mean(point => evaluate(point.x));
    const shared = mean(point => (point.y - meanY) * (evaluate(point.x) - meanFit));
    const spread = mean(point => (point.y - meanY) ** 2) * mean(point => (evaluate(point.x) - meanFit) ** 2);
    const alike = transformed.every(point => point.y === transformed[0].y);
    return { coefficients, evaluate, minX, maxX, rSquared: alike ? Number.NaN : shared ** 2 / spread };
  };
  const forced = intercept != null && Number.isFinite(intercept) ? intercept : null;

  if (type === 'exp' || type === 'log' || type === 'power') {
    const stats = linearTrendlineStats(
      transformed.map(point => type === 'exp' ? point.x : Math.log(point.x)),
      transformed.map(point => type === 'log' ? point.y : Math.log(point.y)),
      type === 'exp' && forced != null ? Math.log(forced) : null,
    );
    if (!stats || ![stats.slope, stats.intercept].every(Number.isFinite)) return null;
    const { slope } = stats;
    const constant = type === 'log' ? stats.intercept : Math.exp(stats.intercept);
    // In the exponent, where the constant underflows beside dates.
    return withFit([constant, slope], type === 'log' ? x => slope * Math.log(x) + constant
      : x => Math.exp(slope * (type === 'exp' ? x : Math.log(x)) + stats.intercept));
  }

  if (type === 'poly') {
    // A forced intercept leaves out the constant column, so x is not centred.
    const first = forced == null ? 0 : 1;
    const distinct = new Set(transformed.map(point => point.x));
    if (first) distinct.delete(0);
    const degree = Math.min(6, distinct.size - 1 + first, Math.max(2, Math.round(order ?? 2)));
    if (degree < 2) return null;
    // Halved addition avoids overflow for large opposite-sign endpoints.
    const center = first ? 0 : minX / 2 + maxX / 2;
    const scale = Math.max(Math.abs(minX - center), Math.abs(maxX - center));
    if (!Number.isFinite(center) || !Number.isFinite(scale) || scale <= 0) {
      return null;
    }
    const rowCount = transformed.length;
    const columnCount = degree + 1 - first;
    const columns: number[][] = Array.from({ length: columnCount }, () => Array(rowCount).fill(0));
    for (let row = 0; row < rowCount; row++) {
      const z = (transformed[row].x - center) / scale;
      let power = first ? z : 1;
      for (let column = 0; column < columnCount; column++) {
        columns[column][row] = power;
        power *= z;
      }
    }
    const orthonormal: number[][] = [];
    const upper: number[][] = Array.from(
      { length: columnCount },
      () => Array(columnCount).fill(0),
    );
    const projectedY = Array(columnCount).fill(0);
    for (let column = 0; column < columnCount; column++) {
      const vector = columns[column].slice();
      // The second pass removes what rounding left: the columns of a forced
      // intercept are not centred and nearly parallel for years or dates.
      for (let pass = 0; pass < column * 2; pass++) {
        const prior = pass % column;
        let projection = 0;
        for (let row = 0; row < rowCount; row++) projection += orthonormal[prior][row] * vector[row];
        upper[prior][column] += projection;
        for (let row = 0; row < rowCount; row++) vector[row] -= projection * orthonormal[prior][row];
      }
      let magnitudeSquared = 0;
      for (const value of vector) magnitudeSquared += value * value;
      const magnitude = Math.sqrt(magnitudeSquared);
      if (!Number.isFinite(magnitude) || magnitude <= Number.EPSILON * Math.sqrt(rowCount)) {
        return null;
      }
      upper[column][column] = magnitude;
      const normalized = vector.map(value => value / magnitude);
      orthonormal.push(normalized);
      let projection = 0;
      for (let row = 0; row < rowCount; row++) projection += normalized[row] * (transformed[row].y - (forced ?? 0));
      if (!Number.isFinite(projection)) return null;
      projectedY[column] = projection;
    }
    const coefficients: number[] = Array(columnCount).fill(0);
    for (let row = columnCount - 1; row >= 0; row--) {
      let remainder = projectedY[row];
      for (let column = row + 1; column < columnCount; column++) {
        remainder -= upper[row][column] * coefficients[column];
      }
      coefficients[row] = remainder / upper[row][row];
      if (!Number.isFinite(coefficients[row])) return null;
    }
    if (first) coefficients.unshift(forced!);
    const evaluate = (x: number): number => {
      const z = (x - center) / scale;
      let value = coefficients[degree];
      for (let index = degree - 1; index >= 0; index--) value = value * z + coefficients[index];
      return value;
    };
    // The same Horner scheme on polynomials in x gives the authored powers.
    let powers = [coefficients[degree]];
    for (let index = degree - 1; index >= 0; index--) {
      powers = [0, ...powers].map((value, power) =>
        (value - center * (powers[power] ?? 0)) / scale + (power === 0 ? coefficients[index] : 0));
    }
    return withFit(powers, evaluate);
  }
  return null;
}

/** Fit a trendline to `(xs, ys)` data points (nulls already filtered by the
 *  caller). Implements every ECMA-376 `ST_TrendlineType` (§21.2.3.50):
 *   - `linear` — ordinary least-squares `y = m·x + b` (honors a forced
 *     `intercept`), sampled at both ends (a straight line).
 *   - `exp`, `log`, `power` and `poly` — see {@link fitTrendlineCurve}, sampled
 *     as a bounded 65-point curve.
 *   - `movingAvg` — the trailing average of the previous `period` points
 *     (default 2), producing a point from index `period-1` onward.
 * Any non-finite fit or sample
 * fails closed instead of sending invalid geometry to Canvas. */
export function fitTrendline(
  xs: number[], ys: number[], type: string,
  opts?: {
    period?: number | null;
    order?: number | null;
    intercept?: number | null;
    forward?: number | null;
    backward?: number | null;
    /** The x values that the line spans before its periods; the points otherwise. */
    range?: readonly [number, number];
    /** The x value that the line is fitted against, where it differs. */
    equationX?: (x: number) => number;
  },
): TrendlinePoints {
  const n = Math.min(xs.length, ys.length);
  if (n < 2) return { xs: [], ys: [] };
  const equationX = opts?.equationX ?? (x => x);
  const fittedXs = opts?.equationX ? xs.map(equationX) : xs;
  if (type === 'linear') {
    const stats = linearTrendlineStats(fittedXs, ys, opts?.intercept);
    if (!stats) return { xs: [], ys: [] };
    const [first, last] = opts?.range ?? [xs[0], xs[n - 1]];
    const ends = [first - (opts?.backward ?? 0), last + (opts?.forward ?? 0)];
    return { xs: ends, ys: ends.map(x => stats.slope * equationX(x) + stats.intercept) };
  }
  if (type === 'movingAvg') {
    const period = Math.max(2, Math.round(opts?.period ?? 2));
    if (n < period) return { xs: [], ys: [] };
    const ox: number[] = []; const oy: number[] = [];
    let sum = 0;
    for (let index = 0; index < period; index++) sum += ys[index];
    for (let i = period - 1; i < n; i++) {
      ox.push(xs[i]); oy.push(sum / period);
      const next = i + 1;
      if (next < n) sum += ys[next] - ys[next - period];
    }
    return { xs: ox, ys: oy };
  }

  const curve = fitTrendlineCurve(fittedXs, ys, type, opts?.order, opts?.intercept);
  if (!curve) return { xs: [], ys: [] };
  const [rangeMin, rangeMax] = opts?.range ?? [curve.minX, curve.maxX];
  const backward = Number.isFinite(opts?.backward) ? Math.max(0, opts?.backward ?? 0) : 0;
  const forward = Number.isFinite(opts?.forward) ? Math.max(0, opts?.forward ?? 0) : 0;
  let sampleMin = rangeMin - backward;
  const sampleMax = rangeMax + forward;
  if (!opts?.equationX && (type === 'log' || type === 'power')) sampleMin = Math.max(Number.MIN_VALUE, sampleMin);
  if (!Number.isFinite(sampleMin) || !Number.isFinite(sampleMax) || sampleMax <= sampleMin) {
    return { xs: [], ys: [] };
  }

  const sample = (evaluate: (x: number) => number): TrendlinePoints => {
    const sampledXs: number[] = [];
    const sampledYs: number[] = [];
    for (let index = 0; index <= 64; index++) {
      const fraction = index / 64;
      const x = sampleMin * (1 - fraction) + sampleMax * fraction;
      const y = evaluate(equationX(x));
      if (!Number.isFinite(x) || !Number.isFinite(y)) return { xs: [], ys: [] };
      sampledXs.push(x);
      sampledYs.push(y);
    }
    return { xs: sampledXs, ys: sampledYs };
  };

  return sample(curve.evaluate);
}
