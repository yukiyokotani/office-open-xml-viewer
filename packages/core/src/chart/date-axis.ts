import { excelSerialToUtcDate, utcDateToExcelSerial } from '../excel-date.js';
import { MAX_AXIS_TICKS } from './axis-scale.js';

export type ChartDateTimeUnit = 'days' | 'months' | 'years';

export interface DateCategoryAxisPlan {
  /** The major interval, unless the file has one. */
  automatic: { unit: ChartDateTimeUnit; step: number } | null;
  positions: number[];
  /** See {@link dateOrder}. */
  order: readonly number[] | undefined;
  /** Base units from the first date, which is 1, as the periods of trendlines count. */
  units: number[];
  /** Serial of the day that opens such a unit, in proportion between two of them:
   * the x value that trendlines are fitted against. */
  unitSerial: (unit: number) => number;
  /** Position of such an x value, also between and beyond the dates. */
  unitFraction: (unit: number) => number;
  categoryBandFractions: number[];
  /** `labelFraction` is the centre of the base unit the tick opens; Office
   * centres the label there while the tick mark stays on the boundary. */
  majorTicks: Array<{ serial: number; fraction: number; labelFraction: number }>;
  /** The major ticks that carry a label. */
  labelTicks: Array<{ serial: number; labelFraction: number }>;
  /** Where the base unit of a serial starts: the point on it without
   * `crossBetween`. Within the axis. */
  startFraction: (serial: number) => number;
  minorTicks: Array<{ serial: number; fraction: number }>;
}

export interface DateCategoryAxisOptions {
  categories: readonly string[];
  date1904?: boolean;
  baseTimeUnit?: string | null;
  majorTimeUnit?: string | null;
  majorUnit?: number | null;
  minorTimeUnit?: string | null;
  minorUnit?: number | null;
  explicitMin?: number | null;
  explicitMax?: number | null;
  /** Base units that trendlines add before and after the dates. An authored
   * bound of the axis wins (PowerPoint control export for the maximum). */
  unitsBefore?: number;
  unitsAfter?: number;
  crossBetween?: boolean;
  reversed?: boolean;
  /** Axis share one label needs. Enables the automatic major interval. */
  minLabelFraction?: number | null;
  /** Labels of an authored interval that lack this room are left out in even
   * steps; their ticks stay. */
  thinLabels?: boolean;
  /** Units of the automatic interval, else major ticks, from label to label. */
  tickLabelSkip?: number | null;
}

function timeUnit(value: string | null | undefined): ChartDateTimeUnit | null {
  return value === 'days' || value === 'months' || value === 'years' ? value : null;
}

function addUnits(date: Date, count: number, unit: ChartDateTimeUnit): Date {
  if (unit === 'days') return new Date(date.getTime() + count * 86_400_000);
  const result = new Date(date.getTime());
  if (unit === 'months') result.setUTCMonth(result.getUTCMonth() + count);
  else result.setUTCFullYear(result.getUTCFullYear() + count);
  // Jan 31 plus one month is the last day of February, not March 3.
  if (result.getUTCDate() !== date.getUTCDate()) result.setUTCDate(0);
  return result;
}

function unitCoordinate(date: Date, unit: ChartDateTimeUnit): number {
  switch (unit) {
    case 'years': return date.getUTCFullYear();
    case 'months': return date.getUTCFullYear() * 12 + date.getUTCMonth();
    case 'days': return Math.floor(date.getTime() / 86_400_000);
  }
}

/** The day that opens the unit of a {@link unitCoordinate}. */
function unitStart(coordinate: number, unit: ChartDateTimeUnit): Date {
  switch (unit) {
    case 'years': return new Date(Date.UTC(coordinate, 0, 1));
    case 'months': return new Date(Date.UTC(Math.floor(coordinate / 12), coordinate % 12, 1));
    case 'days': return new Date(coordinate * 86_400_000);
  }
}

const UNIT_DAYS: Record<ChartDateTimeUnit, number> = { days: 1, months: 28, years: 365 };

/** Without `c:baseTimeUnit` Office takes years from a least gap of 365 days up,
 * months from 28 days up, else days, even where two dates then share a month or
 * a year (Word, PowerPoint and Excel control exports of date-base-r1). */
function derivedBaseUnit(serials: readonly number[]): ChartDateTimeUnit {
  const days = [...new Set(serials.map(Math.floor))].sort((a, b) => a - b);
  if (days.length < 2) return 'days';
  const gap = days.reduce(
    (least, day, index) => index ? Math.min(least, day - days[index - 1]) : least, Infinity,
  );
  return (['years', 'months'] as const).find(unit => gap >= UNIT_DAYS[unit]) ?? 'days';
}

/** Up to twelve days that carry labels, evenly from the first to the last. Dates
 * in months or years are labelled with the day that opens their unit. */
export function dateAxisLabelRange(
  categories: readonly string[], baseTimeUnit?: string | null, explicitMin?: number | null, explicitMax?: number | null, date1904 = false,
): number[] | null {
  const serials = categories.map(Number);
  if (serials.length === 0 || !serials.every(Number.isFinite)) return null;
  const unit = timeUnit(baseTimeUnit) ?? derivedBaseUnit(serials);
  const low = Math.floor(explicitMin ?? serials.reduce((a, b) => Math.min(a, b)));
  const days = Math.max(0, Math.floor(explicitMax ?? serials.reduce((a, b) => Math.max(a, b))) - low);
  const steps = Math.min(11, days);
  return Array.from({ length: steps + 1 }, (_, index) => utcDateToExcelSerial(
    unitStart(unitCoordinate(excelSerialToUtcDate(low + Math.round(index * days / Math.max(1, steps)), date1904), unit), unit), date1904,
  ));
}

/** The automatic interval for labels that need `minUnits` base units each.
 * Month and year data take any whole count. Daily data step by 1, 2 or 7 days,
 * 1 or 2 months, then years. The limits between them lie, in the Excel exports
 * of date-intervals-r1, between 3.6 and 4.3 days and between 1.3 and 1.8 months. */
function automaticInterval(
  unit: ChartDateTimeUnit,
  minUnits: number,
): { unit: ChartDateTimeUnit; step: number } {
  const whole = (units: number): number => Math.max(1, Math.ceil(units - 1e-9));
  if (unit !== 'days') return { unit, step: whole(minUnits) };
  if (minUnits <= 4) return { unit, step: minUnits <= 2 ? whole(minUnits) : 7 };
  const months = minUnits / 30.4;
  return months <= 1.5 ? { unit: 'months', step: whole(months) } : { unit: 'years', step: whole(months / 12) };
}

/** The indices of the dates from the first to the last, `undefined` where the
 * file has them in that order. Lines, areas and moving averages join the points
 * of a date axis so. Points in one month keep the order of their days, those on
 * one day the order of their times, those of one time the order of the file
 * (Word, PowerPoint and Excel control exports of date-order-r1, for the times
 * Excel ones of final-charts-r1). With a text among them there is no date axis, and no order. */
export function dateOrder(categories: readonly string[]): number[] | undefined {
  const serials = categories.map(Number);
  if (!serials.every(Number.isFinite)
    || !serials.some((serial, index) => serial < serials[index - 1])) return undefined;
  return serials.map((_, index) => index).sort((a, b) => serials[a] - serials[b]);
}

/**
 * Plan a classic DrawingML `<c:dateAx>` from its authored serial categories.
 * CT_DateAx supplies a `baseTimeUnit`: values within one base calendar unit
 * occupy the same category slot (for example January 1 and January 31 share
 * the January slot when the base unit is months). Major/minor ticks advance on
 * UTC calendar dates rather than on elapsed-day fractions, counted from the
 * base unit of the first date or of the authored minimum: months from the 17th
 * stand on the 17th of each month (PowerPoint and Excel control exports
 * chart-2332-dates2; inferred for minor units).
 *
 * OOXML does not define the automatic major interval. It is planned from
 * `minLabelFraction`; an omitted minor unit adds no ticks, as in PowerPoint.
 */
export function planDateCategoryAxis(
  options: DateCategoryAxisOptions,
): DateCategoryAxisPlan | null {
  const serials = options.categories.map(value => Number(value));
  if (serials.length === 0 || serials.some(value => !Number.isFinite(value))) return null;

  const date1904 = options.date1904 === true;
  const baseUnit = timeUnit(options.baseTimeUnit)
    ?? derivedBaseUnit(serials);
  // Major units finer than the base unit would stack their labels on one
  // category slot, so the base unit is the finest major unit.
  const authoredMajorUnit = timeUnit(options.majorTimeUnit) ?? baseUnit;
  const majorIsFiner = UNIT_DAYS[authoredMajorUnit] < UNIT_DAYS[baseUnit];
  const majorUnit = majorIsFiner ? baseUnit : authoredMajorUnit;
  const minorUnit = timeUnit(options.minorTimeUnit) ?? baseUnit;
  const authoredStep = (
    value: number | null | undefined,
    unit: ChartDateTimeUnit,
  ): number | null => {
    if (value == null || !(value > 0) || !Number.isFinite(value)) return null;
    // MS-OE376 §§2.1.1514 and 2.1.1522 set a minimum interval of one
    // for date axes. Excel's Windows and Mac exports use daily ticks for
    // an authored half-day major interval on a day-based axis.
    if (value < 1) return 1;
    if (unit === 'days') return value;
    // ST_AxisUnit permits positive doubles, but neither ECMA-376 nor MS-OE376
    // defines fractional calendar-month/year arithmetic. Preserve integral
    // authored calendar units; a fractional major one becomes automatic.
    // PowerPoint's own labels stop matching their ticks there.
    return Number.isInteger(value) ? value : null;
  };
  const majorStep = majorIsFiner ? null : authoredStep(options.majorUnit, majorUnit);
  const minorStep = authoredStep(options.minorUnit, minorUnit);

  const coordinate = (serial: number): number =>
    unitCoordinate(excelSerialToUtcDate(serial, date1904), baseUnit);
  const coordinates = new Array<number>(serials.length);
  let dataMin = Infinity;
  let dataMax = -Infinity;
  let serialMin = Infinity;
  let serialMax = -Infinity;
  for (let index = 0; index < serials.length; index++) {
    const serial = serials[index];
    const value = coordinate(serial);
    coordinates[index] = value;
    dataMin = Math.min(dataMin, value);
    dataMax = Math.max(dataMax, value);
    serialMin = Math.min(serialMin, serial);
    serialMax = Math.max(serialMax, serial);
  }
  const authoredMin = options.explicitMin;
  const authoredMax = options.explicitMax;
  const authoredMinCoordinate = authoredMin != null && Number.isFinite(authoredMin)
    ? coordinate(authoredMin)
    : null;
  const authoredMaxCoordinate = authoredMax != null && Number.isFinite(authoredMax)
    ? coordinate(authoredMax)
    : null;
  // A broken period adds at most as many units as Office's calendar has (years
  // 1900 to 9999), so that dates and ticks beyond the axis stay valid.
  const wholeUnits = (units = 0): number => Math.min(units, Math.floor(2_958_465 / UNIT_DAYS[baseUnit]));
  const unitsBefore = wholeUnits(options.unitsBefore);
  const unitsAfter = wholeUnits(options.unitsAfter);
  const crossBetween = options.crossBetween !== false;
  // A date axis groups values into base-unit buckets. With `crossBetween`, the
  // authored scaling bounds and calendar ticks address bucket boundaries while
  // the category mark is painted at the bucket centre. This distinction is
  // observable when an authored minimum equals the first visible category: a
  // column starts inside the plot instead of being centred on the value axis.
  let domainMin = authoredMinCoordinate ?? dataMin - unitsBefore;
  let domainMax = (authoredMaxCoordinate ?? dataMax + unitsAfter) + (crossBetween ? 1 : 0);
  if (!(domainMax > domainMin)) {
    domainMin -= 0.5;
    domainMax += 0.5;
  }
  const range = domainMax - domainMin;
  const rawAxisFraction = (serial: number): number => (coordinate(serial) - domainMin) / range;
  const axisFraction = options.reversed
    ? (serial: number): number => 1 - rawAxisFraction(serial)
    : rawAxisFraction;
  const coordinateFraction = (value: number): number => {
    const fraction = (value + (crossBetween ? 0.5 : 0) - domainMin) / range;
    return options.reversed ? 1 - fraction : fraction;
  };
  const categoryFraction = (serial: number): number => coordinateFraction(coordinate(serial));

  const positions = serials.map(categoryFraction);
  const categoryBandFractions = serials.map(() => 1 / range);

  const beyond = (serial: number, units: number): number => units === 0 ? serial
    : utcDateToExcelSerial(addUnits(excelSerialToUtcDate(serial, date1904), units, baseUnit), date1904);
  const tickMinSerial = authoredMin != null && Number.isFinite(authoredMin)
    ? authoredMin
    : beyond(serialMin, -unitsBefore);
  const tickMaxSerial = authoredMax != null && Number.isFinite(authoredMax)
    ? authoredMax
    : beyond(serialMax, unitsAfter);
  // Compared in base units, so data from mid-January still opens the January
  // bucket of a month-based axis, and data at 08:00 the bucket of its day.
  // Only an authored minimum excludes the day it cuts.
  const firstCoordinate = authoredMinCoordinate != null && baseUnit === 'days'
    ? coordinate(Math.ceil(tickMinSerial))
    : coordinate(tickMinSerial);
  const lastCoordinate = coordinate(tickMaxSerial);
  const planTicks = (
    unit: ChartDateTimeUnit,
    step: number | null,
  ): DateCategoryAxisPlan['majorTicks'] => {
    if (step == null) return [];
    const origin = unitStart(coordinate(tickMinSerial), baseUnit);
    let index = 0;
    let tickDate = origin;
    let tickSerial = utcDateToExcelSerial(tickDate, date1904);
    for (let count = 0; coordinate(tickSerial) < firstCoordinate && count < MAX_AXIS_TICKS; count++) {
      const nextDate = addUnits(origin, ++index * step, unit);
      const nextSerial = utcDateToExcelSerial(nextDate, date1904);
      if (!(nextSerial > tickSerial)) return [];
      tickDate = nextDate;
      tickSerial = nextSerial;
    }
    if (coordinate(tickSerial) < firstCoordinate) return [];
    const ticks: DateCategoryAxisPlan['majorTicks'] = [];
    while (coordinate(tickSerial) <= lastCoordinate) {
      // An authored interval remains authored: when it exceeds the shared
      // tick-layer ceiling, omit the whole layer instead of painting a prefix
      // or inventing a coarser interval.
      if (ticks.length === MAX_AXIS_TICKS) return [];
      ticks.push({
        serial: tickSerial,
        fraction: axisFraction(tickSerial),
        labelFraction: categoryFraction(tickSerial),
      });
      const nextDate = addUnits(origin, ++index * step, unit);
      const nextSerial = utcDateToExcelSerial(nextDate, date1904);
      if (!(nextSerial > tickSerial)) break;
      tickDate = nextDate;
      tickSerial = nextSerial;
    }
    return ticks;
  };
  const minLabelFraction = options.minLabelFraction;
  const automatic = majorStep == null && minLabelFraction != null && minLabelFraction > 0
    ? automaticInterval(majorUnit, minLabelFraction * range * UNIT_DAYS[baseUnit] / UNIT_DAYS[majorUnit])
    : null;
  const skip = options.tickLabelSkip;
  let majorTicks = automatic ? planTicks(automatic.unit, skip ?? automatic.step) : planTicks(majorUnit, majorStep);
  if (automatic && skip != null) {
    // Library policy: a skip with more ticks than the ceiling is ignored.
    if (majorTicks.length > 0) automatic.step = skip;
    else majorTicks = planTicks(automatic.unit, automatic.step);
  }
  const spacing = majorTicks.reduce((least, tick, index) => index
    ? Math.min(least, Math.abs(tick.fraction - majorTicks[index - 1].fraction)) : least, Infinity);
  const labelStep = !automatic && skip != null ? skip : options.thinLabels && minLabelFraction != null && spacing > 0
    ? Math.max(1, Math.ceil(minLabelFraction / spacing - 1e-9)) : 1;
  const majorCoordinates = new Set(majorTicks.map(tick => coordinate(tick.serial)));
  const minorTicks = minorStep == null
    ? []
    : planTicks(minorUnit, minorStep)
      .filter(tick => !majorCoordinates.has(coordinate(tick.serial)));

  return {
    automatic,
    positions,
    order: dateOrder(options.categories),
    units: coordinates.map(value => value - dataMin + 1),
    unitSerial: unit => {
      const whole = Math.floor(unit);
      const serial = (at: number): number => utcDateToExcelSerial(unitStart(dataMin + at - 1, baseUnit), date1904);
      const start = serial(whole);
      return whole === unit ? start : start + (unit - whole) * (serial(whole + 1) - start);
    },
    unitFraction: unit => coordinateFraction(dataMin + unit - 1),
    categoryBandFractions, majorTicks, minorTicks,
    labelTicks: labelStep === 1 ? majorTicks : majorTicks.filter((_, index) => index % labelStep === 0),
    startFraction: serial => Math.min(1, Math.max(0, axisFraction(serial))),
  };
}
