import { excelSerialToUtcDate, isExcelDisplayDateSerial, utcDateToExcelSerial } from '@silurus/ooxml-core';
import {
  type EvalCtx, type EvalScalar, type EvalValue, extendedNumber, filled, formulaError, FormulaErrorValue, FormulaFailure,
  type FormulaFunction, numberOf, operand, singleCellValue, toNum, toStr,
} from './formula-values.js';

// Calendar functions of the conditional-formatting formula evaluator beyond
// those of formula.ts (ECMA-376 Part 1 §18.17.7).

/** A date argument as a whole serial number of the workbook's date system. */
function day(v: EvalValue, ctx: EvalCtx): number {
  const serial = Math.floor(extendedNumber(v));
  if (!isExcelDisplayDateSerial(serial, ctx.date1904)) throw new FormulaFailure('error', '#NUM!');
  return serial;
}

/** Days since a Monday before the first serial number. Weekdays follow the
 *  serial numbers, as in WEEKDAY. */
const mondays = (serial: number, ctx: EvalCtx) => serial + (ctx.date1904 ? 4 : 5);

/** The working days of a week, counted from Monday. */
const WEEKDAYS = [0, 1, 2, 3, 4];

/** Those that a weekend argument of an `.INTL` function leaves (Microsoft's
 *  NETWORKDAYS.INTL page): a number, or seven digits from Monday on of which a 1
 *  is a day off. */
function workingDays(v: EvalValue | undefined): number[] {
  const weekend = v === undefined ? 1 : operand(singleCellValue(v)) ?? 1;
  let off: (d: number) => boolean;
  if (typeof weekend === 'string') {
    if (!/^[01]{7}$/u.test(weekend)) throw new FormulaFailure('error', '#VALUE!');
    off = (d) => weekend[d] === '1';
  } else {
    const n = Math.trunc(Number(weekend));
    if (!(n > 0 && n < 8) && !(n > 10 && n < 18)) throw new FormulaFailure('error', '#NUM!');
    // 1 is Saturday and Sunday, 2 the days after; 11 is Sunday alone.
    off = (d) => (n < 8 ? d === (n + 5) % 7 || d === (n + 4) % 7 : d === (n + 2) % 7);
  }
  return [0, 1, 2, 3, 4, 5, 6].filter((d) => !off(d));
}

/** The distinct holidays that fall on a working day, in ascending order. */
function holidays(v: EvalValue | undefined, working: number[], ctx: EvalCtx): number[] {
  const days = new Set<number>();
  for (const x of v === undefined ? [] : filled(v)) {
    if (x instanceof FormulaErrorValue) throw new FormulaFailure('error', x.code);
    if (x === null) continue;
    // Text that Excel may read as a date is left to it, and so is a negative
    // number, for which the documented errors differ by function.
    if (typeof x !== 'number' || x < 0) throw new FormulaFailure('unsupported');
    if (working.includes(mondays(Math.floor(x), ctx) % 7)) days.add(Math.floor(x));
  }
  return [...days].sort((a, b) => a - b);
}

/** How many working days there are before a day. */
function workingDaysBefore(serial: number, working: number[], ctx: EvalCtx): number {
  const days = mondays(serial, ctx);
  return Math.floor(days / 7) * working.length + working.filter((d) => d < days % 7).length;
}

/** NETWORKDAYS (§18.17.7.226): working days from start to end, inclusive
 *  ([MS-OI29500]), negative when the end comes first. */
function networkDays([start, end, off]: EvalValue[], ctx: EvalCtx, working = WEEKDAYS): number {
  const a = day(start!, ctx);
  const b = day(end!, ctx);
  const [from, to] = a <= b ? [a, b] : [b, a];
  const count = workingDaysBefore(to + 1, working, ctx) - workingDaysBefore(from, working, ctx)
    - holidays(off, working, ctx).filter((h) => h >= from && h <= to).length;
  return a <= b ? count : -count;
}

/** WORKDAY (§18.17.7.347): the date `days` working days after the start. */
function workday([from, count, off]: EvalValue[], ctx: EvalCtx, working = WEEKDAYS) {
  const start = day(from!, ctx);
  const days = Math.trunc(extendedNumber(count!));
  const free = holidays(off, working, ctx);
  if (!working.length) return formulaError('#VALUE!');
  if (!days) return start;
  const move = (serial: number, n: number) => {
    const index = n > 0 ? workingDaysBefore(serial + 1, working, ctx) + n - 1 : workingDaysBefore(serial, working, ctx) + n;
    const weeks = Math.floor(index / working.length);
    return weeks * 7 + working[index - weeks * working.length]! - mondays(0, ctx);
  };
  let end = move(start, days);
  for (const h of days > 0 ? free : free.reverse()) {
    if (days > 0 ? h > start && h <= end : h < start && h >= end) end = move(end, Math.sign(days));
  }
  return isExcelDisplayDateSerial(end, ctx.date1904) ? end : formulaError('#NUM!');
}

function januaryFirst(serial: number, ctx: EvalCtx): number {
  const year = excelSerialToUtcDate(serial, ctx.date1904).getUTCFullYear();
  return Math.floor(utcDateToExcelSerial(new Date(Date.UTC(year, 0, 1)), ctx.date1904));
}

/** WEEKNUM (§18.17.7.345): week 1 contains January 1, or with type 21 the
 *  first Thursday of the year (ISO 8601). */
function weekNumber(args: EvalValue[], ctx: EvalCtx) {
  const serial = day(args[0]!, ctx);
  // The week of the 1900 system's day 0 is not established.
  if (!ctx.date1904 && serial < 7) throw new FormulaFailure('unsupported');
  const type = args.length > 1 ? Math.trunc(extendedNumber(args[1]!)) : 1;
  if (type === 21) {
    const thursday = serial - mondays(serial, ctx) % 7 + 3;
    return Math.floor((thursday - januaryFirst(thursday, ctx)) / 7) + 1;
  }
  // Days from Monday to the first day of the week.
  const first = type === 1 ? 6 : type === 2 ? 0 : type > 10 && type < 18 ? type - 11 : -1;
  if (first < 0) return formulaError('#NUM!');
  const january = januaryFirst(serial, ctx);
  return Math.floor((serial - january + (mondays(january, ctx) + 7 - first) % 7) / 7) + 1;
}

/** HOUR, MINUTE or SECOND (§18.17.7.144) of a time to the second. */
const clock = (unit: number, size: number): FormulaFunction => [1, 1, 0, ([v], ctx) => {
  // A text that is no number may still be a time.
  const serial = typeof operand(v!) === 'string' && typeof numberOf(operand(v!)) !== 'number' ? dateOrTime(v!, ctx, true) : toNum(v!);
  if (typeof serial !== 'number') return serial;
  return serial < 0 ? formulaError('#NUM!') : Math.floor(Math.round((serial % 1) * 86_400) / unit) % size;
}];

/** DATEDIF (Microsoft's function page): whole years, months or days from start
 * to end, or months without the years. Microsoft warns of its result for `MD`,
 * and does not say which year `YD` counts in. */
function dateDifference([from, to, unit]: EvalValue[], ctx: EvalCtx): EvalScalar {
  const [a, b] = [day(from!, ctx), day(to!, ctx)];
  if (a > b) return formulaError('#NUM!');
  const code = toStr(unit!).toUpperCase();
  if (code === 'D') return b - a;
  if (!/^(Y|M|YM)$/u.test(code)) {
    if (/^[MY]D$/u.test(code)) throw new FormulaFailure('unsupported');
    return formulaError('#NUM!');
  }
  // Before March 1900 the calendar of Excel has another day.
  if (!ctx.date1904 && a < 61) throw new FormulaFailure('unsupported');
  const [x, y] = [a, b].map((serial) => excelSerialToUtcDate(serial, ctx.date1904)) as [Date, Date];
  const months = (y.getUTCFullYear() - x.getUTCFullYear()) * 12 + y.getUTCMonth() - x.getUTCMonth() - Number(y.getUTCDate() < x.getUTCDate());
  return code === 'M' ? months : code === 'Y' ? Math.floor(months / 12) : months % 12;
}

/** YEARFRAC (§18.17.7.352) for the bases whose year has a fixed length. The
 *  actual/actual basis, and February's end in the 30/360 ones, are left out:
 *  the documentation does not say how Excel counts them. */
function yearFraction(args: EvalValue[], ctx: EvalCtx): EvalScalar {
  const [a, b] = [day(args[0]!, ctx), day(args[1]!, ctx)].sort((x, y) => x - y) as [number, number];
  const basis = args.length > 2 ? Math.trunc(toNum(args[2]!)) : 0;
  if (basis < 0 || basis > 4) return formulaError('#NUM!');
  if (basis === 2 || basis === 3) return (b - a) / (basis === 2 ? 360 : 365);
  const ends = [a, b].map((serial) => excelSerialToUtcDate(serial, ctx.date1904));
  const [[y1, m1, d1], [y2, m2, d2]] = ends.map((d) => [d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate()]) as [number, number, number][] as [[number, number, number], [number, number, number]];
  if (basis === 1 || (!ctx.date1904 && a < 61) || ends.some((d) => d.getUTCMonth() === 1 && d.getUTCDate() >= 28)) throw new FormulaFailure('unsupported');
  const from = Math.min(d1, 30);
  return ((y2 - y1) * 360 + (m2 - m1) * 30 + (basis || from === 30 ? Math.min(d2, 30) : d2) - from) / 360;
}

/** TIME (§18.17.7.323): the part of a day. */
function time(args: EvalValue[]): EvalScalar {
  const [hours, minutes, seconds] = args.map((v) => Math.trunc(toNum(v))) as [number, number, number];
  const total = hours * 3600 + minutes * 60 + seconds;
  return total < 0 || Math.max(hours, minutes, seconds) > 32_767 ? formulaError('#NUM!') : total % 86_400 / 86_400;
}

/** The number of a date or time written in a way that no locale reads
 * differently: year first, and hours first. Another spelling with digits is left to
 * Excel. */
function dateOrTime(v: EvalValue, { date1904 }: EvalCtx, time: boolean): EvalScalar {
  const s = operand(v);
  if (typeof s !== 'string') return formulaError('#VALUE!');
  const m = /^ *(?:(\d{4})([-/])(\d{1,2})\2(\d{1,2}))?(?:(?:^| +)(\d{1,2}):(\d{2})(?::(\d{2}))?(?: +([AP])M)?)? *$/iu.exec(s);
  if (!m || (!m[1] && !m[5])) {
    if (/\d/u.test(s)) throw new FormulaFailure('unsupported');
    return formulaError('#VALUE!');
  }
  const [year, month, day, hour, minute, second] = [m[1], m[3], m[4], m[5], m[6], m[7]].map((part) => Number(part ?? 0)) as [number, number, number, number, number, number];
  if (minute > 59 || second > 59 || hour > 23 || (m[8] && (hour < 1 || hour > 12))) throw new FormulaFailure('unsupported');
  if (time) return ((m[8] ? hour % 12 + (/p/iu.test(m[8]) ? 12 : 0) : hour) * 3600 + minute * 60 + second) / 86_400;
  if (!m[1]) return 0;
  const date = new Date(Date.UTC(year, month - 1, day));
  if (date.getUTCMonth() !== month - 1 || date.getUTCDate() !== day || year < (date1904 ? 1904 : 1900)) return formulaError('#VALUE!');
  return Math.floor(utcDateToExcelSerial(date, date1904));
}

export const DATE_FUNCTIONS: Readonly<Record<string, FormulaFunction>> = {
  NETWORKDAYS: [2, 3, -1, (args, ctx) => networkDays(args, ctx)],
  WORKDAY: [2, 3, -1, (args, ctx) => workday(args, ctx)],
  WEEKNUM: [1, 2, -1, weekNumber],
  ISOWEEKNUM: [1, 1, 0, ([v], ctx) => weekNumber([v!, 21], ctx)],
  'NETWORKDAYS.INTL': [2, 4, 15, ([start, end, weekend, off], ctx) => networkDays([start!, end!, off!], ctx, workingDays(weekend))],
  'WORKDAY.INTL': [2, 4, 15, ([start, days, weekend, off], ctx) => workday([start!, days!, off!], ctx, workingDays(weekend))],
  HOUR: clock(3600, 24), MINUTE: clock(60, 60), SECOND: clock(1, 60), TIME: [3, 3, 0, time],
  DATEVALUE: [1, 1, 0, ([v], ctx) => dateOrTime(v!, ctx, false)],
  TIMEVALUE: [1, 1, 0, ([v], ctx) => dateOrTime(v!, ctx, true)],
  DAYS: [2, 2, 0, ([end, start], ctx) => day(end!, ctx) - day(start!, ctx)],
  DATEDIF: [3, 3, 0, dateDifference],
  YEARFRAC: [2, 3, 0, yearFraction],
};
