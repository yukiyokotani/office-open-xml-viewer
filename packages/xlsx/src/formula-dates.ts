import { excelSerialToUtcDate, isExcelDisplayDateSerial, utcDateToExcelSerial } from '@silurus/ooxml-core';
import {
  earlyDate, type EvalCtx, type EvalScalar, type EvalValue, extendedNumber, filled, formulaError, FormulaErrorValue, FormulaFailure,
  type FormulaFunction, momentOf, operand, toNum, toStr,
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

/** The distinct holidays that fall on a weekday, in ascending order. */
function holidays(v: EvalValue | undefined, ctx: EvalCtx): number[] {
  const days = new Set<number>();
  for (const x of v === undefined ? [] : filled(v)) {
    if (x instanceof FormulaErrorValue) throw new FormulaFailure('error', x.code);
    if (x === null) continue;
    // Text that Excel may read as a date is left to it.
    if (typeof x !== 'number') throw new FormulaFailure('unsupported');
    if (mondays(Math.floor(x), ctx) % 7 < 5) days.add(Math.floor(x));
  }
  return [...days].sort((a, b) => a - b);
}

/** NETWORKDAYS (§18.17.7.226): working days from start to end, inclusive
 *  ([MS-OI29500]), negative when the end comes first. */
function networkDays(args: EvalValue[], ctx: EvalCtx): number {
  const a = day(args[0]!, ctx);
  const b = day(args[1]!, ctx);
  const [from, to] = a <= b ? [a, b] : [b, a];
  const weekdaysBefore = (serial: number) => {
    const days = mondays(serial, ctx);
    return Math.floor(days / 7) * 5 + Math.min(days % 7, 5);
  };
  const count = weekdaysBefore(to + 1) - weekdaysBefore(from)
    - holidays(args[2], ctx).filter((h) => h >= from && h <= to).length;
  return a <= b ? count : -count;
}

/** WORKDAY (§18.17.7.347): the date `days` working days after the start. */
function workday(args: EvalValue[], ctx: EvalCtx) {
  const start = day(args[0]!, ctx);
  const days = Math.trunc(extendedNumber(args[1]!));
  const off = holidays(args[2], ctx);
  if (!days) return start;
  const move = (serial: number, n: number) => {
    const weekday = mondays(serial, ctx) % 7;
    // From a weekend, count from the Friday before or the Monday after.
    const index = weekday < 5 ? weekday : n > 0 ? 4 : 7;
    const total = Math.min(index, index % 7) + n;
    const weeks = Math.floor(total / 5);
    return serial - weekday + (index === 7 ? 7 : 0) + weeks * 7 + total - weeks * 5;
  };
  let end = move(start, days);
  for (const h of days > 0 ? off : off.reverse()) {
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
const clock = (unit: number, size: number): FormulaFunction => [1, 1, 0, ([v]) => {
  const serial = toNum(v!);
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
  if (/^[MY]D$/u.test(code)) throw new FormulaFailure('unsupported');
  const [x, y] = [a, b].map((serial) => {
    if (!ctx.date1904 && serial < 61) return earlyDate(serial);
    const date = excelSerialToUtcDate(serial, ctx.date1904);
    return { y: date.getUTCFullYear(), m: date.getUTCMonth() + 1, d: date.getUTCDate() };
  }) as [ReturnType<typeof earlyDate>, ReturnType<typeof earlyDate>];
  const months = (y.y - x.y) * 12 + y.m - x.m - Number(y.d < x.d);
  return code === 'M' ? months : code === 'Y' ? Math.floor(months / 12) : code === 'YM' ? months % 12 : formulaError('#NUM!');
}

/** TIME (§18.17.7.323): the part of a day. */
function time(args: EvalValue[]): EvalScalar {
  const [hours, minutes, seconds] = args.map((v) => Math.trunc(toNum(v))) as [number, number, number];
  const total = hours * 3600 + minutes * 60 + seconds;
  return total < 0 || Math.max(hours, minutes, seconds) > 32_767 ? formulaError('#NUM!') : total % 86_400 / 86_400;
}

/** DATEVALUE or TIMEVALUE. */
const momentValue = (part: 0 | 1): FormulaFunction => [1, 1, 0, ([v]) => {
  const s = operand(v!);
  const moment = typeof s === 'string' ? momentOf(s) : undefined;
  if (moment) return moment[part] ?? 0;
  if (moment === null && /\d/u.test(s as string)) throw new FormulaFailure('unsupported');
  return formulaError('#VALUE!');
}];

export const DATE_FUNCTIONS: Readonly<Record<string, FormulaFunction>> = {
  NETWORKDAYS: [2, 3, -1, networkDays],
  WORKDAY: [2, 3, -1, workday],
  WEEKNUM: [1, 2, -1, weekNumber],
  ISOWEEKNUM: [1, 1, 0, ([v], ctx) => weekNumber([v!, 21], ctx)],
  HOUR: clock(3600, 24), MINUTE: clock(60, 60), SECOND: clock(1, 60), TIME: [3, 3, 0, time],
  DATEVALUE: momentValue(0),
  TIMEVALUE: momentValue(1),
  DAYS: [2, 2, 0, ([end, start], ctx) => day(end!, ctx) - day(start!, ctx)],
  DATEDIF: [3, 3, 0, dateDifference],
};
