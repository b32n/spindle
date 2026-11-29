// Date functions, batch B: DAYS, DAYS360, YEARFRAC, ISOWEEKNUM, WORKDAY.INTL and NETWORKDAYS.INTL.
//
// Dates are Excel serials (1900 date system, 1900-02-29 is serial 60). Every function here lifts over arrays
// (`=DAYS(A1:A3, B1)` spills), takes the whole-day part of a date, and refuses a serial outside 0..2958465.

import type { EagerFn } from './helpers';
import { checkArity, flatten, liftScalar, toBoolean, toNum } from './helpers';
import { dateParts, systemOf, toSerial, ymdToSerial } from './date';
import type { DateSystem } from '../../number-format/dates';

/** 9999-12-31, the last date Excel has (in the 1900 and in the 1904 system). */
const MAX_SERIAL: Record<DateSystem, number> = { 1900: 2_958_465, 1904: 2_957_003 };

/** The whole-day serial of a date argument; a date before 1900-01-00 or after 9999-12-31 is `#NUM!`. */
function dayOf(v: unknown, system: DateSystem): number {
  const day = Math.floor(toSerial(v, system));
  if (day < 0 || day > MAX_SERIAL[system]) throw new Error('#NUM!');
  return day;
}

/** Like `dayOf`, but a number keeps its time of day (DAYS of two date-times is fractional, as in LibreOffice). */
function serialOf(v: unknown, system: DateSystem): number {
  const day = dayOf(v, system);
  return typeof v === 'number' ? v : day;
}

/** Excel's calendar has a 29 February 1900, so 1900 is a leap year here (YEARFRAC basis 1 on 1900 dates is unverified). */
function isLeap(year: number, system: DateSystem): boolean {
  return (year === 1900 && system === 1900) || (year % 4 === 0 && year % 100 !== 0) || year % 400 === 0;
}

function lastDayOfFebruary(year: number, system: DateSystem): number {
  return isLeap(year, system) ? 29 : 28;
}

interface Ymd {
  year: number;
  month: number;
  day: number;
}

/** The 30/360 day count of two dates from their (possibly adjusted) days. */
function count360(a: Ymd, b: Ymd, d1: number, d2: number): number {
  return (b.year - a.year) * 360 + (b.month - a.month) * 30 + (d2 - d1);
}

const isLastOfFebruary = (d: Ymd, system: DateSystem): boolean => d.month === 2 && d.day === lastDayOfFebruary(d.year, system);

/** DAYS360 with method FALSE: the US (NASD) rule, last days of February included. */
function days360Us(a: Ymd, b: Ymd, system: DateSystem): number {
  let d1 = a.day;
  let d2 = b.day;
  if (isLastOfFebruary(a, system)) {
    if (isLastOfFebruary(b, system)) d2 = 30;
    d1 = 30;
  }
  if (d2 === 31 && d1 >= 30) d2 = 30;
  if (d1 === 31) d1 = 30;
  return count360(a, b, d1, d2);
}

/** DAYS360 with method TRUE, and YEARFRAC basis 4: the 31st of a month counts as the 30th. */
function days360Eu(a: Ymd, b: Ymd): number {
  return count360(a, b, Math.min(a.day, 30), Math.min(b.day, 30));
}

/**
 * YEARFRAC basis 0. Excel's rule differs from the NASD one in its handling of the last day of February (the end
 * date only moves when the start is also one), and LibreOffice and Apache POI reproduce it.
 */
function days360Basis0(a: Ymd, b: Ymd, system: DateSystem): number {
  let d1 = a.day;
  let d2 = b.day;
  if (d1 === 31 && d2 === 31) {
    d1 = 30;
    d2 = 30;
  } else if (d1 === 31) {
    d1 = 30;
  } else if (d1 === 30 && d2 === 31) {
    d2 = 30;
  } else if (isLastOfFebruary(a, system)) {
    if (isLastOfFebruary(b, system)) d2 = 30;
    d1 = 30;
  }
  return count360(a, b, d1, d2);
}

/** The year length actual/actual uses: 366 when a 29 February falls in the span (or the span is within a leap year). */
function actualYearLength(a: Ymd, b: Ymd, system: DateSystem): number {
  if (a.year === b.year) return isLeap(a.year, system) ? 366 : 365;
  const oneYearOrLess =
    a.year + 1 === b.year && (a.month > b.month || (a.month === b.month && a.day >= b.day));
  if (!oneYearOrLess) {
    // More than a year: the average length of the calendar years the span touches.
    let total = 0;
    for (let y = a.year; y <= b.year; y++) total += isLeap(y, system) ? 366 : 365;
    return total / (b.year - a.year + 1);
  }
  const feb29 = (y: number) => ymdToSerial(y, 2, 29, system);
  const from = ymdToSerial(a.year, a.month, a.day, system);
  const to = ymdToSerial(b.year, b.month, b.day, system);
  const covers =
    (isLeap(a.year, system) && from <= feb29(a.year) && feb29(a.year) <= to) ||
    (isLeap(b.year, system) && from <= feb29(b.year) && feb29(b.year) <= to);
  return covers ? 366 : 365;
}

/** The weekend as a table by weekday (0 = Sunday): a code of 1-7 and 11-17, or a 7-character Monday-first string. */
function weekendTable(spec: unknown): boolean[] {
  const table: boolean[] = Array(7).fill(false);
  if (spec === undefined) {
    table[6] = table[0] = true; // code 1: Saturday and Sunday
    return table;
  }
  if (typeof spec === 'string') {
    if (!/^[01]{7}$/.test(spec)) throw new Error('#VALUE!');
    for (let i = 0; i < 7; i++) table[(i + 1) % 7] = spec[i] === '1';
  } else {
    const code = Math.trunc(toNum(spec));
    if (code >= 1 && code <= 7) {
      // 1 = Saturday + Sunday, 2 = Sunday + Monday ... 7 = Friday + Saturday
      table[(code + 5) % 7] = table[(code + 6) % 7] = true;
    } else if (code >= 11 && code <= 17) {
      table[code - 11] = true; // 11 = Sunday ... 17 = Saturday
    } else {
      throw new Error('#NUM!');
    }
  }
  return table;
}

/** Weekday of a serial, 0 = Sunday (serial 1 is a Sunday in Excel's 1900 calendar; serial 0 of the 1904 system, 1904-01-01, is a Friday). */
function weekdayOf(serial: number, system: DateSystem): number {
  return (serial + (system === 1904 ? 5 : 6)) % 7;
}

/** The distinct working-day holidays of a holidays argument, sorted. */
function holidayList(arg: unknown, weekend: boolean[], system: DateSystem): number[] {
  if (arg === undefined) return [];
  const days = new Set<number>();
  for (const v of flatten([arg])) {
    if (v === null || v === '') continue; // an empty cell
    const day = Math.floor(toSerial(v, system));
    if (day < 0) throw new Error('#NUM!');
    if (!weekend[weekdayOf(day, system)]) days.add(day);
  }
  return [...days].sort((x, y) => x - y);
}

/** Index of the first element of the sorted `list` that is >= `value`. */
function lowerBound(list: number[], value: number): number {
  let lo = 0;
  let hi = list.length;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if (list[mid] < value) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}

/** Working days in serials 0..x (x >= -1), in constant time. */
function workdaysThrough(x: number, weekend: boolean[], perWeek: number, system: DateSystem): number {
  const weeks = Math.floor((x + 1) / 7);
  let count = weeks * perWeek;
  for (let d = weeks * 7; d <= x; d++) if (!weekend[weekdayOf(d, system)]) count++;
  return count;
}

/** The `n`-th working day after (or, with `step` -1, before) `start`, ignoring holidays; n >= 1. */
function nthWorkday(start: number, n: number, step: 1 | -1, weekend: boolean[], perWeek: number, system: DateSystem): number {
  let day = start + 7 * step * Math.floor((n - 1) / perWeek);
  let left = ((n - 1) % perWeek) + 1;
  while (left > 0) {
    day += step;
    if (!weekend[weekdayOf(day, system)]) left--;
  }
  return day;
}

export const dateExtFunctions: Record<string, EagerFn> = {
  DAYS: (args, ctx) => {
    const system = systemOf(ctx);
    checkArity(args, 2);
    return liftScalar(args, ([end, start]) => serialOf(end, system) - serialOf(start, system));
  },

  DAYS360: (args, ctx) => {
    const system = systemOf(ctx);
    checkArity(args, 2, 3);
    return liftScalar(args, ([start, end, method]) => {
      const a = dateParts(dayOf(start, system), system);
      const b = dateParts(dayOf(end, system), system);
      return method !== undefined && toBoolean(method) ? days360Eu(a, b) : days360Us(a, b, system);
    });
  },

  YEARFRAC: (args, ctx) => {
    const system = systemOf(ctx);
    checkArity(args, 2, 3);
    return liftScalar(args, ([startArg, endArg, basisArg]) => {
      let start = dayOf(startArg, system);
      let end = dayOf(endArg, system);
      const basis = basisArg === undefined ? 0 : Math.trunc(toNum(basisArg));
      if (basis < 0 || basis > 4) throw new Error('#NUM!');
      if (start > end) [start, end] = [end, start];
      const a = dateParts(start, system);
      const b = dateParts(end, system);
      switch (basis) {
        case 0:
          return days360Basis0(a, b, system) / 360;
        case 1:
          return (end - start) / actualYearLength(a, b, system);
        case 2:
          return (end - start) / 360;
        case 3:
          return (end - start) / 365;
        default:
          return days360Eu(a, b) / 360;
      }
    });
  },

  ISOWEEKNUM: (args, ctx) => {
    const system = systemOf(ctx);
    checkArity(args, 1);
    return liftScalar(args, ([date]) => {
      const day = dayOf(date, system);
      const weekday = weekdayOf(day, system) || 7; // Monday = 1 ... Sunday = 7
      const thursday = day + 4 - weekday; // the Thursday of this ISO week decides its year
      const year = dateParts(thursday, system).year;
      return Math.floor((thursday - ymdToSerial(year, 1, 1, system)) / 7) + 1;
    });
  },

  'WORKDAY.INTL': (args, ctx) => {
    const system = systemOf(ctx);
    checkArity(args, 2, 4);
    return liftScalar(args.slice(0, 3), ([startArg, daysArg, weekendArg]) => {
      const start = dayOf(startArg, system);
      const days = Math.trunc(toNum(daysArg));
      const weekend = weekendTable(weekendArg);
      const holidays = holidayList(args[3], weekend, system);
      const perWeek = 7 - weekend.filter(Boolean).length;
      if (perWeek === 0) throw new Error('#VALUE!'); // "1111111": no working day at all
      if (days === 0) return start;
      const step = days > 0 ? 1 : -1;
      // Holidays push the answer out: find the day with `held` extra working days skipped, until it stops changing.
      let held = 0;
      let result = start;
      for (;;) {
        result = nthWorkday(start, Math.abs(days) + held, step, weekend, perWeek, system);
        if (result < 0 || result > MAX_SERIAL[system]) throw new Error('#NUM!');
        const inSpan =
          step === 1
            ? lowerBound(holidays, result + 1) - lowerBound(holidays, start + 1)
            : lowerBound(holidays, start) - lowerBound(holidays, result);
        if (inSpan === held) return result;
        held = inSpan;
      }
    });
  },

  'NETWORKDAYS.INTL': (args, ctx) => {
    const system = systemOf(ctx);
    checkArity(args, 2, 4);
    return liftScalar(args.slice(0, 3), ([startArg, endArg, weekendArg]) => {
      const a = dayOf(startArg, system);
      const b = dayOf(endArg, system);
      const weekend = weekendTable(weekendArg);
      const holidays = holidayList(args[3], weekend, system);
      const from = Math.min(a, b);
      const to = Math.max(a, b);
      const perWeek = 7 - weekend.filter(Boolean).length;
      const held = lowerBound(holidays, to + 1) - lowerBound(holidays, from);
      const count = workdaysThrough(to, weekend, perWeek, system) - workdaysThrough(from - 1, weekend, perWeek, system) - held;
      return a > b && count !== 0 ? -count : count; // a weekend of "1111111" has no working days: 0
    });
  },
};
