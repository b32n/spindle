import { dateFunctions, dateParts, ymdToSerial } from './formula-parser/functions/date';
import { dateExtFunctions } from './formula-parser/functions/date-ext';
import { textFunctions } from './formula-parser/functions/text';
import { formatDisplay } from './number-format';
import type { EvaluationContext } from './formula-parser/types';

// What the date functions do with a serial outside the range of dates, in the 1900 and the 1904 system. The expectations are Excel's rules as
// Microsoft documents them (a date before serial 0 or after 9999-12-31 is #NUM! for these functions; the first date is 1900-01-00 in the
// 1900 system and 1904-01-01 in the 1904 one; the last is serial 2958465 and 2957003) and were not measured in Excel itself.

const make = (dateSystem?: 1904): EvaluationContext => ({ getCellValue: () => null, getRangeValues: () => [], ...(dateSystem ? { dateSystem } : {}) });
const ctx: Record<1900 | 1904, EvaluationContext> = { 1900: make(), 1904: make(1904) };
const all: Record<string, (args: unknown[], c: EvaluationContext) => unknown> = { ...dateFunctions, ...dateExtFunctions, ...textFunctions };
const outcome = (system: 1900 | 1904, name: string, args: unknown[]): unknown => {
  try {
    return all[name](args, ctx[system]);
  } catch (e) {
    return (e as Error).message;
  }
};

const LAST = { 1900: 2958465, 1904: 2957003 };

// [function, arguments, result in the 1900 system, result in the 1904 system]
const TABLE: Array<[string, unknown[], unknown, unknown]> = [
  // the first date
  ['YEAR', [0], 1900, 1904],
  ['MONTH', [0], 1, 1],
  ['DAY', [0], 0, 1],
  ['WEEKDAY', [0], 7, 6],
  ['EDATE', [0, 0], 0, 0],
  ['EDATE', [31, -1], 0, 0],
  ['EOMONTH', [0, 0], 31, 30],
  ['NETWORKDAYS', [0, 5], 4, 4],
  ['DATEDIF', [0, 5, 'D'], 5, 5],
  ['WORKDAY', [0, 1], 2, 3],
  // before it
  ['YEAR', [-1], '#NUM!', '#NUM!'],
  ['MONTH', [-1], '#NUM!', '#NUM!'],
  ['DAY', [-1], '#NUM!', '#NUM!'],
  ['WEEKDAY', [-1], '#NUM!', '#NUM!'],
  ['WEEKNUM', [-1], '#NUM!', '#NUM!'],
  ['YEAR', [-0.5], '#NUM!', '#NUM!'],
  ['EDATE', [0, -1], '#NUM!', '#NUM!'],
  ['EDATE', [1, -1], '#NUM!', '#NUM!'],
  ['EDATE', [-1, 1], '#NUM!', '#NUM!'],
  ['EOMONTH', [0, -1], 0, '#NUM!'],
  ['EOMONTH', [-1, 1], '#NUM!', '#NUM!'],
  ['WORKDAY', [-1, 1], '#NUM!', '#NUM!'],
  ['WORKDAY', [0, -1], '#NUM!', '#NUM!'],
  ['WORKDAY', [3, -5], '#NUM!', '#NUM!'],
  ['NETWORKDAYS', [-1, 5], '#NUM!', '#NUM!'],
  ['NETWORKDAYS', [5, -1], '#NUM!', '#NUM!'],
  ['DATEDIF', [-1, 5, 'D'], '#NUM!', '#NUM!'],
  ['DAYS', [-1, 5], '#NUM!', '#NUM!'],
  ['DAYS360', [-1, 5], '#NUM!', '#NUM!'],
  ['YEARFRAC', [-1, 5], '#NUM!', '#NUM!'],
  ['ISOWEEKNUM', [-1], '#NUM!', '#NUM!'],
  ['WORKDAY.INTL', [-1, 1], '#NUM!', '#NUM!'],
  ['NETWORKDAYS.INTL', [-1, 5], '#NUM!', '#NUM!'],
  // DATE: before the first date and after the last
  ['DATE', [1900, 1, 0], 0, '#NUM!'],
  ['DATE', [1900, 1, -1], '#NUM!', '#NUM!'],
  ['DATE', [1903, 12, 31], 1461, '#NUM!'],
  ['DATE', [1904, 1, 1], 1462, 0],
  ['DATE', [9999, 12, 31], LAST[1900], LAST[1904]],
  ['DATE', [10000, 1, 1], '#NUM!', '#NUM!'],
  ['DATE', [9999, 12, 32], '#NUM!', '#NUM!'],
  // after the last date
  ['YEAR', [LAST[1900]], 9999, '#NUM!'],
  ['YEAR', [LAST[1904]], 9995, 9999],
  ['YEAR', [2957004], 9995, '#NUM!'],
  ['YEAR', [LAST[1900] + 1], '#NUM!', '#NUM!'],
  ['EDATE', [LAST[1900], 1], '#NUM!', '#NUM!'],
  ['EOMONTH', [2958000, 12], 2958373, '#NUM!'],
  ['WORKDAY', [LAST[1900], 1], '#NUM!', '#NUM!'],
  ['WORKDAY', [1, 1e12], '#NUM!', '#NUM!'],
  ['WORKDAY', [1, -1e12], '#NUM!', '#NUM!'],
  ['NETWORKDAYS', [1, 3_000_000], '#NUM!', '#NUM!'],
  ['DATEDIF', [5, 3_000_000, 'D'], '#NUM!', '#NUM!'],
  ['DAYS', [5, 3_000_000], '#NUM!', '#NUM!'],
  // a text date before the first date of the system
  ['DATEVALUE', ['1903-12-31'], 1461, '#VALUE!'],
  ['DATEVALUE', ['1899-12-31'], '#VALUE!', '#VALUE!'],
  ['DATEVALUE', ['1904-01-01'], 1462, 0],
  ['YEAR', ['1903-12-31'], 1903, '#VALUE!'],
  ['YEAR', ['1904-01-01'], 1904, 1904],
];

describe('date functions at the ends of the range, both systems', () => {
  it.each(TABLE.map((row, i) => [i, ...row] as const))('#%i %s(%j)', (_i, name, args, in1900, in1904) => {
    expect(outcome(1900, name, args)).toBe(in1900);
    expect(outcome(1904, name, args)).toBe(in1904);
  });

  it('an error is thrown, not returned as a number: every row whose result is an error really throws it', () => {
    for (const [name, args, in1900, in1904] of TABLE) {
      for (const [system, expected] of [[1900, in1900], [1904, in1904]] as const) {
        if (typeof expected === 'string') expect(() => all[name](args, ctx[system])).toThrow(expected);
      }
    }
  });
});

describe('the same valid date gives the same answer in both systems (everything but the serial itself)', () => {
  const at = (system: 1900 | 1904, y: number, m: number, d: number) => dateFunctions.DATE([y, m, d], ctx[system]) as number;
  it.each([[1904, 1, 1], [1904, 2, 29], [1999, 12, 31], [2000, 2, 29], [2026, 11, 29], [9999, 12, 31]])('%i-%i-%i', (y, m, d) => {
    const [a, b] = [at(1900, y, m, d), at(1904, y, m, d)];
    expect(a - b).toBe(1462);
    for (const name of ['YEAR', 'MONTH', 'DAY', 'WEEKDAY', 'WEEKNUM', 'ISOWEEKNUM']) {
      expect(outcome(1904, name, [b])).toBe(outcome(1900, name, [a]));
    }
  });
});

describe('the helpers past the ends of the range (the plain calendar they fall back to)', () => {
  it('ymdToSerial and dateParts place a date the Excel calendar cannot, in the 1904 system too', () => {
    expect(ymdToSerial(10000, 1, 1, 1900)).toBe(2958466);
    expect(ymdToSerial(10000, 1, 1, 1904)).toBe(2958466 - 1462);
    expect(ymdToSerial(1903, 12, 31, 1904)).toBe(-1);
    expect(ymdToSerial(1899, 12, 31, 1900)).toBe(1); // the plain calendar: 1899-12-30 is serial 0
    expect(dateParts(2957004, 1904)).toMatchObject({ year: 10000, month: 1, day: 1 });
    expect(dateParts(-1, 1904)).toMatchObject({ year: 1903, month: 12, day: 31 });
    expect(dateParts(-1, 1900)).toMatchObject({ year: 1899, month: 12, day: 29 });
  });
});

describe('a number format and TEXT show a serial outside the range as ####', () => {
  it.each([[1900, -1], [1900, LAST[1900] + 1], [1904, -1], [1904, LAST[1904] + 1]] as const)('%i, serial %i', (system, serial) => {
    expect(formatDisplay(serial, 'yyyy-mm-dd', { dateSystem: system })).toBe('####');
    expect(outcome(system, 'TEXT', [serial, 'yyyy-mm-dd'])).toBe('####');
  });
  it('and the first and last dates in range as dates', () => {
    expect(formatDisplay(0, 'yyyy-mm-dd', { dateSystem: 1904 })).toBe('1904-01-01');
    expect(formatDisplay(LAST[1904], 'yyyy-mm-dd', { dateSystem: 1904 })).toBe('9999-12-31');
    expect(formatDisplay(LAST[1900], 'yyyy-mm-dd', { dateSystem: 1900 })).toBe('9999-12-31');
  });
});
