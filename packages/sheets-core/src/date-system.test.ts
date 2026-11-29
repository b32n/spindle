import { WorkbookImpl } from './workbook';
import { dateFunctions, dateParts, toSerial, ymdToSerial } from './formula-parser/functions/date';
import { dateExtFunctions } from './formula-parser/functions/date-ext';
import { financialExtFunctions } from './formula-parser/functions/financial-ext';
import { textFunctions } from './formula-parser/functions/text';
import { dateToSerial, serialToDate, formatDisplay } from './number-format';
import { detectSeries, extrapolate } from './features/autofill';
import { dateStringToExcelSerial, dateTimeStringToExcelSerial, excelDateToJS, formatNumber, jsToExcelDate, parseDateString } from './utils/format-utils';
import type { EvaluationContext } from './formula-parser/types';

// The 1904 date system (S7): serial 0 is 1904-01-01, there is no 29 February 1900, and the functions, the number formats and the typed-date
// helpers read and make serials in the workbook's system.

const ctx1904: EvaluationContext = { getCellValue: () => null, getRangeValues: () => [], dateSystem: 1904 };
const ctx1900: EvaluationContext = { getCellValue: () => null, getRangeValues: () => [] };
const all = { ...dateFunctions, ...dateExtFunctions, ...financialExtFunctions, ...textFunctions };
const call = (c: EvaluationContext, name: string, ...args: unknown[]): unknown => all[name](args, c);
const D = (c: EvaluationContext, y: number, m: number, d: number) => call(c, 'DATE', y, m, d) as number;

describe('the same date in the two systems differs by 1462 days (from 1900-03-01 on)', () => {
  it.each([[1904, 1, 1], [1904, 3, 1], [1999, 12, 31], [2000, 2, 29], [2024, 2, 29], [2026, 11, 29], [9999, 12, 31]])('DATE(%s,%s,%s)', (y, m, d) => {
    expect(D(ctx1900, y, m, d) - D(ctx1904, y, m, d)).toBe(1462);
  });

  it('1904-01-01 is serial 0 and 1904-01-02 is 1', () => {
    expect(D(ctx1904, 1904, 1, 1)).toBe(0);
    expect(D(ctx1904, 1904, 1, 2)).toBe(1);
    expect(D(ctx1904, 1904, 2, 29)).toBe(59);
  });

  it('has no 29 February 1900: 1900 is not a leap year and a date before 1904 is #NUM!', () => {
    expect(() => D(ctx1904, 1903, 12, 31)).toThrow('#NUM!');
    expect(() => D(ctx1904, 1900, 2, 29)).toThrow('#NUM!');
    // (as a number of years added to 1900: DATE(4,1,1) is 1904-01-01)
    expect(D(ctx1904, 4, 1, 1)).toBe(0);
  });

  it('the last date is 9999-12-31 at serial 2957003, one more is an error for the formats', () => {
    expect(D(ctx1904, 9999, 12, 31)).toBe(2957003);
    expect(serialToDate(2957004, 1904)).toBeNull();
  });
});

describe('the functions read serials in the workbook system', () => {
  const s0 = 0; // 1904-01-01, a Friday
  const s = (y: number, m: number, d: number) => D(ctx1904, y, m, d);

  it('YEAR, MONTH, DAY', () => {
    const serial = s(2026, 11, 29);
    expect([call(ctx1904, 'YEAR', serial), call(ctx1904, 'MONTH', serial), call(ctx1904, 'DAY', serial)]).toEqual([2026, 11, 29]);
    expect([call(ctx1904, 'YEAR', s0), call(ctx1904, 'MONTH', s0), call(ctx1904, 'DAY', s0)]).toEqual([1904, 1, 1]);
  });

  it('WEEKDAY: serial 0 is a Friday; every date agrees with the 1900 system', () => {
    expect(call(ctx1904, 'WEEKDAY', 0)).toBe(6);
    expect(call(ctx1904, 'WEEKDAY', 0, 2)).toBe(5);
    for (const [y, m, d] of [[1904, 1, 1], [2000, 1, 1], [2026, 11, 29], [2100, 3, 1]] as const) {
      expect(call(ctx1904, 'WEEKDAY', s(y, m, d))).toBe(call(ctx1900, 'WEEKDAY', D(ctx1900, y, m, d)));
    }
  });

  it('WEEKNUM, EDATE, EOMONTH, DATEDIF agree with the 1900 system on the same dates', () => {
    for (const [y, m, d] of [[1906, 1, 31], [2000, 2, 29], [2024, 12, 31], [2026, 11, 29]] as const) {
      const a = D(ctx1900, y, m, d);
      const b = s(y, m, d);
      expect(call(ctx1904, 'WEEKNUM', b)).toBe(call(ctx1900, 'WEEKNUM', a));
      expect(call(ctx1904, 'WEEKNUM', b, 2)).toBe(call(ctx1900, 'WEEKNUM', a, 2));
      expect((call(ctx1904, 'EDATE', b, 1) as number) + 1462).toBe(call(ctx1900, 'EDATE', a, 1));
      expect((call(ctx1904, 'EDATE', b, -13) as number) + 1462).toBe(call(ctx1900, 'EDATE', a, -13));
      expect((call(ctx1904, 'EOMONTH', b, 0) as number) + 1462).toBe(call(ctx1900, 'EOMONTH', a, 0));
      expect((call(ctx1904, 'EOMONTH', b, 3) as number) + 1462).toBe(call(ctx1900, 'EOMONTH', a, 3));
    }
    const e = s(2026, 11, 29);
    for (const unit of ['D', 'Y', 'M', 'MD', 'YM', 'YD']) {
      expect(call(ctx1904, 'DATEDIF', s(2000, 2, 29), e, unit)).toBe(call(ctx1900, 'DATEDIF', D(ctx1900, 2000, 2, 29), D(ctx1900, 2026, 11, 29), unit));
    }
    expect(() => call(ctx1904, 'DATEDIF', e, s(2000, 1, 1), 'D')).toThrow('#NUM!');
  });

  it('NETWORKDAYS and WORKDAY count weekdays of the real calendar', () => {
    expect(call(ctx1904, 'NETWORKDAYS', s(2026, 11, 23), s(2026, 11, 29))).toBe(5);
    expect(call(ctx1904, 'NETWORKDAYS', s(2026, 11, 29), s(2026, 11, 23))).toBe(-5);
    expect(call(ctx1904, 'NETWORKDAYS', s(2026, 11, 23), s(2026, 11, 29), s(2026, 11, 25))).toBe(4);
    expect(call(ctx1904, 'WORKDAY', s(2026, 11, 27), 1)).toBe(s(2026, 11, 30));
    expect(call(ctx1904, 'WORKDAY', s(2026, 11, 30), -1)).toBe(s(2026, 11, 27));
    expect(call(ctx1904, 'WORKDAY', s(2026, 11, 27), 1, s(2026, 11, 30))).toBe(s(2026, 12, 1));
  });

  it('NETWORKDAYS.INTL, WORKDAY.INTL, ISOWEEKNUM, DAYS, DAYS360, YEARFRAC', () => {
    expect(call(ctx1904, 'NETWORKDAYS.INTL', s(2026, 11, 23), s(2026, 11, 29), 11)).toBe(6);
    expect(call(ctx1904, 'NETWORKDAYS.INTL', s(2026, 11, 23), s(2026, 11, 29))).toBe(5);
    expect(call(ctx1904, 'WORKDAY.INTL', s(2026, 11, 27), 1)).toBe(s(2026, 11, 30));
    expect(call(ctx1904, 'WORKDAY.INTL', s(2026, 11, 27), 1, 1, s(2026, 11, 30))).toBe(s(2026, 12, 1));
    expect(call(ctx1904, 'ISOWEEKNUM', s(2026, 1, 1))).toBe(1);
    expect(call(ctx1904, 'ISOWEEKNUM', s(2021, 1, 3))).toBe(53);
    expect(call(ctx1904, 'DAYS', s(2026, 12, 1), s(2026, 11, 1))).toBe(30);
    expect(call(ctx1904, 'DAYS360', s(2026, 1, 31), s(2026, 3, 31))).toBe(60);
    expect(call(ctx1904, 'YEARFRAC', s(2026, 1, 1), s(2027, 1, 1), 1)).toBe(1);
    // 1900 is a leap year only in the 1900 system: YEARFRAC basis 1 over 1904 uses the real calendar (1904 is a leap year)
    expect(call(ctx1904, 'YEARFRAC', s(1904, 1, 1), s(1904, 12, 31), 1)).toBeCloseTo(365 / 366, 10);
    expect(() => call(ctx1904, 'DAYS', -5, 0)).toThrow('#NUM!');
    expect(() => call(ctx1904, 'DAYS', 3_000_000, 0)).toThrow('#NUM!');
    expect(call(ctx1900, 'DAYS', 2_958_465, 0)).toBe(2_958_465);
  });

  it('DATEVALUE and text arguments parse in the system; TODAY/NOW are in it too', () => {
    expect(call(ctx1904, 'DATEVALUE', '1904-01-02')).toBe(1);
    expect(call(ctx1904, 'DATEVALUE', '2026-11-29')).toBe(s(2026, 11, 29));
    expect(call(ctx1904, 'YEAR', '2026-11-29')).toBe(2026);
    expect(call(ctx1900, 'DATEVALUE', '2026-11-29') as number).toBe(46355 - 0);
    const now = new Date();
    const today = call(ctx1904, 'TODAY') as number;
    expect(call(ctx1900, 'TODAY') as number - today).toBe(1462);
    expect(Math.floor(call(ctx1904, 'NOW') as number) - today).toBeLessThanOrEqual(1);
    expect(serialToDate(today, 1904)).toMatchObject({ year: now.getFullYear() });
  });

  it('XNPV and XIRR read text dates in the system', () => {
    const flows = [[-100], [110]];
    const d1904 = [['2026-01-01'], ['2027-01-01']];
    expect(call(ctx1904, 'XNPV', 0.1, flows, d1904)).toBeCloseTo(call(ctx1900, 'XNPV', 0.1, flows, d1904) as number, 10);
    expect(call(ctx1904, 'XIRR', flows, [[s(2026, 1, 1)], [s(2027, 1, 1)]])).toBeCloseTo(0.1, 6);
  });

  it('TEXT formats a serial in the system, and reads a date text in it', () => {
    expect(call(ctx1904, 'TEXT', 0, 'yyyy-mm-dd')).toBe('1904-01-01');
    expect(call(ctx1900, 'TEXT', 0, 'yyyy-mm-dd')).toBe('1900-01-00');
    expect(call(ctx1904, 'TEXT', s(2026, 11, 29), 'dddd d mmmm yyyy')).toBe('Sunday 29 November 2026');
    expect(call(ctx1904, 'TEXT', '1904-01-02', 'yyyy-mm-dd')).toBe('1904-01-02');
    expect(call(ctx1904, 'TEXT', '(2026-11-29)', 'yyyy')).toBeDefined();
  });
});

describe('number format display and the typed-date helpers', () => {
  it('formatDisplay and formatNumber honour dateSystem', () => {
    expect(formatDisplay(0, 'yyyy-mm-dd', { dateSystem: 1904 })).toBe('1904-01-01');
    expect(formatDisplay(1462, 'yyyy-mm-dd')).toBe('1904-01-01');
    expect(formatNumber(0, { type: 'date', dateFormat: 'YYYY-MM-DD' }, { dateSystem: 1904 })).toBe('1904-01-01');
    expect(formatNumber(0.5, { type: 'time', timeFormat: 'HH:mm:ss' }, { dateSystem: 1904 })).toBe('12:00:00');
    expect(formatNumber(2, { type: 'datetime', dateFormat: 'YYYY-MM-DD', timeFormat: 'HH:mm' }, { dateSystem: 1904 })).toBe('1904-01-03 00:00');
    expect(formatNumber(0, { type: 'custom', pattern: 'd mmm yyyy' }, { dateSystem: 1904 })).toBe('1 Jan 1904');
    expect(formatNumber(1.5, { type: 'number', decimalPlaces: 1 }, { dateSystem: 1904 })).toBe('1.5');
    expect(formatNumber(0.5, { type: 'scientific', decimalPlaces: 1 }, { dateSystem: 1904 })).toBe('5.0E-01');
    expect(formatNumber(0.5, { type: 'fraction' }, { dateSystem: 1904 })).toBeDefined();
    expect(formatNumber(1.5, { type: 'duration' }, { dateSystem: 1904 })).toBeDefined();
  });

  it('dateToSerial and serialToDate are inverse in 1904', () => {
    for (const serial of [0, 1, 59, 60, 366, 36524, 2957003]) {
      const d = serialToDate(serial, 1904)!;
      expect(dateToSerial(d.year, d.month, d.day, 1904)).toBe(serial);
    }
  });

  it('typed dates and the date picker make serials in the system', () => {
    expect(parseDateString('1904-01-01', 1904)).toBe(0);
    expect(parseDateString('2026-11-29', 1904)).toBe((parseDateString('2026-11-29') as number) - 1462);
    expect(parseDateString('1903-12-31', 1904)).toBeNull();
    expect(parseDateString('1903-12-31')).not.toBeNull();
    expect(dateStringToExcelSerial('1904-01-01', 1904)).toBe(0);
    expect(dateTimeStringToExcelSerial('1904-01-01T12:00', 1904)).toBe(0.5);
    expect(jsToExcelDate(new Date(Date.UTC(1904, 0, 1)), 1904)).toBe(0);
    expect(excelDateToJS(0, 1904).toISOString()).toBe('1904-01-01T00:00:00.000Z');
    expect(excelDateToJS(1462).toISOString()).toBe('1904-01-01T00:00:00.000Z');
  });

  it('autofill continues a month series in the system', () => {
    const a = (y: number, m: number) => (parseDateString(`${y}-${String(m).padStart(2, '0')}-15`, 1904) as number);
    const series = detectSeries([a(2026, 1), a(2026, 2)], { isDate: true, dateSystem: 1904 });
    expect(series).toMatchObject({ kind: 'dateMonth', system: 1904 });
    expect(extrapolate(series, [a(2026, 1), a(2026, 2)], 2)).toBe(a(2026, 3));
    const plain = detectSeries([parseDateString('2026-01-15') as number, parseDateString('2026-02-15') as number], { isDate: true });
    expect(plain).not.toHaveProperty('system');
  });
});

describe('a workbook in the 1904 system', () => {
  it('evaluates formulas in the system, and switching it recalculates (cell serials are not changed)', () => {
    const wb = new WorkbookImpl('w', 'W');
    wb.setCellValue(undefined, 0, 0, 0); // serial 0
    wb.setFormula(undefined, 0, 1, '=YEAR(A1)');
    wb.setFormula(undefined, 0, 2, '=DATE(1904,1,2)');
    wb.setFormula(undefined, 0, 3, '=TEXT(A1,"yyyy-mm-dd")');
    expect(wb.getCellCalculatedValue(undefined, 0, 1)).toBe(1900);
    expect(wb.getCellCalculatedValue(undefined, 0, 2)).toBe(1463);
    wb.setDate1904(true);
    expect(wb.date1904).toBe(true);
    expect(wb.getCellCalculatedValue(undefined, 0, 0)).toBe(0);
    expect(wb.getCellCalculatedValue(undefined, 0, 1)).toBe(1904);
    expect(wb.getCellCalculatedValue(undefined, 0, 2)).toBe(1);
    expect(wb.getCellCalculatedValue(undefined, 0, 3)).toBe('1904-01-01');
    expect(wb.getData().date1904).toBe(true);
    wb.setDate1904(true); // no change
    wb.setDate1904(false);
    expect(wb.getCellCalculatedValue(undefined, 0, 1)).toBe(1900);
    expect(wb.getData().date1904).toBeUndefined();
  });

  it('setData restores the flag, and anything but true is the 1900 system', () => {
    const wb = new WorkbookImpl('w', 'W');
    const data = wb.getData();
    wb.setData({ ...data, date1904: true });
    expect(wb.date1904).toBe(true);
    wb.setData({ ...data, date1904: 'yes' as unknown as boolean });
    expect(wb.date1904).toBe(false);
  });
});

describe('the 1900 system stays the default of the exported helpers', () => {
  it('ymdToSerial, dateParts and toSerial without a system', () => {
    expect(ymdToSerial(1900, 3, 1)).toBe(61);
    expect(ymdToSerial(1900, 3, 1, 1900)).toBe(61);
    expect(dateParts(61)).toMatchObject({ year: 1900, month: 3, day: 1 });
    expect(dateParts(0)).toMatchObject({ year: 1900, month: 1, day: 0 });
    expect(toSerial('1900-03-01')).toBe(61);
    expect(toSerial('1904-01-01', 1904)).toBe(0);
    // outside the calendar the helpers fall back to the plain calendar of the system
    expect(ymdToSerial(10000, 1, 1, 1904)).toBe((Date.UTC(10000, 0, 1) - Date.UTC(1904, 0, 1)) / 86_400_000);
    expect(dateParts(-1, 1904)).toMatchObject({ year: 1903, month: 12, day: 31 });
    expect(dateParts(-1)).toMatchObject({ year: 1899, month: 12, day: 29 });
  });

  it('autofill falls back to a copy when the dates are neither a month series nor a constant step', () => {
    const a = (m: number, d: number) => parseDateString(`2026-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`, 1904) as number;
    expect(detectSeries([a(1, 15), a(2, 20), a(5, 1)], { isDate: true, dateSystem: 1904 })).toEqual({ kind: 'copy' });
  });
});
