import type { SpreadsheetDvOperator } from '@b32nio/spindle-shared/export/xlsx';
import { DV_DEFAULT_MESSAGE, DV_DEFAULT_TITLE, MAX_DV_DROPDOWN_OPTIONS, MAX_DV_OPTION_CHARS, createDvChecker, entryOf, parseTimeText, timeEntryOf, type DvChecker, type DvHost, type DvVerdict } from './dv-check';
import { DvFixture } from './test-support/dv-fixtures';

const SHOW = { showErrorMessage: true } as const;
const ok = (v: DvVerdict): boolean => v.ok;

/** One rule of `type` on `A1:A100` that shows its error, and what it says of each entry. */
function judged(type: Parameters<DvFixture['add']>[0], f1: string | undefined, f2: string | undefined, operator: SpreadsheetDvOperator | undefined, entries: readonly string[], date1904 = false): boolean[] {
  const fx = new DvFixture(date1904).add(type, { f1, f2, ...(operator === undefined ? {} : { operator }), flags: SHOW });
  const c = fx.checker();
  return entries.map((e) => ok(c.check(0, 0, e)));
}

describe('what is entered', () => {
  it.each([
    ['', null],
    ['5', 5],
    [' 5 ', 5],
    ['-2.5', -2.5],
    ['1e3', 1000],
    ['0x10', 16],
    ['abc', 'abc'],
    [' ', ' '],
    ['Infinity', 'Infinity'],
    ['NaN', 'NaN'],
    ['TRUE', 'TRUE'],
    ['#REF!', '#REF!'],
    ['2024-01-15', 45306],
    ['1/15/2024', 45306],
    ['15-01-2024', 45306],
    ['2024-02-30', '2024-02-30'],
    ['12:30', 12.5 / 24],
    ['10:00 PM', 22 / 24],
    ['25:00', '25:00'],
    ['10:00:30', 36_030 / 86_400],
  ])('%j is %j', (raw, value) => {
    expect(entryOf(raw, 1900)).toEqual({ text: raw, value });
  });

  it('is a date of the workbook’s system', () => {
    expect(entryOf('2024-01-15', 1904).value).toBe(43844);
    expect(entryOf('1903-12-31', 1904).value).toBe('1903-12-31');
  });

  it.each([
    ['12:00', 0.5],
    ['0:00', 0],
    ['23:59:59', 86_399 / 86_400],
    ['6:30 PM', 18.5 / 24],
    ['12:00 AM', 0],
    ['12:00 pm', 0.5],
    [' 1:05:07 am ', 3907 / 86_400],
    ['24:00', undefined],
    ['12:60', undefined],
    ['12:30:60', undefined],
    ['13:00 PM', undefined],
    ['0:30 AM', undefined],
    ['12', undefined],
    ['12:30:', undefined],
    ['noon', undefined],
    ['', undefined],
  ])('the time %j is %j', (text, fraction) => {
    expect(parseTimeText(text)).toBe(fraction);
  });
});

describe('whole numbers, decimals, dates, times and lengths of text', () => {
  const ops: Array<[SpreadsheetDvOperator, string, string | undefined, number[]]> = [
    // [operator, bound 1, bound 2, the numbers 0..6 that are allowed]
    ['between', '2', '4', [2, 3, 4]],
    ['notBetween', '2', '4', [0, 1, 5, 6]],
    ['equal', '3', undefined, [3]],
    ['notEqual', '3', undefined, [0, 1, 2, 4, 5, 6]],
    ['lessThan', '3', undefined, [0, 1, 2]],
    ['lessThanOrEqual', '3', undefined, [0, 1, 2, 3]],
    ['greaterThan', '3', undefined, [4, 5, 6]],
    ['greaterThanOrEqual', '3', undefined, [3, 4, 5, 6]],
  ];
  const entries = ['0', '1', '2', '3', '4', '5', '6'];

  it.each(ops)('whole %s %s %s allows exactly %j', (operator, a, b, allowed) => {
    expect(judged('whole', a, b, operator, entries)).toEqual(entries.map((_, n) => allowed.includes(n)));
  });

  it.each(ops)('decimal %s %s %s allows exactly %j', (operator, a, b, allowed) => {
    expect(judged('decimal', a, b, operator, entries)).toEqual(entries.map((_, n) => allowed.includes(n)));
  });

  it.each(ops)('a date %s %s %s allows exactly %j (serials, and the dates that are them)', (operator, a, b, allowed) => {
    // (the entries are the serials 45300..45306: a date typed in a form the editor reads is its serial)
    const serials = ['45300', '45301', '45302', '45303', '45304', '45305', '45306'];
    const [lo, hi] = [Number(a) + 45300, b === undefined ? 0 : Number(b) + 45300];
    const fx = new DvFixture().add('date', { f1: String(lo), f2: b === undefined ? undefined : String(hi), operator, flags: SHOW });
    const c = fx.checker();
    expect(serials.map((e) => ok(c.check(0, 0, e)))).toEqual(serials.map((_, n) => allowed.includes(n)));
    // ('2024-01-15' is 45306)
    const day = judged('date', '45300', '45306', 'between', ['2024-01-15', '2024-01-16']);
    expect(day).toEqual([true, false]);
  });

  it.each(ops)('a time %s %s %s allows exactly %j (quarters of a day)', (operator, a, b, allowed) => {
    const quarter = (n: string | undefined): string | undefined => (n === undefined ? undefined : String(Number(n) / 8));
    const fx = new DvFixture().add('time', { f1: quarter(a), f2: quarter(b), operator, flags: SHOW });
    const c = fx.checker();
    // (0..6 eighths of a day: 0:00, 3:00, 6:00, 9:00, 12:00, 15:00, 18:00)
    const typed = ['0:00', '3:00', '6:00', '9:00', '12:00', '15:00', '18:00'];
    expect(typed.map((e) => ok(c.check(0, 0, e)))).toEqual(typed.map((_, n) => allowed.includes(n)));
    expect(entries.map((e) => ok(c.check(0, 0, `${Number(e) / 8}`)))).toEqual(entries.map((_, n) => allowed.includes(n)));
  });

  it.each(ops)('a text length %s %s %s allows exactly %j', (operator, a, b, allowed) => {
    const texts = ['', 'a', 'ab', 'abc', 'abcd', 'abcde', 'abcdef'];
    const fx = new DvFixture().add('textLength', { f1: a, f2: b, operator, flags: SHOW });
    const c = fx.checker();
    // (an empty entry is a cleared cell: always allowed)
    expect(texts.map((e) => ok(c.check(0, 0, e)))).toEqual(texts.map((_, n) => n === 0 || allowed.includes(n)));
  });

  it('whole numbers are integers: 2.5 is not one, 2.0 and 1e2 are, text is not', () => {
    expect(judged('whole', '0', '1000', undefined, ['2.5', '2.0', '1e2', 'two', '2,5', '1e400'])).toEqual([false, true, true, false, false, false]);
  });

  it('decimals are any finite number, not text', () => {
    expect(judged('decimal', '-100', '100', undefined, ['2.5', '-99.999', '100.0001', 'abc', '1e2'])).toEqual([true, true, false, false, true]);
  });

  it('a date is a serial of the system, not a negative number, not one past the last date, not text', () => {
    expect(judged('date', '0', '3000000', undefined, ['0', '-1', '2958465', '2958466', 'tomorrow', '2024-02-30'])).toEqual([true, false, true, false, false, false]);
    expect(judged('date', '0', '3000000', undefined, ['2957003', '2957004'], true)).toEqual([true, false]);
    expect(judged('date', '43844', '43844', 'equal', ['2024-01-15'], true)).toEqual([true]);
  });

  it('a time is a day fraction from 0 up to 1, or a time typed in (which the editor stores as its day fraction), not a whole day, not text', () => {
    expect(judged('time', '0', '0.99999', undefined, ['0', '0.5', '1', '1.5', '-0.1', 'noon', '25:00', '12:00 PM', '9:15'])).toEqual([true, true, false, false, false, false, false, true, true]);
  });

  it('a time between 9:00 and 17:00 judges the times typed as the day fractions the editor stores', () => {
    const rule = (raw: string): boolean => judged('time', '0.375', '0.7083333333333334', 'between', [raw])[0] as boolean;
    expect([rule('9:00'), rule('17:00'), rule('10:00 PM'), rule('8:59'), rule('17:00:01'), rule('25:00'), rule('10:00:30'), rule('9:00 am'), rule('ten')]).toEqual([true, true, false, false, false, false, true, true, false]);
  });

  it.each([
    ['9:00', 0.375, 'HH:mm'],
    ['17:00', 17 / 24, 'HH:mm'],
    ['10:00 PM', 22 / 24, 'h:mm AM/PM'],
    [' 10:00 pm ', 22 / 24, 'h:mm AM/PM'],
    ['10:00:30', 36_030 / 86_400, 'HH:mm:ss'],
  ])('the time %j is stored as %j shown as %s', (raw, serial, timeFormat) => {
    expect(timeEntryOf(raw)).toEqual({ serial, timeFormat });
  });

  it.each(['25:00', '10', '10:00:', '', 'noon', '10:60', '١٠:٠٠'])('%j is not a time to store', (raw) => {
    expect(timeEntryOf(raw)).toBeNull();
  });

  it('a text length counts the characters of a number as the number reads (007 is 7: one character), and of text as typed', () => {
    expect(judged('textLength', '3', '3', 'equal', ['007', '123', 'abc', '12345', 'a b'])).toEqual([false, true, true, false, true]);
  });

  it('a bound can be a formula, a date, a name or a cell, made for the cell the rule covers', () => {
    const fx = new DvFixture().put(2, [10, 20]).add('whole', { f1: '$C$1', f2: '$C$2+DATE(1900,1,1)-DATE(1900,1,1)', flags: SHOW });
    const c = fx.checker();
    expect([ok(c.check(0, 0, '9')), ok(c.check(0, 0, '10')), ok(c.check(0, 0, '20')), ok(c.check(0, 0, '21'))]).toEqual([false, true, true, false]);
    const dates = new DvFixture().add('date', { f1: 'DATE(2024,1,1)', f2: 'DATE(2024,12,31)', flags: SHOW }).checker();
    expect([ok(dates.check(0, 0, '2023-12-31')), ok(dates.check(0, 0, '2024-06-15')), ok(dates.check(0, 0, '2025-01-01'))]).toEqual([false, true, false]);
  });

  it('a bound that follows the cell’s own row is relative to the rule’s first cell', () => {
    const fx = new DvFixture().put(1, [5, 10, 15]).add('whole', { f1: 'B1', f2: 'B1+1', ranges: [[0, 0, 2, 0]], flags: SHOW });
    const c = fx.checker();
    expect([ok(c.check(0, 0, '5')), ok(c.check(0, 0, '10')), ok(c.check(1, 0, '10')), ok(c.check(1, 0, '11')), ok(c.check(2, 0, '16')), ok(c.check(2, 0, '17'))]).toEqual([true, false, true, true, true, false]);
  });

  it('a bound that is not a number, is an error or cannot be run makes the rule not applicable: the entry is allowed and it is counted', () => {
    for (const f1 of ['"abc"', '1/0', 'NOSUCHNAME', 'TRUE', 'A5']) {
      const fx = new DvFixture().add('whole', { f1, f2: '10', flags: SHOW });
      const c = fx.checker();
      expect(c.check(0, 0, '99')).toMatchObject({ ok: true, note: 'unevaluable' });
      expect(c.status.unevaluable).toBe(1);
    }
    const unparsed = new DvFixture();
    unparsed.add('whole', { f1: '1', f2: '10', flags: SHOW });
    unparsed.rules[0] = { ...unparsed.rules[0], formula1: { text: 'NOFUNCTION(' } };
    expect(unparsed.checker().check(0, 0, '99')).toMatchObject({ ok: true, note: 'unevaluable' });
  });
});

describe('a list', () => {
  it('typed in is compared exactly after trimming, by text (a number typed in the list is text: 1 and 1.0 are different)', () => {
    const fx = new DvFixture().add('list', { items: ['Yes', ' No ', 'maybe', '1'], flags: SHOW });
    const c = fx.checker();
    expect(['Yes', 'yes', 'No', ' No ', 'Maybe', 'maybe', '1', '1.0', '', 'Y'].map((e) => ok(c.check(0, 0, e)))).toEqual([true, false, true, true, false, true, true, false, true, false]);
    expect(c.options(0, 0)).toEqual({ options: ['Yes', ' No ', 'maybe', '1'], total: 4, truncated: false, over: false });
  });

  it('read from cells is compared without regard to case, and a number by value', () => {
    const fx = new DvFixture().put(2, ['Yes', 'No', 5, 2.5, true, null, 'x']).add('list', { f1: '$C$1:$C$7', flags: SHOW });
    const c = fx.checker();
    expect(['yes', 'NO', '5', '5.0', ' 5 ', '2.5', '2.50', 'true', 'x', 'y', '6'].map((e) => ok(c.check(0, 0, e)))).toEqual([true, true, true, true, true, true, true, true, true, false, false]);
    // (a blank cell is no item; a boolean is its text)
    expect(c.options(0, 0)).toEqual({ options: ['Yes', 'No', '5', '2.5', 'true', 'x'], total: 6, truncated: false, over: false });
  });

  it('read from a row, a 2D range, a name or another sheet gives its items in reading order', () => {
    const fx = new DvFixture().put(2, ['a', 'b']).put(3, ['c', 'd']);
    fx.wb.addSheet('Other');
    fx.wb.setCellValue(fx.wb.getSheetIdByName('Other'), 0, 0, 'z1');
    fx.wb.setCellValue(fx.wb.getSheetIdByName('Other'), 1, 0, 'z2');
    fx.wb.addDefinedName({ name: 'Pick', refersTo: 'Sheet1!$C$1:$D$2' });
    fx.add('list', { f1: '$C$1:$D$2', ranges: [[0, 0, 0, 0]] });
    fx.add('list', { f1: 'Other!$A$1:$A$2', ranges: [[1, 0, 1, 0]] });
    fx.add('list', { f1: 'Pick', ranges: [[2, 0, 2, 0]], flags: SHOW });
    const c = fx.checker();
    expect(c.options(0, 0)?.options).toEqual(['a', 'c', 'b', 'd']);
    expect(c.options(1, 0)?.options).toEqual(['z1', 'z2']);
    expect(c.options(2, 0)?.options).toEqual(['a', 'c', 'b', 'd']);
    expect([ok(c.check(2, 0, 'D')), ok(c.check(2, 0, 'e'))]).toEqual([true, false]);
  });

  it('a formula that gives one value is a list of one, and one that is an error is no list (the entry is allowed and it is counted)', () => {
    const fx = new DvFixture().add('list', { f1: '"x"&"y"', ranges: [[0, 0, 0, 0]], flags: SHOW }).add('list', { f1: '1/0', ranges: [[1, 0, 1, 0]], flags: SHOW });
    const c = fx.checker();
    expect(c.options(0, 0)?.options).toEqual(['xy']);
    expect(ok(c.check(0, 0, 'XY'))).toBe(true);
    expect(c.options(1, 0)).toBeUndefined();
    expect(c.check(1, 0, 'anything')).toMatchObject({ ok: true, note: 'unevaluable' });
    expect(c.status.unevaluable).toBeGreaterThan(0);
  });

  it('is not offered when the file hides the arrow (the file’s showDropDown flag), but still judges', () => {
    const fx = new DvFixture().add('list', { items: ['a', 'b'], flags: { ...SHOW, hideDropDown: true } });
    const c = fx.checker();
    expect(c.options(0, 0)).toBeUndefined();
    expect(ok(c.check(0, 0, 'c'))).toBe(false);
  });

  it('is not offered by a cell that has no list rule', () => {
    const fx = new DvFixture().add('whole', { f1: '1', f2: '2' });
    expect(fx.checker().options(0, 0)).toBeUndefined();
    expect(fx.checker().options(500, 0)).toBeUndefined();
  });

  it('shows at most the options it may, each cut, and says how many there are; a list over what is read is cut and told', () => {
    const values = Array.from({ length: 1200 }, (_, i) => (i === 0 ? 'x'.repeat(400) : `item ${i}`));
    const fx = new DvFixture().put(2, values).add('list', { f1: '$C$1:$C$1200', flags: SHOW });
    const c = fx.checker();
    const options = c.options(0, 0);
    expect(options?.options).toHaveLength(MAX_DV_DROPDOWN_OPTIONS);
    expect(options?.options[0]).toHaveLength(MAX_DV_OPTION_CHARS);
    expect(options).toMatchObject({ total: 1200, truncated: true, over: false });
    // (every item is judged, the shown ones or not)
    expect(ok(c.check(0, 0, 'item 1199'))).toBe(true);
    const small = fx.checker({ listItems: 100 });
    expect(small.options(0, 0)).toMatchObject({ total: 100, truncated: true, over: true });
    expect(ok(small.check(0, 0, 'item 1199'))).toBe(false);
    expect(fx.checker({ options: 5 }).options(0, 0)).toMatchObject({ total: 1200, truncated: true });
  });

  it('a relative source is read for each cell (a dependent list)', () => {
    const fx = new DvFixture().put(2, ['a1', 'a2']).put(3, ['b1', 'b2']).add('list', { f1: 'C1:C2', ranges: [[0, 0, 0, 1]], flags: SHOW });
    const c = fx.checker();
    expect(c.options(0, 0)?.options).toEqual(['a1', 'a2']);
    expect(c.options(0, 1)?.options).toEqual(['b1', 'b2']);
    expect([ok(c.check(0, 1, 'b2')), ok(c.check(0, 1, 'a2'))]).toEqual([true, false]);
  });

  it('is the same list for every cell of an absolute source (read once for the operation)', () => {
    const fx = new DvFixture().put(2, ['a', 'b']).add('list', { f1: '$C$1:$C$2', flags: SHOW });
    const c = fx.checker();
    for (let r = 0; r < 20; r++) expect(c.check(r, 0, 'a').ok).toBe(true);
    // (the cells change between operations: `begin` drops what was read)
    fx.wb.setCellValue(undefined, 0, 2, 'changed');
    expect(ok(c.check(0, 0, 'a'))).toBe(true);
    c.begin();
    expect([ok(c.check(0, 0, 'a')), ok(c.check(0, 0, 'changed'))]).toEqual([false, true]);
  });
});

describe('a custom formula', () => {
  it('is run with the entry in the cell: a unique value, a number, a text of a length', () => {
    const fx = new DvFixture().put(0, ['a', 'b', 'c']).add('custom', { f1: 'COUNTIF($A$1:$A$10,A4)=1', ranges: [[3, 0, 5, 0]], flags: SHOW });
    const c = fx.checker();
    // (A4 is covered: it is empty, and the entry stands in it; 'a' is in A1, and counting is without regard to case)
    expect([ok(c.check(3, 0, 'a')), ok(c.check(3, 0, 'z')), ok(c.check(4, 0, 'z')), ok(c.check(5, 0, 'B'))]).toEqual([false, true, true, false]);
    const digits = new DvFixture().add('custom', { f1: 'AND(ISNUMBER(A1),A1>0)', flags: SHOW }).checker();
    expect([ok(digits.check(0, 0, '5')), ok(digits.check(0, 0, '-5')), ok(digits.check(0, 0, 'x')), ok(digits.check(7, 0, '8'))]).toEqual([true, false, false, true]);
    const long = new DvFixture().add('custom', { f1: 'LEN(A1)<=3', flags: SHOW }).checker();
    expect([ok(long.check(0, 0, 'abc')), ok(long.check(0, 0, 'abcd'))]).toEqual([true, false]);
  });

  it('reads the entry in a whole column or row range as well, and other cells as they are', () => {
    const fx = new DvFixture().put(1, [1, 2]).add('custom', { f1: 'SUM(A:A)+SUM(B1:B2)=SUM(A:A)+3', flags: SHOW });
    const c = fx.checker();
    expect(ok(c.check(0, 0, '4'))).toBe(true);
    const row = new DvFixture().add('custom', { f1: 'SUM(1:1)=9', flags: SHOW }).checker();
    expect([ok(row.check(0, 0, '9')), ok(row.check(0, 0, '8'))]).toEqual([true, false]);
  });

  it('is true for a true boolean or a number that is not 0, false for 0, text, an error and a formula that cannot run', () => {
    const results: Array<[string, boolean]> = [['TRUE', true], ['FALSE', false], ['1', true], ['0', false], ['-3', true], ['"x"', false], ['1/0', false], ['A1:A2', false]];
    for (const [f1, want] of results) {
      const fx = new DvFixture().add('custom', { f1, flags: SHOW });
      expect([f1, ok(fx.checker().check(0, 0, 'q'))]).toEqual([f1, want]);
    }
  });

  it('is not applied when the engine cannot run it (a function it does not have): the entry is allowed and it is counted', () => {
    const fx = new DvFixture().add('custom', { f1: 'NOSUCH()', flags: SHOW });
    const c = fx.checker();
    expect(c.check(0, 0, 'q')).toMatchObject({ ok: true, note: 'unevaluable' });
    expect(c.status.unevaluable).toBe(1);
  });

  it('does not change the cell, and is not told to the graph: the cell holds what it held after the run', () => {
    const fx = new DvFixture().put(0, ['kept']).add('custom', { f1: 'A1="x"', flags: SHOW });
    const c = fx.checker();
    expect(ok(c.check(0, 0, 'x'))).toBe(true);
    expect(fx.wb.getCell(undefined, 0, 0)?.value).toBe('kept');
    expect(ok(c.check(0, 0, 'x'))).toBe(true);
  });
});

describe('the rule of a cell, its messages and its prompt', () => {
  it('is the first by id when two cover a cell, and none for a cell no rule covers', () => {
    const fx = new DvFixture().add('whole', { id: 'v00002', f1: '1', f2: '1', ranges: [[0, 0, 5, 0]], flags: SHOW }).add('textLength', { id: 'v00001', f1: '1', f2: '9', ranges: [[0, 0, 0, 0], [3, 0, 3, 0]], flags: SHOW });
    const c = fx.checker();
    expect(c.ruleAt(0, 0)?.id).toBe('v00001');
    expect(c.ruleAt(3, 0)?.id).toBe('v00001');
    expect(c.ruleAt(1, 0)?.id).toBe('v00002');
    expect(c.ruleAt(9, 9)).toBeUndefined();
    expect(c.check(9, 9, 'anything')).toEqual({ ok: true });
  });

  it('shows the message of the file with its title; the defaults when there are none', () => {
    const fx = new DvFixture().add('whole', { f1: '1', f2: '2', ranges: [[0, 0, 0, 0]], flags: { showErrorMessage: true, errorTitle: 'Oops', error: 'Use 1 or 2.' } }).add('whole', { f1: '1', f2: '2', ranges: [[1, 0, 1, 0]], flags: SHOW });
    const c = fx.checker();
    expect(c.check(0, 0, '9')).toMatchObject({ ok: false, style: 'stop', title: 'Oops', message: 'Use 1 or 2.' });
    expect(c.check(1, 0, '9')).toMatchObject({ ok: false, style: 'stop', title: DV_DEFAULT_TITLE, message: DV_DEFAULT_MESSAGE });
  });

  it.each([['warning'], ['information'], [undefined]] as const)('has the error style %s', (style) => {
    const fx = new DvFixture().add('whole', { f1: '1', f2: '2', flags: { ...SHOW, ...(style === undefined ? {} : { errorStyle: style }) } });
    expect(fx.checker().check(0, 0, '9')).toMatchObject({ ok: false, style: style ?? 'stop' });
  });

  it('allows what it would reject when the file does not show the error (showErrorMessage off), and says why', () => {
    const fx = new DvFixture().add('whole', { f1: '1', f2: '2' });
    expect(fx.checker().check(0, 0, '9')).toMatchObject({ ok: true, note: 'silent' });
  });

  it('allows a cleared cell and a formula typed in without judging them, whatever the rule', () => {
    const fx = new DvFixture().add('whole', { f1: '1', f2: '2', flags: SHOW });
    const c = fx.checker();
    expect(c.check(0, 0, '')).toMatchObject({ ok: true, note: 'blank' });
    expect(c.check(0, 0, '=99')).toMatchObject({ ok: true, note: 'formula' });
  });

  it('a rule of type none allows anything and only shows its prompt', () => {
    const fx = new DvFixture().add('none', { flags: { showInputMessage: true, promptTitle: 'Note', prompt: 'Type here', ...SHOW } });
    const c = fx.checker();
    expect(c.check(0, 0, 'whatever')).toMatchObject({ ok: true });
    expect(c.prompt(0, 0)).toEqual({ title: 'Note', message: 'Type here' });
  });

  it('has a prompt only when the rule shows it and has text for it, and not when the sheet disables prompts', () => {
    const fx = new DvFixture()
      .add('whole', { f1: '1', f2: '2', ranges: [[0, 0, 0, 0]], flags: { showInputMessage: true, prompt: 'Just a message' } })
      .add('whole', { f1: '1', f2: '2', ranges: [[1, 0, 1, 0]], flags: { showInputMessage: true, promptTitle: 'Just a title' } })
      .add('whole', { f1: '1', f2: '2', ranges: [[2, 0, 2, 0]], flags: { showInputMessage: true } })
      .add('whole', { f1: '1', f2: '2', ranges: [[3, 0, 3, 0]], flags: { prompt: 'Not shown' } });
    const c = fx.checker();
    expect([c.prompt(0, 0), c.prompt(1, 0), c.prompt(2, 0), c.prompt(3, 0), c.prompt(9, 0)]).toEqual([{ message: 'Just a message' }, { title: 'Just a title' }, undefined, undefined, undefined]);
    fx.wb.setDataValidations(fx.sheet.id, fx.rules, { disablePrompts: true });
    expect(fx.wb.getDvChecker(fx.sheet.id).prompt(0, 0)).toBeUndefined();
  });
});

describe('the bounds of an operation', () => {
  it('does not run a formula that is estimated to cost more than a run may (a million cells of an array), allows the entry and counts it', () => {
    const fx = new DvFixture().add('custom', { f1: 'SUM(SEQUENCE(2000000))>0', flags: SHOW });
    const c = fx.checker();
    expect(c.check(0, 0, 'x')).toMatchObject({ ok: true, note: 'tooExpensive' });
    expect(c.status.tooExpensive).toBe(1);
  });

  it('stops running formulas when an operation has used its work, and says the cells were not judged', () => {
    const fx = new DvFixture().add('custom', { f1: 'LEN(A1)>0', flags: SHOW });
    const c = fx.checker({ work: 30 });
    const verdicts = Array.from({ length: 10 }, (_, i) => c.check(i, 0, 'x'));
    expect(verdicts.filter((v) => v.ok && v.note === undefined).length).toBeGreaterThan(0);
    expect(verdicts.some((v) => v.ok && v.note === 'overBudget')).toBe(true);
    expect(c.status.overBudget).toBeGreaterThan(0);
    // (a new operation has its work again)
    c.begin();
    expect(c.check(0, 0, 'x')).toEqual(expect.objectContaining({ ok: true }));
    expect((c.check(0, 0, 'x') as { note?: string }).note).toBeUndefined();
  });

  it('stops looking at the rules of the sheet when an operation has used its looks, and allows the entry', () => {
    const fx = new DvFixture();
    for (let i = 0; i < 20; i++) fx.add('whole', { f1: '1', f2: '1', ranges: [[i, 5, i, 5]], flags: SHOW });
    const c = fx.checker({ probes: 30 });
    const notes = Array.from({ length: 20 }, (_, i) => (c.check(i, 5, '9') as { note?: string }).note);
    expect(notes.includes('overBudget')).toBe(true);
    expect(c.status.overBudget).toBeGreaterThan(0);
    expect(c.ruleAt(19, 5)).toBeUndefined();
    expect(c.options(19, 5)).toBeUndefined();
    expect(c.prompt(19, 5)).toBeUndefined();
  });

  it('a formula that asks for more room than a run has (a text of a million characters) is not run: the entry is allowed and it is counted', () => {
    const fx = new DvFixture().add('custom', { f1: 'LEN(REPT("abcdefghij",90000))>0', flags: SHOW });
    const c = fx.checker();
    expect(c.check(0, 0, 'x')).toMatchObject({ ok: true, note: 'tooExpensive' });
    expect(c.status.tooExpensive).toBe(1);
    // (it is not run again: it asked for more than a run has, for any cell)
    expect(c.check(1, 0, 'x')).toMatchObject({ ok: true, note: 'unevaluable' });
    expect(c.status.tooExpensive).toBe(1);
  });

  it('follows the rules when they change (a new rule is found without a new checker)', () => {
    const fx = new DvFixture().add('whole', { f1: '1', f2: '2', flags: SHOW });
    const c = fx.checker();
    expect(ok(c.check(0, 0, '9'))).toBe(false);
    fx.wb.setDataValidations(fx.sheet.id, []);
    expect(ok(c.check(0, 0, '9'))).toBe(true);
  });
});

describe('a checker never throws', () => {
  const host = (overrides: Partial<DvHost>): DvHost => {
    const fx = new DvFixture().add('custom', { f1: 'A1>0', ranges: [[0, 0, 0, 0]], flags: SHOW }).add('list', { f1: '$C$1:$C$2', ranges: [[1, 0, 1, 0]], flags: SHOW });
    fx.checker();
    return { sheet: fx.sheet, runner: () => { throw new Error('runner'); }, dateSystem: () => 1900, ...overrides };
  };

  it('whatever the runner does: a throwing compile, run or room check is an entry that is allowed and counted', () => {
    const c: DvChecker = createDvChecker(host({}));
    expect(c.check(0, 0, 'x')).toEqual({ ok: true, note: 'error' });
    expect(c.options(1, 0)).toBeUndefined();
    expect(c.status.errors).toBe(2);
    const bad = createDvChecker({ ...host({}), sheet: { ...(host({}).sheet as object), getDvSettings: () => { throw new Error('settings'); }, getDataValidations: () => { throw new Error('rules'); }, getDvVersion: () => 'x' } as never });
    expect(bad.check(0, 0, 'x')).toEqual({ ok: true, note: 'error' });
    expect(bad.ruleAt(0, 0)).toBeUndefined();
    expect(bad.status.errors).toBe(2);
  });

  it('whatever the sheet does when it is asked for a prompt, or for what the rules are', () => {
    const fx = new DvFixture().add('none', { flags: { showInputMessage: true, prompt: 'p' } });
    fx.checker();
    const c = createDvChecker({ sheet: Object.assign(Object.create(fx.sheet), { getDvSettings: () => { throw new Error('x'); } }), runner: () => { throw new Error('r'); }, dateSystem: () => 1900 });
    expect(c.prompt(0, 0)).toBeUndefined();
    expect(c.status.errors).toBe(1);
  });
});
