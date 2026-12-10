import type { CfKind } from './conditional-format';
import { CF_ICON_SET_SIZES } from './conditional-format';
import { createCfPainter, mixColors, scaleColor, scanCells } from './cf-eval';
import type { SheetImpl } from './sheet';
import { dateToSerial } from './number-format/dates';
import { BOLD, CfFixture, isBold } from './test-support/cf-eval-support';

// The reading of each kind of rule (documentation/sheets/conditional-formatting.md), as oracle tables over the real workbook, the real model of rules and the real painter. A rule formats a cell with bold here so that
// "the rows where the rule is true" is read from what is painted.

const rows = (f: CfFixture, count: number): number[] => f.rowsWhere(count, isBold);

/** The rules over column A with these values, one rule, bold when true. */
function one(values: readonly unknown[], kind: CfKind | ((f: (t: string) => ReturnType<CfFixture['f']>) => CfKind), extra: (f: CfFixture) => void = () => undefined): CfFixture {
  const f = new CfFixture();
  f.put(0, values);
  extra(f);
  return f.add(kind, { format: BOLD }).apply();
}

describe('cellIs: the engine’s own comparison, with a table of values of every sort', () => {
  // rows:        0  1   2   3      4      5    6     7    8  9
  const values = [1, 5, 10, 'abc', 'ABC', 'b', null, '5', 0, 5];
  const table: Array<[string, string[], number[]]> = [
    ['equal', ['5'], [1, 9]],
    ['equal', ['"ABC"'], [3, 4]],
    // (a blank is the zero value of the other side: it equals 0)
    ['equal', ['0'], [6, 8]],
    ['notEqual', ['5'], [0, 2, 3, 4, 5, 6, 7, 8]],
    // (text is greater than any number by the engine's ordering, which compares them as text; the text "5" is the number 5)
    ['greaterThan', ['5'], [2, 3, 4, 5]],
    ['greaterThanOrEqual', ['5'], [1, 2, 3, 4, 5, 7, 9]],
    ['lessThan', ['5'], [0, 6, 8]],
    ['lessThanOrEqual', ['5'], [0, 1, 6, 7, 8, 9]],
    ['between', ['1', '5'], [0, 1, 7, 9]],
    ['notBetween', ['1', '5'], [2, 3, 4, 5, 6, 8]],
    ['greaterThan', ['"b"'], []],
    ['lessThan', ['"b"'], [0, 1, 2, 3, 4, 6, 7, 8, 9]],
  ];

  it.each(table)('%s %j is true of rows %j', (operator, operands, expected) => {
    const f = one(values, (m) => ({ kind: 'cellIs', operator: operator as 'equal', formulas: operands.map(m) }));
    expect(rows(f, 10)).toEqual(expected);
  });

  it('compares with a cell (absolute) and with a cell relative to the anchor, as a cell’s own formula would', () => {
    const absolute = one([1, 5, 10], (m) => ({ kind: 'cellIs', operator: 'greaterThan', formulas: [m('$C$1')] }), (f) => f.put(2, [5]));
    expect(rows(absolute, 3)).toEqual([2]);
    const relative = one([1, 5, 10], (m) => ({ kind: 'cellIs', operator: 'greaterThan', formulas: [m('C1')] }), (f) => f.put(2, [2, 5, 3]));
    expect(rows(relative, 3)).toEqual([2]);
  });

  it('is false when an operand is an error, and counts the error', () => {
    const f = one([1, 2], (m) => ({ kind: 'cellIs', operator: 'greaterThan', formulas: [m('1/0')] }));
    expect(rows(f, 2)).toEqual([]);
    expect((f.painter as NonNullable<typeof f.painter>).status.errors).toBeGreaterThan(0);
    const between = one([1, 2], (m) => ({ kind: 'cellIs', operator: 'between', formulas: [m('0'), m('1/0')] }));
    expect(rows(between, 2)).toEqual([]);
  });

  it('compares booleans as the engine does (a boolean equals only a boolean; ordered, it is the number 1 or 0)', () => {
    const f = one([true, false, 1], (m) => ({ kind: 'cellIs', operator: 'equal', formulas: [m('TRUE')] }));
    expect(rows(f, 3)).toEqual([0]);
  });
});

describe('expression: the truth of the engine’s IF', () => {
  const sheetWith = (text: string, extra: (f: CfFixture) => void = () => undefined, values: readonly unknown[] = [1, 2, 3, 4, 5]): CfFixture => one(values, (m) => ({ kind: 'expression', formula: m(text) }), (f) => (f.put(1, [5, 4, 3, 2, 1]), extra(f)));

  it.each([
    ['A1>B1', [3, 4]],
    ['MOD(A1,2)=0', [1, 3]],
    ['TRUE', [0, 1, 2, 3, 4]],
    ['FALSE', []],
    // (a number is true unless it is 0; text, a blank and an error are false)
    ['A1-1', [1, 2, 3, 4]],
    ['0', []],
    ['"text"', []],
    ['1/0', []],
    ['NOSUCHCELL', []],
    ['AND(A1>1,B1>1)', [1, 2, 3]],
    ['$B$1>4', [0, 1, 2, 3, 4]],
    ['ISNUMBER(A1)', [0, 1, 2, 3, 4]],
  ])('%s is true of rows %j', (text, expected) => {
    expect(rows(sheetWith(text), 5)).toEqual(expected);
  });

  it('takes the first value of an array result', () => {
    expect(rows(sheetWith('A1:A2>1'), 5)).toEqual([1, 2, 3, 4]);
    expect(rows(sheetWith('{1,0}'), 5)).toEqual([0, 1, 2, 3, 4]);
  });

  it('evaluates relative references against the cell shown, from the anchor of the rule’s FIRST range', () => {
    // the rule is on A1:A5 and C1:C5 with the formula `A1>1` written for A1: for C3 it reads C3, for A3 it reads A3
    const f = new CfFixture();
    f.put(0, [1, 1, 1, 1, 1]).put(2, [5, 5, 5, 5, 5]);
    f.add((m) => ({ kind: 'expression', formula: m('A1>1') }), { format: BOLD, ranges: [[0, 0, 4, 0], [0, 2, 4, 2]] }).apply();
    expect(f.rowsWhere(5, isBold, 0)).toEqual([]);
    expect(f.rowsWhere(5, isBold, 2)).toEqual([0, 1, 2, 3, 4]);
  });

  it('reads another sheet and a defined name, as a cell’s formula does', () => {
    const f = new CfFixture();
    f.put(0, [1, 2, 3, 4]);
    const other = f.wb.addSheet('Other');
    f.wb.setCellValue(other.id, 0, 0, 2);
    f.wb.addDefinedName({ name: 'Limit', refersTo: 'Other!$A$1' });
    f.add((m) => ({ kind: 'expression', formula: m('A1>Other!$A$1') }), { format: BOLD }).apply();
    expect(rows(f, 4)).toEqual([2, 3]);
    const named = new CfFixture();
    named.put(0, [1, 2, 3, 4]);
    named.wb.addDefinedName({ name: 'Limit', refersTo: 'Sheet1!$A$2' });
    named.add((m) => ({ kind: 'expression', formula: m('A1>Limit') }), { format: BOLD }).apply();
    expect(rows(named, 4)).toEqual([2, 3]);
  });

  it('reads the stored value of a formula cell and never calculates one', () => {
    const f = new CfFixture();
    f.put(0, [1, 2, 3]);
    f.wb.setFormula(undefined, 0, 1, '=A1*10');
    f.wb.setFormula(undefined, 1, 1, '=A2*10');
    f.wb.setFormula(undefined, 2, 1, '=A3*10');
    f.add((m) => ({ kind: 'expression', formula: m('B1>15') }), { format: BOLD }).apply();
    expect(rows(f, 3)).toEqual([1, 2]);
    // (the rule's own cells are formula cells here and the rule reads them as it reads any other)
    f.wb.setCellValue(undefined, 0, 0, 9);
    expect(rows(f, 3)).toEqual([0, 1, 2]);
  });

  it('a rule formula that reads cells another rule formats is no cycle (a rule is not a cell)', () => {
    const f = new CfFixture();
    f.put(0, [1, 2, 3]).put(1, [3, 2, 1]);
    f.add((m) => ({ kind: 'expression', formula: m('B1>A1') }), { format: BOLD, ranges: [[0, 0, 2, 0]] });
    f.add((m) => ({ kind: 'expression', formula: m('A1>B1') }), { format: BOLD, ranges: [[0, 1, 2, 1]] }).apply();
    expect(f.rowsWhere(3, isBold, 0)).toEqual([0]);
    expect(f.rowsWhere(3, isBold, 1)).toEqual([2]);
  });
});

describe('top10', () => {
  const tens = [10, 20, 30, 40, 50, 60, 70, 80, 90, 100];
  it.each<[string, Partial<Extract<CfKind, { kind: 'top10' }>>, number[]]>([
    ['top 3', { rank: 3 }, [7, 8, 9]],
    ['bottom 2', { rank: 2, bottom: true }, [0, 1]],
    ['top 20 percent of 10 values is 2', { rank: 20, percent: true }, [8, 9]],
    ['bottom 50 percent', { rank: 50, percent: true, bottom: true }, [0, 1, 2, 3, 4]],
    ['a percentage that rounds down to 0 is still one value', { rank: 5, percent: true }, [9]],
    ['a rank over the count is all of them', { rank: 50 }, [0, 1, 2, 3, 4, 5, 6, 7, 8, 9]],
    ['100 percent is all of them', { rank: 100, percent: true }, [0, 1, 2, 3, 4, 5, 6, 7, 8, 9]],
  ])('%s', (_name, over, expected) => {
    expect(rows(one(tens, { kind: 'top10', rank: 1, ...over } as CfKind), 10)).toEqual(expected);
  });

  it('includes ties (more cells than the rank), and counts only numbers: text, blanks and booleans are not values and are never formatted', () => {
    expect(rows(one([5, 5, 3, 1], { kind: 'top10', rank: 1 }), 4)).toEqual([0, 1]);
    expect(rows(one([5, 5, 3, 1], { kind: 'top10', rank: 2 }), 4)).toEqual([0, 1]);
    expect(rows(one([5, 5, 3, 1], { kind: 'top10', rank: 3 }), 4)).toEqual([0, 1, 2]);
    expect(rows(one([1, 'x', null, true, 9, 5], { kind: 'top10', rank: 2 }), 6)).toEqual([4, 5]);
    expect(rows(one(['x', null], { kind: 'top10', rank: 2 }), 2)).toEqual([]);
  });

  it('a percentage of the count that is not whole is rounded down (50 percent of 5 values is 2, not 3)', () => {
    const five = [10, 20, 30, 40, 50];
    expect(rows(one(five, { kind: 'top10', rank: 50, percent: true }), 5)).toEqual([3, 4]);
    expect(rows(one(five, { kind: 'top10', rank: 50, percent: true, bottom: true }), 5)).toEqual([0, 1]);
  });
});

describe('aboveAverage', () => {
  it.each<[string, Partial<Extract<CfKind, { kind: 'aboveAverage' }>>, number[]]>([
    ['above the mean (4)', {}, [4]],
    ['at or above', { equalAverage: true }, [3, 4]],
    ['below', { below: true }, [0, 1, 2]],
    ['at or below', { below: true, equalAverage: true }, [0, 1, 2, 3]],
  ])('%s', (_name, over, expected) => {
    expect(rows(one([1, 2, 3, 4, 10], { kind: 'aboveAverage', ...over }), 5)).toEqual(expected);
  });

  it('takes the value on the average line for the average through float noise (the mean of 0.1, 0.2 and 0.3 is 0.20000000000000004)', () => {
    const values = [0.1, 0.2, 0.3];
    expect(rows(one(values, { kind: 'aboveAverage' }), 3)).toEqual([2]);
    expect(rows(one(values, { kind: 'aboveAverage', equalAverage: true }), 3)).toEqual([1, 2]);
    expect(rows(one(values, { kind: 'aboveAverage', below: true }), 3)).toEqual([0]);
    expect(rows(one(values, { kind: 'aboveAverage', below: true, equalAverage: true }), 3)).toEqual([0, 1]);
  });

  it('uses the sample standard deviation for stdDev (mean 5, deviation 2.138 for these values)', () => {
    const values = [2, 4, 4, 4, 5, 5, 7, 9];
    expect(rows(one(values, { kind: 'aboveAverage', stdDev: 1 }), 8)).toEqual([7]);
    expect(rows(one(values, { kind: 'aboveAverage', stdDev: 2 }), 8)).toEqual([]);
    expect(rows(one(values, { kind: 'aboveAverage', below: true, stdDev: 1 }), 8)).toEqual([0]);
  });

  it('the edge is the sample deviation, not the population one (mean + 1 deviation is 7.14 for the sample and 7.0 for the population)', () => {
    // (7.1 is over the population edge and under the sample edge)
    const values = [2, 4, 4, 4, 5, 5, 7.1, 9];
    expect(rows(one(values, { kind: 'aboveAverage', stdDev: 1 }), 8)).toEqual([7]);
  });

  it('one value is not above its own average; text and blanks are not counted and are not formatted', () => {
    expect(rows(one([5], { kind: 'aboveAverage' }), 1)).toEqual([]);
    expect(rows(one([1, 'x', null, 9], { kind: 'aboveAverage' }), 4)).toEqual([3]);
    expect(rows(one(['x'], { kind: 'aboveAverage' }), 1)).toEqual([]);
  });
});

describe('duplicateValues and uniqueValues', () => {
  //              0    1    2    3  4  5    6     7   8     9
  const values = ['a', 'A', 'b', 1, 1, '1', null, '', 'B ', 'x'];
  it('duplicates: text without regard to case, numbers by value; the text "1" is not the number 1; blanks are never formatted', () => {
    expect(rows(one(values, { kind: 'duplicateValues' }), 10)).toEqual([0, 1, 3, 4]);
  });
  it('unique: what occurs once', () => {
    expect(rows(one(values, { kind: 'duplicateValues', unique: true }), 10)).toEqual([2, 5, 8, 9]);
  });
  it('booleans are values too, and only the rule’s own ranges are counted', () => {
    expect(rows(one([true, true, false], { kind: 'duplicateValues' }), 3)).toEqual([0, 1]);
    const f = new CfFixture();
    f.put(0, [1, 2, 1, 3]);
    f.add({ kind: 'duplicateValues' }, { format: BOLD, ranges: [[0, 0, 1, 0]] }).apply();
    expect(rows(f, 4)).toEqual([]);
  });
  it('counts the cells of overlapping ranges once', () => {
    const f = new CfFixture();
    f.put(0, [1, 2, 3]);
    f.add({ kind: 'duplicateValues' }, { format: BOLD, ranges: [[0, 0, 2, 0], [1, 0, 2, 0]] }).apply();
    expect(rows(f, 3)).toEqual([]);
  });
});

describe('text rules', () => {
  //              0            1            2        3         4      5     6
  const values = ['Apple pie', 'pineapple', 'APPLE', 'banana', 12345, null, 'a?c'];
  it.each<[string, 'contains' | 'notContains' | 'beginsWith' | 'endsWith', string, number[]]>([
    ['contains apple, without regard to case', 'contains', 'apple', [0, 1, 2]],
    ['does not contain apple (a blank does not)', 'notContains', 'apple', [3, 4, 5, 6]],
    ['begins with apple', 'beginsWith', 'apple', [0, 2]],
    ['ends with apple', 'endsWith', 'apple', [1, 2]],
    ['a number is its text', 'contains', '234', [4]],
    ['? is not a wildcard', 'contains', 'a?c', [6]],
    ['* is not a wildcard', 'contains', 'a*e', []],
  ])('%s', (_name, match, text, expected) => {
    expect(rows(one(values, { kind: 'containsText', match, text }), 7)).toEqual(expected);
  });
});

describe('timePeriod', () => {
  // today is Wednesday 13 March 2024; weeks begin on Sunday
  const today = new Date(2024, 2, 13, 15, 30);
  const day = (y: number, m: number, d: number, system: 1900 | 1904 = 1900): number => dateToSerial(y, m, d, system) as number;
  const days: Array<[string, [number, number, number]]> = [
    ['29 Feb', [2024, 2, 29]], ['2 Mar', [2024, 3, 2]], ['3 Mar', [2024, 3, 3]], ['6 Mar', [2024, 3, 6]], ['7 Mar', [2024, 3, 7]], ['9 Mar', [2024, 3, 9]], ['10 Mar', [2024, 3, 10]],
    ['12 Mar', [2024, 3, 12]], ['13 Mar', [2024, 3, 13]], ['14 Mar', [2024, 3, 14]], ['16 Mar', [2024, 3, 16]], ['17 Mar', [2024, 3, 17]], ['23 Mar', [2024, 3, 23]], ['24 Mar', [2024, 3, 24]], ['1 Apr', [2024, 4, 1]],
  ];
  // the rows of `days` each period is true of
  const names = days.map(([n]) => n);
  const expected: Array<[string, string[]]> = [
    ['today', ['13 Mar']],
    ['yesterday', ['12 Mar']],
    ['tomorrow', ['14 Mar']],
    ['last7Days', ['7 Mar', '9 Mar', '10 Mar', '12 Mar', '13 Mar']],
    ['thisWeek', ['10 Mar', '12 Mar', '13 Mar', '14 Mar', '16 Mar']],
    ['lastWeek', ['3 Mar', '6 Mar', '7 Mar', '9 Mar']],
    ['nextWeek', ['17 Mar', '23 Mar']],
    ['thisMonth', ['2 Mar', '3 Mar', '6 Mar', '7 Mar', '9 Mar', '10 Mar', '12 Mar', '13 Mar', '14 Mar', '16 Mar', '17 Mar', '23 Mar', '24 Mar']],
    ['lastMonth', ['29 Feb']],
    ['nextMonth', ['1 Apr']],
  ];

  describe.each([[1900], [1904]] as const)('in the %i date system', (system) => {
    it.each(expected)('%s', (period, expectedDays) => {
      const f = new CfFixture(system === 1904);
      f.put(0, days.map(([, [y, m, d]]) => day(y, m, d, system)));
      f.add({ kind: 'timePeriod', period: period as 'today' }, { format: BOLD }).apply();
      f.paint({ now: () => today });
      expect(rows(f, days.length).map((r) => names[r])).toEqual(expectedDays);
    });
  });

  it('uses the whole-day part of a serial, and nothing that is not a number', () => {
    const f = new CfFixture();
    f.put(0, [day(2024, 3, 13) + 0.75, day(2024, 3, 14) - 0.01, day(2024, 3, 14), 'x', true, null]);
    f.add({ kind: 'timePeriod', period: 'today' }, { format: BOLD }).apply();
    f.paint({ now: () => today });
    // (the second is 13.99 days into the day before tomorrow: still today)
    expect(rows(f, 6)).toEqual([0, 1]);
  });

  it('uses the clock the painter is given, and asks again each frame (a new day gives new results)', () => {
    const f = new CfFixture();
    f.put(0, [day(2024, 3, 13), day(2024, 3, 14)]);
    f.add({ kind: 'timePeriod', period: 'today' }, { format: BOLD }).apply();
    let now = today;
    f.paint({ now: () => now });
    expect(rows(f, 2)).toEqual([0]);
    const before = f.painter?.version;
    now = new Date(2024, 2, 14, 0, 1);
    expect(rows(f, 2)).toEqual([1]);
    expect(f.painter?.version).not.toBe(before);
  });

  it('a date out of the range of the system is no date', () => {
    const f = new CfFixture();
    f.put(0, [3_000_000, -5]);
    for (const period of ['thisMonth', 'thisWeek'] as const) f.add({ kind: 'timePeriod', period }, { format: BOLD });
    f.apply().paint({ now: () => today });
    expect(rows(f, 2)).toEqual([]);
  });

  it('a clock with a date no system holds gives no period at all', () => {
    const f = new CfFixture();
    f.put(0, [day(2024, 3, 13)]);
    f.add({ kind: 'timePeriod', period: 'today' }, { format: BOLD }).apply();
    f.paint({ now: () => new Date(NaN) });
    expect(rows(f, 1)).toEqual([]);
  });
});

describe('colorScale', () => {
  const two = (min: string, max: string) => ({ kind: 'colorScale' as const, stops: [{ value: { type: 'min' as const }, color: min }, { value: { type: 'max' as const }, color: max }] });
  const fills = (f: CfFixture, n: number): Array<string | undefined> => f.column(n).map((p) => p?.fill);

  it('interpolates two stops linearly in red, green and blue, and rounds', () => {
    const f = one([0, 50, 100, 25], two('#000000', '#ffffff'));
    expect(fills(f, 4)).toEqual(['#000000', '#808080', '#ffffff', '#404040']);
  });

  it('three stops with a percentile, a number and the ends, clamped outside the ends', () => {
    const f = one([0, 10, 20, 30, 100], { kind: 'colorScale', stops: [{ value: { type: 'min' }, color: '#ff0000' }, { value: { type: 'percentile', value: 50 }, color: '#ffff00' }, { value: { type: 'max' }, color: '#00ff00' }] });
    expect(fills(f, 5)).toEqual(['#ff0000', '#ff8000', '#ffff00', '#dfff00', '#00ff00']);
    const clamped = one([-50, 50, 150], { kind: 'colorScale', stops: [{ value: { type: 'num', value: 0 }, color: '#000000' }, { value: { type: 'num', value: 100 }, color: '#ffffff' }] });
    expect(fills(clamped, 3)).toEqual(['#000000', '#808080', '#ffffff']);
  });

  it('a range of numbers whose span overflows (1e308 and -1e308) puts 0 in the middle: the span is not Infinity', () => {
    expect(fills(one([1e308, -1e308, 0], two('#000000', '#ffffff')), 3)).toEqual(['#ffffff', '#000000', '#808080']);
    const percent = one([1e308, -1e308, 0], { kind: 'colorScale', stops: [{ value: { type: 'percent', value: 0 }, color: '#000000' }, { value: { type: 'percent', value: 50 }, color: '#ff0000' }, { value: { type: 'percent', value: 100 }, color: '#ffffff' }] });
    expect(fills(percent, 3)).toEqual(['#ffffff', '#000000', '#ff0000']);
    expect(scaleColor(0, [{ at: -1e308, color: '#000000' }, { at: 1e308, color: '#ffffff' }])).toBe('#808080');
  });

  it('a percent threshold of +-1e308 over finite data is no threshold: the rule is not applied, no colour is NaN', () => {
    const percent = (...values: number[]): CfKind => ({ kind: 'colorScale', stops: values.map((value, i) => ({ value: { type: 'percent' as const, value }, color: i === 0 ? '#000000' : '#ffffff' })) });
    for (const v of [[1e308, 100], [-1e308, 100], [0, 1e308], [0, -1e308], [-1e308, 1e308]]) {
      expect(fills(one([1, 2, 3], percent(...v)), 3)).toEqual([undefined, undefined, undefined]);
    }
  });

  it('a stop whose formula asks for more than a run may blocks the rule, as a rule of an expression is', () => {
    const f = one([10, 20, 30], (m) => ({ kind: 'colorScale', stops: [{ value: { type: 'formula', formula: m('LEN(REPT("a",$B$1))') }, color: '#000000' }, { value: { type: 'max' }, color: '#ffffff' }] }), (x) => x.put(1, [1e9]));
    const paint = f.paint();
    paint.begin();
    expect(paint.resolve(0, 0, { value: 10 })).toBeUndefined();
    expect(paint.status.tooExpensive).toBe(1);
  });

  it('percent thresholds are a percent of the range, and a formula threshold is a cell’s value', () => {
    const f = one([10, 15, 20], { kind: 'colorScale', stops: [{ value: { type: 'percent', value: 0 }, color: '#000000' }, { value: { type: 'percent', value: 100 }, color: '#ffffff' }] });
    expect(fills(f, 3)).toEqual(['#000000', '#808080', '#ffffff']);
    const formula = one([10, 20, 30], (m) => ({ kind: 'colorScale', stops: [{ value: { type: 'formula', formula: m('$B$1') }, color: '#000000' }, { value: { type: 'max' }, color: '#ffffff' }] }), (x) => x.put(1, [10]));
    expect(fills(formula, 3)).toEqual(['#000000', '#808080', '#ffffff']);
    const text = one([10, 20, 30], (m) => ({ kind: 'colorScale', stops: [{ value: { type: 'formula', formula: m('"abc"') }, color: '#000000' }, { value: { type: 'max' }, color: '#ffffff' }] }));
    expect(fills(text, 3)).toEqual([undefined, undefined, undefined]);
    const broken = one([10, 20], (m) => ({ kind: 'colorScale', stops: [{ value: { type: 'min' }, color: '#000000' }, { value: { type: 'formula', formula: m('1/0') }, color: '#888888' }, { value: { type: 'max' }, color: '#ffffff' }] }));
    expect(fills(broken, 2)).toEqual([undefined, undefined]);
  });

  it('colours only numbers (text, blanks and booleans get none) and a column of one value', () => {
    const f = one([1, 'x', null, true, 3], two('#000000', '#ffffff'));
    expect(fills(f, 5)).toEqual(['#000000', undefined, undefined, undefined, '#ffffff']);
    // (when both ends are the same number a value at or below the first stop has the first colour)
    expect(fills(one([7, 7], two('#000000', '#ffffff')), 2)).toEqual(['#000000', '#000000']);
    expect(fills(one(['x'], two('#000000', '#ffffff')), 1)).toEqual([undefined]);
  });

  it('mixColors and scaleColor: the ends, the middle, a colour that is not #rrggbb, stops out of order', () => {
    expect(mixColors('#000000', '#ffffff', 0)).toBe('#000000');
    expect(mixColors('#000000', '#ffffff', 0.5)).toBe('#808080');
    expect(mixColors('red', '#ffffff', 0.2)).toBe('red');
    expect(mixColors('red', '#ffffff', 0.8)).toBe('#ffffff');
    const unordered = [{ at: 50, color: '#000000' }, { at: 10, color: '#ff0000' }, { at: 100, color: '#ffffff' }];
    expect(scaleColor(30, unordered)).toBe('#000000');
    // (the second stop is cut up to the first, so 50 to 100 runs from the second colour to the third)
    expect(scaleColor(75, unordered)).toBe('#ff8080');
    expect(scaleColor(500, unordered)).toBe('#ffffff');
  });
});

describe('dataBar', () => {
  const bar = (over: Partial<Extract<CfKind, { kind: 'dataBar' }>> = {}): CfKind => ({ kind: 'dataBar', min: { type: 'min' }, max: { type: 'max' }, color: '#638ec6', ...over });
  const lengths = (f: CfFixture, n: number): Array<number | undefined> => f.column(n).map((p) => p?.bar?.length);

  it('is 10 to 90 percent of the cell’s width by default (the defaults of CT_DataBar in sml.xsd)', () => {
    expect(lengths(one([0, 50, 100], bar()), 3)).toEqual([0.1, 0.5, 0.9]);
    expect(one([0, 50, 100], bar()).at(1)?.bar).toEqual({ length: 0.5, color: '#638ec6' });
  });

  it('takes minLength and maxLength from the rule, and cuts values past the ends', () => {
    expect(lengths(one([0, 50, 100], bar({ minLength: 0, maxLength: 100 })), 3)).toEqual([0, 0.5, 1]);
    expect(lengths(one([-20, 0, 25, 50, 100], bar({ min: { type: 'num', value: 0 }, max: { type: 'num', value: 50 } })), 5)).toEqual([0.1, 0.1, 0.5, 0.9, 0.9]);
  });

  it('a percent end of +-1e308 over finite data draws no bar (no length is NaN), and num ends of -1e308 and 1e308 put 0 in the middle', () => {
    for (const [min, max] of [[1e308, 100], [-1e308, 100], [0, 1e308], [0, -1e308], [-1e308, 1e308]]) {
      expect(lengths(one([1, 2, 3], bar({ min: { type: 'percent', value: min }, max: { type: 'percent', value: max } })), 3)).toEqual([undefined, undefined, undefined]);
    }
    expect(lengths(one([0], bar({ min: { type: 'num', value: -1e308 }, max: { type: 'num', value: 1e308 } })), 1)).toEqual([0.5]);
  });

  it('draws negative values as any value between the ends (no axis: an approximation), and the longest bar when the ends are the same', () => {
    expect(lengths(one([-10, 0, 10], bar()), 3)).toEqual([0.1, 0.5, 0.9]);
    expect(lengths(one([5, 5], bar()), 2)).toEqual([0.9, 0.9]);
  });

  it('showValue false hides the text, and only numbers have a bar', () => {
    const f = one([1, 'x', null, 3], bar({ showValue: false }));
    expect(f.column(4).map((p) => [p?.bar !== undefined, p?.hideText])).toEqual([[true, true], [false, undefined], [false, undefined], [true, true]]);
    expect(one([1, 3], bar()).at(0)?.hideText).toBeUndefined();
  });

  it('takes an end from a formula, and has no bar when it is not a number', () => {
    const f = one([10, 20], (m) => bar({ min: { type: 'formula', formula: m('$B$1') } }), (x) => x.put(1, [10]));
    expect(lengths(f, 2)).toEqual([0.1, 0.9]);
    const text = one([10, 20], (m) => bar({ max: { type: 'formula', formula: m('"x"') } }));
    expect(lengths(text, 2)).toEqual([undefined, undefined]);
  });
});

describe('iconSet', () => {
  const set = (iconSet: string, thresholds: Array<{ type: string; value?: number; gte?: false }>, over: object = {}): CfKind => ({ kind: 'iconSet', iconSet, thresholds, ...over }) as CfKind;
  const indexes = (f: CfFixture, n: number): Array<number | undefined> => f.column(n).map((p) => p?.icon?.index);

  it('takes the highest threshold the value reaches (at or above; above for gte="0"), whatever the percent is of', () => {
    const percents = [{ type: 'percent', value: 0 }, { type: 'percent', value: 33, gte: false as const }, { type: 'percent', value: 67 }];
    expect(indexes(one([0, 33, 34, 67, 100], set('3Arrows', percents)), 5)).toEqual([0, 0, 1, 2, 2]);
    expect(indexes(one([0, 10, 40, 50, 70, 100], set('3Arrows', percents)), 6)).toEqual([0, 0, 1, 1, 2, 2]);
  });

  it('reverse turns the order of the icons round, and showValue false hides the text', () => {
    const percents = [{ type: 'percent', value: 0 }, { type: 'percent', value: 33 }, { type: 'percent', value: 67 }];
    expect(indexes(one([0, 50, 100], set('3Arrows', percents, { reverse: true })), 3)).toEqual([2, 1, 0]);
    expect(one([0, 100], set('3Arrows', percents, { showValue: false })).at(0)).toMatchObject({ icon: { set: '3Arrows', index: 0 }, hideText: true });
  });

  it('takes number, percentile, min, max and formula thresholds', () => {
    const f = one([1, 2, 3, 4, 5, 6, 7, 8], (m) => set('5Arrows', [{ type: 'min' }, { type: 'num', value: 3 }, { type: 'percentile', value: 70 }, { type: 'max' }, { type: 'formula' }].map((t, i) => (i === 4 ? { type: 'formula', formula: m('$B$1') } : t)) as never), (x) => x.put(1, [9]));
    // (percentile 70 of 1..8 is 5.9)
    expect(indexes(f, 8)).toEqual([0, 0, 1, 1, 1, 2, 2, 3]);
  });

  it('has no icon for a value that is not a number, or a threshold that is not one', () => {
    const percents = [{ type: 'percent', value: 0 }, { type: 'percent', value: 50 }, { type: 'percent', value: 90 }];
    expect(indexes(one([1, 'x', null, 3], set('3Arrows', percents)), 4)).toEqual([0, undefined, undefined, 2]);
    const f = one([1, 2], (m) => ({ kind: 'iconSet', iconSet: '3Arrows', thresholds: [{ type: 'min' }, { type: 'formula', formula: m('"x"') }, { type: 'max' }] }));
    expect(indexes(f, 2)).toEqual([undefined, undefined]);
  });

  it.each([...CF_ICON_SET_SIZES])('%s: a value n is the icon n of its %i icons', (name, size) => {
    const thresholds = Array.from({ length: size }, (_, i) => ({ type: 'num', value: i }));
    const f = one(Array.from({ length: size }, (_, i) => i), set(name, thresholds));
    expect(f.column(size).map((p) => p?.icon)).toEqual(Array.from({ length: size }, (_, i) => ({ set: name, index: i })));
  });
});

describe('which rule wins', () => {
  it('the rule of the higher priority wins a property; the others combine; a tie is broken by the id in code-unit order', () => {
    const f = new CfFixture();
    f.put(0, [1]);
    f.add({ kind: 'expression', formula: f.f('TRUE') }, { id: 'b', priority: 2, format: { fontColor: '#ff0000', bold: true } });
    f.add({ kind: 'expression', formula: f.f('TRUE') }, { id: 'a', priority: 1, format: { fontColor: '#0000ff', italic: true } }).apply();
    expect(f.at(0)?.style).toEqual({ fontColor: '#0000ff', italic: true, bold: true });
    const tie = new CfFixture();
    tie.put(0, [1]);
    tie.add({ kind: 'expression', formula: tie.f('TRUE') }, { id: 'B', priority: 1, format: { fontColor: '#ff0000' } });
    tie.add({ kind: 'expression', formula: tie.f('TRUE') }, { id: 'a', priority: 1, format: { fontColor: '#0000ff' } }).apply();
    // ('B' is before 'a' by code unit)
    expect(tie.at(0)?.style).toEqual({ fontColor: '#ff0000' });
  });

  it('stopIfTrue stops the rules of a lower priority for that cell only', () => {
    const f = new CfFixture();
    f.put(0, [1, 9]);
    f.add((m) => ({ kind: 'expression', formula: m('A1>5') }), { priority: 1, stopIfTrue: true, format: { bold: true } });
    f.add({ kind: 'expression', formula: f.f('TRUE') }, { priority: 2, format: { italic: true } }).apply();
    expect(f.at(0)?.style).toEqual({ italic: true });
    expect(f.at(1)?.style).toEqual({ bold: true });
  });

  it('a rule that is not true does not stop the others, and stopIfTrue stops a colour scale, a bar and an icon too', () => {
    const f = new CfFixture();
    f.put(0, [1, 2, 3]);
    f.add({ kind: 'colorScale', stops: [{ value: { type: 'min' }, color: '#000000' }, { value: { type: 'max' }, color: '#ffffff' }] }, { priority: 1, stopIfTrue: true });
    f.add({ kind: 'dataBar', min: { type: 'min' }, max: { type: 'max' }, color: '#000000' }, { priority: 2 }).apply();
    expect(f.at(1)).toEqual({ fill: '#808080' });
  });

  it('a colour scale and a rule’s own fill compete for the fill by priority', () => {
    const scale = { kind: 'colorScale' as const, stops: [{ value: { type: 'min' as const }, color: '#000000' }, { value: { type: 'max' as const }, color: '#ffffff' }] };
    const dxf = new CfFixture();
    dxf.put(0, [1, 3]);
    dxf.add({ kind: 'expression', formula: dxf.f('TRUE') }, { priority: 1, format: { backgroundColor: '#ff0000', fontColor: '#00ff00' } });
    dxf.add(scale, { priority: 2 }).apply();
    expect(dxf.at(0)).toEqual({ style: { backgroundColor: '#ff0000', fontColor: '#00ff00' } });
    const scaleFirst = new CfFixture();
    scaleFirst.put(0, [1, 3]);
    scaleFirst.add(scale, { priority: 1 });
    scaleFirst.add({ kind: 'expression', formula: scaleFirst.f('TRUE') }, { priority: 2, format: { backgroundColor: '#ff0000', fontColor: '#00ff00' } }).apply();
    // (the fill is the scale's; the font colour of the other rule still applies)
    expect(scaleFirst.at(0)).toEqual({ fill: '#000000', style: { fontColor: '#00ff00' } });
  });

  it('a data bar and an icon are both drawn; of two bars the higher priority’s is', () => {
    const f = new CfFixture();
    f.put(0, [0, 100]);
    f.add({ kind: 'dataBar', min: { type: 'min' }, max: { type: 'max' }, color: '#111111' }, { priority: 2 });
    f.add({ kind: 'dataBar', min: { type: 'min' }, max: { type: 'max' }, color: '#222222' }, { priority: 1 });
    f.add({ kind: 'iconSet', iconSet: '3Arrows', thresholds: [{ type: 'percent', value: 0 }, { type: 'percent', value: 33 }, { type: 'percent', value: 67 }] }, { priority: 3 }).apply();
    expect(f.at(1)).toEqual({ bar: { length: 0.9, color: '#222222' }, icon: { set: '3Arrows', index: 2 } });
  });

  it('a number format replaces the cell’s (the first rule that has one), and rules with no format change nothing', () => {
    const f = new CfFixture();
    f.put(0, [1]);
    f.add({ kind: 'expression', formula: f.f('TRUE') }, { priority: 1, format: { numberFormat: '0.00%' } });
    f.add({ kind: 'expression', formula: f.f('TRUE') }, { priority: 2, format: { numberFormat: '0.0' } });
    f.add({ kind: 'expression', formula: f.f('TRUE') }, { priority: 3 }).apply();
    expect(f.at(0)).toEqual({ format: { type: 'percentage', decimalPlaces: 2 } });
    const none = new CfFixture();
    none.put(0, [1]);
    none.add({ kind: 'expression', formula: none.f('TRUE') }).apply();
    expect(none.at(0)).toBeUndefined();
  });

  it('rules on overlapping ranges: each cell has the rules whose ranges hold it', () => {
    const f = new CfFixture();
    f.put(0, [1, 1, 1, 1, 1, 1]);
    f.add({ kind: 'expression', formula: f.f('TRUE') }, { priority: 1, format: { bold: true }, ranges: [[0, 0, 3, 0]] });
    f.add({ kind: 'expression', formula: f.f('TRUE') }, { priority: 2, format: { italic: true }, ranges: [[2, 0, 5, 0]] }).apply();
    expect(f.column(6).map((p) => p?.style)).toEqual([{ bold: true }, { bold: true }, { bold: true, italic: true }, { bold: true, italic: true }, { italic: true }, { italic: true }]);
  });

  it('the formats map to the editor’s style: decoration, borders as the cell’s shorthand', () => {
    const f = new CfFixture();
    f.put(0, [1]);
    f.add({ kind: 'expression', formula: f.f('TRUE') }, { format: { underline: true, underlineKind: 'double', strikethrough: true, borderTop: { style: 'thin', color: '#112233' }, borderLeft: { style: 'hair' } } }).apply();
    expect(f.at(0)?.style).toEqual({ textDecoration: 'underline', underlineKind: 'double', strikethrough: true, borderTop: '1px solid #112233', borderLeft: '1px dotted #000000', borderLeftKind: 'hair' });
  });
});

describe('what is not applied', () => {
  it('a rule kept as written (opaque) and a rule with a formula the engine could not keep are not applied', () => {
    const f = new CfFixture();
    f.put(0, [1]);
    f.add({ kind: 'opaque' }, { format: BOLD, id: 'o', raw: '<cfRule type="colorScale"/>' });
    f.add({ kind: 'expression', formula: { text: 'NOSUCH(A1)' } }, { format: BOLD, id: 'x' }).apply();
    expect(f.at(0)).toBeUndefined();
  });

  it('a sheet with no rules has nothing for any cell, and a rule with every range deleted none', () => {
    const f = new CfFixture();
    f.put(0, [1, 2]);
    expect(f.at(0)).toBeUndefined();
    f.add({ kind: 'expression', formula: f.f('TRUE') }, { format: BOLD, ranges: [[0, 0, 0, 0]] }).apply();
    expect(f.at(0)).toBeDefined();
    f.sheet.deleteRows(0, 1);
    expect(f.at(0)).toBeUndefined();
  });

  it('a formula with a reference to a line that was deleted is not applied (the reference is #REF!)', () => {
    const f = new CfFixture();
    f.put(0, [1, 2, 3]);
    f.put(1, [9, 9, 9]);
    f.add((m) => ({ kind: 'expression', formula: m('B1>A1') }), { format: BOLD }).apply();
    expect(rows(f, 3)).toEqual([0, 1, 2]);
    f.sheet.deleteCols(1, 1);
    expect(rows(f, 3)).toEqual([]);
  });
});

describe('scanCells', () => {
  it('visits the cells inside a range when they are fewer than the stored cells, else the stored ones (tested against the range), each cell once', () => {
    const f = new CfFixture();
    f.put(0, [1, 2, 3, 4, 5, 6, 7, 8, 9, 10]);
    const seen = (ranges: Array<[number, number, number, number]>, limit = 1000): { values: unknown[]; ok: boolean } => {
      const values: unknown[] = [];
      const ok = scanCells(f.sheet, ranges.map(([startRow, startCol, endRow, endCol]) => ({ startRow, startCol, endRow, endCol })), limit, (v) => values.push(v));
      return { values, ok };
    };
    expect(seen([[0, 0, 2, 0]])).toEqual({ values: [1, 2, 3], ok: true });
    // (a range of a million rows is walked by the stored cells)
    expect(seen([[5, 0, 1_000_000, 3]])).toEqual({ values: [6, 7, 8, 9, 10], ok: true });
    // (overlapping ranges count a cell once)
    expect(seen([[0, 0, 4, 0], [3, 0, 6, 0]]).values).toEqual([1, 2, 3, 4, 5, 6, 7]);
    // (the bound is on the cells visited)
    expect(seen([[0, 0, 4, 0]], 4).ok).toBe(false);
    expect(seen([[0, 0, 100_000, 0]], 5).ok).toBe(false);
  });

  it('a range inside an earlier one (or the same one again) is not walked again: a thousand copies of the whole sheet cost one walk', () => {
    const f = new CfFixture();
    f.put(0, [1, 2, 3, 4, 5]);
    const whole = Array.from({ length: 1000 }, (): [number, number, number, number] => [0, 0, 1_048_575, 16_383]);
    const ranges = whole.map(([startRow, startCol, endRow, endCol]) => ({ startRow, startCol, endRow, endCol }));
    const values: unknown[] = [];
    // (the limit is 20 visits: one walk of the 5 stored cells fits it, a thousand would not)
    expect(scanCells(f.sheet, ranges, 20, (v) => values.push(v))).toBe(true);
    expect(values).toEqual([1, 2, 3, 4, 5]);
    // (a range that is not inside the earlier ones is walked)
    const apart = [{ startRow: 0, startCol: 0, endRow: 1, endCol: 0 }, { startRow: 3, startCol: 0, endRow: 4, endCol: 0 }, { startRow: 0, startCol: 0, endRow: 0, endCol: 0 }];
    const more: unknown[] = [];
    scanCells(f.sheet, apart, 100, (v) => more.push(v));
    expect(more).toEqual([1, 2, 4, 5]);
  });
});

describe('the painter never changes the workbook', () => {
  it('resolving every cell of a sheet of formulas, names and other sheets writes no cell, marks nothing in the graph and emits no event', () => {
    const f = new CfFixture();
    f.put(0, [1, 2, 3, 4, 5]);
    for (let r = 0; r < 5; r++) f.wb.setFormula(undefined, r, 1, `=A${r + 1}*2`);
    const other = f.wb.addSheet('Other');
    f.wb.setFormula(other.id, 0, 0, '=Sheet1!B3+1');
    f.wb.addDefinedName({ name: 'Total', refersTo: 'SUM(Sheet1!$A$1:$A$5)' });
    f.add((m) => ({ kind: 'expression', formula: m('B1>Other!$A$1-Total/10+SUM(A:A)*0') }), { format: BOLD });
    f.add((m) => ({ kind: 'cellIs', operator: 'greaterThan', formulas: [m('B1')] }), { format: BOLD, ranges: [[0, 2, 4, 2]] });
    f.add({ kind: 'top10', rank: 2 }, { format: BOLD, ranges: [[0, 1, 4, 1]] });
    f.add({ kind: 'colorScale', stops: [{ value: { type: 'min' }, color: '#000000' }, { value: { type: 'max' }, color: '#ffffff' }] }, { ranges: [[0, 0, 4, 0]] }).apply();
    const events: string[] = [];
    for (const type of ['cellChange', 'sheetChange', 'workbookChange', 'sheetAdd', 'sheetDelete', 'sheetRename', 'cellSelection', 'circularReference', 'commentChange'] as const) f.wb.on(type, () => events.push(type));
    const snapshot = (): string =>
      JSON.stringify({
        cells: [...f.sheet.cells.entries()],
        other: [...(f.wb.sheets.get(other.id) as SheetImpl).cells.entries()],
        graph: [...f.wb.getFormulaGraph().nodes.entries()].map(([k, n]) => [k, n.isDirty, n.cachedValue]),
        styles: f.wb.getStylePool().getAllStyles().size,
        version: f.sheet.getContentVersion(),
        generation: f.wb._cfValuesGeneration(),
      });
    const before = snapshot();
    const painter = f.paint();
    for (let n = 0; n < 3; n++) {
      painter.begin();
      for (let r = 0; r < 6; r++) for (let c = 0; c < 4; c++) painter.resolve(r, c);
    }
    expect(snapshot()).toBe(before);
    expect(events).toEqual([]);
  });

  it('evaluateCfFormula: the value of a formula for a cell, an error value for an error and for a reference to a deleted line, and nothing written', () => {
    const f = new CfFixture();
    f.put(0, [1, 2, 3]);
    const ast = (text: string, row = 0, col = 0) => f.f(text, row, col).ast as NonNullable<ReturnType<CfFixture['f']>['ast']>;
    expect(f.wb.evaluateCfFormula(f.sheet.id, ast('A1*10'), 0, 0, 2, 0)).toBe(30);
    expect(f.wb.evaluateCfFormula(f.sheet.id, ast('1/0'), 0, 0, 0, 0)).toBe('#DIV/0!');
    expect(f.wb.evaluateCfFormula(f.sheet.id, ast('NOSUCH+1'), 0, 0, 0, 0)).toBe('#NAME?');
    expect(f.wb.evaluateCfFormula(f.sheet.id, ast('A1+B1'), 0, 0, 0, 0)).toBe(1);
    const dead = ast('B1');
    f.sheet.deleteCols(1, 1);
    expect(f.wb.evaluateCfFormula(f.sheet.id, dead, 0, 0, 0, 0)).toBe('#REF!');
    // (anything else the engine throws is an error value too)
    expect(f.wb.evaluateCfFormula(f.sheet.id, ast('A1+"x"'), 0, 0, 0, 0)).toBe('#VALUE!');
    expect(f.sheet.getCell(0, 1)).toBeUndefined();
    // (a throw that is not one of the engine's error values, whatever it is made of, is a #VALUE! as well)
    const parser = (f.wb as unknown as { formulaParser: { evaluate: () => unknown } }).formulaParser;
    const thrown = jest.spyOn(parser, 'evaluate').mockImplementation(() => {
      throw new RangeError('Invalid string length');
    });
    try {
      expect(f.wb.evaluateCfFormula(f.sheet.id, ast('A1'), 0, 0, 0, 0)).toBe('#VALUE!');
    } finally {
      thrown.mockRestore();
    }
  });
});

describe('the cache is kept while nothing it depends on changed, and made again when anything does', () => {
  it('an edit of a precedent changes the result of the rule that reads it (and of a formula cell the edit recalculated)', () => {
    const f = new CfFixture();
    f.put(0, [1, 2, 3]).put(1, [10, 10, 10]);
    f.wb.setFormula(undefined, 0, 2, '=A1+B1');
    f.add((m) => ({ kind: 'expression', formula: m('B1>5') }), { format: BOLD, ranges: [[0, 0, 2, 0]] });
    f.add((m) => ({ kind: 'expression', formula: m('C1>11') }), { format: BOLD, ranges: [[0, 4, 0, 4]] }).apply();
    expect(rows(f, 3)).toEqual([0, 1, 2]);
    expect(f.rowsWhere(1, isBold, 4)).toEqual([]);
    f.wb.setCellValue(undefined, 1, 1, 1);
    expect(rows(f, 3)).toEqual([0, 2]);
    // (C1 is recalculated by the edit of A1, and the rule reads the stored result)
    f.wb.setCellValue(undefined, 0, 0, 5);
    expect(f.rowsWhere(1, isBold, 4)).toEqual([0]);
  });

  it('a structural edit moves the rule with its cells, and the formula with its references', () => {
    const f = new CfFixture();
    f.put(0, [1, 9, 1, 9]);
    f.add((m) => ({ kind: 'expression', formula: m('A1>5') }), { format: BOLD, ranges: [[0, 0, 3, 0]] }).apply();
    expect(rows(f, 4)).toEqual([1, 3]);
    const painter = f.painter as NonNullable<typeof f.painter>;
    const before = painter.version;
    f.sheet.insertRows(0, 2);
    expect(painter.version).not.toBe(before);
    expect(f.rowsWhere(8, isBold)).toEqual([3, 5]);
    f.sheet.deleteRows(0, 2);
    expect(f.rowsWhere(8, isBold)).toEqual([1, 3]);
  });

  it('a change of the rules makes new results, and the painter’s version says so', () => {
    const f = new CfFixture();
    f.put(0, [1, 9]);
    f.add((m) => ({ kind: 'expression', formula: m('A1>5') }), { format: BOLD }).apply();
    expect(rows(f, 2)).toEqual([1]);
    const painter = f.painter as NonNullable<typeof f.painter>;
    const version = painter.version;
    f.rules = [];
    f.add((m) => ({ kind: 'expression', formula: m('A1<5') }), { format: BOLD }).apply();
    expect(painter.version).not.toBe(version);
    expect(rows(f, 2)).toEqual([0]);
    f.wb.setConditionalFormats(f.sheet.id, undefined);
    expect(rows(f, 2)).toEqual([]);
  });

  it('a rule that reads another sheet or a name follows the sheet and the name when they change', () => {
    const f = new CfFixture();
    f.put(0, [1, 5, 9]);
    const other = f.wb.addSheet('Other');
    f.wb.setCellValue(other.id, 0, 0, 4);
    f.wb.addDefinedName({ name: 'Limit', refersTo: 'Other!$A$1' });
    f.add((m) => ({ kind: 'expression', formula: m('A1>Limit') }), { format: BOLD }).apply();
    expect(rows(f, 3)).toEqual([1, 2]);
    f.wb.setCellValue(other.id, 0, 0, 6);
    expect(rows(f, 3)).toEqual([2]);
    f.wb.updateDefinedName('Limit', undefined as never, { refersTo: '2' });
    expect(rows(f, 3)).toEqual([1, 2]);
    f.wb.renameSheet(other.id, 'Renamed');
    expect(rows(f, 3)).toEqual([1, 2]);
  });

  it('the generation is worked out once for a frame, not for each cell (it is one pass over the sheets), and a change between frames is seen', () => {
    const f = new CfFixture();
    for (let i = 0; i < 40; i++) f.wb.addSheet(`S${i}`);
    f.put(0, [1, 2, 3, 4]);
    f.add({ kind: 'cellIs', operator: 'greaterThan', formulas: [f.f('2')] }, { format: BOLD }).apply();
    const spy = jest.spyOn(f.wb, '_cfValuesGeneration');
    const painter = f.paint();
    painter.begin();
    expect(spy).toHaveBeenCalledTimes(1);
    for (let r = 0; r < 100; r++) painter.resolve(r, 0);
    expect(spy).toHaveBeenCalledTimes(1);
    painter.begin();
    expect(spy).toHaveBeenCalledTimes(2);
    expect(painter.resolve(0, 0)).toBeUndefined();
    f.wb.setCellValue(undefined, 0, 0, 9);
    painter.begin();
    expect(painter.resolve(0, 0)?.style?.bold).toBe(true);
    expect(spy).toHaveBeenCalledTimes(3);
    spy.mockRestore();
  });

  it('the same cell in the same generation gives the very same object (it is built once), and a new generation a new one', () => {
    const f = new CfFixture();
    f.put(0, [1]);
    f.add({ kind: 'expression', formula: f.f('TRUE') }, { format: BOLD }).apply();
    const painter = f.paint();
    painter.begin();
    const first = painter.resolve(0, 0);
    expect(painter.resolve(0, 0)).toBe(first);
    painter.begin();
    expect(painter.resolve(0, 0)).toBe(first);
    f.wb.setCellValue(undefined, 5, 5, 1);
    painter.begin();
    expect(painter.resolve(0, 0)).not.toBe(first);
    expect(painter.resolve(0, 0)).toEqual(first);
  });

  it('a rule with a volatile function gets a new result for each frame and the same one inside a frame', () => {
    const f = new CfFixture();
    f.put(0, [1, 1, 1, 1, 1, 1, 1, 1]);
    f.add((m) => ({ kind: 'expression', formula: m('RAND()>0.5') }), { format: BOLD }).apply();
    const painter = f.paint();
    const frames: Array<Array<boolean>> = [];
    for (let n = 0; n < 30; n++) {
      painter.begin();
      const once = Array.from({ length: 8 }, (_, r) => painter.resolve(r, 0) !== undefined);
      const again = Array.from({ length: 8 }, (_, r) => painter.resolve(r, 0) !== undefined);
      expect(again).toEqual(once);
      frames.push(once);
    }
    // (thirty frames of eight random cells are not all the same)
    expect(new Set(frames.map((x) => x.join())).size).toBeGreaterThan(1);
  });
});

describe('what a frame may spend', () => {
  const ones = (n: number): CfFixture => {
    const f = new CfFixture();
    f.put(0, Array.from({ length: n }, () => 1));
    return f;
  };

  it('a frame gives CF to at most the cells it has room for; the rest are counted, the host is told once, and the next frame goes on where this one stopped', () => {
    const f = ones(6);
    f.add({ kind: 'expression', formula: f.f('TRUE') }, { format: BOLD }).apply();
    let told = 0;
    const painter = f.paint({ limits: { cellsPerResolve: 3 }, onInvalidate: () => told++ });
    painter.begin();
    const first = Array.from({ length: 6 }, (_, r) => painter.resolve(r, 0) !== undefined);
    expect(first).toEqual([true, true, true, false, false, false]);
    expect(painter.status.overBudget).toBe(3);
    expect(told).toBe(1);
    painter.begin();
    const second = Array.from({ length: 6 }, (_, r) => painter.resolve(r, 0) !== undefined);
    expect(second).toEqual([true, true, true, true, true, true]);
    expect(told).toBe(1);
    // (a frame that ran out again tells the host again)
    const small = ones(4);
    small.add({ kind: 'expression', formula: small.f('TRUE') }, { format: BOLD }).apply();
    const again = small.paint({ limits: { cellsPerResolve: 1 }, onInvalidate: () => told++ });
    again.begin();
    again.resolve(0, 0);
    again.resolve(1, 0);
    again.begin();
    again.resolve(2, 0);
    again.resolve(3, 0);
    expect(told).toBe(3);
  });

  it('a frame ends at the deadline of the clock it was given (looked at every few steps), and a cell with no CF yet gets none', () => {
    const f = ones(200);
    f.add({ kind: 'expression', formula: f.f('TRUE') }, { format: BOLD, ranges: [[0, 0, 199, 0]] }).apply();
    let now = 0;
    const painter = f.paint({ clock: () => now++, limits: { frameMs: 3 } });
    painter.begin();
    const painted = Array.from({ length: 200 }, (_, r) => painter.resolve(r, 0) !== undefined).filter(Boolean).length;
    expect(painted).toBeGreaterThan(0);
    expect(painted).toBeLessThan(200);
    expect(painter.status.overBudget).toBe(200 - painted);
  });

  it('a frame stops at its work: a cell whose rules did not all run is not kept (it is worked out whole in a later frame)', () => {
    const f = ones(20);
    f.add((m) => ({ kind: 'expression', formula: m('SUM(A1:A20)>0') }), { format: BOLD }).apply();
    const painter = f.paint({ limits: { workPerFrame: 60 } });
    painter.begin();
    const first = Array.from({ length: 20 }, (_, r) => painter.resolve(r, 0) !== undefined);
    expect(first.filter(Boolean).length).toBeGreaterThan(0);
    expect(first.filter(Boolean).length).toBeLessThan(20);
    expect(painter.status.overBudget).toBeGreaterThan(0);
    for (let n = 0; n < 40 && painter.status.overBudget > 0 && !first.every(Boolean); n++) {
      painter.begin();
      Array.from({ length: 20 }, (_, r) => painter.resolve(r, 0));
    }
    painter.begin();
    expect(Array.from({ length: 20 }, (_, r) => painter.resolve(r, 0) !== undefined).every(Boolean)).toBe(true);
  });

  it('a rule over more cells than may be scanned is not applied and is counted (the other rules are)', () => {
    const f = new CfFixture();
    f.put(0, [1, 2, 3, 4, 5, 6, 7, 8, 9, 10]);
    f.add({ kind: 'top10', rank: 2 }, { format: BOLD, id: 'a' });
    f.add((m) => ({ kind: 'expression', formula: m('A1>5') }), { format: { italic: true }, id: 'b' }).apply();
    const painter = f.paint({ limits: { scanCells: 5 } });
    painter.begin();
    expect(painter.resolve(9, 0)).toEqual({ style: { italic: true } });
    expect(painter.status.overScan).toBe(1);
    // (counted once for the generation, not for each cell)
    painter.resolve(8, 0);
    expect(painter.status.overScan).toBe(1);
  });

  it('the cache is cleared when it is full, and the results stay right', () => {
    const f = ones(6);
    f.add((m) => ({ kind: 'expression', formula: m('ROW()>2') }), { format: BOLD }).apply();
    const painter = f.paint({ limits: { cellCache: 2 } });
    painter.begin();
    for (let n = 0; n < 3; n++) expect(Array.from({ length: 6 }, (_, r) => painter.resolve(r, 0) !== undefined)).toEqual([false, false, true, true, true, true]);
  });

  it('stats of a rule are made once for a generation, even for a rule over a million rows on a sheet with few cells', () => {
    const f = new CfFixture();
    f.put(0, [3, 1, 2]);
    f.add({ kind: 'top10', rank: 1 }, { format: BOLD, ranges: [[0, 0, 1_048_575, 16_383]] }).apply();
    expect(rows(f, 3)).toEqual([0]);
  });
});

describe('hostile rules, in process and small', () => {
  it('thousands of overlapping rules and ranges give the same cell the same result as one rule would, in a bounded frame', () => {
    const f = new CfFixture();
    f.put(0, [1, 2, 3]);
    for (let i = 0; i < 300; i++) f.add({ kind: 'expression', formula: f.f('TRUE') }, { id: `r${String(i).padStart(5, '0')}`, priority: i, format: i % 2 === 0 ? { bold: true } : { italic: true }, ranges: [[0, 0, 2, 0], [0, 0, 1_048_575, 16_383]] });
    f.apply();
    expect(f.at(1)?.style).toEqual({ bold: true, italic: true });
  });

  it('a rule over a million rows and every column of a nearly empty sheet is cheap to ask about a cell far away', () => {
    const f = new CfFixture();
    f.put(0, [5]);
    f.add({ kind: 'aboveAverage' }, { format: BOLD, ranges: [[0, 0, 1_048_575, 16_383]] }).apply();
    expect(f.at(1_000_000, 16_000)).toBeUndefined();
  });

  it('a formula that reads a cell the same rule formats is no cycle, and a formula with a volatile function or a deep tree is only a formula', () => {
    const f = new CfFixture();
    f.put(0, [1, 2]);
    // (a chain of calls 20 levels deep: the tree is deep, not wide)
    let text = 'A1';
    for (let i = 0; i < 20; i++) text = `ABS(${text})`;
    f.add((m) => ({ kind: 'expression', formula: m(`${text}>0`) }), { format: BOLD });
    f.add((m) => ({ kind: 'expression', formula: m('NOW()>A1') }), { format: { italic: true }, ranges: [[0, 0, 1, 0]] }).apply();
    expect(f.at(0)?.style).toEqual({ bold: true, italic: true });
  });

  it('a tree over the bounds that reaches the painter (it was not sanitized) is not run: the rule is not applied and the error is counted', () => {
    const f = new CfFixture();
    f.put(0, [1]);
    const deep = (n: number): unknown => (n === 0 ? { type: 'number', value: 1 } : { type: 'percent', left: deep(n - 1) });
    const resolved = [{ rule: { kind: 'expression', id: 'x', priority: 1, ranges: [], formula: { text: '1', ast: deep(40) } }, ranges: [{ startRow: 0, startCol: 0, endRow: 0, endCol: 0 }], anchor: { row: 0, col: 0 } }];
    const host = {
      sheet: {
        getCfVersion: () => 'v',
        getConditionalFormats: () => resolved,
        getCell: () => undefined,
        cells: new Map(),
      },
      generation: () => 1,
      epoch: () => 1,
      dateSystem: () => 1900 as const,
      runner: () => ({ compile: () => ({}), run: () => true, overRoom: () => false }),
      isVolatile: () => false,
    };
    const painter = createCfPainter(host as never);
    painter.begin();
    expect(painter.resolve(0, 0)).toBeUndefined();
    expect(painter.status.errors).toBe(1);
    // a tree that has too many nodes is not run either
    const wide = { type: 'function', functionName: 'SUM', args: Array.from({ length: 300 }, () => ({ type: 'number', value: 1 })) };
    (resolved[0].rule.formula as { ast: unknown }).ast = wide;
    const again = createCfPainter({ ...host, generation: () => 2 } as never);
    again.begin();
    expect(again.resolve(0, 0)).toBeUndefined();
    expect(again.status.errors).toBe(1);
  });

  it('a rule whose reference was deleted, an __proto__ name and a name of the prototype in a text rule are only text or no rule', () => {
    const f = new CfFixture();
    f.put(0, ['__proto__', 'constructor', 'toString']);
    f.add({ kind: 'containsText', match: 'contains', text: '__proto__' }, { format: BOLD, ranges: [[0, 0, 2, 0]] });
    f.add({ kind: 'containsText', match: 'beginsWith', text: 'const' }, { format: { italic: true }, ranges: [[0, 0, 2, 0]] }).apply();
    expect(f.column(3).map((p) => p?.style)).toEqual([{ bold: true }, { italic: true }, undefined]);
  });
});

describe('the generation of the values (what the painter’s results depend on)', () => {
  it('moves with a cell, a calculated cell, a sheet added, renamed or deleted, a name, the date system and the rules, and stands still when nothing changed', () => {
    const f = new CfFixture();
    f.put(0, [1]);
    const gen = (): number => f.wb._cfValuesGeneration();
    const g0 = gen();
    expect(gen()).toBe(g0);
    f.wb.setCellValue(undefined, 0, 0, 2);
    const g1 = gen();
    expect(g1).not.toBe(g0);
    f.wb.setFormula(undefined, 1, 0, '=A1*2');
    const g2 = gen();
    expect(g2).not.toBe(g1);
    const other = f.wb.addSheet('Other');
    const g3 = gen();
    expect(g3).not.toBe(g2);
    f.wb.renameSheet(other.id, 'Renamed');
    const g4 = gen();
    expect(g4).not.toBe(g3);
    f.wb.addDefinedName({ name: 'Nm', refersTo: '1' });
    const g5 = gen();
    expect(g5).not.toBe(g4);
    f.wb.setDate1904(true);
    const g6 = gen();
    expect(g6).not.toBe(g5);
    f.add({ kind: 'duplicateValues' }).apply();
    const g7 = gen();
    expect(g7).not.toBe(g6);
    f.wb.deleteSheet(other.id);
    expect(gen()).not.toBe(g7);
  });

  it('a name that uses a volatile function makes the rule that uses the name volatile (a new result for each frame)', () => {
    const f = new CfFixture();
    f.put(0, [1, 1, 1, 1, 1, 1, 1, 1]);
    f.wb.addDefinedName({ name: 'Coin', refersTo: 'RAND()' });
    f.add((m) => ({ kind: 'expression', formula: m('Coin>0.5') }), { format: BOLD }).apply();
    const painter = f.paint();
    const seen = new Set<string>();
    for (let n = 0; n < 30; n++) {
      painter.begin();
      seen.add(Array.from({ length: 8 }, (_, r) => (painter.resolve(r, 0) === undefined ? '0' : '1')).join(''));
    }
    expect(seen.size).toBeGreaterThan(1);
  });

  it('reads a spilled range by its anchor without calculating the anchor', () => {
    const f = new CfFixture();
    f.put(0, [1, 2, 3]);
    f.wb.setFormula(undefined, 0, 3, '=A1:A3');
    f.add((m) => ({ kind: 'expression', formula: m('SUM(D1#)>5') }), { format: BOLD, ranges: [[0, 5, 0, 5]] }).apply();
    expect(f.at(0, 5)?.style).toEqual({ bold: true });
    expect(f.at(0, 5)).toBeDefined();
    f.add((m) => ({ kind: 'expression', formula: m('SUM(Z9#)>5') }), { format: BOLD, ranges: [[1, 5, 1, 5]] }).apply();
    expect(f.at(1, 5)).toBeUndefined();
  });
});

describe('the corners of the painter', () => {
  it('a cell inside the box of a rule’s ranges and in none of them has nothing from the rule', () => {
    const f = new CfFixture();
    f.put(0, [1, 2, 3, 4, 5, 6]);
    f.add({ kind: 'expression', formula: f.f('TRUE') }, { format: BOLD, ranges: [[0, 0, 1, 0], [4, 0, 5, 0]] }).apply();
    expect(rows(f, 6)).toEqual([0, 1, 4, 5]);
  });

  it('numbers that are not finite are not values to count', () => {
    const f = new CfFixture();
    f.put(0, [Infinity, Infinity, Number.NaN, Number.NaN, 4, 4]);
    f.add({ kind: 'duplicateValues' }, { format: BOLD }).apply();
    expect(rows(f, 6)).toEqual([4, 5]);
  });

  it('resolve works from the start of the painter without begin, and a cell given to it is the cell’s content (a cell the sheet does not hold)', () => {
    const f = new CfFixture();
    f.add((m) => ({ kind: 'cellIs', operator: 'greaterThan', formulas: [m('1')] }), { format: BOLD }).apply();
    const painter = f.paint();
    expect(painter.resolve(0, 0, { value: 5 })?.style).toEqual({ bold: true });
    expect(painter.resolve(1, 0, { value: 0 })).toBeUndefined();
    // (the sheet has no number in the rule's ranges: a colour scale has nothing to scale, even for a cell given to it)
    const scale = new CfFixture();
    scale.add({ kind: 'colorScale', stops: [{ value: { type: 'min' }, color: '#000000' }, { value: { type: 'max' }, color: '#ffffff' }] }).apply();
    expect(scale.at(0, 0, { value: 5 })).toBeUndefined();
  });

  it('with the work or the time gone a rule that has no formula is cut as well as one that has', () => {
    const f = new CfFixture();
    f.put(0, [1, 2, 3, 4, 5, 6, 7, 8]);
    f.add({ kind: 'top10', rank: 8 }, { format: BOLD }).apply();
    const painter = f.paint({ limits: { workPerFrame: 3 } });
    painter.begin();
    const made = Array.from({ length: 8 }, (_, r) => painter.resolve(r, 0) !== undefined);
    expect(made.filter(Boolean).length).toBeGreaterThan(0);
    expect(made.filter(Boolean).length).toBeLessThan(8);
    // (several rules on one cell: the rule that goes over the work is cut, and the cell is not kept)
    const many = new CfFixture();
    many.put(0, [1, 2, 3]);
    for (let i = 0; i < 5; i++) many.add({ kind: 'top10', rank: 1 }, { format: BOLD });
    many.apply();
    const crowded = many.paint({ limits: { workPerFrame: 3 } });
    crowded.begin();
    expect(crowded.resolve(2, 0)).toBeUndefined();
    expect(crowded.status.overBudget).toBe(1);
    // (a cell outside every range costs no work: the clock is what cuts those)
    const idle = new CfFixture();
    idle.put(0, [1]);
    idle.add({ kind: 'expression', formula: idle.f('TRUE') }, { format: BOLD, ranges: [[0, 0, 0, 0]] }).apply();
    let late = false;
    const clocked = idle.paint({ clock: () => (late ? 100 : 0), limits: { frameMs: 10 } });
    clocked.begin();
    late = true;
    const outside = Array.from({ length: 80 }, (_, r) => clocked.resolve(r + 1, 0));
    expect(outside.every((p) => p === undefined)).toBe(true);
    expect(clocked.status.overBudget).toBeGreaterThan(0);
  });

  it('a formula the frame has no room to run leaves the rule undone for the cell, whichever operand it is', () => {
    const one = new CfFixture();
    one.put(0, [1, 2]);
    one.add((m) => ({ kind: 'cellIs', operator: 'greaterThan', formulas: [m('0')] }), { format: BOLD }).apply();
    const p1 = one.paint({ limits: { workPerFrame: 5 } });
    p1.begin();
    expect(p1.resolve(0, 0)).toBeUndefined();
    expect(p1.status.overBudget).toBe(1);
    const two = new CfFixture();
    two.put(0, [1, 2]);
    two.add((m) => ({ kind: 'cellIs', operator: 'between', formulas: [m('0'), m('5')] }), { format: BOLD }).apply();
    const p2 = two.paint({ limits: { workPerFrame: 20 } });
    p2.begin();
    expect(p2.resolve(0, 0)).toBeUndefined();
    expect(p2.status.overBudget).toBe(1);
    const expr = new CfFixture();
    expr.put(0, [1]);
    expr.add((m) => ({ kind: 'expression', formula: m('TRUE') }), { format: BOLD }).apply();
    const p3 = expr.paint({ limits: { workPerFrame: 5 } });
    p3.begin();
    expect(p3.resolve(0, 0)).toBeUndefined();
  });

  it('a rule over more cells than may be scanned gives nothing for the rules that need its statistics, whichever they are', () => {
    for (const kind of [{ kind: 'duplicateValues' }, { kind: 'aboveAverage' }, { kind: 'top10', rank: 1 }, { kind: 'colorScale', stops: [{ value: { type: 'min' }, color: '#000000' }, { value: { type: 'max' }, color: '#ffffff' }] }] as CfKind[]) {
      const f = new CfFixture();
      f.put(0, [1, 1, 2, 3, 4, 5, 6, 7, 8, 9]);
      f.add(kind, { format: BOLD }).apply();
      const painter = f.paint({ limits: { scanCells: 3 } });
      painter.begin();
      expect(painter.resolve(0, 0)).toBeUndefined();
      expect(painter.status.overScan).toBe(1);
    }
  });
});

describe('the engine’s context for a rule’s formula (a cell’s formula is run with the same one)', () => {
  it('reads a formula cell as a formula (ISFORMULA, on this sheet and another), an indirect reference, and a sheet that was deleted as #REF!', () => {
    const f = new CfFixture();
    f.put(0, [1, 2, 3]);
    f.wb.setFormula(undefined, 0, 1, '=A1*2');
    const other = f.wb.addSheet('Other');
    f.wb.setFormula(other.id, 0, 0, '=1+1');
    f.add((m) => ({ kind: 'expression', formula: m('ISFORMULA(B1)') }), { format: BOLD, ranges: [[0, 0, 2, 0]] });
    f.add((m) => ({ kind: 'expression', formula: m('ISFORMULA(Other!A1)') }), { format: { italic: true }, ranges: [[0, 0, 0, 0]] });
    f.add((m) => ({ kind: 'expression', formula: m('INDIRECT("A"&(ROW()))>1') }), { format: { underline: true }, ranges: [[0, 0, 2, 0]] }).apply();
    expect(f.column(3).map((p) => p?.style)).toEqual([{ bold: true, italic: true }, { textDecoration: 'underline', strikethrough: false }, { textDecoration: 'underline', strikethrough: false }]);
    // (the sheet is deleted: its references are #REF!, a reference value and a range alike, and the rule is false)
    f.rules = [];
    f.add((m) => ({ kind: 'expression', formula: m('Other!A1>0') }), { format: BOLD, ranges: [[0, 0, 0, 0]] });
    f.add((m) => ({ kind: 'expression', formula: m('SUM(Other!A1:A3)>0') }), { format: { italic: true }, ranges: [[1, 0, 1, 0]] });
    f.add((m) => ({ kind: 'expression', formula: m('ISFORMULA(Other!A1)') }), { format: { underline: true }, ranges: [[2, 0, 2, 0]] }).apply();
    expect(f.column(3).map((p) => p?.style)).toEqual([{ bold: true }, { italic: true }, { textDecoration: 'underline', strikethrough: false }]);
    f.wb.deleteSheet(other.id);
    expect(f.column(3).map((p) => p?.style)).toEqual([undefined, undefined, undefined]);
  });

  it('an indirect reference to a sheet that is not there is #REF! (a cell) or nothing (a range); a formula cell with no value is blank', () => {
    const f = new CfFixture();
    f.put(0, [1, 2, 3]);
    f.wb.addSheet('Other');
    f.add((m) => ({ kind: 'expression', formula: m('ISERROR(INDIRECT("Missing!A1"))') }), { format: BOLD, ranges: [[0, 0, 0, 0]] });
    f.add((m) => ({ kind: 'expression', formula: m('SUM(INDIRECT("Missing!A1:A3"))=0') }), { format: { italic: true }, ranges: [[1, 0, 1, 0]] });
    f.apply();
    expect(f.column(2).map((p) => p?.style)).toEqual([{ bold: true }, { italic: true }]);
    // (a formula cell whose stored value is nothing is a blank to a rule: it never calculates it)
    const blank = new CfFixture();
    blank.wb.setCell(undefined, 0, 0, { formula: '=1', value: null });
    blank.add((m) => ({ kind: 'expression', formula: m('ISBLANK(A1)') }), { format: BOLD, ranges: [[0, 0, 0, 0]] }).apply();
    expect(blank.at(0)?.style).toEqual({ bold: true });
  });

  it('the context answers for the sheets by name and for formula cells, as the context of a cell’s formula does (the read-only one too)', () => {
    const f = new CfFixture();
    const other = f.wb.addSheet('Other');
    f.wb.setFormula(other.id, 0, 0, '=1+1');
    f.wb.setCell(other.id, 1, 0, { value: 3, formulaAst: f.f('1').ast });
    f.wb.setCellValue(other.id, 2, 0, 5);
    type Context = { getSheetIdByName(name: string): string | undefined; isCellFormula(row: number, col: number, sheetName?: string): boolean };
    const make = f.wb as unknown as { makeEvaluationContext(sheetId: string, cursor: { row: number; col: number }, readOnly: boolean): Context };
    for (const readOnly of [true, false]) {
      const ctx = make.makeEvaluationContext(f.sheet.id, { row: 0, col: 0 }, readOnly);
      expect(ctx.getSheetIdByName('Other')).toBe(other.id);
      expect(ctx.getSheetIdByName('Missing')).toBeUndefined();
      expect([0, 1, 2, 3].map((r) => ctx.isCellFormula(r, 0, 'Other'))).toEqual([true, true, false, false]);
      expect(ctx.isCellFormula(0, 0, 'Missing')).toBe(false);
      expect(ctx.isCellFormula(0, 0)).toBe(false);
    }
  });

  it('anything the engine throws that is not one of its error values is a #VALUE!, and a rule that throws is false', () => {
    const f = new CfFixture();
    // (the count is read from a cell: the cost model does not know it, so the engine is run, and it throws)
    f.put(0, [1]);
    f.add((m) => ({ kind: 'expression', formula: m('LEN(REPT("x",A1*1000000000))>0') }), { format: BOLD }).apply();
    expect(f.at(0)).toBeUndefined();
    expect((f.painter as NonNullable<typeof f.painter>).status.errors).toBe(1);
  });
});

describe('what the painter makes of what a runner gives back', () => {
  /** A painter over a stub host: one sheet with one rule on A1 and a runner that gives `give`. */
  function stubbed(rule: object, give: unknown): ReturnType<typeof createCfPainter> {
    const host = {
      sheet: {
        getCfVersion: () => 'v',
        getConditionalFormats: () => [{ rule, ranges: [{ startRow: 0, startCol: 0, endRow: 0, endCol: 0 }], anchor: { row: 0, col: 0 } }],
        getCell: () => ({ value: 1 }),
        cells: new Map(),
        entries: () => [][Symbol.iterator](),
      },
      generation: () => 1,
      epoch: () => 1,
      dateSystem: () => 1900 as const,
      runner: () => ({ compile: () => ({}), run: () => give, overRoom: () => false }),
      isVolatile: () => false,
    };
    return createCfPainter(host as never);
  }
  const num = { type: 'number', value: 1 };
  const expression = (): object => ({ kind: 'expression', id: 'a', priority: 1, ranges: [], formula: { text: '1', ast: num }, format: { bold: true } });

  it('nothing at all is a blank (which is false), a flat array stands for its first value, and a nested one for its first', () => {
    expect(stubbed(expression(), undefined).resolve(0, 0)).toBeUndefined();
    expect(stubbed(expression(), [1]).resolve(0, 0)?.style).toEqual({ bold: true });
    expect(stubbed(expression(), [[1]]).resolve(0, 0)?.style).toEqual({ bold: true });
    expect(stubbed(expression(), [[0]]).resolve(0, 0)).toBeUndefined();
    expect(stubbed(expression(), []).resolve(0, 0)).toBeUndefined();
  });
});
