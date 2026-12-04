import { FilterManager, MAX_FILTER_EVALUATIONS } from './filter';
import { SheetImpl } from '../sheet';
import type { ColumnFilter, FilterCriteria, Sheet } from '../types';

const filterOf = (column: number, criteria: FilterCriteria): ColumnFilter => ({ column, type: 'text', criteria });
const map = (...entries: Array<[number, FilterCriteria]>): Map<number, ColumnFilter> => new Map(entries.map(([c, k]) => [c, filterOf(c, k)]));
const sorted = (s: Set<number>): number[] => [...s].sort((a, b) => a - b);

/** A sheet with a header row and the values of column 0 below it (and column 1, when given). */
function sheetOf(col0: Array<string | number | null>, col1?: Array<string | number | null>): SheetImpl {
  const sheet = new SheetImpl('s', 'S');
  sheet.setCellValue(0, 0, 'Head0');
  sheet.setCellValue(0, 1, 'Head1');
  col0.forEach((v, i) => v !== null && sheet.setCellValue(i + 1, 0, v));
  col1?.forEach((v, i) => v !== null && sheet.setCellValue(i + 1, 1, v));
  return sheet;
}

describe('FilterManager.getHiddenRows without a filter range', () => {
  it('is empty when there are no filters', () => {
    expect(FilterManager.getHiddenRows(sheetOf(['a', 'b']), new Map()).size).toBe(0);
  });

  it('hides the data rows that do not match, never the header, from row 1 to the last row with data', () => {
    const sheet = sheetOf(['a', 'b', 'a', 'c']);
    expect(sorted(FilterManager.getHiddenRows(sheet, map([0, { type: 'equals', value: 'a' }])))).toEqual([2, 4]);
    // the header (row 0) does not match 'a' and is not hidden
    expect(FilterManager.getHiddenRows(sheet, map([0, { type: 'equals', value: 'zzz' }])).has(0)).toBe(false);
  });

  it('every filter applies (a row must pass them all)', () => {
    const sheet = sheetOf(['a', 'a', 'b'], [1, 2, 1]);
    const hidden = FilterManager.getHiddenRows(sheet, map([0, { type: 'equals', value: 'a' }], [1, { type: 'equals', value: 1 }]));
    expect(sorted(hidden)).toEqual([2, 3]);
  });

  it('legacyDataRows is from row 1 (or the first row with data) to the last row with data', () => {
    expect(FilterManager.legacyDataRows(sheetOf(['a', 'b', 'c']))).toEqual({ startRow: 1, endRow: 3 });
    const gap = new SheetImpl('s', 'S');
    gap.setCellValue(4, 0, 'x');
    gap.setCellValue(7, 0, 'y');
    expect(FilterManager.legacyDataRows(gap)).toEqual({ startRow: 4, endRow: 7 });
    const empty = new SheetImpl('s', 'S');
    const rows = FilterManager.legacyDataRows(empty);
    expect(rows.startRow).toBe(1);
    expect(rows.endRow).toBe(Math.max(0, empty.rowCount - 1));
  });
});

describe('FilterManager.getHiddenRows with a filter range', () => {
  it('only the data rows of the range are in play: the header row of the range, and rows above and below it, are never hidden', () => {
    const sheet = sheetOf(['a', 'b', 'c', 'd', 'e']);
    sheet.setAutoFilter({ startRow: 1, startCol: 0, endRow: 4, endCol: 1 });
    // the header of the range is row 1; rows 2..4 are data; row 0 and row 5 are outside
    const hidden = FilterManager.getHiddenRows(sheet, map([0, { type: 'equals', value: 'zzz' }]));
    expect(sorted(hidden)).toEqual([2, 3, 4]);
  });

  it('a filter on a column outside the range is ignored', () => {
    const sheet = sheetOf(['a', 'b'], ['x', 'y']);
    sheet.setAutoFilter({ startRow: 0, startCol: 0, endRow: 2, endCol: 0 });
    expect(FilterManager.getHiddenRows(sheet, map([1, { type: 'equals', value: 'zzz' }])).size).toBe(0);
    expect(sorted(FilterManager.getHiddenRows(sheet, map([1, { type: 'equals', value: 'zzz' }], [0, { type: 'equals', value: 'a' }])))).toEqual([2]);
    const left = sheetOf(['a', 'b'], ['x', 'y']);
    left.setAutoFilter({ startRow: 0, startCol: 1, endRow: 2, endCol: 1 });
    expect(FilterManager.getHiddenRows(left, map([0, { type: 'equals', value: 'zzz' }])).size).toBe(0);
  });

  it('does not use the sheet rows the range does not cover even when there are data rows past it', () => {
    const sheet = sheetOf(['a', 'b', 'c', 'd']);
    sheet.setAutoFilter({ startRow: 0, startCol: 0, endRow: 2, endCol: 0 });
    expect(sorted(FilterManager.getHiddenRows(sheet, map([0, { type: 'equals', value: 'a' }])))).toEqual([2]);
  });

  it('a range of a header row only has no data rows to hide', () => {
    const sheet = sheetOf(['a']);
    sheet.setAutoFilter({ startRow: 0, startCol: 0, endRow: 0, endCol: 0 });
    expect(FilterManager.getHiddenRows(sheet, map([0, { type: 'equals', value: 'zzz' }])).size).toBe(0);
  });

  it('extra criteria match every row', () => {
    const sheet = sheetOf(['a', 'b']);
    sheet.setAutoFilter({ startRow: 0, startCol: 0, endRow: 2, endCol: 0 });
    expect(FilterManager.getHiddenRows(sheet, map([0, { type: 'extra', spec: { kind: 'color', cellColor: true } }])).size).toBe(0);
    const both = map([0, { type: 'extra', spec: { kind: 'color', cellColor: true } }], [1, { type: 'equals', value: 'q' }]);
    expect(FilterManager.getHiddenRows(sheet, both).size).toBe(0); // column 1 is outside the range
  });

  it('a stub sheet without getAutoFilter is read as having no range', () => {
    const stub = { rowCount: 3, colCount: 1, getCell: (r: number) => ({ value: ['h', 'a', 'b'][r] }) } as unknown as Sheet;
    expect(sorted(FilterManager.getHiddenRows(stub, map([0, { type: 'equals', value: 'a' }])))).toEqual([2]);
  });

  it('takes the filter column from the map key', () => {
    const sheet = sheetOf(['a', 'b']);
    sheet.setAutoFilter({ startRow: 0, startCol: 0, endRow: 2, endCol: 0 });
    const filters = new Map<number, ColumnFilter>([[0, { column: 9, type: 'text', criteria: { type: 'equals', value: 'a' } }]]);
    expect(sorted(FilterManager.getHiddenRows(sheet, filters))).toEqual([2]);
  });
});

describe('FilterManager.matchesFilter', () => {
  const m = FilterManager.matchesFilter.bind(FilterManager);

  it('texts compare without regard to case: equals, notEquals, contains, notContains, startsWith, endsWith, and a multi-select', () => {
    expect(m('Apple', { type: 'equals', value: 'aPPLE' })).toBe(true);
    expect(m('Apple', { type: 'notEquals', value: 'aPPLE' })).toBe(false);
    expect(m('Apple', { type: 'notEquals', value: 'pear' })).toBe(true);
    expect(m('Apple', { type: 'contains', value: 'PPL' })).toBe(true);
    expect(m('Apple', { type: 'notContains', value: 'PPL' })).toBe(false);
    expect(m('Apple', { type: 'notContains', value: 'zz' })).toBe(true);
    expect(m('Apple', { type: 'startsWith', value: 'AP' })).toBe(true);
    expect(m('Apple', { type: 'startsWith', value: 'PL' })).toBe(false);
    expect(m('Apple', { type: 'endsWith', value: 'LE' })).toBe(true);
    expect(m('Apple', { type: 'endsWith', value: 'AP' })).toBe(false);
    expect(m('Apple', { type: 'custom', values: new Set(['APPLE']) })).toBe(true);
    expect(m('Apple', { type: 'custom', values: new Set(['pear']) })).toBe(false);
  });

  it('numbers: equals on a number compares as numbers, on a text as text; the multi-select takes a number or its text', () => {
    expect(m(5, { type: 'equals', value: 5 })).toBe(true);
    expect(m(5, { type: 'equals', value: 6 })).toBe(false);
    expect(m(5, { type: 'equals', value: '5' })).toBe(true);
    expect(m('5', { type: 'equals', value: 5 })).toBe(true);
    expect(m(5, { type: 'notEquals', value: 5 })).toBe(false);
    expect(m(5, { type: 'notEquals', value: 6 })).toBe(true);
    expect(m(5, { type: 'custom', values: new Set([5]) })).toBe(true);
    expect(m(5, { type: 'custom', values: new Set(['5']) })).toBe(true);
    expect(m(5, { type: 'custom', values: new Set([6]) })).toBe(false);
    expect(m(true, { type: 'equals', value: 'TRUE' })).toBe(true);
  });

  it('the ordered comparisons and between hold for numbers only', () => {
    expect(m(5, { type: 'greaterThan', value: 4 })).toBe(true);
    expect(m(5, { type: 'greaterThan', value: 5 })).toBe(false);
    expect(m(5, { type: 'greaterThanOrEqual', value: 5 })).toBe(true);
    expect(m(5, { type: 'lessThan', value: 6 })).toBe(true);
    expect(m(5, { type: 'lessThan', value: 5 })).toBe(false);
    expect(m(5, { type: 'lessThanOrEqual', value: 5 })).toBe(true);
    expect(m(5, { type: 'between', min: 5, max: 5 })).toBe(true);
    expect(m(5, { type: 'between', min: 6, max: 9 })).toBe(false);
    expect(m(-1, { type: 'lessThan', value: 0 })).toBe(true);
    for (const text of ['9', 'abc', '']) {
      expect(m(text, { type: 'greaterThan', value: 0 })).toBe(false);
      expect(m(text, { type: 'greaterThanOrEqual', value: 0 })).toBe(false);
      expect(m(text, { type: 'lessThan', value: 100 })).toBe(false);
      expect(m(text, { type: 'lessThanOrEqual', value: 100 })).toBe(false);
      expect(m(text, { type: 'between', min: 0, max: 100 })).toBe(false);
    }
    expect(m(true, { type: 'greaterThan', value: 0 })).toBe(false);
  });

  it('a blank cell: equals "" and the negative criteria and the list with the blank entry match; the rest do not', () => {
    for (const blank of [null, undefined]) {
      expect(m(blank, { type: 'equals', value: '' })).toBe(true);
      expect(m(blank, { type: 'equals', value: 'a' })).toBe(false);
      expect(m(blank, { type: 'equals', value: 0 })).toBe(false);
      expect(m(blank, { type: 'notEquals', value: '' })).toBe(false);
      expect(m(blank, { type: 'notEquals', value: 'a' })).toBe(true);
      expect(m(blank, { type: 'notContains', value: 'a' })).toBe(true);
      expect(m(blank, { type: 'contains', value: 'a' })).toBe(false);
      expect(m(blank, { type: 'startsWith', value: 'a' })).toBe(false);
      expect(m(blank, { type: 'endsWith', value: 'a' })).toBe(false);
      expect(m(blank, { type: 'greaterThan', value: -1 })).toBe(false);
      expect(m(blank, { type: 'greaterThanOrEqual', value: -1 })).toBe(false);
      expect(m(blank, { type: 'lessThan', value: 1 })).toBe(false);
      expect(m(blank, { type: 'lessThanOrEqual', value: 1 })).toBe(false);
      expect(m(blank, { type: 'between', min: -1, max: 1 })).toBe(false);
      expect(m(blank, { type: 'custom', values: new Set(['']) })).toBe(true);
      expect(m(blank, { type: 'custom', values: new Set(['a']) })).toBe(false);
      expect(m(blank, { type: 'extra', spec: { kind: 'color', cellColor: true } })).toBe(true);
    }
  });

  it('an extra matches every value, and an unknown criteria type shows the row', () => {
    for (const v of ['a', 5, null, true]) expect(m(v, { type: 'extra', spec: { kind: 'icon', iconSet: '3Arrows', iconId: 1 } })).toBe(true);
    expect(m('a', { type: 'bogus' } as never)).toBe(true);
  });

  it('an empty-text cell is not a blank cell: it matches contains "" and the list with the blank entry only by text', () => {
    expect(m('', { type: 'equals', value: '' })).toBe(true);
    expect(m('', { type: 'custom', values: new Set(['']) })).toBe(true);
    expect(m('', { type: 'custom', values: new Set(['a']) })).toBe(false);
  });
});

describe('the evaluation budget of one pass', () => {
  it('stops after MAX_FILTER_EVALUATIONS checks and leaves the rows past it visible', () => {
    expect(MAX_FILTER_EVALUATIONS).toBe(20_000_000);
    let calls = 0;
    const cell = { value: 'x' };
    const stub = {
      rowCount: 0,
      colCount: 0,
      getAutoFilter: () => ({ range: { startRow: 0, startCol: 0, endRow: MAX_FILTER_EVALUATIONS + 1_000_000, endCol: 0 } }),
      getCell: () => {
        calls++;
        return cell;
      },
    } as unknown as Sheet;
    const started = Date.now();
    // (an extra matches every row, so no row is added to the set while the budget is spent)
    const hidden = FilterManager.getHiddenRows(stub, map([0, { type: 'extra', spec: { kind: 'color', cellColor: true } }]));
    expect(hidden.size).toBe(0);
    expect(calls).toBe(MAX_FILTER_EVALUATIONS);
    expect(Date.now() - started).toBeLessThan(15_000);
  }, 30_000);

  it('with several filters, a row is checked against all of them or the pass stops at the budget (the last row may be partial)', () => {
    let calls = 0;
    const stub = {
      rowCount: 0,
      colCount: 0,
      getAutoFilter: () => ({ range: { startRow: 0, startCol: 0, endRow: 20_000_000, endCol: 3 } }),
      getCell: () => {
        calls++;
        return { value: 'x' };
      },
    } as unknown as Sheet;
    const extra: FilterCriteria = { type: 'extra', spec: { kind: 'color', cellColor: true } };
    FilterManager.getHiddenRows(stub, map([0, extra], [1, extra], [2, extra]));
    // 3 checks a row: the pass stops once the budget is spent, within one row of it
    expect(calls).toBeGreaterThanOrEqual(MAX_FILTER_EVALUATIONS - 3);
    expect(calls).toBeLessThanOrEqual(MAX_FILTER_EVALUATIONS + 3);
  }, 30_000);
});
