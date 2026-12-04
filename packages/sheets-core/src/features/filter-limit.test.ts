import { FilterManager, MAX_FILTER_EVALUATIONS, filterLimitNotice, filterRowLimit, filterRowsPast } from './filter';
import { SheetImpl } from '../sheet';
import type { ColumnFilter, FilterCriteria, Sheet } from '../types';

// The limit of one pass is rows times filtered columns, whatever the data: a number of rows that the import report and the editor's status can name.

const extra: FilterCriteria = { type: 'extra', spec: { kind: 'color', cellColor: true } };
const filtersOf = (columns: number[], criteria: FilterCriteria = extra): Map<number, ColumnFilter> => new Map(columns.map((c) => [c, { column: c, type: 'text', criteria }]));

describe('filterRowLimit and filterRowsPast', () => {
  it('divides the budget by the filtered columns', () => {
    expect(filterRowLimit(1)).toBe(5_000_000);
    expect(filterRowLimit(5)).toBe(1_000_000);
    expect(filterRowLimit(3)).toBe(1_666_666);
    expect(filterRowLimit(16_384)).toBe(305);
    expect(filterRowLimit(0)).toBe(0);
    expect(MAX_FILTER_EVALUATIONS).toBe(5_000_000);
  });

  it('counts the rows past the limit, none for a filter without a column', () => {
    expect(filterRowsPast(1_000_000, 5)).toBe(0);
    expect(filterRowsPast(1_000_001, 5)).toBe(1);
    expect(filterRowsPast(1_200_000, 5)).toBe(200_000);
    expect(filterRowsPast(10, 0)).toBe(0);
  });
});

/** A sheet stub with a filter range of `rows` data rows over `cols` columns whose cells all pass. */
function stub(rows: number, cols: number, onCell?: () => void): Sheet {
  return {
    rowCount: 0,
    colCount: 0,
    getFilters: () => filtersOf(Array.from({ length: cols }, (_, c) => c)),
    getAutoFilter: () => ({ range: { startRow: 0, startCol: 0, endRow: rows, endCol: cols - 1 } }),
    getCell: () => {
      onCell?.();
      return { value: 'x' };
    },
  } as unknown as Sheet;
}

describe('the rows a pass checks', () => {
  it('rowsPastLimit is arithmetic (no pass), counting only the filters inside the range', () => {
    let reads = 0;
    const sheet = stub(1_200_000, 5, () => reads++);
    expect(FilterManager.rowsPastLimit(sheet, sheet.getFilters())).toBe(200_000);
    expect(FilterManager.rowsPastLimit(sheet, filtersOf([0, 1, 2, 3, 4, 9]))).toBe(200_000);
    expect(FilterManager.rowsPastLimit(sheet, filtersOf([0]))).toBe(0);
    expect(FilterManager.rowsPastLimit(sheet, new Map())).toBe(0);
    expect(FilterManager.rowsPastLimit({ getFilters: () => new Map() } as unknown as Sheet, new Map())).toBe(0);
    expect(reads).toBe(0);
  });

  it('a pass reads rows times columns cells and no more, whether or not the first column hides the row', () => {
    let reads = 0;
    const sheet = stub(1_200_000, 5, () => reads++);
    const hidingFirst = new Map<number, ColumnFilter>(filtersOf([0, 1, 2, 3, 4], { type: 'equals', value: 'nope' }));
    const hidden = FilterManager.getHiddenRows(sheet, hidingFirst);
    // every checked row is hidden by its first column; the 200,000 rows past the limit stay visible
    expect(hidden.size).toBe(1_000_000);
    expect(hidden.has(1_000_000)).toBe(true);
    expect(hidden.has(1_000_001)).toBe(false);
    expect(reads).toBe(1_000_000);
  }, 30_000);

  it('the cheap criteria are checked before a list, so a row they hide never makes its display text', () => {
    const sheet = new SheetImpl('s', 'S');
    sheet.setCellValue(0, 0, 'H');
    sheet.setCellValue(0, 1, 'H');
    sheet.setCellValue(1, 0, 'a');
    sheet.setCellValue(1, 1, 5);
    sheet.setCellValue(2, 0, 'b');
    sheet.setCellValue(2, 1, 6);
    sheet.setAutoFilter({ startRow: 0, startCol: 0, endRow: 2, endCol: 1 });
    const filters = new Map<number, ColumnFilter>([
      [0, { column: 0, type: 'text', criteria: { type: 'custom', values: new Set(['a', 'b']) } }],
      [1, { column: 1, type: 'number', criteria: { type: 'greaterThan', value: 5 } }],
    ]);
    expect([...FilterManager.getHiddenRows(sheet, filters)]).toEqual([1]);
  });
});

describe('filterLimitNotice', () => {
  it('is none while every row is checked', () => {
    expect(filterLimitNotice(stub(1_000_000, 5))).toBeUndefined();
  });

  it('says how many rows are checked, the rule, and how many stay visible', () => {
    const text = filterLimitNotice(stub(1_200_000, 5));
    expect(text).toContain('checks 1,000,000 of 1,200,000 rows');
    expect(text).toContain('5,000,000 cells: rows times filtered columns');
    expect(text).toContain('The last 200,000 rows are not filtered and stay visible.');
  });
});
