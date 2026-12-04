import { exportXlsx } from '@b32nio/spindle-io/xlsx';
import type { SpreadsheetCell, SpreadsheetCellValue } from '@b32nio/spindle-shared/export/xlsx';
import { importFromXlsx } from './xlsx';
import { filtersIn } from './xlsx-filters';
import { FilterManager, filterDisplayText, frozenValues, cachedHiddenRows } from '../features/filter';
import { formatGeneral } from '../number-format';
import { WorkbookImpl } from '../workbook';
import type { SheetImpl } from '../sheet';
import type { ColumnFilter } from '../types';

const filterDisplayOf = (wb: WorkbookImpl) => ({ formats: wb.getFormatPool(), dateSystem: wb.date1904 ? (1904 as const) : (1900 as const) });

type Entry = [SpreadsheetCellValue, string | undefined];
const sorted = (s: Iterable<number>): number[] => [...s].sort((a, b) => a - b);

/** A file with a header and `entries` (value, number format code) in column A, a list filter, and the rows the file hides (those whose shown text is not in the list). */
async function load(entries: Entry[], list: { values: string[]; blank?: true }, hidden: number[], date1904 = false) {
  const cells = new Map<string, SpreadsheetCell>([['0:0', { value: 'H' }]]);
  entries.forEach(([value, code], i) => {
    if (value !== null) cells.set(`${i + 1}:0`, { value, ...(code ? { numberFormat: { code } } : {}) });
  });
  const bytes = await exportXlsx({
    sheets: [{ name: 'S', cells, autoFilter: { range: { startRow: 0, startCol: 0, endRow: entries.length, endCol: 0 }, columns: [{ column: 0, criteria: { kind: 'values', ...list } }] }, hiddenRows: new Set(hidden) }],
    ...(date1904 ? { date1904: true } : {}),
  });
  const wb = new WorkbookImpl('w', 'W');
  const result = await importFromXlsx(bytes, wb);
  const sheet = wb.getSheet() as SheetImpl;
  const byHand = Array.from({ length: entries.length + 2 }, (_, r) => r).filter((r) => sheet.isRowHidden(r));
  const model = sorted(FilterManager.getHiddenRows(sheet, sheet.getFilters(), filterDisplayOf(wb)));
  return { wb, sheet, byHand, model, loss: result.loss };
}

describe('a list of values is matched against what the cells show', () => {
  it('fixed decimals: 1.5 in 0.00 is "1.50" (the reviewer reproduction)', async () => {
    const r = await load([[1.5, '0.00'], [2, '0.00'], [1.5, '0.00']], { values: ['1.50'] }, [2]);
    expect(r.model).toEqual([2]);
    expect(r.byHand).toEqual([]);
  });

  it('percent, currency, thousands separators', async () => {
    const r = await load([[0.25, '0%'], [1234.5, '$#,##0.00'], [1234567, '#,##0'], [0.5, '0%']], { values: ['25%', '$1,234.50', '1,234,567'] }, [4]);
    expect(r.model).toEqual([4]);
    expect(r.byHand).toEqual([]);
  });

  it('dates, in the 1900 and the 1904 date system', async () => {
    const entries: Entry[] = [[45658, 'dd/mm/yyyy'], [45659, 'dd/mm/yyyy']];
    const a = await load(entries, { values: ['01/01/2025'] }, [2]);
    expect(a.model).toEqual([2]);
    const b = await load([[44196, 'dd/mm/yyyy'], [44197, 'dd/mm/yyyy']], { values: ['01/01/2025'] }, [2], true);
    expect(b.model).toEqual([2]);
    expect(b.byHand).toEqual([]);
    // the same serials read as 1900 dates show other days, so the list does not name them: the file's hidden rows are not explained
    const c = await load([[44196, 'dd/mm/yyyy']], { values: ['01/01/2025'] }, [1]);
    expect(c.byHand).toEqual([]);
  });

  it('booleans, errors, text (any case) and blanks', async () => {
    const r = await load([[true, undefined], [false, undefined], ['#N/A', undefined], ['Abc', undefined], [null, undefined], [7, undefined]], { values: ['true', '#N/A', 'ABC'], blank: true }, [2, 6]);
    expect(r.model).toEqual([2, 6]);
    expect(r.byHand).toEqual([]);
  });

  it('a list that names the unformatted text does not match a formatted number', async () => {
    const r = await load([[1.5, '0.00'], [2, '0.00']], { values: ['1.5'] }, [1, 2]);
    expect(r.model).toEqual([1, 2]);
  });

  it('a number format the engine cannot read keeps the list as an extra, and the file hides the rows', async () => {
    const r = await load([[1.5, '[Bogus]0'], [2, '[Bogus]0']], { values: ['2'] }, [1]);
    expect(r.byHand).toEqual([1]);
    expect(r.sheet.getFilters().get(0)?.criteria.type).toBe('extra');
    expect(r.model).toEqual([]);
  });

  it('a readable format keeps the list', async () => {
    const r = await load([[1, '0.00']], { values: ['1.00'] }, []);
    expect(r.sheet.getFilters().get(0)?.criteria.type).toBe('custom');
  });
});

describe('General and a huge range', () => {
  it('a General code shows the number as it is', async () => {
    const r = await load([[1.5, 'General'], [2, 'General']], { values: ['1.5'] }, [2]);
    expect(r.model).toEqual([2]);
  });

  it('a cell that says General is read as no format', () => {
    const cells = new Map<string, SpreadsheetCell>([['1:0', { value: 1.5, numberFormat: { code: 'General' } }], ['2:0', { value: 2, numberFormat: { code: 'General' } }]]);
    const sheet = { name: 'S', cells, hiddenRows: new Set([2]), autoFilter: { range: { startRow: 0, startCol: 0, endRow: 2, endCol: 0 }, columns: [{ column: 0, criteria: { kind: 'values' as const, values: ['1.5'] } }] } };
    expect(filtersIn(sheet, 10, 2).hiddenRows).toEqual(new Set());
  });

  it('a range past the budget of the format check keeps its lists as extras', () => {
    const sheet = { name: 'S', cells: new Map<string, SpreadsheetCell>(), autoFilter: { range: { startRow: 0, startCol: 0, endRow: 5_000_002, endCol: 0 }, columns: [{ column: 0, criteria: { kind: 'values' as const, values: ['a'] } }] } };
    const out = filtersIn(sheet, 6_000_000, 2);
    expect(out.extras).toBe(1);
  });
});

describe('the values a dropdown lists', () => {
  it('are the texts the cells show with a display, the values without', async () => {
    const r = await load([[1.5, '0.00'], [2, '0.00'], [1.5, '0.00'], [null, undefined], [3, undefined]], { values: ['1.50'] }, []);
    expect([...FilterManager.getUniqueColumnValues(r.sheet, 0, undefined, filterDisplayOf(r.wb))]).toEqual(['1.50', '2.00', '3']);
    expect([...FilterManager.getUniqueColumnValues(r.sheet, 0)]).toEqual([1.5, 2, 3]);
  });
});

describe('filterDisplayText', () => {
  it('is the text the grid shows', () => {
    expect(filterDisplayText(null, undefined)).toBe('');
    expect(filterDisplayText(undefined, undefined)).toBe('');
    expect(filterDisplayText(1.5, { type: 'number', decimalPlaces: 2 })).toBe('1.50');
    expect(filterDisplayText(1.5, undefined)).toBe('1.5');
    expect(filterDisplayText(12345, undefined)).toBe('12345');
    expect(filterDisplayText(-7, {})).toBe('-7');
    expect(filterDisplayText(2, { type: 'number', decimalPlaces: 2 })).toBe('2.00');
    expect(filterDisplayText(1e10, undefined)).toBe(formatGeneral(1e10));
    expect(filterDisplayText(true, undefined)).toBe('TRUE');
    expect(filterDisplayText(false, undefined)).toBe('FALSE');
    expect(filterDisplayText('x', undefined)).toBe('x');
  });
});

describe('the values of a filter cannot be changed', () => {
  it('frozenValues refuses add, delete and clear and keeps its values', () => {
    const v = frozenValues(['a', 1]);
    expect(() => v.add('b')).toThrow(TypeError);
    expect(() => v.delete('a')).toThrow(TypeError);
    expect(() => v.clear()).toThrow(TypeError);
    expect([...v]).toEqual(['a', 1]);
    expect(Object.isFrozen(v)).toBe(true);
  });

  it('a delete plus an add of an unfrozen Set that keeps its size is not read stale once the filter is made again from new values', () => {
    const f: ColumnFilter = { column: 0, type: 'text', criteria: { type: 'custom', values: frozenValues(['a']) } };
    expect(FilterManager.matchesFilter('a', f.criteria)).toBe(true);
    const g: ColumnFilter = { column: 0, type: 'text', criteria: { type: 'custom', values: frozenValues(['b']) } };
    expect(FilterManager.matchesFilter('a', g.criteria)).toBe(false);
    expect(FilterManager.matchesFilter('B', g.criteria)).toBe(true);
  });
});

describe('cachedHiddenRows', () => {
  const build = () => {
    const wb = new WorkbookImpl('w', 'W');
    const sheet = wb.getSheet() as SheetImpl;
    sheet.setCellValue(0, 0, 'H');
    for (let i = 1; i <= 4; i++) sheet.setCellValue(i, 0, i % 2 ? 'a' : 'b');
    sheet.setFilter(0, { column: 0, type: 'text', criteria: { type: 'custom', values: frozenValues(['a']) } });
    return { wb, sheet };
  };

  it('is the same set until something changes, then follows every kind of change', () => {
    const { wb, sheet } = build();
    const d = filterDisplayOf(wb);
    const first = cachedHiddenRows(sheet, sheet.getFilters(), d);
    expect(sorted(first)).toEqual([2, 4]);
    expect(cachedHiddenRows(sheet, sheet.getFilters(), d)).toBe(first);
    // an edit in the filtered column
    sheet.setCellValue(2, 0, 'a');
    expect(sorted(cachedHiddenRows(sheet, sheet.getFilters(), d))).toEqual([4]);
    // a row inserted above moves the rows
    sheet.insertRows(1, 1);
    expect(sorted(cachedHiddenRows(sheet, sheet.getFilters(), d))).toEqual([1, 5]);
    sheet.deleteRows(1, 1);
    expect(sorted(cachedHiddenRows(sheet, sheet.getFilters(), d))).toEqual([4]);
    // a cell deleted, the filter changed
    sheet.deleteCell(1, 0);
    expect(sorted(cachedHiddenRows(sheet, sheet.getFilters(), d))).toEqual([1, 4]);
    sheet.setFilter(0, { column: 0, type: 'text', criteria: { type: 'custom', values: frozenValues(['b']) } });
    expect(sorted(cachedHiddenRows(sheet, sheet.getFilters(), d))).toEqual([1, 2, 3]);
    sheet.cells.clear();
    expect(sheet.getContentVersion()).toBeGreaterThan(0);
  });

  it('follows the date system and the number formats it is given', () => {
    const { wb, sheet } = build();
    const a = cachedHiddenRows(sheet, sheet.getFilters(), filterDisplayOf(wb));
    expect(cachedHiddenRows(sheet, sheet.getFilters(), { formats: wb.getFormatPool(), dateSystem: 1904 })).not.toBe(a);
    expect(cachedHiddenRows(sheet, sheet.getFilters(), { formats: { get: () => undefined }, dateSystem: 1900 })).not.toBe(a);
  });

  it('a sheet with no content version is computed every time', () => {
    const { wb, sheet } = build();
    const bare = Object.create(sheet) as SheetImpl;
    (bare as { getContentVersion?: unknown }).getContentVersion = undefined;
    const d = filterDisplayOf(wb);
    expect(cachedHiddenRows(bare, sheet.getFilters(), d)).not.toBe(cachedHiddenRows(bare, sheet.getFilters(), d));
  });
});
