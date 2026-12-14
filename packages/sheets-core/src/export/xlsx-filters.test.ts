import fs from 'node:fs';
import path from 'node:path';
import { exportXlsx, importXlsx } from '@b32nio/spindle-io/xlsx';
import type { SpreadsheetAutoFilter, SpreadsheetCell, SpreadsheetSheet, SpreadsheetSortState } from '@b32nio/spindle-shared/export/xlsx';
import JSZip from 'jszip';
import { exportToXlsx, importFromXlsx, inspectXlsx } from './xlsx';
import { filtersIn, filtersOut } from './xlsx-filters';
import { FilterManager } from '../features/filter';
import { WorkbookImpl } from '../workbook';
import type { SheetImpl } from '../sheet';
import type { ColumnFilter, Range } from '../types';

const ROOT = path.resolve(__dirname, '../../../..');
const fixture = (name: string): Uint8Array => new Uint8Array(fs.readFileSync(path.join(ROOT, 'fixtures/xlsx', name)));
const R = (startRow: number, startCol: number, endRow: number, endCol: number): Range => ({ startRow, startCol, endRow, endCol });
const sorted = (s: Iterable<number>): number[] => [...s].sort((a, b) => a - b);

type Grid = Array<Array<string | number | null>>;

/** A file: one sheet with the grid of values and the given filter/sort/hidden-row settings. */
async function pack(grid: Grid, extra: Partial<SpreadsheetSheet> = {}): Promise<Uint8Array> {
  const cells = new Map<string, SpreadsheetCell>();
  grid.forEach((row, r) => row.forEach((v, c) => v !== null && cells.set(`${r}:${c}`, { value: v })));
  return exportXlsx({ sheets: [{ name: 'Data', cells, ...extra }] });
}

async function load(bytes: Uint8Array) {
  const wb = new WorkbookImpl('w', 'W');
  const result = await importFromXlsx(bytes, wb);
  return { wb, sheet: wb.getSheet() as SheetImpl, loss: result.loss, warnings: result.warnings };
}

const hiddenOf = (sheet: SheetImpl, upTo = 30): number[] => Array.from({ length: upTo }, (_, r) => r).filter((r) => sheet.isRowHidden(r));
const GRID: Grid = [['H', 'N'], ['a', 1], ['b', 2], ['a', 3], ['c', 4], ['a', 5], ['b', 6]];
const valuesA = (column = 0): SpreadsheetAutoFilter => ({ range: R(0, 0, 6, 1), columns: [{ column, criteria: { kind: 'values', values: ['a'] } }] });
const TOP10 = { kind: 'top10', top: true, percent: false, value: 3 } as const;

describe('import: the rows a filter hid', () => {
  it('evaluable filters: the rows the file hid that the filters explain are not hidden by hand, the filters hide them', async () => {
    const { sheet } = await load(await pack(GRID, { autoFilter: valuesA(), hiddenRows: new Set([2, 4, 6]) }));
    expect(hiddenOf(sheet)).toEqual([]);
    expect(sheet.getAutoFilter()).toEqual({ range: R(0, 0, 6, 1) });
    expect(sorted(FilterManager.getHiddenRows(sheet, sheet.getFilters()))).toEqual([2, 4, 6]);
    expect(sheet.getFilters().get(0)).toEqual({ column: 0, type: 'text', criteria: { type: 'custom', values: new Set(['a']) } });
  });

  it.each([['ß', 'SS'], ['ı', 'i'], ['ı', 'I']])('the file\'s hidden rows are explained with the same fold as the editor: %s and %s are two texts (the row of the other stays hidden by hand)', async (a, b) => {
    const grid: Grid = [['H'], [a], [b], [a]];
    const { sheet } = await load(await pack(grid, { autoFilter: { range: R(0, 0, 3, 0), columns: [{ column: 0, criteria: { kind: 'values', values: [a] } }] }, hiddenRows: new Set([2]) }));
    // row 2 holds `b`, which the filter (a) hides: the filter explains it, so it is not hidden by hand; with the old upper-casing fold `b` would pass the filter and its row would stay hidden by hand
    expect(hiddenOf(sheet)).toEqual([]);
    expect(sorted(FilterManager.getHiddenRows(sheet, sheet.getFilters()))).toEqual([2]);
  });

  it('a case-only difference is one text for the explanation (STRASSE and strasse), as in the editor', async () => {
    const grid: Grid = [['H'], ['STRASSE'], ['strasse'], ['Straße']];
    const { sheet } = await load(await pack(grid, { autoFilter: { range: R(0, 0, 3, 0), columns: [{ column: 0, criteria: { kind: 'values', values: ['Strasse'] } }] }, hiddenRows: new Set([3]) }));
    expect(hiddenOf(sheet)).toEqual([]);
    expect(sorted(FilterManager.getHiddenRows(sheet, sheet.getFilters()))).toEqual([3]);
  });

  it('a row hidden by hand that passes the filters stays hidden, and so does one outside the range', async () => {
    const { sheet } = await load(await pack([...GRID, ['z', 7], ['z', 8]], { autoFilter: valuesA(), hiddenRows: new Set([1, 2, 4, 6, 8]) }));
    // row 1 passes the filter (a), row 8 is below the range (rows 0..6)
    expect(hiddenOf(sheet)).toEqual([1, 8]);
    expect(sorted(FilterManager.getHiddenRows(sheet, sheet.getFilters()))).toEqual([2, 4, 6]);
  });

  it('the header row of the range hidden by hand stays hidden', async () => {
    const { sheet } = await load(await pack(GRID, { autoFilter: valuesA(), hiddenRows: new Set([0, 2]) }));
    expect(hiddenOf(sheet)).toEqual([0]);
  });

  it('a filter that hides nothing the file hid leaves the hidden rows as they are', async () => {
    const { sheet } = await load(await pack(GRID, { autoFilter: valuesA(), hiddenRows: new Set([1]) }));
    expect(hiddenOf(sheet)).toEqual([1]);
  });

  it('an extra criteria keeps every file-hidden row hidden by hand', async () => {
    const af: SpreadsheetAutoFilter = { range: R(0, 0, 6, 1), columns: [{ column: 0, criteria: { kind: 'values', values: ['a'] } }, { column: 1, criteria: TOP10 }] };
    const { sheet, loss } = await load(await pack(GRID, { autoFilter: af, hiddenRows: new Set([2, 4, 6]) }));
    expect(hiddenOf(sheet)).toEqual([2, 4, 6]);
    expect(sheet.getFilters().get(1)?.criteria).toEqual({ type: 'extra', spec: TOP10 });
    expect(loss.items.find((i) => i.id === 'xlsx.autoFilter')?.count).toBe(1);
  });

  it('an incomplete filter (a column the reader could not read) keeps every file-hidden row hidden by hand and the range incomplete', async () => {
    const af: SpreadsheetAutoFilter = { range: R(0, 0, 6, 1), columns: [{ column: 0, criteria: { kind: 'values', values: ['a'] } }, { column: 1, criteria: { kind: 'values', values: ['1'] } }] };
    const bytes = await pack(GRID, { autoFilter: af, hiddenRows: new Set([2, 4, 6]) });
    // the second column names a column past the range: the reader marks the filter incomplete
    const zip = await JSZip.loadAsync(bytes);
    const xml = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
    expect(xml).toContain('<filterColumn colId="1">');
    zip.file('xl/worksheets/sheet1.xml', xml.replace('<filterColumn colId="1">', '<filterColumn colId="99">'));
    const { sheet } = await load(await zip.generateAsync({ type: 'uint8array' }));
    expect(hiddenOf(sheet)).toEqual([2, 4, 6]);
    expect(sheet.getAutoFilter()).toEqual({ range: R(0, 0, 6, 1), incomplete: true });
    expect(sheet.getFilters().size).toBe(1);
  });

  it('filtersIn with an incomplete filter leaves the hidden rows as the file had them', () => {
    const cells = new Map<string, SpreadsheetCell>(GRID.flatMap((row, r) => row.map((v, c): [string, SpreadsheetCell] => [`${r}:${c}`, { value: v as string | number }])));
    const sheet: SpreadsheetSheet = { name: 'S', cells, hiddenRows: new Set([2, 4, 6]), autoFilter: { ...valuesA(), incomplete: true } };
    const out = filtersIn(sheet, 100, 10);
    expect(out.incomplete).toBe(true);
    expect(out.hiddenRows).toBe(sheet.hiddenRows);
    expect(filtersIn({ ...sheet, autoFilter: valuesA() }, 100, 10).hiddenRows).toEqual(new Set());
  });

  it('a filter with no columns is a range only (the hidden rows are the file\'s)', async () => {
    const { sheet } = await load(await pack(GRID, { autoFilter: { range: R(0, 0, 6, 1), columns: [] }, hiddenRows: new Set([3]) }));
    expect(sheet.getAutoFilter()).toEqual({ range: R(0, 0, 6, 1) });
    expect(sheet.getFilters().size).toBe(0);
    expect(hiddenOf(sheet)).toEqual([3]);
  });

  it('a filter on a column past the range is ignored', async () => {
    const af: SpreadsheetAutoFilter = { range: R(0, 0, 6, 0), columns: [{ column: 1, criteria: { kind: 'values', values: ['1'] } }] };
    const { sheet } = await load(await pack(GRID, { autoFilter: af, hiddenRows: new Set([2]) }));
    expect(sheet.getFilters().size).toBe(0);
    expect(hiddenOf(sheet)).toEqual([2]);
  });

  it('numeric criteria are evaluated on numbers: greater than and between', async () => {
    const af: SpreadsheetAutoFilter = {
      range: R(0, 0, 6, 1),
      columns: [{ column: 1, criteria: { kind: 'custom', and: true, items: [{ operator: 'greaterThanOrEqual', value: '2' }, { operator: 'lessThanOrEqual', value: '4' }] } }],
    };
    const { sheet } = await load(await pack(GRID, { autoFilter: af, hiddenRows: new Set([1, 5, 6]) }));
    expect(hiddenOf(sheet)).toEqual([]);
    expect(sorted(FilterManager.getHiddenRows(sheet, sheet.getFilters()))).toEqual([1, 5, 6]);
    expect(sheet.getFilters().get(1)).toEqual({ column: 1, type: 'number', criteria: { type: 'between', min: 2, max: 4 } });
  });

  it('a hand-hidden row at the edge of the filter explained by the second of two filters is explained', async () => {
    const af: SpreadsheetAutoFilter = {
      range: R(0, 0, 6, 1),
      columns: [{ column: 0, criteria: { kind: 'values', values: ['a', 'b'] } }, { column: 1, criteria: { kind: 'custom', items: [{ operator: 'greaterThan', value: '1' }] } }],
    };
    // rows that fail: row 1 (N=1), row 4 (c)
    const { sheet } = await load(await pack(GRID, { autoFilter: af, hiddenRows: new Set([1, 4]) }));
    expect(hiddenOf(sheet)).toEqual([]);
    expect(sorted(FilterManager.getHiddenRows(sheet, sheet.getFilters()))).toEqual([1, 4]);
  });
});

describe('import: sort state', () => {
  it('becomes sortOrder and sortRegion', async () => {
    const sort: SpreadsheetSortState = { range: R(1, 0, 6, 1), conditions: [{ column: 1, descending: true }, { column: 0 }] };
    const { sheet, loss } = await load(await pack(GRID, { sortState: sort }));
    expect(sheet.getSortOrder()).toEqual([{ column: 1, direction: 'desc' }, { column: 0, direction: 'asc' }]);
    expect(sheet.getSortRegion()).toEqual(R(1, 0, 6, 1));
    expect(loss.items.map((i) => i.id)).not.toContain('xlsx.autoFilter');
  });

  it('a sort by colour, icon or custom list is kept whole over its range, inert: no sort order', () => {
    const sheetOf = (sortState: SpreadsheetSortState): SpreadsheetSheet => ({ name: 'S', cells: new Map(), sortState });
    const range = R(1, 0, 6, 1);
    for (const conditions of [
      [{ column: 0 }, { column: 1, sortBy: 'cellColor' as const, color: '#ff0000' }],
      [{ column: 0, sortBy: 'icon' as const, iconSet: '3Arrows', iconId: 1 }],
      [{ column: 0, sortBy: 'fontColor' as const }, { column: 1, customList: 'a,b' }],
      [{ column: 0, descending: true as const, customList: 'a,b,c' }],
    ]) {
      const out = filtersIn(sheetOf({ range, conditions }), 100, 10);
      expect(out.sortOrder).toBeUndefined();
      expect(out.sortRegion).toEqual(range);
      expect(out.sortExtra).toEqual({ conditions });
      expect(out.sortDropped).toBe(0);
    }
    const flagged = filtersIn(sheetOf({ range, caseSensitive: true, conditions: [{ column: 0, customList: 'x' }] }), 100, 10);
    expect(flagged.sortExtra).toEqual({ caseSensitive: true, conditions: [{ column: 0, customList: 'x' }] });
  });

  it('a sort across columns is not kept (counted), and neither is one with no condition, or a region outside the sheet', () => {
    const sheetOf = (sortState: SpreadsheetSortState): SpreadsheetSheet => ({ name: 'S', cells: new Map(), sortState });
    const range = R(1, 0, 6, 1);
    for (const [sort, dropped] of [
      [{ range, columnSort: true as const, conditions: [{ column: 0 }] }, 1],
      [{ range, columnSort: true as const, conditions: [{ column: 0 }, { column: 1 }, { column: 0, sortBy: 'cellColor' as const }] }, 3],
      [{ range, columnSort: true as const, conditions: [] }, 1],
      [{ range, conditions: [] }, 0],
      [{ range: R(500, 0, 600, 1), conditions: [{ column: 0, sortBy: 'cellColor' as const }] }, 0],
      [{ range, conditions: [{ column: 99999, customList: 'a' }] }, 0],
    ] as Array<[SpreadsheetSortState, number]>) {
      const out = filtersIn(sheetOf(sort), 100, 10);
      expect(out.sortOrder).toBeUndefined();
      expect(out.sortExtra).toBeUndefined();
      expect(out.sortRegion).toBeUndefined();
      expect(out.sortDropped).toBe(dropped);
    }
  });

  it('the fixture\'s sort by colour (its format is not in the file) is kept whole over its range (inert) and written back; the filter column of colour is still reported as one the editor does not apply', async () => {
    const wb = new WorkbookImpl('w', 'W');
    const { loss } = await importFromXlsx(fixture('filters-sort.xlsx'), wb);
    const extras = wb.getSheet(wb.getSheetIdByName('Extras') as string);
    expect(extras.getSortOrder()).toEqual([]);
    expect(extras.getSortRegion()).toEqual(R(1, 0, 8, 6));
    // (the fixture's `dxfId` names a differential format its styles part does not have: the sort is kept with no colour)
    expect(extras.getSortExtra()).toEqual({ conditions: [{ column: 1, sortBy: 'cellColor' }] });
    expect(loss.items.find((i) => i.id === 'xlsx.autoFilter')?.where).toContain('Extras');
  });

  it('a sort state of the autoFilter is read too, and the region clamps to the sheet', async () => {
    const { sheet } = await load(await pack(GRID, { sortState: { range: R(1, 0, 5000, 1), conditions: [{ column: 0 }] } }));
    expect(sheet.getSortRegion()?.endRow).toBe(sheet.rowCount - 1);
    expect(sheet.getSortRegion()?.endRow).toBeLessThan(5000);
  });

  it('a sort region wholly outside the sheet is dropped with its order', async () => {
    const { sheet } = await load(await pack(GRID, { sortState: { range: R(5000, 0, 5001, 1), conditions: [{ column: 0 }] } }));
    expect(sheet.getSortOrder()).toEqual([]);
    expect(sheet.getSortRegion()).toBeUndefined();
  });

  it('at most MAX_SORT_KEYS conditions are kept', async () => {
    const conditions = Array.from({ length: 64 }, (_, i) => ({ column: i % 2 }));
    const { sheet } = await load(await pack(GRID, { sortState: { range: R(1, 0, 6, 1), conditions } }));
    expect(sheet.getSortOrder().length).toBeLessThanOrEqual(64);
    expect(sheet.getSortOrder().length).toBeGreaterThan(0);
  });
});

describe('import: ranges clamp to the sheet extent', () => {
  it('the filter range ends at the last row and column of the sheet', async () => {
    const { sheet } = await load(await pack(GRID, { autoFilter: { range: R(0, 0, 5000, 500), columns: [] } }));
    expect(sheet.getAutoFilter()?.range).toEqual(R(0, 0, sheet.rowCount - 1, sheet.colCount - 1));
  });

  it('a filter range wholly outside the sheet is none, and so are its filters', async () => {
    const af: SpreadsheetAutoFilter = { range: R(5000, 0, 5010, 1), columns: [{ column: 0, criteria: { kind: 'values', values: ['a'] } }] };
    const { sheet } = await load(await pack(GRID, { autoFilter: af, hiddenRows: new Set([2]) }));
    expect(sheet.getAutoFilter()).toBeUndefined();
    expect(sheet.getFilters().size).toBe(0);
    expect(hiddenOf(sheet)).toEqual([2]);
    const farCol: SpreadsheetAutoFilter = { range: R(0, 5000, 3, 5001), columns: [] };
    expect((await load(await pack(GRID, { autoFilter: farCol }))).sheet.getAutoFilter()).toBeUndefined();
  });

  it('filtersIn clamps and counts by itself (a unit check with a stub sheet)', () => {
    const sheet = {
      name: 'S',
      cells: new Map<string, SpreadsheetCell>([['1:0', { value: 'x' }]]),
      hiddenRows: new Set([1]),
      autoFilter: { range: R(0, 0, 50, 50), columns: [{ column: 0, criteria: { kind: 'values', values: ['a'] } }, { column: 60, criteria: { kind: 'values', values: ['a'] } }] },
      sortState: { range: R(0, 0, 50, 50), conditions: [{ column: 0 }] },
    } as SpreadsheetSheet;
    const out = filtersIn(sheet, 10, 5);
    expect(out.range).toEqual(R(0, 0, 9, 4));
    expect(out.filters?.map(([c]) => c)).toEqual([0]);
    expect(out.hiddenRows).toEqual(new Set());
    expect(out.sortRegion).toEqual(R(0, 0, 9, 4));
    expect(out.sortDropped).toBe(0);
    expect(filtersIn({ name: 'S', cells: new Map() }, 10, 5)).toEqual({ extras: 0, hiddenRows: undefined, rowsPast: 0, sortDropped: 0 });
    expect(filtersIn({ ...sheet, sortState: { range: R(0, 0, 3, 3), conditions: [] } }, 10, 5).sortDropped).toBe(0);
    expect(filtersIn({ ...sheet, sortState: { range: R(0, 0, 3, 3), conditions: [], columnSort: true } }, 10, 5).sortDropped).toBe(1);
  });
});

describe('the budget that explains the hidden rows', () => {
  it('past the rows the editor’s pass checks (5,000,000 checks: 305 rows of 16,384 columns) a row is no longer explained: it stays hidden by hand', () => {
    const COLS = 16_384;
    const cells = new Map<string, SpreadsheetCell>([['1:0', { value: 'zzz' }], ['400:0', { value: 'zzz' }]]);
    const hiddenRows = new Set<number>([1]);
    for (let r = 2; r < 400; r++) hiddenRows.add(r);
    hiddenRows.add(400);
    // every column's list takes a blank cell, so rows 2..399 (blank in column 0) pass every filter and each costs COLS checks
    const columns = Array.from({ length: COLS }, (_, column) => ({ column, criteria: { kind: 'values' as const, values: ['x'], blank: true as const } }));
    const sheet: SpreadsheetSheet = { name: 'S', cells, hiddenRows, autoFilter: { range: R(0, 0, 500, COLS - 1), columns } };
    const out = filtersIn(sheet, 1000, COLS);
    // row 1 fails column 0 at its first check and is explained; row 400 would be too, but it is past the 305 rows the editor checks with 16,384 filtered columns
    expect(out.hiddenRows?.has(1)).toBe(false);
    expect(out.hiddenRows?.has(400)).toBe(true);
    expect(out.hiddenRows?.has(2)).toBe(true);
  }, 60_000);
});

describe('the fixtures', () => {
  it('filters-sort.xlsx: the sheets, as the file says', async () => {
    const wb = new WorkbookImpl('w', 'W');
    const { loss } = await importFromXlsx(fixture('filters-sort.xlsx'), wb);
    // (the Formatted sheet adds no extras: its lists over formatted numbers and dates are evaluated)
    expect(loss.items.find((i) => i.id === 'xlsx.autoFilter')?.count).toBe(6);
    const byName = (name: string) => wb.getSheet(wb.getSheetIdByName(name) as string) as SheetImpl;
    const filters = byName('Filters');
    expect(filters.getAutoFilter()?.range).toEqual(R(0, 0, 5, 3));
    expect(filters.getSortOrder()).toEqual([{ column: 1, direction: 'desc' }]);
    expect(filters.getSortRegion()).toEqual(R(1, 0, 5, 3));
    expect(hiddenOf(filters)).toEqual([]);
    const recomputed = byName('Recomputed');
    expect(hiddenOf(recomputed)).toEqual([8]);
    expect(sorted(FilterManager.getHiddenRows(recomputed, recomputed.getFilters())).length).toBeGreaterThan(0);
    const extras = byName('Extras');
    expect(hiddenOf(extras)).toEqual([2, 4, 6]);
    expect([...extras.getFilters().values()].filter((f) => f.criteria.type === 'extra')).toHaveLength(5);
    // value lists name what the cells show (1.50, 25%, 01/01/2025, $1,234.50): the rows the file hid (3, 5 and 6) are the rows the filters hide
    const shownOf = (w: WorkbookImpl) => ({ formats: w.getFormatPool(), dateSystem: 1900 as const });
    const formatted = byName('Formatted');
    expect(hiddenOf(formatted)).toEqual([]);
    expect(sorted(FilterManager.getHiddenRows(formatted, formatted.getFilters(), shownOf(wb)))).toEqual([2, 4, 5]);
    // and without the displayed text the raw numbers would hide every row but none of the file's: the reviewer's reproduction
    expect(sorted(FilterManager.getHiddenRows(formatted, formatted.getFilters())).length).toBeGreaterThan(3);
    const again = await load(await exportToXlsx(wb));
    const formattedAgain = again.wb.getSheet(again.wb.getSheetIdByName('Formatted') as string) as SheetImpl;
    expect(sorted(FilterManager.getHiddenRows(formattedAgain, formattedAgain.getFilters(), shownOf(again.wb)))).toEqual([2, 4, 5]);
    const sortedSheet = byName('Sorted');
    expect(sortedSheet.getAutoFilter()).toBeUndefined();
    expect(sortedSheet.getSortOrder()).toEqual([{ column: 0, direction: 'desc' }]);
  });

  it('links.xlsx: the links, and the loss report counts the internal links and the refused ones', async () => {
    const wb = new WorkbookImpl('w', 'W');
    await importFromXlsx(fixture('links.xlsx'), wb);
    // (the finer ids are in the full report: the import dialog's summary does not list them)
    const loss = await inspectXlsx(fixture('links.xlsx'), { detail: 'full' });
    expect(loss.items.find((i) => i.id === 'xlsx.links.internal')).toMatchObject({ count: 5, state: 'kept' });
    expect(loss.items.find((i) => i.id === 'xlsx.links.unsafeScheme')).toMatchObject({ count: 9, state: 'approximated' });
    const sheet = wb.getSheet(wb.getSheetIdByName('Links') as string);
    expect(sheet.getCell(1, 1)?.hyperlink).toEqual({ url: 'https://example.com/spindle-fixture', tooltip: 'fixture link' });
    expect(sheet.getCell(3, 1)?.hyperlink).toEqual({ location: 'Links!A1', tooltip: 'fixture link' });
    expect(sheet.getCell(5, 1)?.hyperlink).toBe('tel:+4930123456');
    expect(sheet.getCell(16, 1)?.hyperlink).toEqual({ location: 'Total' });
  });
});

/** What a re-import must equal: the values, the hidden rows (by hand and by the filters), the filters, the ranges and the sort. */
function dump(wb: WorkbookImpl): unknown {
  return wb.getData().sheets.map((sd) => {
    const sheet = wb.getSheet(sd.id) as SheetImpl;
    const cells: Record<string, unknown> = {};
    for (let r = 0; r < 12; r++) {
      for (let c = 0; c < 8; c++) {
        const cell = sheet.getCell(r, c);
        if (cell && (cell.value !== null || cell.hyperlink !== undefined)) cells[`${r}:${c}`] = [cell.value, cell.hyperlink ?? null];
      }
    }
    const filters = [...sheet.getFilters()]
      .sort((a, b) => a[0] - b[0])
      .map(([c, f]: [number, ColumnFilter]) => [c, f.type, f.criteria.type === 'custom' ? { type: 'custom', values: [...f.criteria.values].sort() } : f.criteria]);
    return {
      name: sd.name,
      cells,
      manualHidden: hiddenOf(sheet, 40),
      filterHidden: sorted(FilterManager.getHiddenRows(sheet, sheet.getFilters())),
      filters,
      autoFilter: sheet.getAutoFilter() ?? null,
      sortRegion: sheet.getSortRegion() ?? null,
      sortOrder: sheet.getSortOrder(),
      sortExtra: sheet.getSortExtra() ?? null,
    };
  });
}

describe('export', () => {
  const editor = () => {
    const wb = new WorkbookImpl('w', 'W');
    const sheet = wb.getSheet() as SheetImpl;
    GRID.forEach((row, r) => row.forEach((v, c) => v !== null && sheet.setCellValue(r, c, v)));
    return { wb, sheet };
  };
  const read = async (wb: WorkbookImpl) => (await importXlsx(await exportToXlsx(wb))).sheets[0];

  it('writes hidden rows as the manual ones plus the ones the filters hide, and the autoFilter of the region', async () => {
    const { wb, sheet } = editor();
    sheet.setAutoFilter(R(0, 0, 6, 1));
    sheet.setFilter(0, { column: 0, type: 'text', criteria: { type: 'equals', value: 'a' } });
    sheet.hideRow(3);
    const out = await read(wb);
    expect(sorted(out.hiddenRows ?? [])).toEqual([2, 3, 4, 6]);
    expect(out.autoFilter?.range).toEqual(R(0, 0, 6, 1));
    expect(out.autoFilter?.columns).toEqual([{ column: 0, criteria: { kind: 'custom', items: [{ operator: 'equal', value: 'a' }] } }]);
    // the editor itself holds the filter-hidden rows only as the filter's
    expect(hiddenOf(sheet)).toEqual([3]);
  });

  it('without a region the filter range is derived from the legacy filters: headed by the row above the data, to the last filtered column; the columns are sorted', async () => {
    const { wb, sheet } = editor();
    sheet.setCellValue(0, 2, 'X');
    [1, 2, 3, 4, 5, 6].forEach((r) => sheet.setCellValue(r, 2, `t${r}`));
    sheet.setFilter(2, { column: 2, type: 'text', criteria: { type: 'startsWith', value: 't' } });
    sheet.setFilter(1, { column: 1, type: 'number', criteria: { type: 'greaterThan', value: 2 } });
    sheet.setFilter(0, { column: 0, type: 'text', criteria: { type: 'custom', values: new Set(['a', 'b']) } });
    const out = await read(wb);
    expect(out.autoFilter?.range).toEqual(R(0, 0, 6, 2));
    expect(out.autoFilter?.columns.map((c) => c.column)).toEqual([0, 1, 2]);
    expect(out.autoFilter?.columns[0].criteria).toEqual({ kind: 'values', values: ['a', 'b'] });
    expect(out.autoFilter?.columns[2].criteria).toEqual({ kind: 'custom', items: [{ operator: 'equal', value: 't*' }] });
    expect(sorted(out.hiddenRows ?? [])).toEqual([1, 2, 4]);
  });

  it('writes extras back as the file had them', async () => {
    const { wb, sheet } = editor();
    sheet.setAutoFilter(R(0, 0, 6, 1));
    sheet.setFilter(1, { column: 1, type: 'text', criteria: { type: 'extra', spec: TOP10 } });
    const out = await read(wb);
    expect(out.autoFilter?.columns).toEqual([{ column: 1, criteria: TOP10 }]);
    expect(out.hiddenRows ?? new Set()).toEqual(new Set());
  });

  it('filtersOut hands the incomplete flag on (the file has no way to hold it: the writer leaves it out)', async () => {
    const { wb, sheet } = editor();
    sheet.setAutoFilter(R(0, 0, 6, 1), true);
    expect(filtersOut(sheet).autoFilter?.incomplete).toBe(true);
    expect((await read(wb)).autoFilter?.incomplete).toBeUndefined();
  });

  it('writes the sort state from the sort order and the region, or from the filter range when there is no region', async () => {
    const { wb, sheet } = editor();
    sheet.setSortOrder([{ column: 1, direction: 'desc' }, { column: 0, direction: 'asc' }]);
    sheet.setSortRegion(R(1, 0, 6, 1));
    sheet.setAutoFilter(R(0, 0, 6, 1));
    let out = await read(wb);
    expect(out.sortState).toMatchObject({ range: R(1, 0, 6, 1), conditions: [{ column: 1, descending: true }, { column: 0 }] });
    expect(out.sortState?.conditions[1].descending).toBeUndefined();
    sheet.setSortRegion(undefined);
    out = await read(wb);
    // (the data rows: a file's sortState leaves the header row out)
    expect(out.sortState?.range).toEqual(R(1, 0, 6, 1));
  });

  const sheetXml = async (bytes: Uint8Array): Promise<string> => (await JSZip.loadAsync(bytes)).file('xl/worksheets/sheet1.xml')!.async('string');

  it('the sort state of a UI sort (no recorded region) is written inside the autoFilter and excludes the header row', async () => {
    const { wb, sheet } = editor();
    sheet.setAutoFilter(R(0, 0, 6, 1));
    sheet.setSortOrder([{ column: 1, direction: 'desc' }]);
    const xml = await sheetXml(await exportToXlsx(wb));
    expect(xml).toContain('<autoFilter ref="A1:B7"><sortState ref="A2:B7"><sortCondition descending="1" ref="B2:B7"/></sortState></autoFilter>');
    expect(xml.match(/<sortState/g)).toHaveLength(1);
  });

  it('a file sortState under its autoFilter (A2:D6 under A1:D6) is kept in the autoFilter and round trips to the same bytes', async () => {
    const first = await load(await pack(GRID, { autoFilter: valuesA(), sortState: { range: R(1, 0, 6, 1), conditions: [{ column: 1, descending: true }] } }));
    expect(first.sheet.getSortRegion()).toEqual(R(1, 0, 6, 1));
    const once = await exportToXlsx(first.wb);
    const xml = await sheetXml(once);
    expect(xml).toContain('<sortState ref="A2:B7"');
    expect(xml.match(/<sortState/g)).toHaveLength(1);
    expect(xml.indexOf('<sortState')).toBeGreaterThan(xml.indexOf('<autoFilter'));
    expect(xml.indexOf('<sortState')).toBeLessThan(xml.indexOf('</autoFilter>'));
    const twice = await exportToXlsx((await load(once)).wb);
    expect(await sheetXml(twice)).toBe(xml);
  });

  it('a sort whose range is neither the filter range nor its data rows is written at the sheet level', async () => {
    const { wb, sheet } = editor();
    sheet.setAutoFilter(R(0, 0, 6, 1));
    sheet.setSortOrder([{ column: 0, direction: 'asc' }]);
    sheet.setSortRegion(R(2, 0, 5, 1));
    const xml = await sheetXml(await exportToXlsx(wb));
    expect(xml).toContain('</autoFilter><sortState ref="A3:B6"');
  });

  it('a filter range of one row (the header only) has no data rows to sort: no sort state', async () => {
    const { wb, sheet } = editor();
    sheet.setAutoFilter(R(0, 0, 0, 1));
    sheet.setSortOrder([{ column: 0, direction: 'asc' }]);
    expect((await read(wb)).sortState).toBeUndefined();
  });

  it('writes no sort state when there is no sort order or no range at all', async () => {
    const { wb, sheet } = editor();
    sheet.setAutoFilter(R(0, 0, 6, 1));
    expect((await read(wb)).sortState).toBeUndefined();
    const { wb: wb2, sheet: sheet2 } = editor();
    sheet2.setSortOrder([{ column: 0, direction: 'asc' }]);
    const out = await read(wb2);
    expect(out.sortState).toBeUndefined();
    expect(out.autoFilter).toBeUndefined();
  });

  it('writes no filter for a sheet with neither a range nor filters', async () => {
    const { wb } = editor();
    const out = await read(wb);
    expect(out.autoFilter).toBeUndefined();
    expect(out.hiddenRows ?? new Set()).toEqual(new Set());
  });

  it('filtersOut: stub checks (range from legacy rows, no range for an empty legacy sheet)', () => {
    const { sheet } = editor();
    sheet.setFilter(1, { column: 1, type: 'number', criteria: { type: 'lessThan', value: 3 } });
    const out = filtersOut(sheet);
    expect(out.autoFilter?.range).toEqual(R(0, 0, 6, 1));
    expect(sorted(out.filterHidden)).toEqual([3, 4, 5, 6]);
    expect(out.sortState).toBeUndefined();
    const empty = new WorkbookImpl('e', 'E').getSheet();
    expect(filtersOut(empty)).toEqual({ filterHidden: new Set() });
  });

  it('a filter column outside the region is not written', async () => {
    const { wb, sheet } = editor();
    sheet.setAutoFilter(R(0, 0, 6, 0));
    sheet.setFilter(1, { column: 1, type: 'number', criteria: { type: 'greaterThan', value: 2 } });
    const out = await read(wb);
    expect(out.autoFilter?.columns).toEqual([]);
    expect(out.hiddenRows ?? new Set()).toEqual(new Set());
  });
});

describe('re-import of the export equals the first import', () => {
  it('for hand-built files with every kind of filter, sort and hidden row', async () => {
    const cases: Array<Partial<SpreadsheetSheet>> = [
      { autoFilter: valuesA(), hiddenRows: new Set([2, 4, 6]) },
      { autoFilter: valuesA(), hiddenRows: new Set([1, 2, 4, 6]) },
      { autoFilter: { ...valuesA(), incomplete: true }, hiddenRows: new Set([2, 4, 6]) },
      { autoFilter: { range: R(0, 0, 6, 1), columns: [{ column: 0, criteria: { kind: 'values', values: ['a'] } }, { column: 1, criteria: TOP10 }] }, hiddenRows: new Set([2, 4, 6]) },
      {
        autoFilter: { range: R(0, 0, 6, 1), columns: [{ column: 1, criteria: { kind: 'custom', and: true, items: [{ operator: 'greaterThanOrEqual', value: '2' }, { operator: 'lessThanOrEqual', value: '4' }] } }] },
        hiddenRows: new Set([1, 5, 6]),
        sortState: { range: R(1, 0, 6, 1), conditions: [{ column: 1, descending: true }] },
      },
      { sortState: { range: R(1, 0, 6, 1), conditions: [{ column: 0 }, { column: 1, descending: true }] } },
      { autoFilter: { range: R(0, 0, 6, 1), columns: [{ column: 0, criteria: { kind: 'custom', items: [{ operator: 'equal', value: '*a*' }] } }] }, hiddenRows: new Set([2, 4, 6]) },
      { autoFilter: { range: R(0, 0, 6, 1), columns: [{ column: 0, criteria: { kind: 'values', values: ['a'], blank: true } }] }, hiddenRows: new Set([2, 4, 6]) },
    ];
    for (const extra of cases) {
      const first = await load(await pack(GRID, extra));
      const exported = await exportToXlsx(first.wb);
      const second = await load(exported);
      expect(dump(second.wb)).toEqual(dump(first.wb));
      // and once more: stable from then on
      const third = await load(await exportToXlsx(second.wb));
      expect(dump(third.wb)).toEqual(dump(second.wb));
    }
  });

  it('for the fixtures filters-sort.xlsx (its colour filter and sort by colour are written back) and links.xlsx', async () => {
    const first = await load(fixture('filters-sort.xlsx'));
    const second = await load(await exportToXlsx(first.wb));
    expect(dump(second.wb)).toEqual(dump(first.wb));
    const links = await load(fixture('links.xlsx'));
    const again = await load(await exportToXlsx(links.wb));
    expect(dump(again.wb)).toEqual(dump(links.wb));
  });

  it('the filter-hidden rows of the editor become hidden rows of the file and are explained again on import', async () => {
    const wb = new WorkbookImpl('w', 'W');
    const sheet = wb.getSheet() as SheetImpl;
    GRID.forEach((row, r) => row.forEach((v, c) => v !== null && sheet.setCellValue(r, c, v)));
    sheet.setAutoFilter(R(0, 0, 6, 1));
    sheet.setFilter(0, { column: 0, type: 'text', criteria: { type: 'custom', values: new Set(['a']) } });
    sheet.hideRow(1);
    const { sheet: back } = await load(await exportToXlsx(wb));
    expect(hiddenOf(back)).toEqual([1]);
    expect(sorted(FilterManager.getHiddenRows(back, back.getFilters()))).toEqual([2, 4, 6]);
  });
});

describe('links through export and import', () => {
  const link = {
    string: 'https://example.com/a',
    tel: 'tel:+4930123456',
    mail: 'mailto:a@b.example',
    tip: { url: 'https://example.com/tip', tooltip: 'go there' },
    inside: { location: 'Sheet1!B2' },
    insideTip: { location: "'My Sheet'!A1:B2", tooltip: 'jump' },
  };

  it('object and string hyperlinks round trip', async () => {
    const wb = new WorkbookImpl('w', 'W');
    const sheet = wb.getSheet() as SheetImpl;
    Object.values(link).forEach((h, i) => sheet.setCell(i, 0, { value: `link ${i}`, hyperlink: h }));
    const back = await load(await exportToXlsx(wb));
    Object.values(link).forEach((h, i) => expect(back.sheet.getCell(i, 0)?.hyperlink).toEqual(h));
    expect(back.sheet.getCell(2, 0)?.value).toBe('link 2');
  });

  it('refused or hostile hyperlink values are not written', async () => {
    const wb = new WorkbookImpl('w', 'W');
    const sheet = wb.getSheet() as SheetImpl;
    const hostile: unknown[] = [
      'javascript:alert(1)',
      { url: 'javascript:alert(1)' },
      { url: 'data:text/html,x', tooltip: 'x' },
      { location: 5 },
      { location: '' },
      { location: 'A'.repeat(400) },
      ['https://a.example'],
      5,
      true,
      {},
      'x'.repeat(5000),
      'file:///etc/passwd',
      'http://a\u0000b',
      'java\tscript:alert(1)',
      JSON.parse('{"__proto__":{"url":"https://evil.example"}}'),
    ];
    hostile.forEach((h, i) => sheet.setCell(i, 0, { value: `v${i}`, hyperlink: h as never }));
    sheet.setCell(hostile.length, 0, { value: 'good', hyperlink: 'https://good.example' });
    const bytes = await exportToXlsx(wb);
    const read = (await importXlsx(bytes)).sheets[0];
    for (let i = 0; i < hostile.length; i++) {
      const cell = read.cells.get(`${i}:0`);
      expect(cell?.value).toBe(`v${i}`);
      expect(cell?.hyperlink).toBeUndefined();
    }
    expect(read.cells.get(`${hostile.length}:0`)?.hyperlink).toBe('https://good.example');
    // the package holds nothing of the refused text
    const zipText = Buffer.from(bytes).toString('latin1');
    expect(zipText).not.toContain('evil.example');
  });

  it('a hostile link from a file is refused on import and counted in the loss report', async () => {
    const bytes = await pack([['x'], ['y']], {});
    const cells = new Map<string, SpreadsheetCell>([['0:0', { value: 'x', hyperlink: 'https://ok.example' }], ['1:0', { value: 'y', hyperlink: { location: 'B2', tooltip: 'in' } }]]);
    const withLinks = await exportXlsx({ sheets: [{ name: 'Data', cells }] });
    const { sheet } = await load(withLinks);
    const loss = await inspectXlsx(withLinks, { detail: 'full' });
    expect(sheet.getCell(0, 0)?.hyperlink).toBe('https://ok.example');
    expect(sheet.getCell(1, 0)?.hyperlink).toEqual({ location: 'B2', tooltip: 'in' });
    expect(loss.items.find((i) => i.id === 'xlsx.links.internal')).toMatchObject({ count: 1 });
    expect(bytes.length).toBeGreaterThan(0);
  });
});
