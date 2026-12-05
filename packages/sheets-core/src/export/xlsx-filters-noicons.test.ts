import { exportXlsx } from '@b32nio/spindle-io/xlsx';
import type { SpreadsheetAutoFilter, SpreadsheetCell, SpreadsheetSheet } from '@b32nio/spindle-shared/export/xlsx';
import JSZip from 'jszip';
import * as Y from 'yjs';
import { exportToXlsx, importFromXlsx } from './xlsx';
import { filtersIn, filtersOut } from './xlsx-filters';
import { FilterManager } from '../features/filter';
import { WorkbookImpl } from '../workbook';
import type { SheetImpl } from '../sheet';
import { hydrateYDocFromData, serializeYDocToData } from '../collab/y-schema';
import { isInertFilter, sanitizeColumnFilter } from '../filters';
import type { ColumnFilter, Range } from '../types';

// The x14 icon filter of `NoIcons` ([MS-XLSX] CT_IconFilter: "this record does not specify a filter and MUST be ignored"), under the owner's ruling of
// 2026-12-05: kept as preserved, inert data (never a criterion), written back as the file had it with no customFilters Fallback, UNVERIFIED in Excel.

const R = (startRow: number, startCol: number, endRow: number, endCol: number): Range => ({ startRow, startCol, endRow, endCol });
const NO_ICONS = { kind: 'icon', iconSet: 'NoIcons', iconId: 0 } as const;
const INERT: ColumnFilter = { column: 1, type: 'text', criteria: { type: 'extra', spec: NO_ICONS } };
const GRID: Array<Array<string | number>> = [['H', 'N'], ['a', 1], ['b', 2], ['a', 3], ['c', 4], ['a', 5], ['b', 6]];
const values = (): SpreadsheetAutoFilter => ({ range: R(0, 0, 6, 1), columns: [{ column: 0, criteria: { kind: 'values', values: ['a'] } }, { column: 1, criteria: NO_ICONS }] });
const only = (): SpreadsheetAutoFilter => ({ range: R(0, 0, 6, 1), columns: [{ column: 1, criteria: NO_ICONS }] });

async function pack(autoFilter: SpreadsheetAutoFilter, hiddenRows: number[]): Promise<Uint8Array> {
  const cells = new Map<string, SpreadsheetCell>();
  GRID.forEach((row, r) => row.forEach((v, c) => cells.set(`${r}:${c}`, { value: v })));
  const sheet: SpreadsheetSheet = { name: 'Data', cells, autoFilter, hiddenRows: new Set(hiddenRows) };
  return exportXlsx({ sheets: [sheet] });
}

async function load(bytes: Uint8Array) {
  const wb = new WorkbookImpl('w', 'W');
  const result = await importFromXlsx(bytes, wb);
  return { wb, sheet: wb.getSheet() as SheetImpl, loss: result.loss };
}
const hiddenOf = (sheet: SheetImpl): number[] => Array.from({ length: 10 }, (_, r) => r).filter((r) => sheet.isRowHidden(r));
const sheetXml = async (bytes: Uint8Array): Promise<string> => (await (await JSZip.loadAsync(bytes)).file('xl/worksheets/sheet1.xml')!.async('string'));

describe('NoIcons: preserved, inert data on import', () => {
  it('is kept beside a real filter but is no filter: not in getFilters, not an extra, not lost, and the real filter explains the rows it hides', async () => {
    const { sheet, loss } = await load(await pack(values(), [2, 4, 6]));
    expect([...sheet.getFilters().keys()]).toEqual([0]);
    expect(sheet.getFilters().get(0)?.criteria).toEqual({ type: 'custom', values: new Set(['a']) });
    expect(sheet.getInertFilters().get(1)).toEqual(INERT);
    expect(sheet.hasFilter(1)).toBe(false);
    expect(sheet.hasFilter(0)).toBe(true);
    // (a column the sheet has no id for is no filter either)
    expect(sheet.hasFilter(16_000)).toBe(false);
    expect(sheet.getAutoFilter()).toEqual({ range: R(0, 0, 6, 1) });
    // (not an extra: the file's hidden rows are explained by the filter, so none stays hidden by hand, and nothing is counted lost)
    expect(hiddenOf(sheet)).toEqual([]);
    expect([...FilterManager.getHiddenRows(sheet, sheet.getFilters())].sort()).toEqual([2, 4, 6]);
    expect(loss.items.find((i) => i.id === 'xlsx.autoFilter')).toBeUndefined();
  });

  it('a column with only the record has no criterion: the filter is not incomplete, nothing is lost, and the rows the file hid stay hidden by hand', async () => {
    const { sheet, loss } = await load(await pack(only(), [2, 4]));
    expect(sheet.getFilters().size).toBe(0);
    expect(sheet.getInertFilters().size).toBe(1);
    expect(sheet.getAutoFilter()).toEqual({ range: R(0, 0, 6, 1) });
    expect(hiddenOf(sheet)).toEqual([2, 4]);
    expect(FilterManager.getHiddenRows(sheet, sheet.getFilters()).size).toBe(0);
    expect(loss.items.find((i) => i.id === 'xlsx.autoFilter')).toBeUndefined();
  });

  it('filtersIn: the record is an entry of the model that is neither counted as an extra nor given the rows-past budget nor used to explain hidden rows', async () => {
    const sheet = (await (async () => {
      const cells = new Map<string, SpreadsheetCell>();
      GRID.forEach((row, r) => row.forEach((v, c) => cells.set(`${r}:${c}`, { value: v })));
      return { name: 'S', cells, autoFilter: only(), hiddenRows: new Set([2]) } as SpreadsheetSheet;
    })());
    const out = filtersIn(sheet, 10, 10);
    expect(out.extras).toBe(0);
    expect(out.rowsPast).toBe(0);
    expect(out.incomplete).toBeUndefined();
    // (left as the file had them: the very set, not a recomputed one)
    expect(out.hiddenRows).toBe(sheet.hiddenRows);
    expect(out.filters).toEqual([[1, INERT]]);
  });

  it('filtersIn: a record is not given the budget of the rows a filter checks (a filter over more rows than one pass checks is a loss, a record is no filter)', () => {
    const cells = new Map<string, SpreadsheetCell>();
    const range = R(0, 0, 5_500_000, 1);
    const sheet: SpreadsheetSheet = { name: 'S', cells, autoFilter: { range, columns: [{ column: 1, criteria: NO_ICONS }] } };
    expect(filtersIn(sheet, 6_000_000, 10).rowsPast).toBe(0);
    // (a real filter beside the record is checked over its own columns: 3,000,000 rows are within the limit of one column, 5,000,000 cells, and past the limit of two)
    const beside: SpreadsheetSheet = { name: 'S', cells, autoFilter: { range: R(0, 0, 3_000_000, 1), columns: [{ column: 0, criteria: { kind: 'values', values: ['a'] } }, { column: 1, criteria: NO_ICONS }] } };
    expect(filtersIn(beside, 6_000_000, 10).rowsPast).toBe(0);
    // (the same range with a real filter on the column is past the limit)
    const real: SpreadsheetSheet = { name: 'S', cells, autoFilter: { range, columns: [{ column: 1, criteria: { kind: 'values', values: ['a'] } }] } };
    expect(filtersIn(real, 6_000_000, 10).rowsPast).toBeGreaterThan(0);
  });

  it('an extra that is a real one (top 10) still counts and keeps the hidden rows by hand, beside the record', async () => {
    const af: SpreadsheetAutoFilter = { range: R(0, 0, 6, 1), columns: [{ column: 0, criteria: { kind: 'top10', top: true, percent: false, value: 3 } }, { column: 1, criteria: NO_ICONS }] };
    const { sheet, loss } = await load(await pack(af, [2, 4]));
    expect(hiddenOf(sheet)).toEqual([2, 4]);
    expect(loss.items.find((i) => i.id === 'xlsx.autoFilter')?.count).toBe(1);
    expect(sheet.getFilters().size).toBe(1);
  });

  it('evaluation ignores the record, even when it is handed to the matcher as a filter', async () => {
    const { sheet } = await load(await pack(only(), []));
    for (let r = 1; r <= 6; r++) expect(FilterManager.matchesFilter(GRID[r][1], INERT.criteria)).toBe(true);
    expect(sheet.getFilters().size).toBe(0);
    expect(isInertFilter(INERT)).toBe(true);
  });
});

describe('NoIcons: written back as the file had it, with no Fallback', () => {
  it('exports the Choice alone (iconSet NoIcons, iconId 0), the hidden rows by hand and a second round trip that is the same', async () => {
    const { wb, loss } = await (async () => {
      const l = await load(await pack(values(), [2, 4, 6]));
      return { wb: l.wb, loss: l.loss };
    })();
    expect(loss.items).toEqual([]);
    const bytes = await exportToXlsx(wb);
    const xml = await sheetXml(bytes);
    expect(xml).toContain('<mc:Choice Requires="x14"><x14:iconFilter iconSet="NoIcons" iconId="0"/></mc:Choice></mc:AlternateContent>');
    expect(xml).not.toContain('<mc:Fallback>');
    expect(xml).toContain('<filterColumn colId="1">');
    const again = await load(bytes);
    expect(again.sheet.getInertFilters().get(1)).toEqual(INERT);
    expect([...FilterManager.getHiddenRows(again.sheet, again.sheet.getFilters())].sort()).toEqual([2, 4, 6]);
    expect(await sheetXml(await exportToXlsx(again.wb))).toBe(xml);
  });

  it('a column with only the record is written, the rows hidden by hand stay hidden, and the file is read again as the same model', async () => {
    const { wb } = await load(await pack(only(), [2, 4]));
    const bytes = await exportToXlsx(wb);
    const xml = await sheetXml(bytes);
    expect(xml).toContain('<autoFilter ref="A1:B7"><filterColumn colId="1"><mc:AlternateContent');
    expect(xml).not.toContain('Fallback');
    expect(xml).toMatch(/<row r="3"[^>]*hidden="1"/);
    expect(xml).toMatch(/<row r="5"[^>]*hidden="1"/);
    const again = await load(bytes);
    expect(hiddenOf(again.sheet)).toEqual([2, 4]);
    expect(again.sheet.getInertFilters().get(1)).toEqual(INERT);
  });

  it('filtersOut: the record is a column of the autoFilter, in column order, and only within the range', async () => {
    const { sheet } = await load(await pack(values(), []));
    sheet.setFilter(2, { column: 2, type: 'text', criteria: { type: 'equals', value: 'x' } });
    const inner = filtersOut(sheet);
    expect(inner.autoFilter?.columns.map((c) => c.column)).toEqual([0, 1]);
    expect(inner.autoFilter?.columns[1].criteria).toEqual(NO_ICONS);
    // (a record outside the region's columns is not written)
    sheet.setAutoFilter(R(0, 0, 6, 0));
    expect(filtersOut(sheet).autoFilter?.columns.map((c) => c.column)).toEqual([0]);
  });

  it('filtersOut: the columns are in column order whichever of them is the record', async () => {
    const af: SpreadsheetAutoFilter = { range: R(0, 0, 6, 1), columns: [{ column: 0, criteria: NO_ICONS }, { column: 1, criteria: { kind: 'values', values: ['2'] } }] };
    const { sheet } = await load(await pack(af, []));
    expect(filtersOut(sheet).autoFilter?.columns.map((c) => c.column)).toEqual([0, 1]);
  });

  it('a filter the person sets on the column replaces the record; clearing it, or all filters, drops it', async () => {
    const { sheet } = await load(await pack(only(), []));
    sheet.setFilter(1, { column: 1, type: 'number', criteria: { type: 'greaterThan', value: 2 } });
    expect(sheet.getInertFilters().size).toBe(0);
    expect(sheet.hasFilter(1)).toBe(true);
    const a = await load(await pack(only(), []));
    a.sheet.clearFilter(1);
    expect(a.sheet.getInertFilters().size).toBe(0);
    const b = await load(await pack(only(), []));
    b.sheet.clearAllFilters();
    expect(b.sheet.getInertFilters().size).toBe(0);
  });
});

describe('NoIcons: sanitised and shared', () => {
  it('sanitizeColumnFilter keeps the record with the one id it may have, and isInertFilter tells it from every other criteria', () => {
    expect(sanitizeColumnFilter({ column: 1, type: 'text', criteria: { type: 'extra', spec: { kind: 'icon', iconSet: 'NoIcons', iconId: 7 } } })).toEqual(INERT);
    expect(isInertFilter({ column: 1, type: 'text', criteria: { type: 'extra', spec: { kind: 'icon', iconSet: '3Stars', iconId: 1 } } })).toBe(false);
    expect(isInertFilter({ column: 1, type: 'text', criteria: { type: 'extra', spec: { kind: 'top10', top: true, percent: false, value: 1 } } })).toBe(false);
    expect(isInertFilter({ column: 1, type: 'text', criteria: { type: 'equals', value: 'NoIcons' } })).toBe(false);
  });

  it('survives the shared document (the same extra shape as any other: no new key) and stays inert', async () => {
    const { wb, sheet } = await load(await pack(values(), [2]));
    const ydoc = new Y.Doc();
    hydrateYDocFromData(ydoc, wb.getData());
    const copy = new WorkbookImpl('c', 'C');
    copy.setData(serializeYDocToData(ydoc));
    const back = copy.getSheet() as SheetImpl;
    expect(back.getInertFilters().get(1)).toEqual(INERT);
    expect([...back.getFilters().keys()]).toEqual([0]);
    expect(back.getAutoFilter()).toEqual(sheet.getAutoFilter());
  });
});
