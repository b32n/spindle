import { exportXlsx } from '@b32nio/spindle-io/xlsx';
import type { SpreadsheetCell, SpreadsheetSheet } from '@b32nio/spindle-shared/export/xlsx';
import JSZip from 'jszip';
import { exportToXlsx, importFromXlsx } from './xlsx';
import { SortManager } from '../features/sort';
import { WorkbookImpl } from '../workbook';
import type { SheetImpl } from '../sheet';
import type { Range, SortOrder } from '../types';

// The `ref` of the `sortState` a file gets after a sort in the editor names the rows that were sorted, not the range the opened file recorded.

const R = (startRow: number, startCol: number, endRow: number, endCol: number): Range => ({ startRow, startCol, endRow, endCol });
const ASC: SortOrder[] = [{ column: 1, direction: 'asc' }];

/** A file: header row and nine data rows over A:B (autoFilter A1:B10), with the given sort state. */
async function file(extra: Partial<SpreadsheetSheet>): Promise<Uint8Array> {
  const cells = new Map<string, SpreadsheetCell>();
  cells.set('0:0', { value: 'H' });
  cells.set('0:1', { value: 'N' });
  for (let r = 1; r <= 9; r++) {
    cells.set(`${r}:0`, { value: `t${r}` });
    cells.set(`${r}:1`, { value: 10 - r });
  }
  return exportXlsx({ sheets: [{ name: 'Data', cells, ...extra }] });
}

const FILTER = { range: R(0, 0, 9, 1), columns: [] };
const STATE = { range: R(1, 0, 5, 1), conditions: [{ column: 0 }] };

async function open(extra: Partial<SpreadsheetSheet>) {
  const wb = new WorkbookImpl('w', 'W');
  await importFromXlsx(await file(extra), wb);
  return { wb, sheet: wb.getSheet() as SheetImpl };
}

const sheetXml = async (wb: WorkbookImpl): Promise<string> => (await JSZip.loadAsync(await exportToXlsx(wb))).file('xl/worksheets/sheet1.xml')!.async('string');
const stateRefs = (xml: string): string[] => [...xml.matchAll(/<sortState ref="([A-Z0-9:]+)"/g)].map((m) => m[1]);

describe('the sort state written after a sort in the editor', () => {
  it('the file keeps its state until the editor sorts (A2:B6 under A1:B10)', async () => {
    const { wb, sheet } = await open({ autoFilter: FILTER, sortState: STATE });
    expect(sheet.getSortRegion()).toEqual(R(1, 0, 5, 1));
    expect(stateRefs(await sheetXml(wb))).toEqual(['A2:B6']);
  });

  it('a sort of the whole filter data rows (wider than the file’s A2:B6) is written as A2:B10', async () => {
    const { wb, sheet } = await open({ autoFilter: FILTER, sortState: STATE });
    wb.setSortOrder(ASC);
    wb.sortSheet();
    expect(sheet.getCell(1, 1)?.value).toBe(1);
    expect(sheet.getSortRegion()).toBeUndefined();
    const xml = await sheetXml(wb);
    expect(stateRefs(xml)).toEqual(['A2:B10']);
    expect(xml).toContain('<autoFilter ref="A1:B10"><sortState ref="A2:B10"><sortCondition ref="B2:B10"/></sortState></autoFilter>');
  });

  it('a sort of fewer rows than the file’s range (A3:B5) is written as that range, with the filter’s columns, at the sheet level', async () => {
    const { wb, sheet } = await open({ autoFilter: FILTER, sortState: STATE });
    sheet.setSortOrder(ASC);
    SortManager.sortRows(sheet, ASC, { startRow: 2, endRow: 4 });
    expect(sheet.getSortRegion()).toEqual(R(2, 0, 4, 1));
    expect(stateRefs(await sheetXml(wb))).toEqual(['A3:B5']);
  });

  it('a sort that includes the header row (no header) is written from row 1', async () => {
    const { wb, sheet } = await open({ autoFilter: FILTER, sortState: STATE });
    sheet.setSortOrder(ASC);
    SortManager.sortRows(sheet, ASC, { startRow: 0, endRow: 9 });
    expect(sheet.getSortRegion()).toEqual(R(0, 0, 9, 1));
    expect(stateRefs(await sheetXml(wb))).toEqual(['A1:B10']);
  });

  it('several sort columns are all written, over the rows sorted', async () => {
    const { wb } = await open({ autoFilter: FILTER, sortState: STATE });
    const order: SortOrder[] = [{ column: 1, direction: 'desc' }, { column: 0, direction: 'asc' }];
    wb.setSortOrder(order);
    wb.sortSheet();
    const xml = await sheetXml(wb);
    expect(xml).toContain('<sortState ref="A2:B10"><sortCondition descending="1" ref="B2:B10"/><sortCondition ref="A2:A10"/></sortState>');
  });

  it('a sort inside a filtered range follows the filter’s data rows, and still does after the filter range changes', async () => {
    const { wb, sheet } = await open({ autoFilter: { range: R(0, 0, 9, 1), columns: [{ column: 0, criteria: { kind: 'values', values: ['t2', 't3', 't4'] } }] }, sortState: STATE });
    wb.setSortOrder(ASC);
    wb.sortSheet();
    expect(sheet.getSortRegion()).toBeUndefined();
    expect(stateRefs(await sheetXml(wb))).toEqual(['A2:B10']);
    sheet.setAutoFilter(R(0, 0, 7, 1));
    expect(stateRefs(await sheetXml(wb))).toEqual(['A2:B8']);
  });

  it('a new sort order drops the range the file recorded: the filter’s data rows are the range', async () => {
    const { wb, sheet } = await open({ autoFilter: FILTER, sortState: STATE });
    wb.setSortOrder([{ column: 0, direction: 'desc' }]);
    expect(sheet.getSortRegion()).toBeUndefined();
    expect(stateRefs(await sheetXml(wb))).toEqual(['A2:B10']);
  });

  it('clearing the sort drops the sort state, with its range', async () => {
    const { wb, sheet } = await open({ autoFilter: FILTER, sortState: STATE });
    wb.clearSort();
    expect(sheet.getSortRegion()).toBeUndefined();
    expect(sheet.getSortOrder()).toEqual([]);
    expect(stateRefs(await sheetXml(wb))).toEqual([]);
  });

  it('undo and redo of a sort and of a clear bring the range back with the order', async () => {
    const { wb } = await open({ autoFilter: FILTER, sortState: STATE });
    wb.setSortOrder(ASC);
    wb.sortSheet();
    expect(stateRefs(await sheetXml(wb))).toEqual(['A2:B10']);
    wb.undo();
    expect(stateRefs(await sheetXml(wb))).toEqual(['A2:B10']);
    wb.undo();
    // (undo makes the sheet again from the snapshot: look at the sheet that is there now)
    expect((wb.getSheet() as SheetImpl).getSortRegion()).toEqual(R(1, 0, 5, 1));
    expect(stateRefs(await sheetXml(wb))).toEqual(['A2:B6']);
    wb.redo();
    wb.redo();
    expect((wb.getSheet() as SheetImpl).getSortRegion()).toBeUndefined();
    expect(stateRefs(await sheetXml(wb))).toEqual(['A2:B10']);
    wb.clearSort();
    expect(stateRefs(await sheetXml(wb))).toEqual([]);
    wb.undo();
    expect(stateRefs(await sheetXml(wb))).toEqual(['A2:B10']);
    wb.redo();
    expect(stateRefs(await sheetXml(wb))).toEqual([]);
  });

  it('a file sort state without a filter keeps its columns for the rows the editor sorts', async () => {
    const { wb, sheet } = await open({ sortState: { range: R(1, 0, 5, 1), conditions: [{ column: 0 }] } });
    // (the order the file had: a new order would drop its range, and with no filter there is no range left to write)
    SortManager.sortRows(sheet, [{ column: 0, direction: 'asc' }], { startRow: 1, endRow: 8 });
    expect(sheet.getSortRegion()).toEqual(R(1, 0, 8, 1));
    expect(stateRefs(await sheetXml(wb))).toEqual(['A2:B9']);
  });

  it('a sheet with neither a filter nor a recorded range records none, and a sort that has nothing to sort changes nothing', async () => {
    const { wb, sheet } = await open({});
    sheet.setSortOrder(ASC);
    SortManager.sortRows(sheet, ASC, { startRow: 1, endRow: 8 });
    expect(sheet.getSortRegion()).toBeUndefined();
    expect(stateRefs(await sheetXml(wb))).toEqual([]);
    const filtered = await open({ autoFilter: FILTER, sortState: STATE });
    SortManager.sortRows(filtered.sheet, ASC, { startRow: 5, endRow: 5 });
    expect(filtered.sheet.getSortRegion()).toEqual(R(1, 0, 5, 1));
  });
});
