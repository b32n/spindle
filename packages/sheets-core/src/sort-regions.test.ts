import { SortManager } from './features/sort';
import { WorkbookImpl } from './workbook';
import type { SheetImpl } from './sheet';
import type { ColumnFilter, Range, WorkbookData } from './types';

const R = (startRow: number, startCol: number, endRow: number, endCol: number): Range => ({ startRow, startCol, endRow, endCol });

/** A workbook whose first sheet holds a header and `names.length` data rows: column 0 text, column 1 a number. */
function build(names = ['d', 'b', 'c', 'a', 'e']) {
  const wb = new WorkbookImpl('w', 'W');
  const sheet = wb.getSheet();
  sheet.setCellValue(0, 0, 'Name');
  sheet.setCellValue(0, 1, 'N');
  names.forEach((n, i) => {
    sheet.setCellValue(i + 1, 0, n);
    sheet.setCellValue(i + 1, 1, i + 1);
  });
  return { wb, sheet, id: sheet.id };
}
const column = (sheet: SheetImpl, col: number, rows: number): unknown[] => Array.from({ length: rows }, (_, r) => sheet.getCell(r, col)?.value ?? null);

describe('SortManager.sortRows and the ranges of the filter and the sort', () => {
  it('keeps the autoFilter at the same row indices (the ids move, the ranges do not), and the sort region is the rows sorted', () => {
    const { sheet } = build();
    sheet.setAutoFilter(R(0, 0, 5, 1));
    sheet.setSortRegion(R(1, 0, 5, 1));
    const before = sheet.config.autoFilter;
    SortManager.sortRows(sheet, [{ column: 0, direction: 'asc' }]);
    expect(column(sheet, 0, 6)).toEqual(['Name', 'a', 'b', 'c', 'd', 'e']);
    expect(sheet.getAutoFilter()).toEqual({ range: R(0, 0, 5, 1) });
    // (the rows sorted are the filter's data rows, the range the file recorded: the sort records none and the writer takes the filter's data rows, which it follows)
    expect(sheet.getSortRegion()).toBeUndefined();
    // the cells moved with their rows, and the anchors are on the rows that are now at the corners
    expect(column(sheet, 1, 6)).toEqual(['N', 4, 2, 3, 1, 5]);
    expect(sheet.config.autoFilter).toMatchObject({ startColId: before?.startColId, endColId: before?.endColId });
    expect(sheet.config.autoFilter?.endRowId).toBe(sheet.getRowId(5));
  });

  it('keeps incomplete on the filter range', () => {
    const { sheet } = build();
    sheet.setAutoFilter(R(0, 0, 5, 1), true);
    SortManager.sortRows(sheet, [{ column: 0, direction: 'desc' }]);
    expect(column(sheet, 0, 6)).toEqual(['Name', 'e', 'd', 'c', 'b', 'a']);
    expect(sheet.getAutoFilter()).toEqual({ range: R(0, 0, 5, 1), incomplete: true });
    expect(sheet.config.sortRegion).toBeUndefined();
  });

  it('with a filter range sorts only its data rows (its header row stays, rows outside stay)', () => {
    const { sheet } = build(['d', 'b', 'c', 'a', 'e', 'z', 'y']);
    // the range covers rows 2..5 (header row 2): data rows 3..5
    sheet.setAutoFilter(R(2, 0, 5, 1));
    SortManager.sortRows(sheet, [{ column: 0, direction: 'asc' }]);
    // rows 0..2 are as they were; rows 3..5 (c, a, e) sorted: a, c, e; rows 6, 7 as they were
    expect(column(sheet, 0, 8)).toEqual(['Name', 'd', 'b', 'a', 'c', 'e', 'z', 'y']);
    expect(sheet.getAutoFilter()?.range).toEqual(R(2, 0, 5, 1));
  });

  it('an explicit data range overrides the filter range', () => {
    const { sheet } = build(['d', 'b', 'c', 'a', 'e']);
    sheet.setAutoFilter(R(0, 0, 2, 1));
    SortManager.sortRows(sheet, [{ column: 0, direction: 'asc' }], { startRow: 1, endRow: 5 });
    expect(column(sheet, 0, 6)).toEqual(['Name', 'a', 'b', 'c', 'd', 'e']);
    expect(sheet.getAutoFilter()?.range).toEqual(R(0, 0, 2, 1));
  });

  it('a sheet with no filter range sorts the data rows as before and has no ranges afterwards', () => {
    const { sheet } = build();
    SortManager.sortRows(sheet, [{ column: 0, direction: 'asc' }]);
    expect(column(sheet, 0, 6)).toEqual(['Name', 'a', 'b', 'c', 'd', 'e']);
    expect(sheet.getAutoFilter()).toBeUndefined();
    expect(sheet.getSortRegion()).toBeUndefined();
    expect(sheet.regionRanges()).toEqual({});
  });

  it('a filter range of header and one data row has nothing to sort', () => {
    const { sheet } = build();
    sheet.setAutoFilter(R(0, 0, 1, 1));
    SortManager.sortRows(sheet, [{ column: 0, direction: 'asc' }]);
    expect(column(sheet, 0, 6)).toEqual(['Name', 'd', 'b', 'c', 'a', 'e']);
  });

  it('the workbook sort (sortSheet) keeps the ranges as well', () => {
    const { wb, sheet, id } = build();
    sheet.setAutoFilter(R(0, 0, 5, 1));
    wb.setSortOrder([{ column: 0, direction: 'asc' }], id);
    wb.sortSheet(id);
    expect(column(sheet, 0, 6)).toEqual(['Name', 'a', 'b', 'c', 'd', 'e']);
    expect(sheet.getAutoFilter()?.range).toEqual(R(0, 0, 5, 1));
    // and an undo puts the order back with the range
    expect(wb.undo()).toBe(true);
    expect(column(wb.getSheet(), 0, 6)).toEqual(['Name', 'd', 'b', 'c', 'a', 'e']);
    expect(wb.getSheet().getAutoFilter()?.range).toEqual(R(0, 0, 5, 1));
  });
});

describe('deleting and inserting rows and columns', () => {
  it('deleting a row that is a corner of the filter range drops autoFilter and sortRegion; a row between does not', () => {
    for (const [corner, dropped] of [[0, true], [5, true], [2, false], [3, false]] as const) {
      const { sheet } = build();
      sheet.setAutoFilter(R(0, 0, 5, 1));
      sheet.setSortRegion(R(0, 0, 5, 1));
      sheet.deleteRows(corner, 1);
      expect(sheet.getAutoFilter() === undefined).toBe(dropped);
      expect(sheet.getSortRegion() === undefined).toBe(dropped);
      expect(sheet.config.autoFilter === undefined).toBe(dropped);
    }
  });

  it('the two regions are dropped on their own corners', () => {
    const { sheet } = build();
    sheet.setAutoFilter(R(0, 0, 5, 1));
    sheet.setSortRegion(R(1, 0, 4, 1));
    sheet.deleteRows(4, 1);
    expect(sheet.getAutoFilter()?.range).toEqual(R(0, 0, 4, 1));
    expect(sheet.getSortRegion()).toBeUndefined();
  });

  it('deleting a column that is a corner drops the ranges; one between does not, and the range shrinks', () => {
    for (const [col, dropped] of [[0, true], [3, true], [1, false], [2, false]] as const) {
      const { sheet } = build();
      sheet.setCellValue(0, 2, 'x');
      sheet.setCellValue(0, 3, 'y');
      sheet.setAutoFilter(R(0, 0, 5, 3));
      sheet.setSortRegion(R(1, 0, 5, 3));
      sheet.deleteCols(col, 1);
      expect(sheet.getAutoFilter() === undefined).toBe(dropped);
      expect(sheet.getSortRegion() === undefined).toBe(dropped);
      if (!dropped) expect(sheet.getAutoFilter()?.range).toEqual(R(0, 0, 5, 2));
    }
  });

  it('a corner deleted with others in one call drops the range, and rows outside it do not', () => {
    const { sheet } = build(['a', 'b', 'c', 'd', 'e', 'f', 'g']);
    sheet.setAutoFilter(R(1, 0, 4, 1));
    sheet.deleteRows(6, 2);
    expect(sheet.getAutoFilter()?.range).toEqual(R(1, 0, 4, 1));
    sheet.deleteRows(3, 2);
    expect(sheet.getAutoFilter()).toBeUndefined();
  });

  it('deleting a column also drops the filter of that column', () => {
    const { sheet } = build();
    const f: ColumnFilter = { column: 1, type: 'number', criteria: { type: 'greaterThan', value: 1 } };
    sheet.setFilter(1, f);
    sheet.deleteCols(1, 1);
    expect(sheet.getFilters().size).toBe(0);
  });

  it('inserting rows above shifts the range with the rows; rows inside the range grow it', () => {
    const { sheet } = build();
    sheet.setAutoFilter(R(1, 0, 4, 1));
    sheet.setSortRegion(R(2, 0, 4, 1));
    sheet.insertRows(0, 2);
    expect(sheet.getAutoFilter()?.range).toEqual(R(3, 0, 6, 1));
    expect(sheet.getSortRegion()).toEqual(R(4, 0, 6, 1));
    sheet.insertRows(5, 1);
    expect(sheet.getAutoFilter()?.range).toEqual(R(3, 0, 7, 1));
    sheet.insertRows(20, 1);
    expect(sheet.getAutoFilter()?.range).toEqual(R(3, 0, 7, 1));
  });

  it('inserting columns left of the range shifts it', () => {
    const { sheet } = build();
    sheet.setAutoFilter(R(0, 0, 5, 1));
    sheet.insertCols(0, 3);
    expect(sheet.getAutoFilter()?.range).toEqual(R(0, 3, 5, 4));
  });

  it('undo and redo restore the range (and the cells with it)', () => {
    const { wb, sheet } = build();
    sheet.setAutoFilter(R(0, 0, 5, 1));
    sheet.setSortRegion(R(1, 0, 5, 1));
    wb.recordHistory();
    sheet.deleteRows(5, 1);
    expect(wb.getSheet().getAutoFilter()).toBeUndefined();
    expect(wb.undo()).toBe(true);
    expect(wb.getSheet().getAutoFilter()?.range).toEqual(R(0, 0, 5, 1));
    expect(wb.getSheet().getSortRegion()).toEqual(R(1, 0, 5, 1));
    expect(wb.getSheet().getCell(5, 0)?.value).toBe('e');
    expect(wb.redo()).toBe(true);
    expect(wb.getSheet().getAutoFilter()).toBeUndefined();
    expect(wb.getSheet().getSortRegion()).toBeUndefined();
  });

  it('undo of setting a range takes it away, redo puts it back', () => {
    const { wb } = build();
    wb.recordHistory();
    wb.getSheet().setAutoFilter(R(0, 0, 5, 1), true);
    expect(wb.undo()).toBe(true);
    expect(wb.getSheet().getAutoFilter()).toBeUndefined();
    expect(wb.redo()).toBe(true);
    expect(wb.getSheet().getAutoFilter()).toEqual({ range: R(0, 0, 5, 1), incomplete: true });
  });
});

describe('sheet.setAutoFilter, getAutoFilter, setSortRegion', () => {
  it('sets, reads and clears; incomplete only as true', () => {
    const { sheet } = build();
    expect(sheet.getAutoFilter()).toBeUndefined();
    sheet.setAutoFilter(R(0, 0, 3, 1));
    expect(sheet.getAutoFilter()).toEqual({ range: R(0, 0, 3, 1) });
    sheet.setAutoFilter(R(0, 0, 3, 1), true);
    expect(sheet.getAutoFilter()).toEqual({ range: R(0, 0, 3, 1), incomplete: true });
    sheet.setAutoFilter(R(0, 0, 3, 1), false as never);
    expect(sheet.getAutoFilter()).toEqual({ range: R(0, 0, 3, 1) });
    sheet.setAutoFilter(undefined);
    expect(sheet.getAutoFilter()).toBeUndefined();
    sheet.setSortRegion(R(1, 0, 3, 1));
    expect(sheet.getSortRegion()).toEqual(R(1, 0, 3, 1));
    sheet.setSortRegion(undefined);
    expect(sheet.getSortRegion()).toBeUndefined();
  });

  it('notifies a structure change', () => {
    const { sheet } = build();
    let n = 0;
    sheet.__setStructureChangeListener(() => n++);
    sheet.setAutoFilter(R(0, 0, 3, 1));
    sheet.setSortRegion(R(1, 0, 3, 1));
    expect(n).toBe(2);
  });

  it('a range whose ids are not on the sheet reads as none', () => {
    const { sheet } = build();
    sheet.config.autoFilter = { startRowId: 'zz1', startColId: 'zz2', endRowId: 'zz3', endColId: 'zz4' };
    sheet.config.sortRegion = { startRowId: 'zz1', startColId: 'zz2', endRowId: 'zz3', endColId: 'zz4' };
    expect(sheet.getAutoFilter()).toBeUndefined();
    expect(sheet.getSortRegion()).toBeUndefined();
    expect(sheet.regionRanges()).toEqual({});
  });
});

describe('getData and setData', () => {
  const roundTrip = (wb: WorkbookImpl): WorkbookImpl => {
    const copy = new WorkbookImpl('c', 'C');
    copy.setData(JSON.parse(JSON.stringify(wb.getData())) as WorkbookData);
    return copy;
  };

  it('keeps the filter range, the sort range and the filters (with Sets) across a copy', () => {
    const { wb, sheet } = build();
    sheet.setAutoFilter(R(0, 0, 5, 1), true);
    sheet.setSortRegion(R(1, 0, 5, 1));
    const data = wb.getData();
    expect(data.sheets[0].config.autoFilter).toMatchObject({ incomplete: true });
    expect(data.sheets[0].config.sortRegion).toBeDefined();
    // (a copy of the data, so a change of it does not reach the workbook)
    (data.sheets[0].config.autoFilter as { startRowId: string }).startRowId = 'changed';
    expect(sheet.config.autoFilter?.startRowId).not.toBe('changed');

    const multi: ColumnFilter = { column: 0, type: 'text', criteria: { type: 'custom', values: new Set(['a', 5, '']) } };
    sheet.setFilter(0, multi);
    sheet.setFilter(1, { column: 1, type: 'number', criteria: { type: 'extra', spec: { kind: 'top10', top: true, percent: false, value: 3 } } });
    const direct = new WorkbookImpl('d', 'D');
    direct.setData(wb.getData());
    expect(direct.getSheet().getAutoFilter()).toEqual({ range: R(0, 0, 5, 1), incomplete: true });
    expect(direct.getSheet().getSortRegion()).toEqual(R(1, 0, 5, 1));
    expect(direct.getSheet().getFilters().get(0)).toEqual(multi);
    expect(direct.getSheet().getFilters().get(1)?.criteria).toEqual({ type: 'extra', spec: { kind: 'top10', top: true, percent: false, value: 3 } });
    // through JSON a Set is an empty object: it is dropped, not kept as a broken filter
    const viaJson = roundTrip(wb);
    expect(viaJson.getSheet().getFilters().has(0)).toBe(false);
    expect(viaJson.getSheet().getFilters().get(1)).toBeDefined();
    expect(viaJson.getSheet().getAutoFilter()?.range).toEqual(R(0, 0, 5, 1));
  });

  it('a workbook without them gets none', () => {
    const { wb } = build();
    const data = wb.getData();
    expect(data.sheets[0].config.autoFilter).toBeUndefined();
    expect(data.sheets[0].config.sortRegion).toBeUndefined();
    const copy = new WorkbookImpl('c', 'C');
    copy.setData(data);
    expect(copy.getSheet().config.autoFilter).toBeUndefined();
  });

  it('sanitizes hostile ranges: incomplete only true, sortRegion never carries incomplete, bad ids drop the range', () => {
    const { wb, sheet } = build();
    sheet.setAutoFilter(R(0, 0, 5, 1));
    const base = wb.getData();
    const ids = base.sheets[0].config.autoFilter as unknown as Record<string, string>;
    const load = (autoFilter: unknown, sortRegion: unknown) => {
      const data = JSON.parse(JSON.stringify(base)) as WorkbookData;
      data.sheets[0].config.autoFilter = autoFilter as never;
      data.sheets[0].config.sortRegion = sortRegion as never;
      const copy = new WorkbookImpl('c', 'C');
      copy.setData(data);
      return copy.getSheet();
    };
    const a = load({ ...ids, incomplete: 'yes', extra: { x: 1 } }, { ...ids, incomplete: true, extra: 1 });
    expect(a.config.autoFilter).toEqual(ids);
    expect(a.config.sortRegion).toEqual({ ...ids });
    expect(a.config.sortRegion).not.toHaveProperty('incomplete');
    const b = load({ ...ids, incomplete: true }, undefined);
    expect(b.config.autoFilter).toEqual({ ...ids, incomplete: true });
    for (const bad of [5, 'x', [], null, { ...ids, startRowId: 5 }, { ...ids, endColId: '__proto__' }, { ...ids, endRowId: '' }, { ...ids, startColId: 'c'.repeat(100) }]) {
      const s = load(bad, bad);
      expect(s.config.autoFilter).toBeUndefined();
      expect(s.config.sortRegion).toBeUndefined();
    }
  });

  it('sanitizes hostile filters on load: only valid ones come in, and as fresh objects', () => {
    const { wb, sheet } = build();
    sheet.setFilter(0, { column: 0, type: 'text', criteria: { type: 'equals', value: 'a' } });
    const base = JSON.parse(JSON.stringify(wb.getData())) as WorkbookData;
    const colId = sheet.getColId(0) as string;
    const bad = { column: 'x', type: 'weird', criteria: { type: '__proto__', value: 1 } };
    const hostile = { column: 1, type: 'text', criteria: { type: 'equals', value: 'ok', extra: { deep: 1 } }, junk: 1 };
    base.sheets[0].config.filters = [[colId, bad as never], ['otherCol', hostile as never]];
    const copy = new WorkbookImpl('c', 'C');
    copy.setData(base);
    const filters = copy.getSheet().config.filters as Map<string, ColumnFilter>;
    expect(filters.has(colId)).toBe(false);
    expect(filters.get('otherCol')).toEqual({ column: 1, type: 'text', criteria: { type: 'equals', value: 'ok' } });
  });

  it('sanitizes a hyperlink of a cell on load (an invalid one is dropped, the cell stays)', () => {
    const { wb, sheet } = build();
    const base = JSON.parse(JSON.stringify(wb.getData())) as WorkbookData;
    const cells = base.sheets[0].cells;
    const first = cells.find((c) => (c.cell as { value: unknown }).value === 'd');
    const second = cells.find((c) => (c.cell as { value: unknown }).value === 'b');
    const third = cells.find((c) => (c.cell as { value: unknown }).value === 'c');
    const fourth = cells.find((c) => (c.cell as { value: unknown }).value === 'a');
    (first!.cell as { hyperlink?: unknown }).hyperlink = 'javascript:alert(1)';
    (second!.cell as { hyperlink?: unknown }).hyperlink = { url: ' https://a.example ', tooltip: 'tip', evil: 1 };
    (third!.cell as { hyperlink?: unknown }).hyperlink = { location: 5 };
    (fourth!.cell as { hyperlink?: unknown }).hyperlink = { location: ' Sheet1!A1 ' };
    const copy = new WorkbookImpl('c', 'C');
    copy.setData(base);
    const s = copy.getSheet();
    expect(s.getCell(1, 0)?.value).toBe('d');
    expect(s.getCell(1, 0)).not.toHaveProperty('hyperlink');
    expect(s.getCell(2, 0)?.hyperlink).toEqual({ url: 'https://a.example', tooltip: 'tip' });
    expect(s.getCell(3, 0)).not.toHaveProperty('hyperlink');
    expect(s.getCell(4, 0)?.hyperlink).toEqual({ location: 'Sheet1!A1' });
    expect(sheet.getCell(1, 0)).not.toHaveProperty('hyperlink');
  });
});
