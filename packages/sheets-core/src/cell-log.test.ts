import { BLOCKED_MAP_THRESHOLD } from '@b32nio/spindle-shared';
import { CELL_LOG_SIZE, CellMap } from './sheet';
import type { SheetImpl } from './sheet';
import { WorkbookImpl } from './workbook';

// The log of the cells that changed (S17, WP5): what is computed from the cells of a region asks which cells changed since it was made, so an edit elsewhere does not make it again. Bounded (the last `CELL_LOG_SIZE` changes), and
// it says it cannot tell (`undefined`) when the log no longer reaches back.

const cell = { value: 1 };

describe('CellMap.changedSince', () => {
  it('lists the keys that were set or deleted since a version, oldest first, a key as often as it changed, and nothing for the version it is at', () => {
    const map = new CellMap();
    const start = map.version;
    expect(map.changedSince(start)).toEqual([]);
    map.set('a:b', cell);
    map.set('c:d', cell);
    map.set('a:b', cell);
    map.delete('c:d');
    expect(map.changedSince(start)).toEqual(['a:b', 'c:d', 'a:b', 'c:d']);
    expect(map.changedSince(start + 3)).toEqual(['c:d']);
    expect(map.changedSince(map.version)).toEqual([]);
  });

  it('cannot tell for a version from the future, for one older than the log reaches, or after a clear (all the cells changed)', () => {
    const map = new CellMap();
    const start = map.version;
    expect(map.changedSince(start + 1)).toBeUndefined();
    for (let i = 0; i < CELL_LOG_SIZE; i++) map.set(`k${i}:c`, cell);
    expect(map.changedSince(start)?.length).toBe(CELL_LOG_SIZE);
    // (the log is cut in blocks: it keeps at least `CELL_LOG_SIZE` of the last changes and never more than twice that)
    for (let i = 0; i < 3 * CELL_LOG_SIZE; i++) map.set(`n${i}:c`, cell);
    expect(map.changedSince(start)).toBeUndefined();
    const recent = map.changedSince(map.version - CELL_LOG_SIZE);
    expect(recent?.length).toBe(CELL_LOG_SIZE);
    expect(recent?.[CELL_LOG_SIZE - 1]).toBe(`n${3 * CELL_LOG_SIZE - 1}:c`);
    const before = map.version;
    map.clear();
    expect(map.changedSince(before)).toBeUndefined();
    map.set('x:y', cell);
    expect(map.changedSince(before)).toBeUndefined();
    expect(map.changedSince(map.version - 1)).toEqual(['x:y']);
  });
});

describe('the sheet’s log of changed cells', () => {
  const book = (): { wb: WorkbookImpl; sheet: SheetImpl } => {
    const wb = new WorkbookImpl('w', 'W');
    return { wb, sheet: wb.getSheet() as SheetImpl };
  };

  it('gives the rows and columns of the cells that changed since a version of the cells, and cannot tell when the log does not reach back', () => {
    const { wb, sheet } = book();
    wb.setCellValue(undefined, 0, 0, 1);
    const at = sheet.getCellsVersion();
    wb.setCellValue(undefined, 3, 2, 'x');
    wb.setCellValue(undefined, 5, 1, 7);
    expect(sheet.getCellChangesSince(at)).toEqual([[3, 2], [5, 1]]);
    expect(sheet.getCellChangesSince(sheet.getCellsVersion())).toEqual([]);
    for (let i = 0; i < 4 * CELL_LOG_SIZE; i++) wb.setCellValue(undefined, i % 50, 0, i);
    expect(sheet.getCellChangesSince(at)).toBeUndefined();
  });

  it('leaves out a cell whose row is gone (it is no cell of the sheet), and the version moves with every change of the store', () => {
    const { wb, sheet } = book();
    wb.setCellValue(undefined, 4, 0, 1);
    wb.setCellValue(undefined, 5, 0, 2);
    const at = sheet.getCellsVersion();
    wb.setCellValue(undefined, 4, 0, 3);
    wb.setCellValue(undefined, 5, 0, 4);
    sheet.deleteRows(4, 1);
    // (the deleted row's cell went with it, its change is not a change of a cell of the sheet; the other one is at row 4 now)
    expect(sheet.getCellChangesSince(at)).toEqual([[4, 0]]);
    expect(sheet.getCellsVersion()).toBeGreaterThan(at);
  });
});

describe('CellMap past the size where it keeps its cells in blocks (L10b)', () => {
  it('keeps what a Map and a CellMap promise: its order, its flags, its log, and the cells of a sheet read and written through the sheet', () => {
    const map = new CellMap();
    const plain = new Map<string, { value: number; formula?: string }>();
    const start = map.version;
    for (let i = 0; i < BLOCKED_MAP_THRESHOLD + 100; i++) {
      const value = i % 5000 === 0 ? { value: i, formula: '=1' } : { value: i };
      map.set(`r${i}:c${i % 9}`, value);
      plain.set(`r${i}:c${i % 9}`, value);
    }
    expect(map).toBeInstanceOf(Map);
    expect(map.maybeFormulas).toBe(true);
    expect(map.size).toBe(plain.size);
    expect([...map]).toEqual([...plain]);
    expect(map.changedSince(start)).toBeUndefined();
    const before = map.version;
    map.set('r9:c0', { value: -1 });
    plain.set('r9:c0', { value: -1 });
    expect(map.changedSince(before)).toEqual(['r9:c0']);
    map.delete('r7:c7');
    plain.delete('r7:c7');
    expect(map.get('r7:c7')).toBeUndefined();
    expect(map.size).toBe(plain.size);
    map.clear();
    expect(map.size).toBe(0);
    expect(map.changedSince(before)).toBeUndefined();

    const workbook = new WorkbookImpl('w', 'W');
    const sheet = workbook.getSheet();
    const n = BLOCKED_MAP_THRESHOLD + 50;
    for (let row = 0; row < n; row++) sheet.setCell(row, row % 3, { value: row });
    expect(sheet.cells.size).toBe(n);
    expect(sheet.getCell(n - 1, (n - 1) % 3)?.value).toBe(n - 1);
    sheet.deleteCell(10, 1);
    expect(sheet.getCell(10, 1)).toBeUndefined();
    expect([...sheet.entries()].length).toBe(n - 1);
  });
});
