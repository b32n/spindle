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
