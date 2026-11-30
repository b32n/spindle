import { InMemoryProvider, __resetInMemoryRooms, type CollabIdentity } from '@b32nio/spindle-shared';
import { WorkbookImpl } from '../workbook';
import { MAX_SHEET_COLS, MAX_SHEET_ROWS } from '../formula-parser/types';
import {
  MAX_LINE_SIZE,
  MAX_SORT_KEYS,
  sanitizeCount,
  sanitizeFrozen,
  sanitizeSize,
  sanitizeSortOrder,
} from '../sheet-properties';
import { getSheetYTypes, getWorkbookYTypes, serializeYDocToData } from './y-schema';

// Counts, sizes and sort keys a collaborator (or a saved document) writes are data: a count is a whole number up to Excel's limits, a size is
// a positive finite number up to a cap, a sort key is a column and a direction. The canvas loops over rowCount on every render, so a count of
// 1e12 must never reach it.

const identity = (name: string): CollabIdentity => ({ userId: name, displayName: name, color: '#123456' });

const BAD_COUNTS: unknown[] = [1e12, Infinity, -Infinity, -1, 1.5, NaN, '5', null, undefined, {}, [], true, MAX_SHEET_ROWS + 1];
const BAD_SIZES: unknown[] = [0, -3, Infinity, -Infinity, NaN, '20', null, undefined, {}, [], true];

describe('sanitizers', () => {
  it('sanitizeCount keeps a whole number from 0 to the maximum', () => {
    expect(sanitizeCount(0, 10)).toBe(0);
    expect(sanitizeCount(10, 10)).toBe(10);
    for (const bad of [...BAD_COUNTS, 11]) expect(sanitizeCount(bad, 10)).toBeUndefined();
  });

  it('sanitizeFrozen stays below the sheet count and drops zero', () => {
    expect(sanitizeFrozen(3, 100)).toBe(3);
    expect(sanitizeFrozen(500, 100)).toBe(99);
    expect(sanitizeFrozen(5, 1)).toBeUndefined();
    expect(sanitizeFrozen(0, 100)).toBeUndefined();
    for (const bad of BAD_COUNTS.filter((v) => v !== 1e12 && v !== MAX_SHEET_ROWS + 1)) expect(sanitizeFrozen(bad, 100)).toBeUndefined();
    expect(sanitizeFrozen(1e12, 100)).toBe(99);
  });

  it('sanitizeSize keeps a positive finite number and cuts it to the cap', () => {
    expect(sanitizeSize(20)).toBe(20);
    expect(sanitizeSize(0.5)).toBe(0.5);
    expect(sanitizeSize(1e12)).toBe(MAX_LINE_SIZE);
    for (const bad of BAD_SIZES) expect(sanitizeSize(bad)).toBeUndefined();
  });

  it('sanitizeSortOrder keeps valid keys as fresh objects, drops the rest and bounds the length', () => {
    const good = { column: 2, direction: 'desc', extra: 1 };
    const out = sanitizeSortOrder([good, { column: -1, direction: 'asc' }, { column: 1.5, direction: 'asc' }, { column: 0, direction: 'up' }, { column: 0 }, { column: 0, direction: 5 }, null, 7, 'x', { column: MAX_SHEET_COLS, direction: 'asc' }, { column: 0, direction: 'asc' }]);
    expect(out).toEqual([{ column: 2, direction: 'desc' }, { column: 0, direction: 'asc' }]);
    expect(out![0]).not.toBe(good);
    for (const bad of [undefined, null, 'asc', 5, {}, { length: 3, 0: { column: 0, direction: 'asc' } }, [], [null], [{ column: NaN, direction: 'asc' }]]) expect(sanitizeSortOrder(bad)).toBeUndefined();
    const many = Array.from({ length: 100_000 }, (_, i) => ({ column: i % 10, direction: 'asc' }));
    expect(sanitizeSortOrder(many)).toHaveLength(MAX_SORT_KEYS);
  });
});

const hostileData = (rowCount: unknown, colCount: unknown, frozen: unknown) => {
  const wb = new WorkbookImpl('w', 'W');
  const data = wb.getData();
  const sheet = data.sheets[0];
  (sheet as { rowCount: unknown }).rowCount = rowCount;
  (sheet as { colCount: unknown }).colCount = colCount;
  sheet.config.frozenRows = frozen as number;
  sheet.config.frozenCols = frozen as number;
  return data;
};

describe('setData with hostile counts and sizes', () => {
  it.each(BAD_COUNTS.map((v) => [String(v), v] as const))('rowCount/colCount/frozen %s load as the defaults (or the limit)', (_, v) => {
    const wb = new WorkbookImpl('x', 'X');
    wb.setData(hostileData(v, v, v));
    const sheet = wb.getSheet(undefined);
    expect(sheet.rowCount).toBe(1000);
    expect(sheet.colCount).toBe(100);
    // (a whole number too big for the sheet is cut below the sheet's count; anything else is no freeze)
    expect(sheet.getFrozenRows()).toBe(v === 1e12 || v === MAX_SHEET_ROWS + 1 ? 999 : 0);
    expect(sheet.getFrozenCols()).toBe(v === 1e12 || v === MAX_SHEET_ROWS + 1 ? 99 : 0);
  });

  it('keeps counts at the sheet limits and cuts the frozen counts below the sheet counts', () => {
    const wb = new WorkbookImpl('x', 'X');
    wb.setData(hostileData(MAX_SHEET_ROWS, MAX_SHEET_COLS, 1e12));
    const sheet = wb.getSheet(undefined);
    expect([sheet.rowCount, sheet.colCount]).toEqual([MAX_SHEET_ROWS, MAX_SHEET_COLS]);
    expect([sheet.getFrozenRows(), sheet.getFrozenCols()]).toEqual([MAX_SHEET_ROWS - 1, MAX_SHEET_COLS - 1]);
    wb.setData(hostileData(10, 5, 9));
    expect([wb.getSheet(undefined).getFrozenRows(), wb.getSheet(undefined).getFrozenCols()]).toEqual([9, 4]);
    wb.setData(hostileData(10, 5, 3));
    expect([wb.getSheet(undefined).getFrozenRows(), wb.getSheet(undefined).getFrozenCols()]).toEqual([3, 3]);
  });

  it('cuts huge or invalid default sizes, row heights and column widths, and a bad sort order', () => {
    const wb = new WorkbookImpl('x', 'X');
    const data = wb.getData();
    data.defaultRowHeight = 1e12;
    data.defaultColWidth = NaN;
    const sheet = data.sheets[0];
    sheet.config.defaultRowHeight = -5;
    sheet.config.defaultColWidth = Infinity;
    const rid = sheet.rowOrder![0]?.[1] ?? 'r1';
    const cid = sheet.colOrder![0]?.[1] ?? 'c1';
    sheet.config.rowHeights = [[rid, 1e12], ['bad', NaN as number]];
    sheet.config.colWidths = [[cid, '9' as unknown as number]];
    sheet.config.sortOrder = [{ column: 1e12, direction: 'asc' }] as never;
    wb.setData(data);
    expect(wb.defaultRowHeight).toBe(MAX_LINE_SIZE);
    expect(wb.defaultColWidth).toBe(100);
    const s = wb.getSheet(undefined);
    expect(s.config.defaultRowHeight).toBeUndefined();
    expect(s.config.defaultColWidth).toBeUndefined();
    expect([...s.config.rowHeights!.values()]).toEqual([MAX_LINE_SIZE]);
    expect(s.config.colWidths!.size).toBe(0);
    expect(s.config.sortOrder).toBeUndefined();
    data.defaultRowHeight = -1;
    data.defaultColWidth = 1e12;
    wb.setData(data);
    expect([wb.defaultRowHeight, wb.defaultColWidth]).toEqual([20, MAX_LINE_SIZE]);
  });

  it('a huge count never reaches the editor: a layout loop over rowCount stays finite', () => {
    const wb = new WorkbookImpl('x', 'X');
    wb.setData(hostileData(1e12, 1e12, 1e12));
    const sheet = wb.getSheet(undefined);
    let n = 0;
    for (let r = 0; r < sheet.rowCount; r++) n++;
    expect(n).toBe(1000);
  });
});

describe('a collaborator writing hostile counts into a live room', () => {
  afterEach(() => __resetInMemoryRooms());

  it('serializeYDocToData reads them as data, and a second peer holds the clamped values', async () => {
    const a = new WorkbookImpl('room', 'WB');
    const sheetId = a.getSheet(undefined).id;
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'hostile-counts' });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'hostile-counts' });

    const meta = getSheetYTypes(getWorkbookYTypes(ha.ydoc).sheets.get(sheetId)!).meta;
    const write = (rowCount: unknown, colCount: unknown, frozen: unknown, size: unknown, sort: unknown) => {
      ha.ydoc.transact(() => {
        meta.set('rowCount', rowCount);
        meta.set('colCount', colCount);
        meta.set('frozenRows', frozen);
        meta.set('frozenCols', frozen);
        meta.set('defaultRowHeight', size);
        meta.set('defaultColWidth', size);
        meta.set('sortOrder', sort);
      });
    };
    for (const v of [1e12, -1, 1.5, NaN, Infinity, '9', null, {}, [7]]) {
      write(v, v, v, v, v);
      const read = serializeYDocToData(hb.ydoc).sheets[0];
      expect(read.rowCount).toBe(1000);
      expect(read.colCount).toBe(100);
      expect(read.config.frozenRows).toBe(v === 1e12 ? 999 : undefined);
      expect(read.config.frozenCols).toBe(v === 1e12 ? 99 : undefined);
      expect(read.config.sortOrder).toBeUndefined();
      const sheet = b.getSheet(sheetId);
      let n = 0;
      for (let r = 0; r < sheet.rowCount; r++) n++;
      expect(n).toBeLessThanOrEqual(MAX_SHEET_ROWS);
    }
    // A size above the cap is cut to it on every peer that reads it.
    write(MAX_SHEET_ROWS, MAX_SHEET_COLS, 1e12, 1e12, [{ column: 0, direction: 'asc' }, { column: 1e12, direction: 'x' }]);
    const read = serializeYDocToData(hb.ydoc).sheets[0];
    expect([read.rowCount, read.colCount]).toEqual([MAX_SHEET_ROWS, MAX_SHEET_COLS]);
    expect([read.config.frozenRows, read.config.frozenCols]).toEqual([MAX_SHEET_ROWS - 1, MAX_SHEET_COLS - 1]);
    expect(read.config.defaultRowHeight).toBe(MAX_LINE_SIZE);
    expect(read.config.sortOrder).toEqual([{ column: 0, direction: 'asc' }]);
    expect(b.getSheet(sheetId).rowCount).toBe(MAX_SHEET_ROWS);

    // Hostile row heights and column widths written by a peer are dropped or cut.
    const types = getSheetYTypes(getWorkbookYTypes(ha.ydoc).sheets.get(sheetId)!);
    ha.ydoc.transact(() => {
      types.rowHeights.set('r-big', 1e12);
      types.rowHeights.set('r-nan', NaN);
      types.colWidths.set('c-str', '5' as unknown as number);
      types.colWidths.set('c-ok', 80);
    });
    const after = serializeYDocToData(hb.ydoc).sheets[0].config;
    expect(after.rowHeights).toEqual([['r-big', MAX_LINE_SIZE]]);
    expect(after.colWidths).toEqual([['c-ok', 80]]);
    ha.detach();
    hb.detach();
  });
});

describe('setRowHeight and setColWidth apply the reader\'s bounds', () => {
  afterEach(() => __resetInMemoryRooms());

  it('keeps a size within (0, MAX_LINE_SIZE] and ignores NaN, zero, negative, infinite and non-numbers', () => {
    const wb = new WorkbookImpl('x', 'X');
    const s = wb.getSheet(undefined);
    s.setRowHeight(3, 12_800);
    s.setColWidth(3, 12_800);
    expect([s.getRowHeight(3), s.getColWidth(3)]).toEqual([MAX_LINE_SIZE, MAX_LINE_SIZE]);
    s.setRowHeight(3, 33);
    s.setColWidth(3, 44.5);
    expect([s.getRowHeight(3), s.getColWidth(3)]).toEqual([33, 44.5]);
    for (const bad of [NaN, -5, 0, Infinity, -Infinity, '9' as unknown as number, undefined as unknown as number]) {
      s.setRowHeight(3, bad);
      s.setColWidth(3, bad);
      expect([s.getRowHeight(3), s.getColWidth(3)]).toEqual([33, 44.5]);
    }
    // nothing was created for a row that only ever got bad values
    s.setRowHeight(9, NaN);
    s.setColWidth(9, -1);
    expect([s.getRowHeight(9), s.getColWidth(9)]).toEqual([20, 100]);
  });

  it('a value outside the bounds does not announce a change', () => {
    const wb = new WorkbookImpl('x', 'X');
    const s = wb.getSheet(undefined);
    const spy = jest.spyOn(s as never as { notifyStructureChange(): void }, 'notifyStructureChange');
    s.setRowHeight(0, NaN);
    s.setColWidth(0, -1);
    expect(spy).not.toHaveBeenCalled();
    s.setRowHeight(0, 30);
    expect(spy).toHaveBeenCalledTimes(1);
  });

  it('two peers see the same size the local model keeps, and a reload keeps it too', async () => {
    const a = new WorkbookImpl('room', 'WB');
    const sheetId = a.getSheet(undefined).id;
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'size-setters' });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'size-setters' });
    const sa = a.getSheet(sheetId);
    sa.setRowHeight(2, 12_800);
    sa.setColWidth(2, 12_800);
    sa.setRowHeight(4, NaN);
    sa.setColWidth(4, -7);
    const sb = b.getSheet(sheetId);
    expect([sa.getRowHeight(2), sa.getColWidth(2)]).toEqual([MAX_LINE_SIZE, MAX_LINE_SIZE]);
    expect([sb.getRowHeight(2), sb.getColWidth(2)]).toEqual([sa.getRowHeight(2), sa.getColWidth(2)]);
    expect([sb.getRowHeight(4), sb.getColWidth(4)]).toEqual([sa.getRowHeight(4), sa.getColWidth(4)]);
    // a reload of the saved data gives the same
    const reloaded = new WorkbookImpl('c', 'C');
    reloaded.setData(a.getData());
    const sc = reloaded.getSheet(sheetId);
    expect([sc.getRowHeight(2), sc.getColWidth(2)]).toEqual([MAX_LINE_SIZE, MAX_LINE_SIZE]);
    ha.detach();
    hb.detach();
  });
});
