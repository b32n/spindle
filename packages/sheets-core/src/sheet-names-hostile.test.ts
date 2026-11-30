import { InMemoryProvider, __resetInMemoryRooms, type CollabIdentity } from '@b32nio/spindle-shared';
import { WorkbookImpl } from './workbook';
import { getSheetYTypes, getWorkbookYTypes } from './collab/y-schema';
import type { WorkbookData } from './types';

// A peer (or a saved document) can hold anything in a sheet's name and other fields: a name that is not a string must not make a
// client throw (a thrown reload aborts the load on every peer), and the other fields a peer writes are checked before use.

const identity = (name: string): CollabIdentity => ({ userId: name, displayName: name, color: '#123456' });
afterEach(() => __resetInMemoryRooms());

const HOSTILE: Array<[string, unknown]> = [
  ['a number', 5],
  ['null', null],
  ['undefined', undefined],
  ['an object', {}],
  ['an array', ['a']],
  ['a boolean', true],
  ['a nested array', [['x']]],
];

describe('setData with a sheet name that is not a string', () => {
  it.each(HOSTILE)('%s becomes the default name and is made unique like any other', (_label, hostile) => {
    const wb = new WorkbookImpl('w', 'W');
    const data = JSON.parse(JSON.stringify(wb.getData())) as WorkbookData;
    const copy = (id: string, name: unknown) => ({ ...data.sheets[0], id, name: name as string });
    data.sheets = [copy('a', hostile), copy('b', hostile), copy('c', 'sheet')];
    expect(() => wb.setData(data)).not.toThrow();
    expect(wb.getSheetNames()).toEqual(['Sheet', 'Sheet (2)', 'sheet (3)']);
  });
});

describe('a live peer writing a sheet name that is not a string', () => {
  it.each(HOSTILE.filter(([, v]) => v !== undefined))('%s does not throw on the other peer, and a late joiner reads the same', async (_label, hostile) => {
    const a = new WorkbookImpl('A', 'A');
    const b = new WorkbookImpl('B', 'B');
    await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: `hostile-${_label}` });
    const handleB = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: `hostile-${_label}` });
    a.addSheet('Data');
    const sheetId = a.getSheetIdByName('Data') as string;
    const ySheet = getWorkbookYTypes(handleB.ydoc).sheets.get(sheetId);
    expect(ySheet).toBeDefined();
    expect(() => getSheetYTypes(ySheet as never).meta.set('name', hostile)).not.toThrow();
    // (the writer's own model is what it typed: only the peers that receive the write reload)
    expect(a.getSheetNames()).toEqual(['Sheet1', '']);
    // a late joiner reads the same
    const c = new WorkbookImpl('C', 'C');
    await c.attachCollab(new InMemoryProvider(), identity('C'), { roomId: `hostile-${_label}` });
    expect(c.getSheetNames()).toEqual(a.getSheetNames());
  });

  it('the other fields of a sheet a peer wrote (id, counts, sizes, frozen panes) are checked too', async () => {
    const a = new WorkbookImpl('A', 'A');
    const b = new WorkbookImpl('B', 'B');
    await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'hostile-fields' });
    const handleB = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'hostile-fields' });
    const ySheet = getWorkbookYTypes(handleB.ydoc).sheets.get(a.getSheetIdByName('Sheet1') as string);
    const meta = getSheetYTypes(ySheet as never).meta;
    handleB.ydoc.transact(() => {
      meta.set('rowCount', 'many');
      meta.set('colCount', -4);
      meta.set('frozenRows', {});
      meta.set('frozenCols', 1.5);
      meta.set('defaultRowHeight', NaN);
      meta.set('defaultColWidth', 'wide');
    });
    const sheet = a.getSheet(a.getSheetIdByName('Sheet1'));
    expect(sheet.rowCount).toBe(1000);
    expect(sheet.colCount).toBe(100);
    expect(sheet.config.frozenRows).toBeUndefined();
    expect(sheet.config.frozenCols).toBeUndefined();
    expect(sheet.config.defaultRowHeight).toBeUndefined();
    expect(sheet.config.defaultColWidth).toBeUndefined();
    // workbook-level values too
    const workbookMeta = getWorkbookYTypes(handleB.ydoc).meta;
    handleB.ydoc.transact(() => {
      workbookMeta.set('id', 7);
      workbookMeta.set('name', null);
      workbookMeta.set('defaultRowHeight', 'tall');
      workbookMeta.set('defaultColWidth', -1);
    });
    expect(a.getSheetNames()).toEqual(['Sheet1']);
    expect(typeof a.getData().id).toBe('string');
  });
});
