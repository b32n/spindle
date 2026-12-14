import * as Y from 'yjs';
import { InMemoryProvider, __resetInMemoryRooms, type CollabIdentity } from '@b32nio/spindle-shared';
import { WorkbookImpl } from '../workbook';
import { sanitizeSortExtra, sanitizeSpec } from '../filters';
import { filtersOut } from '../export/xlsx-filters';
import type { ColumnFilter, Range, SortExtra } from '../types';
import { COLLAB_SCHEMA_VERSION, CollabSchemaVersionError, assertSchemaVersion, getSheetYTypes, getWorkbookYTypes, hydrateYDocFromData, readSchemaVersion, serializeYDocToData } from './y-schema';

// Schema 11: the sort a file recorded that the editor cannot apply (by colour, icon or a custom list) is the flat key `sortExtra` of a sheet's meta map, over the range of
// `sortRegion`, and the spec of an extra colour filter may carry `color`. A sort run in the editor replaces the extra.

const identity = (name: string): CollabIdentity => ({ userId: name, displayName: name, color: '#123456' });
const R = (startRow: number, startCol: number, endRow: number, endCol: number): Range => ({ startRow, startCol, endRow, endCol });
const sheetTypes = (ydoc: Y.Doc, sheetId: string) => getSheetYTypes(getWorkbookYTypes(ydoc).sheets.get(sheetId) as Y.Map<unknown>);

const EXTRA: SortExtra = {
  caseSensitive: true,
  conditions: [{ column: 0, sortBy: 'cellColor', color: '#ff0000' }, { column: 1, descending: true, sortBy: 'icon', iconSet: '3Arrows', iconId: 2 }, { column: 1, customList: 'Low,Medium,High' }],
};

function seeded(): { wb: WorkbookImpl; s1: string } {
  const wb = new WorkbookImpl('room', 'WB');
  const s1 = wb.getSheet().id;
  for (let r = 0; r < 6; r++) {
    wb.setCellValue(s1, r, 0, r === 0 ? 'H' : `v${r}`);
    wb.setCellValue(s1, r, 1, r);
  }
  return { wb, s1 };
}

describe('sanitizeSortExtra', () => {
  it('keeps the fields of each kind of condition and nothing else, as fresh objects', () => {
    const given = { caseSensitive: true, evil: 1, conditions: [{ column: 2, descending: true, sortBy: 'fontColor', color: '#00AA11', iconSet: '3Arrows', iconId: 1, customList: 'a,b', extra: 1 }] };
    const out = sanitizeSortExtra(given) as SortExtra;
    expect(out).toEqual({ caseSensitive: true, conditions: [{ column: 2, descending: true, sortBy: 'fontColor', color: '#00AA11', customList: 'a,b' }] });
    expect(out.conditions[0]).not.toBe(given.conditions[0]);
    expect(sanitizeSortExtra({ conditions: [{ column: 0, sortBy: 'icon', iconSet: 'NoIcons', iconId: 0 }, { column: 1, sortBy: 'cellColor', color: '#abcdef' }] })).toEqual({
      conditions: [{ column: 0, sortBy: 'icon', iconSet: 'NoIcons', iconId: 0 }, { column: 1, sortBy: 'cellColor', color: '#abcdef' }],
    });
    expect(sanitizeSortExtra(EXTRA)).toEqual(EXTRA);
  });

  it.each([
    ['a colour that is not #rrggbb', { column: 0, sortBy: 'cellColor', color: 'red' }, { column: 0, sortBy: 'cellColor' }],
    ['a colour of another kind of sort', { column: 0, sortBy: 'icon', color: '#ff0000' }, { column: 0, sortBy: 'icon' }],
    ['an icon set that is not one', { column: 0, sortBy: 'icon', iconSet: 'x', iconId: 1 }, { column: 0, sortBy: 'icon' }],
    ['an icon id that is not an unsigned integer', { column: 0, sortBy: 'icon', iconSet: '3Arrows', iconId: -1 }, { column: 0, sortBy: 'icon' }],
    ['an icon id that is a fraction', { column: 0, sortBy: 'icon', iconSet: '3Arrows', iconId: 0.5 }, { column: 0, sortBy: 'icon' }],
    ['an icon set of a sort by colour', { column: 0, sortBy: 'cellColor', iconSet: '3Arrows', iconId: 1 }, { column: 0, sortBy: 'cellColor' }],
    ['a sortBy that is not a kind', { column: 0, sortBy: 'value' }, { column: 0 }],
    ['a custom list over 255 characters', { column: 0, customList: 'x'.repeat(256) }, { column: 0 }],
    ['an empty custom list', { column: 0, customList: '' }, { column: 0 }],
    ['a custom list that is not text', { column: 0, customList: true }, { column: 0 }],
    ['a descending that is not true', { column: 0, descending: 1 }, { column: 0 }],
  ])('drops %s from a condition', (_why, condition, expected) => {
    expect(sanitizeSortExtra({ conditions: [condition] })).toEqual({ conditions: [expected] });
  });

  it('keeps an icon id up to 4,294,967,295 (an unsigned int) and drops the next', () => {
    const at = (iconId: number) => sanitizeSortExtra({ conditions: [{ column: 0, sortBy: 'icon', iconSet: '3Arrows', iconId }] });
    expect(at(4_294_967_295)).toEqual({ conditions: [{ column: 0, sortBy: 'icon', iconSet: '3Arrows', iconId: 4_294_967_295 }] });
    expect(at(4_294_967_296)).toEqual({ conditions: [{ column: 0, sortBy: 'icon' }] });
  });

  it('drops the conditions with no valid column, keeps at most 64, and is nothing without a condition', () => {
    expect(sanitizeSortExtra({ conditions: [{ column: -1 }, { column: 1.5 }, { column: '1' }, { column: 16_384 }, null, 'x', [], { column: 3 }] })).toEqual({ conditions: [{ column: 3 }] });
    const many = sanitizeSortExtra({ conditions: Array.from({ length: 100 }, (_, i) => ({ column: i })) }) as SortExtra;
    expect(many.conditions).toHaveLength(64);
    expect(many.conditions[63].column).toBe(63);
    for (const bad of [undefined, null, 'x', 7, [], {}, { conditions: 'x' }, { conditions: [] }, { conditions: [null] }, { conditions: [{ column: -1 }] }]) expect(sanitizeSortExtra(bad)).toBeUndefined();
  });

  it('does not take caseSensitive that is not true, or a hostile key', () => {
    expect(sanitizeSortExtra({ caseSensitive: 'yes', conditions: [{ column: 0 }] })).toEqual({ conditions: [{ column: 0 }] });
    const hostile = JSON.parse('{"__proto__":{"polluted":true},"conditions":[{"column":0,"__proto__":{"polluted":true},"constructor":{"x":1}}]}');
    expect(sanitizeSortExtra(hostile)).toEqual({ conditions: [{ column: 0 }] });
    expect(({} as Record<string, unknown>).polluted).toBeUndefined();
  });
});

describe('sanitizeSpec: the colour of a colour filter', () => {
  it('keeps a colour that is #rrggbb, and no other', () => {
    expect(sanitizeSpec({ kind: 'color', cellColor: true, color: '#FF0000' })).toEqual({ kind: 'color', cellColor: true, color: '#FF0000' });
    expect(sanitizeSpec({ kind: 'color', cellColor: false, color: '#00aa11' })).toEqual({ kind: 'color', cellColor: false, color: '#00aa11' });
    for (const color of [undefined, null, 'red', '#fff', '#ff00zz', 'ff0000', 7, '#ff0000;']) expect(sanitizeSpec({ kind: 'color', cellColor: true, color })).toEqual({ kind: 'color', cellColor: true });
  });
});

describe('Sheet: the sort the editor does not run', () => {
  it('is kept with its region, and a sort run in the editor, or cleared, replaces it', () => {
    const { wb, s1 } = seeded();
    const sheet = wb.getSheet(s1);
    expect(sheet.getSortExtra()).toBeUndefined();
    sheet.setSortRegion(R(1, 0, 5, 1));
    sheet.setSortExtra(EXTRA);
    expect(sheet.getSortExtra()).toEqual(EXTRA);
    sheet.setSortOrder([{ column: 0, direction: 'asc' }]);
    expect(sheet.getSortExtra()).toBeUndefined();
    sheet.setSortRegion(R(1, 0, 5, 1));
    sheet.setSortExtra(EXTRA);
    sheet.clearSort();
    expect(sheet.getSortExtra()).toBeUndefined();
    expect(sheet.getSortRegion()).toBeUndefined();
  });

  it('tells the sheet that it changed when it is set, and the export hands out copies of it', () => {
    const { wb, s1 } = seeded();
    const sheet = wb.getSheet(s1);
    const changes: boolean[] = [];
    (sheet as unknown as { structureChangeListener: (f: boolean) => void }).structureChangeListener = (f) => changes.push(f);
    sheet.setSortRegion(R(1, 0, 5, 1));
    const before = changes.length;
    sheet.setSortExtra(EXTRA);
    expect(changes.length).toBe(before + 1);
    const expected = JSON.parse(JSON.stringify(EXTRA)) as SortExtra;
    const out = filtersOut(sheet).sortState;
    expect(out).toEqual({ range: R(1, 0, 5, 1), caseSensitive: true, conditions: expected.conditions });
    (out?.conditions[0] as { column: number }).column = 9;
    expect(sheet.getSortExtra()).toEqual(expected);
  });

  it('goes with its region when a corner row or column of the region is deleted, and stays when another one is', () => {
    const { wb, s1 } = seeded();
    const sheet = wb.getSheet(s1);
    sheet.setSortRegion(R(1, 0, 4, 1));
    sheet.setSortExtra(EXTRA);
    sheet.deleteRows(5, 1);
    expect(sheet.getSortExtra()).toEqual(EXTRA);
    sheet.deleteRows(4, 1);
    expect(sheet.getSortRegion()).toBeUndefined();
    expect(sheet.getSortExtra()).toBeUndefined();
  });

  it('is in the data of the workbook and comes back through setData as a rebuilt copy; one with no region is dropped', () => {
    const { wb, s1 } = seeded();
    const sheet = wb.getSheet(s1);
    sheet.setSortRegion(R(1, 0, 5, 1));
    sheet.setSortExtra(EXTRA);
    const data = wb.getData();
    const config = data.sheets[0].config as { sortExtra?: SortExtra; sortRegion?: unknown };
    expect(config.sortExtra).toEqual(EXTRA);
    expect(config.sortExtra).not.toBe(EXTRA);
    const copy = new WorkbookImpl('c', 'C');
    copy.setData(JSON.parse(JSON.stringify(data)));
    expect(copy.getSheet(copy.getData().sheets[0].id).getSortExtra()).toEqual(EXTRA);
    const hostile = JSON.parse(JSON.stringify(data));
    hostile.sheets[0].config.sortExtra = { conditions: [{ column: 0, sortBy: 'cellColor', color: 'javascript:1' }] };
    const other = new WorkbookImpl('d', 'D');
    other.setData(hostile);
    expect(other.getSheet(other.getData().sheets[0].id).getSortExtra()).toEqual({ conditions: [{ column: 0, sortBy: 'cellColor' }] });
    delete hostile.sheets[0].config.sortRegion;
    const noRegion = new WorkbookImpl('e', 'E');
    noRegion.setData(hostile);
    expect(noRegion.getSheet(noRegion.getData().sheets[0].id).getSortExtra()).toBeUndefined();
  });

  it('undo goes back over a sort run in the editor, with the extra the sheet had (and redo runs it again)', () => {
    const { wb, s1 } = seeded();
    wb.getSheet(s1).setSortRegion(R(1, 0, 5, 1));
    wb.getSheet(s1).setSortExtra(EXTRA);
    wb.setSortOrder([{ column: 1, direction: 'desc' }], s1);
    expect(wb.getSheet(s1).getSortExtra()).toBeUndefined();
    wb.undo();
    expect(wb.getSheet(s1).getSortExtra()).toEqual(EXTRA);
    expect(wb.getSheet(s1).getSortOrder()).toEqual([]);
    wb.redo();
    expect(wb.getSheet(s1).getSortExtra()).toBeUndefined();
    expect(wb.getSheet(s1).getSortOrder()).toEqual([{ column: 1, direction: 'desc' }]);
  });
});

describe('schema 11: the sort the editor does not run in the Y layout', () => {
  afterEach(() => __resetInMemoryRooms());

  it('is version 11; a hydrated room holds it as the flat key sortExtra with the region, and reads it back; a workbook without one has no key', () => {
    expect(COLLAB_SCHEMA_VERSION).toBe(11);
    const { wb, s1 } = seeded();
    const sheet = wb.getSheet(s1);
    const plain = new Y.Doc();
    hydrateYDocFromData(plain, wb.getData());
    expect(sheetTypes(plain, s1).meta.has('sortExtra')).toBe(false);
    expect(serializeYDocToData(plain).sheets[0].config.sortExtra).toBeUndefined();
    sheet.setSortRegion(R(1, 0, 5, 1));
    sheet.setSortExtra(EXTRA);
    const ydoc = new Y.Doc();
    hydrateYDocFromData(ydoc, wb.getData());
    expect(readSchemaVersion(ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    expect(sheetTypes(ydoc, s1).meta.get('sortExtra')).toEqual(EXTRA);
    expect(JSON.parse(JSON.stringify(sheetTypes(ydoc, s1).meta.get('sortExtra')))).toEqual(EXTRA);
    const back = serializeYDocToData(ydoc);
    expect(back.sheets[0].config.sortExtra).toEqual(EXTRA);
    const copy = new WorkbookImpl('c', 'C');
    copy.setData(back);
    expect(copy.getSheet(copy.getData().sheets[0].id).getSortExtra()).toEqual(EXTRA);
  });

  it('a room at version 10 is stamped with the first write of the sort, and a version 10 client is then refused', async () => {
    const { wb, s1 } = seeded();
    const handle = await wb.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'gate-sort' });
    handle.ydoc.getMap('meta').set('schemaVersion', 10);
    expect(() => assertSchemaVersion(handle.ydoc, 10)).not.toThrow();
    wb.getSheet(s1).setSortRegion(R(1, 0, 5, 1));
    wb.getSheet(s1).setSortExtra(EXTRA);
    expect(readSchemaVersion(handle.ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    expect(() => assertSchemaVersion(handle.ydoc, 10)).toThrow(CollabSchemaVersionError);
    handle.detach();
  });

  it('a peer reads the sort, and a sort run on either peer replaces it on both; the colour of an extra filter reaches the peer', async () => {
    const { wb: a, s1 } = seeded();
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'peers-sort' });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'peers-sort' });
    const sheetA = a.getSheet(s1);
    sheetA.setSortRegion(R(1, 0, 5, 1));
    sheetA.setSortExtra(EXTRA);
    const colour: ColumnFilter = { column: 1, type: 'text', criteria: { type: 'extra', spec: { kind: 'color', cellColor: false, color: '#112233' } } };
    a.setFilter(1, colour, s1);
    expect(b.getSheet(s1).getSortExtra()).toEqual(EXTRA);
    expect(b.getSheet(s1).getSortRegion()).toEqual(R(1, 0, 5, 1));
    expect(b.getFilters(s1).get(1)).toEqual(colour);
    b.getSheet(s1).setSortOrder([{ column: 0, direction: 'asc' }]);
    expect(a.getSheet(s1).getSortExtra()).toBeUndefined();
    expect(b.getSheet(s1).getSortExtra()).toBeUndefined();
    ha.detach();
    hb.detach();
  });

  it('what a peer writes into the key is rebuilt: a hostile value is bounded and cleaned, one that is no sort is none', async () => {
    const { wb, s1 } = seeded();
    const handle = await wb.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'hostile-sort' });
    handle.ydoc.transact(() => {
      sheetTypes(handle.ydoc, s1).meta.set('sortRegion', { startRowId: 'a', startColId: 'b', endRowId: 'c', endColId: 'd' });
      sheetTypes(handle.ydoc, s1).meta.set('sortExtra', JSON.parse('{"conditions":[{"column":0,"sortBy":"cellColor","color":"url(x)","__proto__":{"polluted":true}},{"column":-3}],"caseSensitive":"1"}'));
    }, 'remote');
    const first = serializeYDocToData(handle.ydoc, undefined, s1).sheets.find((s) => s.id === s1)?.config as { sortExtra?: SortExtra };
    expect(first.sortExtra).toEqual({ conditions: [{ column: 0, sortBy: 'cellColor' }] });
    expect(({} as Record<string, unknown>).polluted).toBeUndefined();
    handle.ydoc.transact(() => sheetTypes(handle.ydoc, s1).meta.set('sortExtra', 'not a sort'), 'remote');
    const second = serializeYDocToData(handle.ydoc, undefined, s1).sheets.find((s) => s.id === s1)?.config as { sortExtra?: SortExtra };
    expect(second.sortExtra).toBeUndefined();
    handle.detach();
  });
});
