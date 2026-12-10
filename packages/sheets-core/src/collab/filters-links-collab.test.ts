import * as Y from 'yjs';
import { InMemoryProvider, __resetInMemoryRooms, type CollabIdentity } from '@b32nio/spindle-shared';
import { WorkbookImpl } from '../workbook';
import type { SheetImpl } from '../sheet';
import type { ColumnFilter, Range } from '../types';
import {
  COLLAB_SCHEMA_VERSION,
  CollabSchemaVersionError,
  assertSchemaVersion,
  getSheetYTypes,
  getWorkbookYTypes,
  hydrateYDocFromData,
  readSchemaVersion,
  serializeYDocToData,
} from './y-schema';
import { getCollabBlockers } from './blockers';
import type { CollabHandle } from './binding';

// Schema 6 (S10): a cell's hyperlink may be an object; the filter range and the sort range are the flat keys `autoFilter` and `sortRegion` of a
// sheet's meta map; a filter's multi-select values are an array (never a Set) and a filter may be an `extra`. Nothing is a nested map.

const identity = (name: string): CollabIdentity => ({ userId: name, displayName: name, color: '#123456' });
const R = (startRow: number, startCol: number, endRow: number, endCol: number): Range => ({ startRow, startCol, endRow, endCol });

class GatedProvider extends InMemoryProvider {
  private held: Array<['doc' | 'awareness', Uint8Array]> = [];
  private open = true;
  send(channel: 'doc' | 'awareness', payload: Uint8Array): void {
    if (this.open) super.send(channel, payload);
    else this.held.push([channel, payload]);
  }
  gate(): void {
    this.open = false;
  }
  release(): void {
    this.open = true;
    for (const [channel, payload] of this.held.splice(0)) super.send(channel, payload);
  }
}

const sheetTypes = (ydoc: Y.Doc, sheetId: string) => getSheetYTypes(getWorkbookYTypes(ydoc).sheets.get(sheetId) as Y.Map<unknown>);
const filterJson = (f: ColumnFilter) => ({ ...f, criteria: f.criteria.type === 'custom' ? { type: 'custom', values: [...f.criteria.values] } : f.criteria });

/** The S10 state of every sheet as plain data (a Set becomes an array), to compare peers. */
function stateOf(wb: WorkbookImpl): unknown {
  return [...wb.sheets.values()].map((s) => {
    const sheet = s as SheetImpl;
    const links: unknown[] = [];
    for (const [r, c, cell] of sheet.entries()) if (cell.hyperlink !== undefined) links.push([r, c, cell.hyperlink]);
    return {
      autoFilter: sheet.getAutoFilter() ?? null,
      sortRegion: sheet.getSortRegion() ?? null,
      filters: [...sheet.getFilters()].sort((a, b) => a[0] - b[0]).map(([c, f]) => [c, filterJson(f)]),
      links: links.sort((x, y) => JSON.stringify(x).localeCompare(JSON.stringify(y))),
    };
  });
}

/** A workbook with a few cells in rows 0..5 (so the rows and columns have ids); `Sheet1` and `Two`. */
function seeded(): { wb: WorkbookImpl; s1: string; s2: string } {
  const wb = new WorkbookImpl('room', 'WB');
  const s1 = wb.getSheet().id;
  const s2 = wb.addSheet('Two').id;
  for (const id of [s1, s2]) {
    for (let r = 0; r < 6; r++) {
      wb.setCellValue(id, r, 0, r === 0 ? 'H' : `v${r}`);
      wb.setCellValue(id, r, 1, r);
    }
  }
  return { wb, s1, s2 };
}

/** A room at version 5 with one attached client, as an older room (which never held these constructs) would be. */
async function oldRoom(room: string, version = 5) {
  const { wb, s1, s2 } = seeded();
  const handle = await wb.attachCollab(new InMemoryProvider(), identity('A'), { roomId: room });
  handle.ydoc.getMap('meta').set('schemaVersion', version);
  return { wb, s1, s2, handle };
}

const CUSTOM: ColumnFilter = { column: 0, type: 'text', criteria: { type: 'custom', values: new Set(['v1', 'v2', '']) } };
const EXTRA: ColumnFilter = { column: 1, type: 'text', criteria: { type: 'extra', spec: { kind: 'top10', top: true, percent: false, value: 3 } } };

describe('schema 6: filters and links in the Y layout', () => {
  afterEach(() => __resetInMemoryRooms());

  it('is version 10; a workbook with every construct hydrates as flat keys, with arrays, and no nested map', () => {
    expect(COLLAB_SCHEMA_VERSION).toBe(10);
    const { wb, s1 } = seeded();
    const sheet = wb.getSheet(s1);
    sheet.setAutoFilter(R(0, 0, 5, 1), true);
    sheet.setSortRegion(R(1, 0, 5, 1));
    sheet.setFilter(0, CUSTOM);
    sheet.setFilter(1, EXTRA);
    wb.setCell(s1, 1, 0, { hyperlink: { location: 'Two!A1', tooltip: 'go' } });
    wb.setCell(s1, 2, 0, { hyperlink: 'https://a.example' });
    const ydoc = new Y.Doc();
    hydrateYDocFromData(ydoc, wb.getData());
    expect(readSchemaVersion(ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    const t = sheetTypes(ydoc, s1);
    expect(t.meta.get('autoFilter')).toEqual({ ...sheet.config.autoFilter });
    expect(t.meta.get('sortRegion')).toEqual({ ...sheet.config.sortRegion });
    expect((t.meta.get('autoFilter') as { incomplete?: unknown }).incomplete).toBe(true);
    expect(t.meta.get('sortRegion')).not.toHaveProperty('incomplete');
    // filters are JSON with arrays
    const stored = [...t.filters.values()] as unknown as Array<{ criteria: { type: string; values?: unknown } }>;
    expect(stored).toHaveLength(2);
    const custom = stored.find((f) => f.criteria.type === 'custom') as { criteria: { values: unknown } };
    expect(Array.isArray(custom.criteria.values)).toBe(true);
    expect([...(custom.criteria.values as string[])].sort()).toEqual(['', 'v1', 'v2']);
    expect(JSON.parse(JSON.stringify(stored))).toEqual(stored);
    // no nested lazily created map anywhere under the sheet
    for (const map of [t.meta, t.filters, t.cells, t.hiddenRows, t.mergedRegions] as Array<Y.Map<unknown>>) {
      for (const v of map.values()) expect(v instanceof Y.AbstractType).toBe(false);
    }
    expect([...(getWorkbookYTypes(ydoc).sheets.get(s1) as Y.Map<unknown>).keys()].sort()).toEqual(['cells', 'colOrder', 'colWidths', 'filters', 'hiddenCols', 'hiddenRows', 'mergedRegions', 'meta', 'rowHeights', 'rowOrder']);
    // and it reads back to the same state
    const copy = new WorkbookImpl('c', 'C');
    copy.setData(serializeYDocToData(ydoc));
    expect(stateOf(copy)).toEqual(stateOf(wb));
    expect(getCollabBlockers(copy.getData())).toEqual([]);
  });

  it('a workbook without them writes no autoFilter or sortRegion key', () => {
    const { wb, s1 } = seeded();
    const ydoc = new Y.Doc();
    hydrateYDocFromData(ydoc, wb.getData());
    const meta = sheetTypes(ydoc, s1).meta;
    expect(meta.has('autoFilter')).toBe(false);
    expect(meta.has('sortRegion')).toBe(false);
    const back = serializeYDocToData(ydoc);
    expect(back.sheets[0].config.autoFilter).toBeUndefined();
    expect(back.sheets[0].config.sortRegion).toBeUndefined();
  });

  it('a client attaching stamps the room at the current version; an older room (no key, or 5) loads; a newer one is refused', async () => {
    for (const version of [undefined, 1, 5]) {
      const a = new WorkbookImpl('room', 'WB');
      a.setCellValue(undefined, 0, 0, 'hello');
      const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: `old-${version}` });
      expect(readSchemaVersion(ha.ydoc)).toBe(COLLAB_SCHEMA_VERSION);
      if (version === undefined) ha.ydoc.getMap('meta').delete('schemaVersion');
      else ha.ydoc.getMap('meta').set('schemaVersion', version);
      const c = new WorkbookImpl('c', 'C');
      const hc = await c.attachCollab(new InMemoryProvider(), identity('C'), { roomId: `old-${version}` });
      expect(readSchemaVersion(hc.ydoc)).toBe(COLLAB_SCHEMA_VERSION);
      expect(c.getCell(undefined, 0, 0)?.value).toBe('hello');
      ha.detach();
      hc.detach();
    }
    const a = new WorkbookImpl('room', 'WB');
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'newer' });
    ha.ydoc.getMap('meta').set('schemaVersion', COLLAB_SCHEMA_VERSION + 1);
    await expect(new WorkbookImpl('d', 'D').attachCollab(new InMemoryProvider(), identity('D'), { roomId: 'newer' })).rejects.toThrow(CollabSchemaVersionError);
    ha.detach();
  });
});

describe('a version 5 client is refused after the first write of each construct', () => {
  afterEach(() => __resetInMemoryRooms());

  const constructs: Array<[string, (wb: WorkbookImpl, s1: string) => void]> = [
    ['an object hyperlink (internal)', (wb, s1) => wb.setCell(s1, 1, 0, { hyperlink: { location: 'Two!A1' } })],
    ['an object hyperlink (url with a tooltip)', (wb, s1) => wb.setCell(s1, 1, 0, { hyperlink: { url: 'https://a.example', tooltip: 't' } })],
    ['setAutoFilter', (wb, s1) => wb.getSheet(s1).setAutoFilter(R(0, 0, 5, 1))],
    ['setSortRegion', (wb, s1) => wb.getSheet(s1).setSortRegion(R(1, 0, 5, 1))],
    ['setFilter with a custom (multi-select)', (wb) => wb.setFilter(0, CUSTOM)],
    ['setFilter with an extra', (wb) => wb.setFilter(1, EXTRA)],
  ];

  it.each(constructs)('%s', async (name, write) => {
    const { wb, s1, handle } = await oldRoom(`gate-${name}`);
    expect(readSchemaVersion(handle.ydoc)).toBe(5);
    expect(() => assertSchemaVersion(handle.ydoc, 5)).not.toThrow();
    write(wb, s1);
    expect(readSchemaVersion(handle.ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    expect(() => assertSchemaVersion(handle.ydoc, 5)).toThrow(CollabSchemaVersionError);
    expect(() => assertSchemaVersion(handle.ydoc)).not.toThrow();
    handle.detach();
  });

  const plain: Array<[string, (wb: WorkbookImpl, s1: string) => void]> = [
    ['a plain string hyperlink', (wb, s1) => wb.setCell(s1, 1, 0, { hyperlink: 'https://a.example' })],
    ['a greaterThan filter', (wb) => wb.setFilter(1, { column: 1, type: 'number', criteria: { type: 'greaterThan', value: 2 } })],
    ['an equals filter', (wb) => wb.setFilter(0, { column: 0, type: 'text', criteria: { type: 'equals', value: 'v1' } })],
    ['a contains filter', (wb) => wb.setFilter(0, { column: 0, type: 'text', criteria: { type: 'contains', value: 'v' } })],
    ['a between filter', (wb) => wb.setFilter(1, { column: 1, type: 'number', criteria: { type: 'between', min: 1, max: 3 } })],
  ];

  it.each(plain)('%s does not bump an older room', async (name, write) => {
    const { wb, s1, handle } = await oldRoom(`plain-${name}`);
    write(wb, s1);
    expect(readSchemaVersion(handle.ydoc)).toBe(5);
    expect(() => assertSchemaVersion(handle.ydoc, 5)).not.toThrow();
    handle.detach();
  });

  it('a room that holds a custom filter is refused even when a later write is a plain one', async () => {
    const { wb, handle } = await oldRoom('gate-later');
    wb.setFilter(0, CUSTOM);
    wb.setFilter(1, { column: 1, type: 'number', criteria: { type: 'greaterThan', value: 2 } });
    expect(readSchemaVersion(handle.ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    handle.detach();
  });

  it('a version 4 room is stamped 6 as well', async () => {
    const { wb, s1, handle } = await oldRoom('gate-v4', 4);
    wb.getSheet(s1).setAutoFilter(R(0, 0, 5, 1));
    expect(readSchemaVersion(handle.ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    handle.detach();
  });

  it('the filters of a sheet are stored as JSON (arrays) in the room and a peer reads the multi-select as a Set', async () => {
    const { wb, s1, handle } = await oldRoom('gate-json');
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'gate-json' });
    wb.setFilter(0, CUSTOM);
    const stored = [...sheetTypes(handle.ydoc, s1).filters.values()][0] as unknown as { criteria: { values: unknown } };
    expect(Array.isArray(stored.criteria.values)).toBe(true);
    const peer = b.getFilters(s1).get(0);
    expect(peer?.criteria.type).toBe('custom');
    expect(peer?.criteria.type === 'custom' && peer.criteria.values instanceof Set).toBe(true);
    expect(stateOf(b)).toEqual(stateOf(wb));
    handle.detach();
    hb.detach();
  });
});

/** Three gated peers of a room at version 5 (A the relay; B and C held back after their attach). */
async function racePeers(room: string) {
  const { wb: a, s1, s2 } = seeded();
  const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: room });
  const pb = new GatedProvider();
  const pc = new GatedProvider();
  const b = new WorkbookImpl('b', 'B');
  const c = new WorkbookImpl('c', 'C');
  const hb = await b.attachCollab(pb, identity('B'), { roomId: room });
  const hc = await c.attachCollab(pc, identity('C'), { roomId: room });
  // the room is as an older client left it (the others have it too)
  ha.ydoc.getMap('meta').set('schemaVersion', 5);
  pb.gate();
  pc.gate();
  const release = (order: string): void => {
    const [first, second] = order === 'B then C' ? [pb, pc] : [pc, pb];
    first.release();
    second.release();
  };
  return { a, b, c, s1, s2, ha, hb, hc, release, detach: () => [ha, hb, hc].forEach((h: CollabHandle) => h.detach()) };
}

describe.each([['B then C'], ['C then B']])('concurrent first writes into a version 5 room (released %s)', (order) => {
  afterEach(() => __resetInMemoryRooms());

  it('two peers write the first object hyperlink: both keep theirs, the room is at 7, every peer has the same state', async () => {
    const { a, b, c, s1, ha, hb, hc, release, detach } = await racePeers('race-links');
    expect(readSchemaVersion(hb.ydoc)).toBe(5);
    b.setCell(s1, 1, 0, { hyperlink: { location: 'Two!A1', tooltip: 'from B' } });
    c.setCell(s1, 2, 0, { hyperlink: { url: 'https://c.example', tooltip: 'from C' } });
    release(order);
    for (const wb of [a, b, c]) {
      expect(wb.getCell(s1, 1, 0)?.hyperlink).toEqual({ location: 'Two!A1', tooltip: 'from B' });
      expect(wb.getCell(s1, 2, 0)?.hyperlink).toEqual({ url: 'https://c.example', tooltip: 'from C' });
      expect(wb.getCell(s1, 1, 0)?.value).toBe('v1');
    }
    expect(stateOf(b)).toEqual(stateOf(a));
    expect(stateOf(c)).toEqual(stateOf(a));
    for (const h of [ha, hb, hc]) expect(readSchemaVersion(h.ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    detach();
  });

  it('two peers write the first autoFilter (on different sheets) and a custom filter: all are kept, the room is at 6', async () => {
    const { a, b, c, s1, s2, ha, hb, hc, release, detach } = await racePeers('race-filter');
    b.getSheet(s1).setAutoFilter(R(0, 0, 5, 1));
    c.getSheet(s2).setAutoFilter(R(0, 0, 4, 1), true);
    c.getSheet(s2).setSortRegion(R(1, 0, 4, 1));
    c.setFilter(0, CUSTOM, s1);
    release(order);
    for (const wb of [a, b, c]) {
      expect(wb.getSheet(s1).getAutoFilter()).toEqual({ range: R(0, 0, 5, 1) });
      expect(wb.getSheet(s2).getAutoFilter()).toEqual({ range: R(0, 0, 4, 1), incomplete: true });
      expect(wb.getSheet(s2).getSortRegion()).toEqual(R(1, 0, 4, 1));
      expect(wb.getFilters(s1).get(0)).toEqual(CUSTOM);
    }
    expect(stateOf(b)).toEqual(stateOf(a));
    expect(stateOf(c)).toEqual(stateOf(a));
    for (const h of [ha, hb, hc]) expect(readSchemaVersion(h.ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    detach();
  });

  it('two peers write an autoFilter on the same sheet: one wins on every peer, and they converge', async () => {
    const { a, b, c, s1, ha, release, detach } = await racePeers('race-same');
    b.getSheet(s1).setAutoFilter(R(0, 0, 5, 1));
    c.getSheet(s1).setAutoFilter(R(0, 0, 3, 0));
    release(order);
    const winner = a.getSheet(s1).getAutoFilter()?.range;
    expect([R(0, 0, 5, 1), R(0, 0, 3, 0)]).toContainEqual(winner);
    expect(stateOf(b)).toEqual(stateOf(a));
    expect(stateOf(c)).toEqual(stateOf(a));
    expect(readSchemaVersion(ha.ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    detach();
  });

  it('one peer clears the filter range while another sets a new one: they converge', async () => {
    const { a, b, c, s1, release, detach } = await racePeers('race-clear');
    a.getSheet(s1).setAutoFilter(R(0, 0, 5, 1));
    b.getSheet(s1).setAutoFilter(undefined);
    c.getSheet(s1).setAutoFilter(R(0, 0, 2, 1));
    release(order);
    expect(stateOf(b)).toEqual(stateOf(a));
    expect(stateOf(c)).toEqual(stateOf(a));
    detach();
  });
});

describe('a fake peer writes hostile payloads straight into the Y doc', () => {
  afterEach(() => __resetInMemoryRooms());

  it('is sanitised on load: nothing spread, invalid dropped, no crash, no prototype pollution, the rest unharmed', async () => {
    const { wb, s1, handle } = await oldRoom('hostile', 6);
    wb.setCell(s1, 1, 1, { hyperlink: 'https://good.example' });
    wb.getSheet(s1).setAutoFilter(R(0, 0, 5, 1));
    wb.setFilter(1, { column: 1, type: 'number', criteria: { type: 'greaterThan', value: 2 } }, s1);
    const t = sheetTypes(handle.ydoc, s1);
    const keyOf = (row: number, col: number): string => `${wb.getSheet(s1).getRowId(row)}:${wb.getSheet(s1).getColId(col)}`;
    const hostileLinks: Array<[number, unknown]> = [
      [1, { url: 'javascript:alert(1)' }],
      [2, { location: 5 }],
      [3, ['https://a.example']],
      [4, JSON.parse('{"__proto__":{"url":"https://evil.example"},"location":"A1"}')],
      [5, { url: 'https://ok.example', tooltip: 'x'.repeat(5000), evil: { deep: true } }],
    ];
    const colId = (c: number): string => wb.getSheet(s1).getColId(c) as string;
    handle.ydoc.transact(() => {
      for (const [row, hyperlink] of hostileLinks) {
        const key = keyOf(row, 0);
        t.cells.set(key, { ...(t.cells.get(key) as object), hyperlink } as never);
      }
      const huge = Array.from({ length: 150_000 }, (_, i) => `x${i}`);
      const filters = t.filters as Y.Map<unknown>;
      filters.set(colId(2) ?? 'c2', { column: 2, type: 'text', criteria: { type: 'custom', values: 'not an array' } });
      filters.set('hostile-string', { column: 0, type: 'text', criteria: 'custom' });
      filters.set('hostile-huge', { column: 0, type: 'text', criteria: { type: 'custom', values: huge } });
      filters.set('hostile-proto', JSON.parse('{"column":0,"type":"text","criteria":{"type":"__proto__","value":"x"},"__proto__":{"polluted":true}}'));
      filters.set('hostile-array', ['x']);
      filters.set('hostile-null', null);
      filters.set('hostile-extra', { column: 3, type: 'text', criteria: { type: 'extra', spec: { kind: 'values', values: 'no' } } });
      filters.set('hostile-ok', { column: 4, type: 'bogus', criteria: { type: 'equals', value: 'fine', evil: 1 } });
      t.meta.set('sortRegion', { startRowId: 'a', startColId: 'b', endRowId: 'c', endColId: 'd', incomplete: true });
    }, 'remote');

    const data = serializeYDocToData(handle.ydoc, undefined, s1);
    expect(({} as Record<string, unknown>).polluted).toBeUndefined();
    const config = data.sheets.find((s) => s.id === s1)?.config as { filters?: Array<[string, ColumnFilter]>; sortRegion?: Record<string, unknown>; autoFilter?: unknown };
    const kept = new Map(config.filters ?? []);
    // the ones that are not valid are gone; the good ones stay (the custom with a huge array is bounded)
    expect([...kept.keys()].sort()).toEqual(['hostile-huge', 'hostile-ok', colId(1)].sort());
    const huge = kept.get('hostile-huge') as ColumnFilter;
    expect(huge.criteria.type === 'custom' && huge.criteria.values.size).toBe(100_000);
    expect(kept.get('hostile-ok')).toEqual({ column: 4, type: 'text', criteria: { type: 'equals', value: 'fine' } });
    expect(config.sortRegion).toEqual({ startRowId: 'a', startColId: 'b', endRowId: 'c', endColId: 'd' });
    expect(config.autoFilter).toBeDefined();

    // loaded into a workbook as a remote update does
    wb._reloadFromCollab(data);
    const sheet = wb.getSheet(s1);
    expect(sheet.getCell(1, 0)).not.toHaveProperty('hyperlink');
    expect(sheet.getCell(2, 0)).not.toHaveProperty('hyperlink');
    expect(sheet.getCell(3, 0)).not.toHaveProperty('hyperlink');
    expect(sheet.getCell(4, 0)?.hyperlink).toEqual({ location: 'A1' });
    const fifth = sheet.getCell(5, 0)?.hyperlink as { url: string; tooltip: string };
    expect(fifth.url).toBe('https://ok.example');
    expect(fifth.tooltip).toHaveLength(255);
    expect(fifth).not.toHaveProperty('evil');
    expect(sheet.getCell(1, 1)?.hyperlink).toBe('https://good.example');
    expect(({} as Record<string, unknown>).url).toBeUndefined();
    // the rest is not poisoned: the filter range and the good filter, and the cells' values
    expect(sheet.getAutoFilter()).toEqual({ range: R(0, 0, 5, 1) });
    expect(sheet.getFilters().get(1)?.criteria).toEqual({ type: 'greaterThan', value: 2 });
    expect(sheet.getSortRegion()).toBeUndefined();
    expect(sheet.getCell(1, 0)?.value).toBe('v1');
    handle.detach();
  });

  it('a meta autoFilter that is not a region (a number, a string, an array, ids of the wrong type) is no filter range', () => {
    const ydoc = new Y.Doc();
    const { wb, s1 } = seeded();
    hydrateYDocFromData(ydoc, wb.getData());
    const meta = sheetTypes(ydoc, s1).meta;
    const good = { startRowId: 'r1', startColId: 'c1', endRowId: 'r2', endColId: 'c2' };
    const cases: unknown[] = [5, 'x', null, [], [good], true, { ...good, startRowId: 5 }, { ...good, endColId: '' }, { ...good, endRowId: '__proto__' }, { ...good, startColId: 'c'.repeat(100) }, {}];
    for (const bad of cases) {
      meta.set('autoFilter', bad);
      meta.set('sortRegion', bad);
      const config = serializeYDocToData(ydoc).sheets.find((s) => s.id === s1)?.config;
      expect(config?.autoFilter).toBeUndefined();
      expect(config?.sortRegion).toBeUndefined();
    }
    meta.set('autoFilter', { ...good, incomplete: 'yes', extra: 1 });
    meta.set('sortRegion', { ...good, incomplete: true, extra: 1 });
    const config = serializeYDocToData(ydoc).sheets.find((s) => s.id === s1)?.config;
    expect(config?.autoFilter).toEqual(good);
    expect(config?.sortRegion).toEqual(good);
    meta.set('autoFilter', { ...good, incomplete: true });
    expect(serializeYDocToData(ydoc).sheets.find((s) => s.id === s1)?.config.autoFilter).toEqual({ ...good, incomplete: true });
  });
});

describe('undo and redo mirror filters and ranges', () => {
  afterEach(() => __resetInMemoryRooms());

  async function pair(room: string) {
    const { wb: a, s1 } = seeded();
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: room });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: room });
    ha.undoManager.stopCapturing();
    return { a, b, s1, ha, hb };
  }

  it('setFilter: undo removes it on every peer, redo brings it back (a multi-select as a Set)', async () => {
    const { a, b, s1, ha, hb } = await pair('undo-filter');
    a.setFilter(0, CUSTOM, s1);
    expect(b.getFilters(s1).get(0)).toEqual(CUSTOM);
    expect(a.undo()).toBe(true);
    expect(a.getFilters(s1).size).toBe(0);
    expect(b.getFilters(s1).size).toBe(0);
    expect(a.redo()).toBe(true);
    expect(a.getFilters(s1).get(0)).toEqual(CUSTOM);
    expect(b.getFilters(s1).get(0)).toEqual(CUSTOM);
    expect(stateOf(b)).toEqual(stateOf(a));
    ha.detach();
    hb.detach();
  });

  it('setFilter with an extra, then clearFilter: undo of the clear brings the filter back', async () => {
    const { a, b, s1, ha, hb } = await pair('undo-extra');
    a.setFilter(1, EXTRA, s1);
    ha.undoManager.stopCapturing();
    a.clearFilter(1, s1);
    expect(b.getFilters(s1).size).toBe(0);
    expect(a.undo()).toBe(true);
    expect(b.getFilters(s1).get(1)).toEqual(EXTRA);
    expect(a.getFilters(s1).get(1)).toEqual(EXTRA);
    ha.detach();
    hb.detach();
  });

  it('setAutoFilter and setSortRegion: undo removes them on every peer, redo restores them', async () => {
    const { a, b, s1, ha, hb } = await pair('undo-range');
    a.getSheet(s1).setAutoFilter(R(0, 0, 5, 1), true);
    a.getSheet(s1).setSortRegion(R(1, 0, 5, 1));
    expect(b.getSheet(s1).getAutoFilter()).toEqual({ range: R(0, 0, 5, 1), incomplete: true });
    expect(b.getSheet(s1).getSortRegion()).toEqual(R(1, 0, 5, 1));
    expect(a.undo()).toBe(true);
    expect(a.getSheet(s1).getAutoFilter()).toBeUndefined();
    expect(a.getSheet(s1).getSortRegion()).toBeUndefined();
    expect(b.getSheet(s1).getAutoFilter()).toBeUndefined();
    expect(sheetTypes(ha.ydoc, s1).meta.has('autoFilter')).toBe(false);
    expect(a.redo()).toBe(true);
    expect(b.getSheet(s1).getAutoFilter()).toEqual({ range: R(0, 0, 5, 1), incomplete: true });
    expect(b.getSheet(s1).getSortRegion()).toEqual(R(1, 0, 5, 1));
    ha.detach();
    hb.detach();
  });

  it('an object hyperlink: undo takes it, redo brings it back on the peer', async () => {
    const { a, b, s1, ha, hb } = await pair('undo-link');
    a.setCell(s1, 1, 0, { hyperlink: { location: 'Two!A1' } });
    expect(b.getCell(s1, 1, 0)?.hyperlink).toEqual({ location: 'Two!A1' });
    expect(a.undo()).toBe(true);
    expect(b.getCell(s1, 1, 0)?.hyperlink).toBeUndefined();
    expect(a.redo()).toBe(true);
    expect(b.getCell(s1, 1, 0)?.hyperlink).toEqual({ location: 'Two!A1' });
    ha.detach();
    hb.detach();
  });

  // a sort permutes the row ids, and the filter and sort ranges are anchored to the rows that are there again: the room and the peers get the new ids
  it('a sort in a shared workbook keeps the ranges on every peer', async () => {
    const { a, b, s1, ha, hb } = await pair('sort-shared');
    a.getSheet(s1).setAutoFilter(R(0, 0, 5, 1));
    a.setSortOrder([{ column: 0, direction: 'desc' }], s1);
    a.sortSheet(s1);
    expect(a.getCell(s1, 1, 0)?.value).toBe('v5');
    expect(a.getSheet(s1).getAutoFilter()?.range).toEqual(R(0, 0, 5, 1));
    expect(b.getSheet(s1).getAutoFilter()?.range).toEqual(R(0, 0, 5, 1));
    expect(b.getCell(s1, 1, 0)?.value).toBe('v5');
    ha.detach();
    hb.detach();
  });
});
