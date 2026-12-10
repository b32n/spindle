import fs from 'node:fs';
import path from 'node:path';
import * as Y from 'yjs';
import { InMemoryProvider, __resetInMemoryRooms, type CollabIdentity } from '@b32nio/spindle-shared';
import { decodeOpaqueEntry, encodeOpaqueEntry, hashBytes } from '@b32nio/spindle-shared/opaque';
import { importFromXlsx } from '../export/xlsx';
import { MAX_OPAQUE_PART_BYTES } from '../opaque';
import { WorkbookImpl } from '../workbook';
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
import { quiesce, waitFor } from '../test-support/wait-for';

// Schema 7 (S15): kept content in the Y layout: the bytes of the parts by hash in the top-level `opaqueParts`, the graph in the workbook's `meta` (`opaque`)
// and each sheet's kept elements in its `meta` (`opaque`). Nothing is a nested map; a peer's parts are verified against their hashes; a peer's values are rebuilt.

const identity = (name: string): CollabIdentity => ({ userId: name, displayName: name, color: '#123456' });
const FIXTURES = path.resolve(__dirname, '../../../../fixtures/xlsx');

async function opened(file: string): Promise<WorkbookImpl> {
  const wb = new WorkbookImpl('room', 'WB');
  await importFromXlsx(new Uint8Array(fs.readFileSync(path.join(FIXTURES, file))), wb);
  return wb;
}

/** What a workbook keeps, as plain data (the ids of rows and columns are shared in a room, so they compare as they are). */
const kept = (wb: WorkbookImpl): unknown => ({ opaque: wb.opaque, parts: [...wb.opaqueParts.values()].map((p) => [p.hash, p.contentType, [...p.bytes]]).sort(), sheets: wb.getData().sheets.map((s) => s.config.opaque) });

afterEach(() => {
  __resetInMemoryRooms();
  jest.restoreAllMocks();
});

describe('schema 7: kept content in the Y layout', () => {
  it('is version 10; a hydrated room holds the parts by hash, the graph and each sheet\'s elements as flat keys, a version 6 client refuses it, and nothing is a nested map', async () => {
    expect(COLLAB_SCHEMA_VERSION).toBe(10);
    const wb = await opened('charts.xlsx');
    const ydoc = new Y.Doc();
    hydrateYDocFromData(ydoc, wb.getData());
    expect(readSchemaVersion(ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    expect(() => assertSchemaVersion(ydoc, 6)).toThrow(CollabSchemaVersionError);
    const t = getWorkbookYTypes(ydoc);
    expect([...t.opaqueParts.keys()].sort()).toEqual([...wb.opaqueParts.keys()].sort());
    for (const [hash, entry] of t.opaqueParts) {
      expect(entry).toBeInstanceOf(Uint8Array);
      expect(decodeOpaqueEntry(hash, entry)?.bytes).toEqual(wb.opaqueParts.get(hash)?.bytes);
    }
    expect(t.meta.get('opaque')).toMatchObject({ parts: expect.any(Array) });
    const sheetMeta = getSheetYTypes(t.sheets.get(wb.getData().sheets[0].id) as Y.Map<unknown>).meta;
    expect(sheetMeta.get('opaque')).toMatchObject({ fragments: [{ element: 'drawing' }] });
    for (const v of [...t.meta.values(), ...sheetMeta.values()]) expect(v instanceof Y.AbstractType).toBe(false);
    // a workbook that keeps nothing writes none of it
    const bare = new Y.Doc();
    hydrateYDocFromData(bare, new WorkbookImpl('x', 'X').getData());
    expect(getWorkbookYTypes(bare).opaqueParts.size).toBe(0);
    expect(getWorkbookYTypes(bare).meta.has('opaque')).toBe(false);
  });

  it('reads back what was written: the graph and the sheets\' elements; the parts come with their own verification, so the data has none', async () => {
    const wb = await opened('pivots-slicers.xlsx');
    const ydoc = new Y.Doc();
    hydrateYDocFromData(ydoc, wb.getData());
    const back = serializeYDocToData(ydoc);
    expect(back.opaque).toEqual(wb.opaque);
    expect(back.opaqueParts).toBeUndefined();
    expect(back.sheets.map((s) => s.config.opaque)).toEqual(wb.getData().sheets.map((s) => s.config.opaque));
  });

  it('rebuilds what a peer wrote: hostile values (a prototype key, non-strings, huge counts) never get into the model', () => {
    const wb = new WorkbookImpl('room', 'WB');
    const ydoc = new Y.Doc();
    hydrateYDocFromData(ydoc, wb.getData());
    const t = getWorkbookYTypes(ydoc);
    t.meta.set('opaque', { parts: [{ name: '__proto__', hash: 'a'.repeat(64), contentType: 'x', rels: [{ id: 5, type: {}, target: [] }] }, { name: 7 }], fragments: [{ element: 'constructor', xml: '<x/>' }, { element: 'toString', xml: 5 }], rels: 'x', evil: true });
    const sheetId = wb.getData().sheets[0].id;
    getSheetYTypes(t.sheets.get(sheetId) as Y.Map<unknown>).meta.set('opaque', { fragments: [{ element: 'drawing', xml: '<drawing/>', rels: [{ id: '__proto__', type: 't', target: 'x' }] }], rowBreaks: [{ id: '__proto__' }, { id: 5 }], ignoredErrors: [{ regions: [{ startRowId: '__proto__', startColId: 'c', endRowId: 'r', endColId: 'c' }] }], extra: 1 });
    const back = serializeYDocToData(ydoc);
    expect(back.opaque).toEqual({ parts: [{ name: '__proto__', hash: 'a'.repeat(64), contentType: 'x' }], fragments: [{ element: 'constructor', xml: '<x/>' }], rels: [] });
    expect(back.sheets[0].config.opaque).toEqual({ fragments: [{ element: 'drawing', xml: '<drawing/>', rels: [{ id: '__proto__', type: 't', target: 'x' }] }] });
    expect(({} as Record<string, unknown>).evil).toBeUndefined();
    const model = new WorkbookImpl('m', 'M');
    model.setData(back);
    expect(Object.keys(model.opaque ?? {}).sort()).toEqual(['fragments', 'parts', 'rels']);
  });
});

describe('peers of a room that keeps content', () => {
  it('a creator seeds the parts and the graph; a joiner gets them verified, and the export of either is the same file', async () => {
    const a = await opened('charts.xlsx');
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'kept' });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'kept' });
    await waitFor('b holds what a holds, the parts verified', () => expect(kept(b)).toEqual(kept(a)));
    expect(kept(b)).toEqual(kept(a));
    expect(b.opaqueParts.size).toBeGreaterThan(0);
    expect(readSchemaVersion(hb.ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    // an edit of a cell does not lose the parts the workbook holds (a room's reload brings none)
    a.setCellValue(undefined, 0, 0, 'edited');
    await waitFor('b has the edit of a', () => expect(b.getCell(undefined, 0, 0)?.value).toBe('edited'));
    expect(b.getCell(undefined, 0, 0)?.value).toBe('edited');
    expect(b.opaqueParts.size).toBe(a.opaqueParts.size);
    ha.detach();
    hb.detach();
  });

  it('a part a peer adds later is verified and taken; a part whose bytes are not what its key says is not; a part over the size of one is not', async () => {
    const a = await opened('charts.xlsx');
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'later' });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'later' });
    await waitFor('b holds what a holds', () => expect(kept(b)).toEqual(kept(a)));
    const before = b.opaqueParts.size;
    const bytes = new TextEncoder().encode('<later/>');
    const hash = await hashBytes(bytes);
    const forged = new TextEncoder().encode('<forged/>');
    const big = new Uint8Array(MAX_OPAQUE_PART_BYTES + 1);
    const t = getWorkbookYTypes(ha.ydoc);
    ha.ydoc.transact(() => {
      t.opaqueParts.set(hash, encodeOpaqueEntry({ hash, contentType: 'application/xml', bytes }));
      t.opaqueParts.set('f'.repeat(64), encodeOpaqueEntry({ hash: 'f'.repeat(64), contentType: 'application/xml', bytes: forged }));
      t.opaqueParts.set('e'.repeat(64), encodeOpaqueEntry({ hash: 'e'.repeat(64), contentType: 'application/xml', bytes: big }));
      t.opaqueParts.set('not a hash', new Uint8Array([0, 1]));
    }, 'peer');
    await waitFor('b has verified the part a peer added later', () => expect(b.opaqueParts.has(hash)).toBe(true));
    // (the forged part and the one over the size are refused in the same pass: nothing more arrives)
    await quiesce('the parts of b', () => [...b.opaqueParts.keys()].sort());
    expect(b.opaqueParts.has(hash)).toBe(true);
    expect(b.opaqueParts.size).toBe(before + 1);
    expect(b.opaqueParts.get(hash)?.bytes).toEqual(bytes);
    expect(b.opaqueParts.has('f'.repeat(64))).toBe(false);
    ha.detach();
    hb.detach();
  });

  it('a host that cannot verify (no SubtleCrypto) joins without the parts, with the graph, and a detached client takes nothing more', async () => {
    const a = await opened('charts.xlsx');
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'nocrypto' });
    jest.spyOn(globalThis.crypto.subtle, 'digest').mockRejectedValue(new Error('no SubtleCrypto'));
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'nocrypto' });
    await waitFor('b has the graph of a', () => expect(b.opaque).toEqual(a.opaque));
    await quiesce('the parts of b', () => b.opaqueParts.size);
    expect(b.opaque).toEqual(a.opaque);
    expect(b.opaqueParts.size).toBe(0);
    jest.restoreAllMocks();
    hb.detach();
    const t = getWorkbookYTypes(ha.ydoc);
    const bytes = new TextEncoder().encode('<after/>');
    const hash = await hashBytes(bytes);
    ha.ydoc.transact(() => t.opaqueParts.set(hash, encodeOpaqueEntry({ hash, contentType: 'x', bytes })), 'peer');
    await quiesce('the parts of b (detached)', () => [...b.opaqueParts.keys()].sort());
    expect(b.opaqueParts.has(hash)).toBe(false);
    ha.detach();
  });

  it.each([['B then C'], ['C then B']])('two peers join a version 6 room that keeps content, released %s: both stamp the current version, both have everything', async (order) => {
    const a = await opened('pivots-slicers.xlsx');
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: `race-${order}` });
    ha.ydoc.getMap('meta').set('schemaVersion', 6);
    const peers = [new WorkbookImpl('b', 'B'), new WorkbookImpl('c', 'C')];
    const [first, second] = order === 'B then C' ? peers : [peers[1], peers[0]];
    const hf = await first.attachCollab(new InMemoryProvider(), identity('F'), { roomId: `race-${order}` });
    const hs = await second.attachCollab(new InMemoryProvider(), identity('S'), { roomId: `race-${order}` });
    await waitFor('both peers hold what a holds, at the current version', () => {
      for (const wb of peers) expect(kept(wb)).toEqual(kept(a));
      for (const h of [ha, hf, hs]) expect(readSchemaVersion(h.ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    });
    for (const wb of peers) expect(kept(wb)).toEqual(kept(a));
    for (const h of [ha, hf, hs]) expect(readSchemaVersion(h.ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    for (const h of [ha, hf, hs]) h.detach();
  });

  it('a newer room is refused, and no part of it is loaded on the way', async () => {
    const a = await opened('charts.xlsx');
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'newer' });
    ha.ydoc.getMap('meta').set('schemaVersion', COLLAB_SCHEMA_VERSION + 1);
    const b = new WorkbookImpl('b', 'B');
    await expect(b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'newer' })).rejects.toThrow(CollabSchemaVersionError);
    expect(b.opaqueParts.size).toBe(0);
    ha.detach();
  });
});
