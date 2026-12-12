import fs from 'node:fs';
import path from 'node:path';
import * as Y from 'yjs';
import JSZip from 'jszip';
import { InMemoryProvider, __resetInMemoryRooms, type CollabIdentity } from '@b32nio/spindle-shared';
import { ROOM_REPLACED_ID, exportToXlsx, importFromXlsx, inspectXlsx, withRoomNote } from '../export/xlsx';
import { WorkbookImpl } from '../workbook';
import { COLLAB_SCHEMA_VERSION, getWorkbookYTypes, readSchemaVersion, replaceYDocFromData, serializeYDocToData } from './y-schema';
import { converge } from '../test-support/wait-for';

// A file opened into a workbook that is in a room (S15, the ruling that kept content reaches peers). Opening the file REPLACES the room's document with the file's: the
// sheets (with their ids), cells, names, notes and kept content are written in one transaction through the room's own channel (schema 7, flat keys), so the room holds
// the sheets the kept content is anchored to and any peer's export keeps it. The dialog says before the file is opened that the shared workbook is replaced for everyone.

const identity = (name: string): CollabIdentity => ({ userId: name, displayName: name, color: '#123456' });
const FIXTURES = path.resolve(__dirname, '../../../../fixtures/xlsx');
const load = (name: string): Uint8Array => new Uint8Array(fs.readFileSync(path.join(FIXTURES, name)));
/** What a peer holds of a room's workbook: the kept parts (by hash), whether it has the graph of them, its sheets. */
const view = (w: WorkbookImpl): unknown => ({ parts: [...w.opaqueParts.keys()].sort(), graph: w.opaque !== undefined, sheets: w.getData().sheets.map((sh) => sh.id) });
const noted = (items: ReadonlyArray<{ id: string }>): string[] => items.filter((i) => i.id === ROOM_REPLACED_ID).map((i) => i.id);
const names = async (wb: WorkbookImpl): Promise<string[]> => Object.keys((await JSZip.loadAsync(await exportToXlsx(wb))).files).sort();
const kept = (files: string[], re: RegExp): string[] => files.filter((n) => re.test(n));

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

async function roomOf(room: string, provider = (): InMemoryProvider => new InMemoryProvider()): Promise<{ a: WorkbookImpl; b: WorkbookImpl; detach: () => void }> {
  const a = new WorkbookImpl('room', 'WB');
  a.setCellValue(undefined, 0, 0, 'room');
  const ha = await a.attachCollab(provider(), identity('A'), { roomId: room });
  const b = new WorkbookImpl('b', 'B');
  const hb = await b.attachCollab(provider(), identity('B'), { roomId: room });
  await converge('the peers joined', [a, b], (w) => [w.getData().sheets.map((sh) => sh.id), w.getSheet().getCell(0, 0)?.value]);
  return { a, b, detach: () => (ha.detach(), hb.detach()) };
}

afterEach(() => __resetInMemoryRooms());

describe('the import dialog says before a file is opened into a shared workbook that it replaces the shared workbook for everyone', () => {
  it('inspect with inRoom adds the item (lost, its own id), for any file; without inRoom there is none', async () => {
    for (const file of ['charts.xlsx', 'cell-types.xlsx']) {
      expect(noted((await inspectXlsx(load(file))).items)).toEqual([]);
      const report = await inspectXlsx(load(file), { inRoom: true });
      expect(noted(report.items)).toEqual([ROOM_REPLACED_ID]);
      expect(report.items.find((i) => i.id === ROOM_REPLACED_ID)).toMatchObject({ state: 'lost', count: 1 });
      expect(report.items.find((i) => i.id === ROOM_REPLACED_ID)?.effect).toMatch(/replaces the shared workbook for everyone in the room/);
    }
    expect(withRoomNote({ format: 'csv', items: [] }).items).toHaveLength(1);
  });
});

describe('the question asked before a file is opened into a shared workbook', () => {
  it('carries the room note (the file replaces the shared workbook for everyone), and a no leaves the room as it was', async () => {
    const { a, b, detach } = await roomOf('ask-room');
    const asked: Array<{ id: string }[]> = [];
    await expect(importFromXlsx(load('charts.xlsx'), a, { confirmLoss: (r) => (asked.push(r.items), false) })).rejects.toMatchObject({ code: 'declined' });
    expect(noted(asked[0])).toEqual([ROOM_REPLACED_ID]);
    expect(a.getSheet().getCell(0, 0)?.value).toBe('room');
    await converge('b holds what a holds', [a, b], view);
    expect(b.getSheet().getCell(0, 0)?.value).toBe('room');
    const { loss } = await importFromXlsx(load('charts.xlsx'), a, { confirmLoss: (r) => (asked.push(r.items), true) });
    expect(noted(asked[1])).toEqual([ROOM_REPLACED_ID]);
    expect(noted(loss.items)).toEqual([ROOM_REPLACED_ID]);
    detach();
  });
});

describe('a file with kept content opened into a shared workbook', () => {
  it('reaches the peers: the room holds the sheets and the kept content, every peer\'s export keeps it, a late joiner has it, and the room\'s previous content is gone for everyone', async () => {
    const bytes = load('pivots-slicers.xlsx');
    const { a, b, detach } = await roomOf('kept-room');
    const { loss } = await importFromXlsx(bytes, a);
    expect(noted(loss.items)).toEqual([ROOM_REPLACED_ID]);
    await converge('b holds what a holds', [a, b], view);
    const ha = a.getCollabHandle()?.ydoc as Y.Doc;
    const t = getWorkbookYTypes(ha);
    expect(readSchemaVersion(ha)).toBe(COLLAB_SCHEMA_VERSION);
    expect(t.opaqueParts.size).toBe(a.opaqueParts.size);
    expect(t.sheetIds.length).toBe(a.getData().sheets.length);
    expect(t.meta.get('opaque')).toBeDefined();
    // (the opener's own export, a peer's export and a late joiner's are the same file's parts)
    const own = await names(a);
    expect(kept(own, /pivotTable|slicer/i).length).toBeGreaterThan(0);
    expect(kept(await names(b), /pivotTable|slicer/i)).toEqual(kept(own, /pivotTable|slicer/i));
    const c = new WorkbookImpl('c', 'C');
    const hc = await c.attachCollab(new InMemoryProvider(), identity('C'), { roomId: 'kept-room' });
    await converge('the late joiner holds the same', [a, c], view);
    expect(kept(await names(c), /pivotTable|slicer/i)).toEqual(kept(own, /pivotTable|slicer/i));
    // the room's earlier content is replaced on every peer, and the opener has no history step to undo into it
    expect(b.getSheet().getCell(0, 0)?.value).not.toBe('room');
    expect(b.getData().sheets.map((s) => s.name)).toEqual(a.getData().sheets.map((s) => s.name));
    expect(a.canUndo()).toBe(false);
    hc.detach();
    detach();
  });

  it('opened a second time, the first file\'s parts leave the room (the room holds only what the workbook holds), on the peers too, and the parts of a file opened again are the same', async () => {
    const { a, b, detach } = await roomOf('kept-twice');
    await importFromXlsx(load('charts.xlsx'), a);
    await converge('b holds what a holds', [a, b], view);
    const ydoc = a.getCollabHandle()?.ydoc as Y.Doc;
    const first = [...getWorkbookYTypes(ydoc).opaqueParts.keys()].sort();
    expect(first.length).toBeGreaterThan(0);
    expect([...b.opaqueParts.keys()].sort()).toEqual(first);
    // the same file again: a new generation holds it whole, so its parts are written again (the room never holds the old content's beside them); the same parts after it
    await importFromXlsx(load('charts.xlsx'), a);
    await converge('b holds what a holds', [a, b], view);
    expect([...getWorkbookYTypes(ydoc).opaqueParts.keys()].sort()).toEqual(first);
    // another file: its parts, and only its parts
    await importFromXlsx(load('pivots-slicers.xlsx'), a);
    await converge('b holds what a holds', [a, b], view);
    const second = [...a.opaqueParts.keys()].sort();
    expect([...getWorkbookYTypes(ydoc).opaqueParts.keys()].sort()).toEqual(second);
    expect(second.some((h) => first.includes(h))).toBe(false);
    expect([...b.opaqueParts.keys()].sort()).toEqual(second);
    expect(kept(await names(b), /chart/i)).toEqual([]);
    detach();
  });

  it('a file that keeps nothing replaces the room too (the kept content of the old workbook goes with it), and a workbook with nothing kept writes none of it', async () => {
    const { a, b, detach } = await roomOf('kept-none');
    await importFromXlsx(load('charts.xlsx'), a);
    await converge('b holds what a holds', [a, b], view);
    expect(b.opaque).toBeDefined();
    await importFromXlsx(load('cell-types.xlsx'), a);
    await converge('b holds what a holds', [a, b], view);
    const t = getWorkbookYTypes(a.getCollabHandle()?.ydoc as Y.Doc);
    expect(t.opaqueParts.size).toBe(0);
    expect(t.meta.get('opaque')).toBeUndefined();
    expect(b.opaque).toBeUndefined();
    expect(b.opaqueParts.size).toBe(0);
    expect(serializeYDocToData(a.getCollabHandle()?.ydoc as Y.Doc).sheets.length).toBe(b.getData().sheets.length);
    detach();
  });

  it.each([['A then B'], ['B then A']])('two peers open different files at the same moment, released %s: both end with one of the two files, whole, and the same parts', async (order) => {
    const pa = new GatedProvider();
    const pb = new GatedProvider();
    const { a, b, detach } = await roomOf(`kept-race-${order}`, (() => {
      const list = [pa, pb];
      return () => list.shift() as GatedProvider;
    })());
    pa.gate();
    pb.gate();
    await importFromXlsx(load('charts.xlsx'), a);
    await importFromXlsx(load('pivots-slicers.xlsx'), b);
    (order === 'A then B' ? [pa, pb] : [pb, pa]).forEach((p) => p.release());
    await converge('b holds what a holds', [a, b], view);
    expect([...b.opaqueParts.keys()].sort()).toEqual([...a.opaqueParts.keys()].sort());
    expect(await names(a)).toEqual(await names(b));
    // (a sheet of the file that lost is not in the room: no sheet of one file with the content of the other)
    const sheetsOf = (w: WorkbookImpl): string[] => w.getData().sheets.map((s) => s.id);
    expect(sheetsOf(b)).toEqual(sheetsOf(a));
    detach();
  });

  it('a peer that held the old parts takes the new ones and drops the old ones (its store is started again when parts leave the room, so the caps count what the room holds now)', async () => {
    const { a, b, detach } = await roomOf('kept-caps');
    await importFromXlsx(load('charts.xlsx'), a);
    await converge('b holds what a holds', [a, b], view);
    expect(b.opaqueParts.size).toBeGreaterThan(0);
    await importFromXlsx(load('pivots-slicers.xlsx'), a);
    await converge('b holds what a holds', [a, b], view);
    expect([...b.opaqueParts.keys()].sort()).toEqual([...a.opaqueParts.keys()].sort());
    expect(kept(await names(b), /pivotTable/)).not.toEqual([]);
    detach();
  });

  it('a read of the parts that is still running when a second open replaces them is dropped: the peer ends with the second file\'s parts only, none of the first\'s', async () => {
    const pa = new GatedProvider();
    const { a, b, detach } = await roomOf('kept-inflight', (() => {
      const list: InMemoryProvider[] = [pa, new InMemoryProvider()];
      return () => list.shift() as InMemoryProvider;
    })());
    pa.gate();
    await importFromXlsx(load('charts.xlsx'), a);
    const first = [...a.opaqueParts.keys()];
    await importFromXlsx(load('pivots-slicers.xlsx'), a);
    const second = [...a.opaqueParts.keys()].sort();
    // both updates reach the peer in the same turn: the first starts a read (hashing is asynchronous), the second removes what that read is about
    pa.release();
    await converge('b holds what a holds', [a, b], view);
    expect([...b.opaqueParts.keys()].sort()).toEqual(second);
    expect(first.some((h) => b.opaqueParts.has(h))).toBe(false);
    detach();
  });

  it('hostile content in the room is not trusted when it is read: a part under the wrong key, put there after a replacement, is not loaded', async () => {
    const { a, b, detach } = await roomOf('kept-hostile');
    await importFromXlsx(load('charts.xlsx'), a);
    await converge('b holds what a holds', [a, b], view);
    const before = [...b.opaqueParts.keys()].sort();
    getWorkbookYTypes(a.getCollabHandle()?.ydoc as Y.Doc).opaqueParts.set('0'.repeat(64), new Uint8Array([1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20]));
    await converge('b holds what a holds', [a, b], view);
    expect([...b.opaqueParts.keys()].sort()).toEqual(before);
    detach();
  });

  it('is stamped with the current schema version with the write, also when the room was a version 6 room, and the replacement is a plain function of the document (idempotent)', async () => {
    const doc = new Y.Doc();
    doc.getMap('meta').set('schemaVersion', 6);
    const wb = new WorkbookImpl('w', 'W');
    await importFromXlsx(load('charts.xlsx'), wb);
    replaceYDocFromData(doc, wb.getData(), null);
    expect(readSchemaVersion(doc)).toBe(COLLAB_SCHEMA_VERSION);
    const once = serializeYDocToData(doc);
    replaceYDocFromData(doc, wb.getData(), null);
    expect(serializeYDocToData(doc)).toEqual(once);
  });

  it('a workbook that is not shared writes nothing anywhere (and a CSV or an .xlsx opened into it is as before)', async () => {
    const wb = new WorkbookImpl('w', 'W');
    expect(() => wb._mirrorLoadToRoom()).not.toThrow();
    const { loss } = await importFromXlsx(load('charts.xlsx'), wb);
    expect(noted(loss.items)).toEqual([]);
  });
});
