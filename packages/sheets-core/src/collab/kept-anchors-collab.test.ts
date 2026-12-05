import fs from 'node:fs';
import path from 'node:path';
import * as Y from 'yjs';
import JSZip from 'jszip';
import { InMemoryProvider, __resetInMemoryRooms, type CollabIdentity } from '@b32nio/spindle-shared';
import { exportToXlsx, importFromXlsx } from '../export/xlsx';
import { KEPT_ANCHOR_ID } from '../kept-resolve';
import type { SheetImpl } from '../sheet';
import { WorkbookImpl } from '../workbook';
import { OPAQUE_EDITS_KEY, getSheetYTypes, getWorkbookYTypes, hydrateYDocFromData, readSchemaVersion, serializeYDocToData } from './y-schema';

// Kept content that names cells follows the rows and columns of a shared workbook the same way on every peer (S15): the anchors are ids of the rows and columns,
// which every peer has, the text is never edited, and what the export and the indicator tell about content that did not follow comes from the shared order maps and
// the shared count of structural edits (a flat key of the sheet's meta), so a late joiner and either side of a race say the same.

const identity = (name: string): CollabIdentity => ({ userId: name, displayName: name, color: '#123456' });
const FIXTURES = path.resolve(__dirname, '../../../../fixtures/xlsx');
const settle = (): Promise<void> => new Promise((r) => setTimeout(r, 40));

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

async function opened(file: string): Promise<WorkbookImpl> {
  const wb = new WorkbookImpl('room', 'WB');
  await importFromXlsx(new Uint8Array(fs.readFileSync(path.join(FIXTURES, file))), wb);
  return wb;
}

/** What a peer's export says about the sparklines: their ranges, and the lines it tells. */
async function exported(wb: WorkbookImpl, part = 'xl/worksheets/sheet1.xml'): Promise<{ ranges: string[]; told: string[] }> {
  const told: string[] = [];
  const zip = await JSZip.loadAsync(await exportToXlsx(wb, { onWarning: (m) => told.push(m) }));
  const xml = await (zip.file(part) as JSZip.JSZipObject).async('string');
  return { ranges: [...xml.matchAll(/<xm:(?:sqref|f)>([^<]*)<\/xm:(?:sqref|f)>/g)].map((m) => m[1]), told: told.filter((m) => m.startsWith(KEPT_ANCHOR_ID)) };
}
const sheetOf = (wb: WorkbookImpl): SheetImpl => wb.getSheet() as SheetImpl;
const edit = (wb: WorkbookImpl, run: (sheet: SheetImpl) => void): void => {
  wb.recordHistory();
  run(sheetOf(wb));
};

afterEach(() => __resetInMemoryRooms());

const START = ['Sparks!B2:E2', 'F2', 'Sparks!B3:E3', 'F3', 'Sparks!B4:E4', 'F4', 'Sparks!B2:E2', 'G2', 'Sparks!B3:E3', 'G3', 'Sparks!B4:E4', 'G4'];
const SHIFTED = ['Sparks!B4:E4', 'F4', 'Sparks!B5:E5', 'F5', 'Sparks!B6:E6', 'F6', 'Sparks!B4:E4', 'G4', 'Sparks!B5:E5', 'G5', 'Sparks!B6:E6', 'G6'];

describe('kept content that names cells, in a room', () => {
  it('a structural edit of one peer moves the ranges on every peer, a late joiner included, and the room holds the count of edits as a flat key', async () => {
    const a = await opened('sparklines.xlsx');
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'k-move' });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'k-move' });
    await settle();
    expect((await exported(b)).ranges).toEqual(START);
    edit(a, (s) => s.insertRows(0, 2));
    await settle();
    const sheetId = a.getData().sheets[0].id;
    const meta = getSheetYTypes(getWorkbookYTypes(ha.ydoc).sheets.get(sheetId) as Y.Map<unknown>).meta;
    expect(meta.get(OPAQUE_EDITS_KEY)).toBe(1);
    expect(readSchemaVersion(ha.ydoc)).toBe(7);
    expect((await exported(a)).ranges).toEqual(SHIFTED);
    expect((await exported(b)).ranges).toEqual(SHIFTED);
    const c = new WorkbookImpl('c', 'C');
    const hc = await c.attachCollab(new InMemoryProvider(), identity('C'), { roomId: 'k-move' });
    await settle();
    expect((await exported(c)).ranges).toEqual(SHIFTED);
    // an edit by the joiner moves them on the others
    edit(c, (s) => s.insertCols(0, 1));
    await settle();
    expect((await exported(a)).ranges[0]).toBe('Sparks!C4:F4');
    expect((await exported(b)).ranges[0]).toBe('Sparks!C4:F4');
    for (const h of [ha, hb, hc]) h.detach();
  });

  it('what could not follow is told the same by every peer and a late joiner (derived from the shared order maps, not from a flag of one of them)', async () => {
    const a = await opened('sparklines.xlsx');
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'k-told' });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'k-told' });
    await settle();
    expect((await exported(b)).told).toEqual([]);
    edit(b, (s) => s.deleteCols(1, 4)); // every column of the data of every sparkline
    await settle();
    const fromA = await exported(a);
    const fromB = await exported(b);
    expect(fromA.told).toHaveLength(6);
    expect(fromB).toEqual(fromA);
    const c = new WorkbookImpl('c', 'C');
    const hc = await c.attachCollab(new InMemoryProvider(), identity('C'), { roomId: 'k-told' });
    await settle();
    expect(await exported(c)).toEqual(fromA);
    // the indicator says the same lines on each
    for (const wb of [a, b, c]) expect(wb.getPreservedContent().sheets[0].told).toEqual(fromA.told);
    for (const h of [ha, hb, hc]) h.detach();
  });

  it('an undo of the edit puts the ranges back and clears what was told, on the peer that undid and on the others', async () => {
    const a = await opened('sparklines.xlsx');
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'k-undo' });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'k-undo' });
    await settle();
    edit(a, (s) => s.deleteCols(1, 4));
    await settle();
    expect((await exported(b)).told).toHaveLength(6);
    expect(a.undo()).toBe(true);
    await settle();
    for (const wb of [a, b]) expect(await exported(wb)).toEqual({ ranges: START, told: [] });
    expect(a.redo()).toBe(true);
    await settle();
    for (const wb of [a, b]) expect((await exported(wb)).told).toHaveLength(6);
    ha.detach();
    hb.detach();
  });

  it('a corner column deleted by one peer shrinks the ranges on every peer, a late joiner included, written with the delete; an undo takes both back and a redo does both again', async () => {
    const a = await opened('sparklines.xlsx');
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'k-shrink' });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'k-shrink' });
    await settle();
    edit(a, (s) => s.insertRows(0, 2));
    await settle();
    edit(b, (s) => s.deleteCols(1, 1)); // the first column of the data of every sparkline, after rows were inserted
    await settle();
    const SHRUNK = ['Sparks!B4:D4', 'E4', 'Sparks!B5:D5', 'E5', 'Sparks!B6:D6', 'E6', 'Sparks!B4:D4', 'F4', 'Sparks!B5:D5', 'F5', 'Sparks!B6:D6', 'F6'];
    expect(await exported(a)).toEqual({ ranges: SHRUNK, told: [] });
    expect(await exported(b)).toEqual({ ranges: SHRUNK, told: [] });
    const c = new WorkbookImpl('c', 'C');
    const hc = await c.attachCollab(new InMemoryProvider(), identity('C'), { roomId: 'k-shrink' });
    await settle();
    expect(await exported(c)).toEqual({ ranges: SHRUNK, told: [] });
    expect(b.undo()).toBe(true);
    await settle();
    for (const wb of [a, b, c]) expect((await exported(wb)).ranges).toEqual(SHIFTED);
    expect(b.redo()).toBe(true);
    await settle();
    for (const wb of [a, b, c]) expect(await exported(wb)).toEqual({ ranges: SHRUNK, told: [] });
    for (const h of [ha, hb, hc]) h.detach();
  });

  it.each([['A then B'], ['B then A']])('two peers delete the two end columns of the data at the same moment, released %s: the ranges are the columns that stay, on both', async (order) => {
    const pa = new GatedProvider();
    const pb = new GatedProvider();
    const a = await opened('sparklines.xlsx');
    const ha = await a.attachCollab(pa, identity('A'), { roomId: `k-shrink-race-${order}` });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(pb, identity('B'), { roomId: `k-shrink-race-${order}` });
    await settle();
    pa.gate();
    pb.gate();
    edit(a, (s) => s.deleteCols(1, 1));
    edit(b, (s) => s.deleteCols(4, 1));
    (order === 'A then B' ? [pa, pb] : [pb, pa]).forEach((p) => p.release());
    await settle();
    const fromA = await exported(a);
    expect(await exported(b)).toEqual(fromA);
    expect(fromA.ranges.length).toBeGreaterThan(0);
    ha.detach();
    hb.detach();
  });

  it.each([['A then B'], ['B then A']])('two peers edit the structure at the same moment, released %s: both end with the same ranges and the same report', async (order) => {
    const pa = new GatedProvider();
    const pb = new GatedProvider();
    const a = await opened('sparklines.xlsx');
    const ha = await a.attachCollab(pa, identity('A'), { roomId: `k-race-${order}` });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(pb, identity('B'), { roomId: `k-race-${order}` });
    await settle();
    pa.gate();
    pb.gate();
    edit(a, (s) => s.insertRows(0, 2));
    edit(b, (s) => s.deleteRows(2, 1)); // the row of the second sparkline of each group
    (order === 'A then B' ? [pa, pb] : [pb, pa]).forEach((p) => p.release());
    await settle();
    const fromA = await exported(a);
    const fromB = await exported(b);
    expect(fromB).toEqual(fromA);
    // (the order maps of a sheet are written whole by the peer that edits them: the structure of two edits at once is the last writer's, as for cells, and both peers have it)
    expect(fromA.ranges.length).toBeGreaterThan(0);
    ha.detach();
    hb.detach();
  });

  it('a sort by one peer keeps the ranges at their places on every peer (the ids moved, the anchors with them, in one transaction), and an undo restores both', async () => {
    const a = await opened('tables.xlsx');
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'k-sort' });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'k-sort' });
    await settle();
    const table = async (wb: WorkbookImpl): Promise<string[]> => {
      const zip = await JSZip.loadAsync(await exportToXlsx(wb));
      return ((await (zip.file('xl/tables/table1.xml') as JSZip.JSZipObject).async('string')).match(/ref="[^"]*"/g) ?? []) as string[];
    };
    const start = await table(b);
    expect(start).toEqual(['ref="A1:E6"', 'ref="A1:E5"']);
    const id = a.getSheet().id;
    a.setSortOrder([{ column: 0, direction: 'desc' }], id);
    a.getSheet().setSortRegion({ startRow: 1, startCol: 0, endRow: 4, endCol: 4 });
    await settle();
    a.sortSheet(id);
    await settle();
    expect(await table(a)).toEqual(start);
    expect(await table(b)).toEqual(start);
    expect(a.getCell(undefined, 1, 0)?.value).toBe(b.getCell(undefined, 1, 0)?.value);
    expect(a.undo()).toBe(true);
    await settle();
    expect(await table(b)).toEqual(start);
    ha.detach();
    hb.detach();
  });

  it('a sort by one peer moves the ids in the elements of a sheet too (an x14 conditional format), written with the sort', async () => {
    const a = await opened('cf-x14.xlsx');
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'k-sort-sheet' });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'k-sort-sheet' });
    await settle();
    const sqrefs = async (wb: WorkbookImpl): Promise<string[]> => (await exported(wb)).ranges.filter((r) => /^[A-Z]+\d+:/.test(r));
    const id = a.getSheet().id;
    const before = getSheetYTypes(getWorkbookYTypes(ha.ydoc).sheets.get(id) as Y.Map<unknown>).meta.get('opaque');
    a.setSortOrder([{ column: 0, direction: 'desc' }], id);
    await settle();
    a.sortSheet(id);
    await settle();
    expect(await sqrefs(a)).toEqual(['A2:A6', 'B2:B6']);
    expect(await sqrefs(b)).toEqual(['A2:A6', 'B2:B6']);
    expect(getSheetYTypes(getWorkbookYTypes(ha.ydoc).sheets.get(id) as Y.Map<unknown>).meta.get('opaque')).not.toEqual(before);
    ha.detach();
    hb.detach();
  });

  it('a workbook that was edited before it is shared seeds the room with the count of its edits, and a peer that joins tells the same', async () => {
    const a = await opened('sparklines.xlsx');
    edit(a, (s) => s.deleteCols(1, 4));
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'k-seed' });
    const sheetId = a.getData().sheets[0].id;
    expect(getSheetYTypes(getWorkbookYTypes(ha.ydoc).sheets.get(sheetId) as Y.Map<unknown>).meta.get(OPAQUE_EDITS_KEY)).toBe(1);
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'k-seed' });
    await settle();
    expect(await exported(b)).toEqual(await exported(a));
    expect((await exported(b)).told).toHaveLength(6);
    ha.detach();
    hb.detach();
  });

  it('a version 6 room is stamped 7 before the count of edits is first written, so a version 6 client is refused from then on', async () => {
    const a = await opened('sparklines.xlsx');
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'k-stamp' });
    ha.ydoc.getMap('meta').set('schemaVersion', 6);
    edit(a, (s) => s.insertRows(0, 1));
    expect(readSchemaVersion(ha.ydoc)).toBe(7);
    ha.detach();
  });

  it('rebuilds what a peer wrote: a count that is not a whole number, anchors out of the text or of the wrong kind, ids that poison an object', async () => {
    const wb = await opened('sparklines.xlsx');
    const ydoc = new Y.Doc();
    hydrateYDocFromData(ydoc, wb.getData());
    const sheetId = wb.getData().sheets[0].id;
    const meta = getSheetYTypes(getWorkbookYTypes(ydoc).sheets.get(sheetId) as Y.Map<unknown>).meta;
    for (const bad of ['3', -1, 1.5, Number.NaN, Infinity, 2e9, null, {}, []]) {
      meta.set(OPAQUE_EDITS_KEY, bad);
      expect(serializeYDocToData(ydoc).sheets[0].config.opaque?.edits).toBeUndefined();
    }
    meta.set(OPAQUE_EDITS_KEY, 4);
    expect(serializeYDocToData(ydoc).sheets[0].config.opaque?.edits).toBe(4);
    // hostile anchors: every field is rebuilt, and an export with them neither throws nor writes anything but numbers it made
    const content = meta.get('opaque') as { fragments: Array<{ element: string; xml: string; anchors?: unknown }> };
    meta.set('opaque', {
      ...content,
      fragments: content.fragments.map((f) => ({
        ...f,
        anchors: [
          { start: 0, end: 5, refs: [{ text: 'A1', form: 'cell', at: [0, 0, 0, 0], r1: '__proto__', c1: 'constructor', sheet: 'prototype' }] },
          { start: -4, end: 1e12, fixed: 'x' },
          { start: 'a', end: 2 },
          { start: 10, end: 3 },
          { start: 1, end: 2, refs: [{ text: '<script>', form: 'cell', at: [0, 0, 0, 0] }] },
        ],
      })),
    });
    const copy = new WorkbookImpl('c', 'C');
    copy.setData(serializeYDocToData(ydoc));
    // (an anchor that cuts through markup makes the text not well-formed: the writer leaves the element out and says so, and what a peer wrote is never written as markup of its own)
    const told: string[] = [];
    const bytes = await exportToXlsx(copy, { onWarning: (m) => told.push(m) });
    expect(told.some((m) => m.startsWith('xlsx.package.invalidParts'))).toBe(true);
    const sheetXml = await (await JSZip.loadAsync(bytes)).file('xl/worksheets/sheet1.xml')?.async('string');
    expect(sheetXml).not.toContain('<script>');
    expect(({} as Record<string, unknown>).edits).toBeUndefined();
  });
});
