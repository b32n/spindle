import fs from 'node:fs';
import path from 'node:path';
import * as Y from 'yjs';
import JSZip from 'jszip';
import { InMemoryProvider, __resetInMemoryRooms, type CollabIdentity } from '@b32nio/spindle-shared';
import { exportToXlsx, importFromXlsx } from '../export/xlsx';
import { filterHiddenRowsOf } from '../features/filter';
import { roomObjectsItem } from '../export/xlsx-opaque';
import { KEPT_ANCHOR_ID } from '../kept-resolve';
import { MAX_ROOM_OBJECTS, type SheetObject } from '../objects';
import { MAX_OPAQUE_PART_BYTES } from '../opaque';
import type { SheetImpl } from '../sheet';
import { WorkbookImpl } from '../workbook';
import { converge, waitFor } from '../test-support/wait-for';
import { CollabBlockedError, getCollabBlockers } from './blockers';
import {
  COLLAB_SCHEMA_VERSION,
  CollabSchemaVersionError,
  OBJECTS_REST_KEY,
  OBJECT_KEY_PREFIX,
  assertSchemaVersion,
  getSheetYTypes,
  getWorkbookYTypes,
  hydrateYDocFromData,
  readSchemaVersion,
  readSheetObjects,
  serializeYDocToData,
  writeSheetObjects,
} from './y-schema';

// Schema 8 (S16): the objects of a kept drawing in the Y layout. One flat key of the sheet's meta for each object (`object:<id>`), written when a file is opened and again only to follow a
// sort, never edited in place: where an object is now is read from the order maps and the heirs of deleted corners, which every peer has. Peers converge in either order of release, a
// version 7 client is refused once a room holds an object, and every value read from a peer is rebuilt.

const identity = (name: string): CollabIdentity => ({ userId: name, displayName: name, color: '#123456' });
const FIXTURES = path.resolve(__dirname, '../../../../fixtures/xlsx');
const load = (name: string): Uint8Array => new Uint8Array(fs.readFileSync(path.join(FIXTURES, name)));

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

async function opened(file = 'grid-objects.xlsx'): Promise<WorkbookImpl> {
  const wb = new WorkbookImpl('room', 'WB');
  await importFromXlsx(load(file), wb);
  return wb;
}
const sheetOf = (wb: WorkbookImpl): SheetImpl => wb.getSheet() as SheetImpl;
const edit = (wb: WorkbookImpl, run: (sheet: SheetImpl) => void): void => {
  wb.recordHistory();
  run(sheetOf(wb));
};
/** Where each object of a peer's sheet is now, by name (the ids of rows are shared, so the places compare across peers). */
const placed = (wb: WorkbookImpl): ReturnType<SheetImpl['getResolvedObjects']> => sheetOf(wb).getResolvedObjects(filterHiddenRowsOf(sheetOf(wb), wb));
const where = (wb: WorkbookImpl): unknown =>
  placed(wb)
    .map((r) => [r.object.name, r.from && [r.from.row, r.from.col, r.from.rowOff, r.from.colOff], r.to && [r.to.row, r.to.col], r.stays ?? null]);
/** Every corner of every object of a peer's sheet, offsets and all, and why it stays. */
const exact = (wb: WorkbookImpl): unknown =>
  placed(wb)
    .map((r) => [r.object.name, r.from && Object.values(r.from), r.to && Object.values(r.to), r.stays ?? null]);
/**
 * What oneCell and absolute promise, from the sizes the sheet has now, added up row by row: "Cropped photo" (oneCell) is as long and as wide (in distance) as the file made it, and "Callout"
 * (absolute) begins where it did, wherever the rows and columns around them went and whatever they were made.
 */
function keepsItsDistance(wb: WorkbookImpl): void {
  const sheet = sheetOf(wb);
  const rowsTo = (n: number): number => Array.from({ length: n }, (_, i) => Math.round(sheet.objectLines(filterHiddenRowsOf(sheet, wb)).rows.size(i) * 9525)).reduce((a, b) => a + b, 0);
  const colsTo = (n: number): number => Array.from({ length: n }, (_, i) => Math.round(sheet.objectLines(filterHiddenRowsOf(sheet, wb)).cols.size(i) * 9525)).reduce((a, b) => a + b, 0);
  const at = (c: { row: number; col: number; rowOff: number; colOff: number }): { x: number; y: number } => ({ x: colsTo(c.col) + c.colOff, y: rowsTo(c.row) + c.rowOff });
  const photo = placed(wb).find((r) => r.object.name === 'Cropped photo');
  const callout = placed(wb).find((r) => r.object.name === 'Callout');
  const [pBox, cBox] = [photo?.object.anchor.box, callout?.object.anchor.box];
  if (photo?.stays === undefined && photo?.from && photo.to && pBox) {
    expect([at(photo.to).x - at(photo.from).x, at(photo.to).y - at(photo.from).y]).toEqual([pBox.cx, pBox.cy]);
  }
  if (callout?.from && callout.to && cBox) {
    expect([at(callout.from).x, at(callout.from).y]).toEqual([cBox.x, cBox.y]);
    expect([at(callout.to).x - cBox.x, at(callout.to).y - cBox.y]).toEqual([cBox.cx, cBox.cy]);
  }
}

/** The `[col, row]` of each anchor corner in a drawing's text (`from`, then `to`), by the name of the object. */
function writtenCorners(drawing: string): Record<string, Array<[number, number]>> {
  const out: Record<string, Array<[number, number]>> = {};
  for (const anchor of drawing.matchAll(/<xdr:(?:one|two|absolute)(?:Cell)?Anchor\b.*?<\/xdr:(?:one|two|absolute)(?:Cell)?Anchor>/g)) {
    out[/<xdr:cNvPr [^>]*name="([^"]*)"/.exec(anchor[0])![1]] = [...anchor[0].matchAll(/<xdr:(?:from|to)><xdr:col>(\d+)<\/xdr:col><xdr:colOff>-?\d+<\/xdr:colOff><xdr:row>(\d+)<\/xdr:row>/g)].map((m): [number, number] => [Number(m[1]), Number(m[2])]);
  }
  return out;
}

const drawingOf = async (wb: WorkbookImpl): Promise<{ text: string; told: string[] }> => {
  const told: string[] = [];
  const zip = await JSZip.loadAsync(await exportToXlsx(wb, { onWarning: (m) => told.push(m) }));
  return { text: await (zip.file('xl/drawings/drawing1.xml') as JSZip.JSZipObject).async('string'), told: told.filter((m) => m.startsWith(KEPT_ANCHOR_ID) && !/part xl\/charts/.test(m)) };
};
const objectKeys = (meta: Y.Map<unknown>): string[] => [...meta.keys()].filter((k) => k.startsWith(OBJECT_KEY_PREFIX)).sort();

/** Wait until the peers show the same of the objects (by name, where they are, every corner, the text of the drawing they export), and until that no longer changes. */
const sameNames = (peers: WorkbookImpl[]): Promise<void> => converge('the peers hold the same objects', peers, (w) => sheetOf(w).getObjects().map((o) => o.name));
const sameWhere = (peers: WorkbookImpl[]): Promise<void> => converge('the peers place the objects the same', peers, where);
const sameExact = (peers: WorkbookImpl[]): Promise<void> => converge('the peers have the same corners', peers, exact);
const sameDrawing = (peers: WorkbookImpl[]): Promise<void> => converge('the peers export the same drawing', peers, async (w) => (await drawingOf(w)).text);

afterEach(() => __resetInMemoryRooms());

describe('schema 8: the objects in the Y layout', () => {
  it('is version 11 (schema 8 added the objects); a hydrated room holds each object as a flat key of its sheet’s meta, a version 7 client refuses it, and nothing is a nested map', async () => {
    expect(COLLAB_SCHEMA_VERSION).toBe(11);
    const wb = await opened();
    const ydoc = new Y.Doc();
    hydrateYDocFromData(ydoc, wb.getData());
    expect(readSchemaVersion(ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    expect(() => assertSchemaVersion(ydoc, 7)).toThrow(CollabSchemaVersionError);
    const meta = getSheetYTypes(getWorkbookYTypes(ydoc).sheets.get(wb.getData().sheets[0].id) as Y.Map<unknown>).meta;
    expect(objectKeys(meta)).toEqual(Array.from({ length: 8 }, (_, i) => `object:o0000${i + 1}`));
    for (const v of meta.values()) expect(v instanceof Y.AbstractType).toBe(false);
    // (the drawing was read and nothing is left over: written as 0, a flat key like the count)
    expect(meta.get(OBJECTS_REST_KEY)).toBe(0);
    // the objects come back as they went in
    const back = serializeYDocToData(ydoc);
    expect(back.sheets[0].config.objects).toEqual(sheetOf(wb).getObjects());
    // a workbook with nothing in a drawing writes none of it
    const empty = new WorkbookImpl('b', 'B');
    const bare = new Y.Doc();
    hydrateYDocFromData(bare, empty.getData());
    expect(objectKeys(getSheetYTypes(getWorkbookYTypes(bare).sheets.get(empty.getData().sheets[0].id) as Y.Map<unknown>).meta)).toEqual([]);
  });

  it('writes the count of anchors that are not objects as its own flat key', async () => {
    const wb = new WorkbookImpl('room', 'WB');
    await importFromXlsx(load('grid-objects.xlsx'), wb, { limits: { maxObjects: 2 } });
    const ydoc = new Y.Doc();
    hydrateYDocFromData(ydoc, wb.getData());
    const meta = getSheetYTypes(getWorkbookYTypes(ydoc).sheets.get(wb.getData().sheets[0].id) as Y.Map<unknown>).meta;
    expect(objectKeys(meta)).toHaveLength(2);
    expect(meta.get(OBJECTS_REST_KEY)).toBe(6);
    expect(serializeYDocToData(ydoc).sheets[0].config.objectsRest).toBe(6);
  });

  it('reads only valid objects whose id is the key’s, in the order of the keys by code unit, up to the cap, and rebuilds every value', async () => {
    const wb = await opened();
    const ydoc = new Y.Doc();
    hydrateYDocFromData(ydoc, wb.getData());
    const meta = getSheetYTypes(getWorkbookYTypes(ydoc).sheets.get(wb.getData().sheets[0].id) as Y.Map<unknown>).meta;
    const good = sheetOf(wb).getObjects()[0];
    ydoc.transact(() => {
      meta.set('object:__proto__', { ...good, id: '__proto__' });
      meta.set('object:constructor', { ...good, id: 'constructor' });
      meta.set('object:liar', { ...good, id: 'someoneelse' });
      meta.set('object:o99', 'not an object');
      meta.set('object:o98', { ...good, id: 'o98', anchor: { type: 'twoCell' } });
      meta.set('object:o97', { ...good, id: 'o97', kind: '<script>' });
      meta.set('object:o96', [1, 2, 3]);
      meta.set('object:o95', null);
      meta.set('object:o94', { ...good, id: 'o94', name: { toString: 'x' }, extra: { __proto__: { polluted: true } } });
      meta.set(OBJECTS_REST_KEY, -4);
    });
    const read = readSheetObjects(meta);
    expect(read.objects?.map((o) => o.id)).toEqual(['o00001', 'o00002', 'o00003', 'o00004', 'o00005', 'o00006', 'o00007', 'o00008', 'o94']);
    expect(read.objects?.find((o) => o.id === 'o94')?.name).toBeUndefined();
    expect(read.rest).toBeUndefined();
    expect(({} as Record<string, unknown>).polluted).toBeUndefined();
    // over the cap, every peer reads the same first ones
    expect(readSheetObjects(meta, 3).objects?.map((o) => o.id)).toEqual(['o00001', 'o00002', 'o00003']);
    expect(readSheetObjects(meta, 0).objects).toBeUndefined();
    ydoc.transact(() => objectKeys(meta).forEach((k) => meta.delete(k)));
    expect(readSheetObjects(meta)).toEqual({ objects: undefined, rest: undefined });
    // the count a peer wrote is read only when it is a whole number from 0 up to a bound: 0 is read as 0, anything else as never read
    for (const [value, rest] of [[0, 0], [7, 7], [-1, undefined], [1.5, undefined], [NaN, undefined], ['0', undefined], [{ valueOf: 0 }, undefined], [[0], undefined], [null, undefined], [1e9, undefined]] as const) {
      ydoc.transact(() => meta.set(OBJECTS_REST_KEY, value));
      expect(readSheetObjects(meta).rest).toBe(rest);
    }
  });

  it('reads at most MAX_ROOM_OBJECTS over all the sheets of a room, the first ones in the order of the sheets, and counts the rest as anchors that stay: a peer cannot make a room carry more by spreading objects over sheets', async () => {
    const wb = await opened();
    wb.addSheet('Second');
    const ydoc = new Y.Doc();
    hydrateYDocFromData(ydoc, wb.getData());
    const good = sheetOf(wb).getObjects()[0];
    const ids = getWorkbookYTypes(ydoc).sheetIds.toArray();
    expect(ids).toHaveLength(2);
    const metaOf = (id: string): Y.Map<unknown> => getSheetYTypes(getWorkbookYTypes(ydoc).sheets.get(id) as Y.Map<unknown>).meta;
    // 12,000 objects on each of two sheets (each under the cap of a sheet, 20,000), and a count of anchors the second sheet already had
    ydoc.transact(() => {
      for (const id of ids) {
        const meta = metaOf(id);
        objectKeys(meta).forEach((k) => meta.delete(k));
        for (let i = 1; i <= 12_000; i++) meta.set(`${OBJECT_KEY_PREFIX}o${String(i).padStart(5, '0')}`, { ...good, id: `o${String(i).padStart(5, '0')}` });
      }
      metaOf(ids[1]).set(OBJECTS_REST_KEY, 5);
    });
    const data = serializeYDocToData(ydoc);
    expect(data.sheets.map((s) => [s.config.objects?.length, s.config.objectsRest])).toEqual([[12_000, 0], [MAX_ROOM_OBJECTS - 12_000, 5 + 12_000 - (MAX_ROOM_OBJECTS - 12_000)]]);
    // the same on every read: the first objects of the second sheet are the ones kept
    expect(data.sheets[1].config.objects?.[0].id).toBe('o00001');
    expect(data.sheets[1].config.objects?.[MAX_ROOM_OBJECTS - 12_000 - 1]?.id).toBe(`o${String(MAX_ROOM_OBJECTS - 12_000).padStart(5, '0')}`);
  });

  it('writes an object and a count, and skips what is not valid', () => {
    const doc = new Y.Doc();
    const meta = doc.getMap<unknown>('m');
    writeSheetObjects(meta, [{ id: 'bad' } as unknown as SheetObject], 3);
    expect([...meta.keys()]).toEqual([OBJECTS_REST_KEY]);
    for (const v of [undefined, -1, 1.5, NaN, Infinity]) writeSheetObjects(meta, [], v);
    expect(meta.get(OBJECTS_REST_KEY)).toBe(3);
    // zero is a count: the drawing was read and nothing is left over
    writeSheetObjects(meta, [], 0);
    expect(meta.get(OBJECTS_REST_KEY)).toBe(0);
    expect(readSheetObjects(meta).rest).toBe(0);
  });
});

describe('a room that holds objects', () => {
  it('a creator seeds them, a joiner and a late joiner have them in the same places, and an insert by one moves them for all (nothing is written for it)', async () => {
    const a = await opened();
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'o-move' });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'o-move' });
    await sameNames([a, b]);
    expect(where(b)).toEqual(where(a));
    expect(sheetOf(b).getObjects()).toHaveLength(8);
    const keys = (): string[] => objectKeys(getSheetYTypes(getWorkbookYTypes(ha.ydoc).sheets.get(sheetOf(a).id) as Y.Map<unknown>).meta);
    const before = keys();
    edit(a, (s) => s.insertRows(3, 2));
    await sameWhere([a, b]);
    expect(where(b)).toEqual(where(a));
    expect(sheetOf(b).getResolvedObjects()[0].from?.row).toBe(10);
    // (the structure of the sheet is written, an object is not)
    expect(keys()).toEqual(before);
    const late = new WorkbookImpl('late', 'L');
    const hl = await late.attachCollab(new InMemoryProvider(), identity('L'), { roomId: 'o-move' });
    await sameWhere([a, late]);
    expect(where(late)).toEqual(where(a));
    expect((await drawingOf(late)).text).toBe((await drawingOf(a)).text);
    [ha, hb, hl].forEach((h) => h.detach());
  });

  it.each([['A then B', [0, 1]], ['B then A', [1, 0]]] as Array<[string, number[]]>)('a peer that points the span of one object at the corner of another (the chart\'s from is the Callout\'s from element) while another peer inserts rows above both, released %s: both objects stay where the file had them and are told, every other object moves, and the drawing is the same on every peer', async (_name, release) => {
    const gates = [new GatedProvider(), new GatedProvider()];
    const a = await opened();
    const ha = await a.attachCollab(gates[0], identity('A'), { roomId: `o-span-${release.join('')}` });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(gates[1], identity('B'), { roomId: `o-span-${release.join('')}` });
    await sameNames([a, b]);
    const original = writtenCorners((await drawingOf(await opened())).text);
    const [chart, callout] = ['Sales chart', 'Callout'].map((n) => sheetOf(a).getObjects().find((o) => o.name === n) as SheetObject);
    const metaB = getSheetYTypes(getWorkbookYTypes(hb.ydoc).sheets.get(sheetOf(b).id) as Y.Map<unknown>).meta;
    gates.forEach((g) => g.gate());
    // (the peer's value is well formed in every way: the span is a from element that holds, only it is not the chart's own)
    hb.ydoc.transact(() => metaB.set(`${OBJECT_KEY_PREFIX}${chart.id}`, { ...chart, spans: { ...chart.spans, from: callout.spans.from } }));
    edit(a, (s) => s.insertRows(0, 3));
    release.forEach((i) => gates[i].release());
    await sameWhere([a, b]);
    expect(where(a)).toEqual(where(b));
    const [fromA, fromB] = [await drawingOf(a), await drawingOf(b)];
    expect(fromB.text).toBe(fromA.text);
    expect(fromB.told).toEqual(fromA.told);
    const written = writtenCorners(fromA.text);
    // (the chart and the Callout are where the file had them, both corners; the others moved down three rows)
    expect(written['Sales chart']).toEqual(original['Sales chart']);
    expect(written.Callout).toEqual(original.Callout);
    expect(written['Red square']).toEqual(original['Red square'].map(([c, r]) => [c, r + 3]));
    expect(written['Note box']).toEqual(original['Note box'].map(([c, r]) => [c, r + 3]));
    expect(fromA.told.filter((m) => /chart "Sales chart"|shape "Callout"/.test(m)).map((m) => /(chart "Sales chart"|shape "Callout")/.exec(m)![1]).sort()).toEqual(['chart "Sales chart"', 'shape "Callout"']);
    [ha, hb].forEach((h) => h.detach());
  });

  it.each([['A then B', [0, 1]], ['B then A', [1, 0]]] as Array<[string, number[]]>)('an insert above an object and a delete of one of its corner rows at the same moment, released %s: every peer has the same objects in the same places and writes the same drawing', async (_order, release) => {
    const gates = [new GatedProvider(), new GatedProvider()];
    const a = await opened();
    const ha = await a.attachCollab(gates[0], identity('A'), { roomId: `o-race-${release.join('')}` });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(gates[1], identity('B'), { roomId: `o-race-${release.join('')}` });
    await sameNames([a, b]);
    gates.forEach((g) => g.gate());
    edit(a, (s) => s.insertRows(0, 3));
    // row 8 is the top row of three pictures and of the first corner row of "Cropped photo"
    edit(b, (s) => s.deleteRows(8, 1));
    release.forEach((i) => gates[i].release());
    await sameWhere([a, b]);
    expect(where(a)).toEqual(where(b));
    const [fromA, fromB] = [await drawingOf(a), await drawingOf(b)];
    expect(fromA.text).toBe(fromB.text);
    expect(fromA.told).toEqual(fromB.told);
    const late = new WorkbookImpl('late', 'L');
    const hl = await late.attachCollab(new InMemoryProvider(), identity('L'), { roomId: `o-race-${release.join('')}` });
    await sameWhere([a, late]);
    expect(where(late)).toEqual(where(a));
    // no object is left without a place: each is where its cells are, or says why it stays
    for (const r of sheetOf(a).getResolvedObjects()) expect(r.stays === undefined || r.stays === 'deleted' || r.stays === 'absent').toBe(true);
    [ha, hb, hl].forEach((h) => h.detach());
  });

  it.each([['A then B', [0, 1]], ['B then A', [1, 0]]] as Array<[string, number[]]>)('two peers delete the rows an object covers, one the top ones and one the bottom ones, released %s: the same object on both, not wholly deleted', async (_order, release) => {
    const gates = [new GatedProvider(), new GatedProvider()];
    const a = await opened();
    const ha = await a.attachCollab(gates[0], identity('A'), { roomId: `o-two-${release.join('')}` });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(gates[1], identity('B'), { roomId: `o-two-${release.join('')}` });
    await sameNames([a, b]);
    gates.forEach((g) => g.gate());
    // "Cropped photo" covers rows 8 to 11
    edit(a, (s) => s.deleteRows(8, 1));
    edit(b, (s) => s.deleteRows(11, 1));
    release.forEach((i) => gates[i].release());
    await sameWhere([a, b]);
    expect(where(a)).toEqual(where(b));
    expect((await drawingOf(a)).text).toBe((await drawingOf(b)).text);
    [ha, hb].forEach((h) => h.detach());
  });

  it.each([['A then B', [0, 1]], ['B then A', [1, 0]]] as Array<[string, number[]]>)('a peer points the span of an object at a picture element and at a whole anchor, released %s: the drawing every peer writes is well-formed with those elements intact', async (_order, release) => {
    const gates = [new GatedProvider(), new GatedProvider()];
    const a = await opened();
    const original = (await drawingOf(a)).text;
    const ha = await a.attachCollab(gates[0], identity('A'), { roomId: `o-span-${release.join('')}` });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(gates[1], identity('B'), { roomId: `o-span-${release.join('')}` });
    await sameNames([a, b]);
    gates.forEach((g) => g.gate());
    // the hostile peer writes through the real binding's document: two objects whose corner spans are the whole <xdr:pic> and the whole <xdr:oneCellAnchor> of the drawing (elements a patch would replace if the tag were not checked)
    const frame = /<xdr:pic>[\s\S]*?<\/xdr:pic>/.exec(original) as RegExpExecArray;
    const anchor = /<xdr:oneCellAnchor>[\s\S]*?<\/xdr:oneCellAnchor>/.exec(original) as RegExpExecArray;
    const metaB = getSheetYTypes(getWorkbookYTypes(hb.ydoc).sheets.get(sheetOf(b).id) as Y.Map<unknown>).meta;
    const [first, second] = sheetOf(b).getObjects();
    hb.ydoc.transact(() => {
      metaB.set(`${OBJECT_KEY_PREFIX}${first.id}`, { ...first, spans: { ...first.spans, from: { start: frame.index, end: frame.index + frame[0].length, tag: 'xdr:pic' } } });
      metaB.set(`${OBJECT_KEY_PREFIX}${second.id}`, { ...second, spans: { ...second.spans, from: { start: anchor.index, end: anchor.index + anchor[0].length, tag: 'xdr:oneCellAnchor' } } });
    });
    edit(a, (s) => s.insertRows(0, 2));
    release.forEach((i) => gates[i].release());
    await sameDrawing([a, b]);
    for (const wb of [a, b]) {
      const { text } = await drawingOf(wb);
      expect(text).toContain(frame[0]);
      expect(text.split('<xdr:pic>').length).toBe(original.split('<xdr:pic>').length);
      expect(text.split('<xdr:oneCellAnchor>').length).toBe(original.split('<xdr:oneCellAnchor>').length);
      // well-formed: every start tag is closed by its own end tag, in order
      const stack: string[] = [];
      for (const m of text.matchAll(/<(\/?)([A-Za-z][\w:.-]*)[^>]*?(\/?)>/g)) {
        if (m[3] === '/') continue;
        if (m[1] === '') stack.push(m[2]);
        else expect(stack.pop()).toBe(m[2]);
      }
      expect(stack).toEqual([]);
    }
    [ha, hb].forEach((h) => h.detach());
  });

  it.each([['A then B', [0, 1]], ['B then A', [1, 0]]] as Array<[string, number[]]>)('a peer makes the span of a corner run from the first <xdr:from> to the last </xdr:from> of the drawing, released %s: no object between them is erased, on any peer, in the export', async (_order, release) => {
    const gates = [new GatedProvider(), new GatedProvider()];
    const a = await opened();
    const original = (await drawingOf(a)).text;
    const ha = await a.attachCollab(gates[0], identity('A'), { roomId: `o-wide-${release.join('')}` });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(gates[1], identity('B'), { roomId: `o-wide-${release.join('')}` });
    await sameNames([a, b]);
    gates.forEach((g) => g.gate());
    const first = original.indexOf('<xdr:from>');
    // (the furthest `</xdr:from>` within the length a corner can be: the span covers other objects' corners and shapes but is short enough for the length bound to let it through)
    let last = first;
    for (let at = original.indexOf('</xdr:from>', first); at >= 0 && at + 11 - first <= 1000; at = original.indexOf('</xdr:from>', at + 1)) last = at + '</xdr:from>'.length;
    expect(original.slice(first, last).split('<xdr:from>').length).toBeGreaterThan(2);
    const metaB = getSheetYTypes(getWorkbookYTypes(hb.ydoc).sheets.get(sheetOf(b).id) as Y.Map<unknown>).meta;
    const [one] = sheetOf(b).getObjects();
    // (and, so that the span is not caught by the objects it covers, which would overlap it, the peer removes those objects from the shared sheet: their anchors are still in the drawing, which is what must stay)
    const covered = sheetOf(b).getObjects().filter((o) => o.id !== one.id && o.spans.from !== undefined && o.spans.from.start >= first && o.spans.from.end <= last);
    expect(covered.length).toBeGreaterThan(0);
    hb.ydoc.transact(() => {
      metaB.set(`${OBJECT_KEY_PREFIX}${one.id}`, { ...one, spans: { ...one.spans, from: { start: first, end: last, tag: 'xdr:from' } } });
      for (const o of covered) metaB.delete(`${OBJECT_KEY_PREFIX}${o.id}`);
    });
    edit(a, (s) => s.insertRows(0, 2));
    release.forEach((i) => gates[i].release());
    await sameDrawing([a, b]);
    const count = (text: string, tag: string): number => text.split(`<${tag}`).length - 1;
    for (const wb of [a, b]) {
      const { text } = await drawingOf(wb);
      // every element of the original is still there (the corners of the honest objects moved, nothing between them was replaced)
      for (const tag of ['xdr:from', 'xdr:to', 'xdr:pic', 'xdr:sp', 'xdr:graphicFrame', 'xdr:oneCellAnchor', 'xdr:twoCellAnchor', 'xdr:absoluteAnchor', 'xdr:col>', 'xdr:row>']) expect([tag, count(text, tag)]).toEqual([tag, count(original, tag)]);
    }
    [ha, hb].forEach((h) => h.detach());
  });

  it.each([['A then B', [0, 1]], ['B then A', [1, 0]]] as Array<[string, number[]]>)('editAs oneCell and absolute: an insert inside them by one peer and a delete of a corner row by the other, released %s: the same places and the same drawing on every peer and a late joiner, the oneCell picture keeps its extent and the absolute callout its cells', async (_order, release) => {
    const gates = [new GatedProvider(), new GatedProvider()];
    const room = `o-edit-${release.join('')}`;
    const a = await opened();
    const ha = await a.attachCollab(gates[0], identity('A'), { roomId: room });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(gates[1], identity('B'), { roomId: room });
    await sameNames([a, b]);
    gates.forEach((g) => g.gate());
    // rows 9 and 14 (0-based) are inside "Cropped photo" (8 to 11) and the callout (13 to 16); row 8 is the top corner row of the picture, row 16 the bottom corner row of the callout
    edit(a, (s) => {
      s.insertRows(9, 2);
      s.insertRows(15, 1);
    });
    edit(b, (s) => {
      s.deleteRows(8, 1);
      s.deleteRows(16, 1);
    });
    release.forEach((i) => gates[i].release());
    await sameWhere([a, b]);
    expect(where(a)).toEqual(where(b));
    const late = new WorkbookImpl('late', 'L');
    const hl = await late.attachCollab(new InMemoryProvider(), identity('L'), { roomId: room });
    await sameWhere([a, late]);
    expect(where(late)).toEqual(where(a));
    const [fromA, fromB, fromLate] = [await drawingOf(a), await drawingOf(b), await drawingOf(late)];
    expect(fromA.text).toBe(fromB.text);
    expect(fromA.text).toBe(fromLate.text);
    expect(fromA.told).toEqual(fromB.told);
    for (const wb of [a, b, late]) {
      const photo = sheetOf(wb).getResolvedObjects().find((r) => r.object.name === 'Cropped photo');
      const callout = sheetOf(wb).getResolvedObjects().find((r) => r.object.name === 'Callout');
      // the picture is three rows tall as the file had it where it is placed (or, when the two edits left its top row with no place to be, where the file had it: the same on every peer, as the plain two-cell ones do); the callout is at the rows and columns of the file
      expect([undefined, 'deleted']).toContain(photo?.stays);
      expect(photo?.stays === undefined ? (photo?.to?.row as number) - (photo?.from?.row as number) : 3).toBe(3);
      expect(callout).toMatchObject({ from: { row: 13, col: 7 }, to: { row: 16, col: 9 } });
      expect(callout?.stays).toBeUndefined();
    }
    [ha, hb, hl].forEach((h) => h.detach());
  });

  it.each([['A then B', [0, 1]], ['B then A', [1, 0]]] as Array<[string, number[]]>)('a filter by one peer that hides rows above and inside the objects, a row made taller and a delete by the other, released %s: the same corners and the same drawing on every peer and a late joiner; oneCell keeps its size and absolute its distance over the rows that show', async (_order, release) => {
    const gates = [new GatedProvider(), new GatedProvider()];
    const room = `o-filter-${release.join('')}`;
    const a = await opened();
    const ha = await a.attachCollab(gates[0], identity('A'), { roomId: room });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(gates[1], identity('B'), { roomId: room });
    await sameNames([a, b]);
    gates.forEach((g) => g.gate());
    // (a filter that shows only "show": rows 1 to 11, above and inside the pictures, are hidden, as the file would write them)
    a.recordHistory();
    for (let r = 6; r < 24; r++) a.setCellValue(undefined, r, 0, r < 12 ? 'hide' : 'show');
    a.setFilter(0, { column: 0, type: 'text', criteria: { type: 'equals', value: 'show' } } as never);
    edit(b, (s) => {
      s.setRowHeight(10, 60);
      s.deleteRows(16, 1);
    });
    release.forEach((i) => gates[i].release());
    await sameExact([a, b]);
    expect(filterHiddenRowsOf(sheetOf(a), a).size).toBeGreaterThan(10);
    expect(exact(a)).toEqual(exact(b));
    const late = new WorkbookImpl('late', 'L');
    const hl = await late.attachCollab(new InMemoryProvider(), identity('L'), { roomId: room });
    await sameExact([a, late]);
    expect(exact(late)).toEqual(exact(a));
    const [fromA, fromB, fromLate] = [await drawingOf(a), await drawingOf(b), await drawingOf(late)];
    expect(fromA.text).toBe(fromB.text);
    expect(fromA.text).toBe(fromLate.text);
    expect(fromA.told).toEqual(fromB.told);
    for (const wb of [a, b, late]) keepsItsDistance(wb);
    // the file has the corners the editor placed the objects at, with the rows the filter hides counted as hidden
    const written = writtenCorners(fromA.text);
    for (const r of placed(a)) expect([r.object.name, written[r.object.name as string]]).toEqual([r.object.name, [r.from, r.to].filter((c) => c !== undefined).map((c) => [c.col, c.row])]);
    [ha, hb, hl].forEach((h) => h.detach());
  });

  it.each([['A then B', [0, 1]], ['B then A', [1, 0]]] as Array<[string, number[]]>)('editAs and a resize: a row made taller inside the objects and a column made wider by one peer, an insert above and a delete by the other, released %s: the same corners, the same drawing, on every peer and a late joiner; oneCell keeps its size and absolute its distance', async (_order, release) => {
    const gates = [new GatedProvider(), new GatedProvider()];
    const room = `o-resize-${release.join('')}`;
    const a = await opened();
    const ha = await a.attachCollab(gates[0], identity('A'), { roomId: room });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(gates[1], identity('B'), { roomId: room });
    await sameNames([a, b]);
    gates.forEach((g) => g.gate());
    // row 9 is inside "Cropped photo" (oneCell, rows 8 to 11) and above the callout (absolute, rows 13 to 16); column 4 is inside the photo (columns 3 to 5) and before the callout (columns 7 to 9)
    edit(a, (s) => {
      s.setRowHeight(9, 60);
      s.setColWidth(4, 200);
    });
    edit(b, (s) => {
      s.insertRows(2, 1);
      s.deleteRows(20, 1);
    });
    release.forEach((i) => gates[i].release());
    await sameExact([a, b]);
    expect(exact(a)).toEqual(exact(b));
    const late = new WorkbookImpl('late', 'L');
    const hl = await late.attachCollab(new InMemoryProvider(), identity('L'), { roomId: room });
    await sameExact([a, late]);
    expect(exact(late)).toEqual(exact(a));
    const [fromA, fromB, fromLate] = [await drawingOf(a), await drawingOf(b), await drawingOf(late)];
    expect(fromA.text).toBe(fromB.text);
    expect(fromA.text).toBe(fromLate.text);
    expect(fromA.told).toEqual(fromB.told);
    // the picture is as long in distance as the file made it, and the callout is at its distance, on every peer, with the sizes and the rows the two peers made
    for (const wb of [a, b, late]) keepsItsDistance(wb);
    [ha, hb, hl].forEach((h) => h.detach());
  });

  // a small generator, so the same operations are made on every run: the order of release and the operations are what the seed chooses
  const lcg = (seed: number): (() => number) => {
    let x = seed;
    return () => {
      x = (Math.imul(x, 1_664_525) + 1_013_904_223) >>> 0;
      return x / 0x1_0000_0000;
    };
  };
  const operation = (rnd: () => number): ((s: SheetImpl, wb: WorkbookImpl) => void) => {
    const row = Math.floor(rnd() * 30);
    const col = Math.floor(rnd() * 14);
    const size = 5 + Math.floor(rnd() * 90);
    // (the last three: a filter on the first column that shows only "North" (rows 2 to 6 of the sample are hidden, above the objects), the filter taken off, and a sort of the sheet by its second column)
    const kind = Math.floor(rnd() * 11);
    return (s, wb) => {
      if (kind === 0) s.insertRows(row, 1 + Math.floor(size / 40));
      else if (kind === 1) s.deleteRows(row, 1 + Math.floor(size / 40));
      else if (kind === 2) s.insertCols(col, 1);
      else if (kind === 3) s.deleteCols(col, 1);
      else if (kind === 4 || kind === 5) s.setRowHeight(row, size);
      else if (kind === 6) s.setColWidth(col, size * 2);
      else if (kind === 7) s.hideRow(row);
      else if (kind === 8) wb.setFilter(0, { column: 0, type: 'text', criteria: { type: 'equals', value: 'North' } } as never);
      else if (kind === 9) wb.clearFilter(0);
      else {
        wb.setSortOrder([{ column: 1, direction: size % 2 === 0 ? 'asc' : 'desc' }]);
        wb.sortSheet();
      }
    };
  };

  describe('convergence under random concurrent inserts, deletes, hides, resizes, filters and sorts (editAs twoCell, oneCell and absolute together)', () => {
    const seeds = Array.from({ length: 16 }, (_, i) => i + 1);
    it.each(seeds.flatMap((seed) => [[seed, [0, 1]], [seed, [1, 0]]] as Array<[number, number[]]>))('seed %i released %j: every peer, and a joiner, has the same corners and writes the same drawing', async (seed, release) => {
      const gates = [new GatedProvider(), new GatedProvider()];
      const room = `o-fuzz-${seed}-${release.join('')}`;
      const a = await opened();
      const ha = await a.attachCollab(gates[0], identity('A'), { roomId: room });
      const b = new WorkbookImpl('b', 'B');
      const hb = await b.attachCollab(gates[1], identity('B'), { roomId: room });
      await sameNames([a, b]);
      gates.forEach((g) => g.gate());
      const rnd = lcg(seed * 7919);
      for (const peer of [a, b]) {
        const ops = Array.from({ length: 4 }, () => operation(rnd));
        edit(peer, (s) => ops.forEach((op) => op(s, peer)));
      }
      release.forEach((i) => gates[i].release());
      await sameExact([a, b]);
      expect(exact(a)).toEqual(exact(b));
      const late = new WorkbookImpl('late', 'L');
      const hl = await late.attachCollab(new InMemoryProvider(), identity('L'), { roomId: room });
      await sameExact([a, late]);
      expect(exact(late)).toEqual(exact(a));
      expect((await drawingOf(a)).text).toBe((await drawingOf(b)).text);
      expect((await drawingOf(late)).text).toBe((await drawingOf(a)).text);
      for (const wb of [a, b, late]) keepsItsDistance(wb);
      [ha, hb, hl].forEach((h) => h.detach());
    });
  });

  it('a sort by one peer keeps the objects at their places on every peer, and is written under the current version even when the room was version 7', async () => {
    const a = await opened();
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'o-sort' });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'o-sort' });
    await sameNames([a, b]);
    const sheet = sheetOf(a);
    const first = sheet.getObjects()[0];
    const rows = [sheet.ensureRowId(1), sheet.ensureRowId(3)];
    const col = sheet.ensureColId(1);
    // a picture over the data rows the sort moves, written the way an import writes an object
    const placed: SheetObject = { ...first, anchor: { type: 'twoCell', from: { rowId: rows[0], colId: col, rowOff: 0, colOff: 0, row: 1, col: 1 }, to: { rowId: rows[1], colId: col, rowOff: 0, colOff: 0, row: 3, col: 2 } }, spans: { from: first.spans.from, to: { start: 100000, end: 100010, tag: 'xdr:to' } } };
    sheet.setObjects([placed, ...sheet.getObjects().slice(1)]);
    a._mirrorLoadToRoom();
    await converge('b holds the picture a placed', [a, b], (w) => sheetOf(w).getObjects());
    // (the room as a version 7 room, and the object written before: the sort below is what writes it again)
    a.setCellValue(undefined, 1, 1, 5);
    a.setCellValue(undefined, 2, 1, 9);
    a.setCellValue(undefined, 3, 1, 7);
    await converge('b holds the cells a set', [a, b], (w) => [1, 2, 3].map((r) => w.getCell(undefined, r, 1)?.value));
    ha.ydoc.getMap('meta').set('schemaVersion', 7);
    a.setSortOrder([{ column: 1, direction: 'desc' }]);
    a.sortSheet();
    await sameWhere([a, b]);
    expect(readSchemaVersion(ha.ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    expect(where(b)).toEqual(where(a));
    expect(sheetOf(b).getResolvedObjects()[0].from?.row).toBe(1);
    expect(sheetOf(b).getResolvedObjects()[0].to?.row).toBe(3);
    [ha, hb].forEach((h) => h.detach());
  });

  it('is refused to a version 7 client once the room holds objects, a version 7 room that holds a drawing loads (its anchors stay where the file had them), and a newer room is refused', async () => {
    const a = await opened();
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'o-gate' });
    expect(() => assertSchemaVersion(ha.ydoc, 7)).toThrow(CollabSchemaVersionError);
    // a room as a version 7 client wrote it: the drawing is a kept element, there are no objects and no count of what is left over (the drawing was never read)
    const meta = getSheetYTypes(getWorkbookYTypes(ha.ydoc).sheets.get(sheetOf(a).id) as Y.Map<unknown>).meta;
    ha.ydoc.transact(() => {
      objectKeys(meta).forEach((k) => meta.delete(k));
      meta.delete(OBJECTS_REST_KEY);
      ha.ydoc.getMap('meta').set('schemaVersion', 7);
    });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'o-gate' });
    await waitFor('b joined the version 7 room, stamped 8, and keeps the drawing as it was (its part verified)', async () => {
      expect(Object.keys((await JSZip.loadAsync(await exportToXlsx(b))).files)).toContain('xl/drawings/drawing1.xml');
      expect(sheetOf(b).getObjects()).toEqual([]);
      expect(readSchemaVersion(hb.ydoc)).toBe(COLLAB_SCHEMA_VERSION);
      expect(b.getPreservedContent().sheets[0].items.map((i) => i.label)).toEqual(['drawing (charts, shapes, images)']);
    });
    edit(b, (s) => s.insertRows(0, 1));
    const out = await drawingOf(b);
    expect(out.told).toEqual([expect.stringMatching(/drawing objects that are not modelled/)]);
    ha.ydoc.getMap('meta').set('schemaVersion', COLLAB_SCHEMA_VERSION + 1);
    await expect(new WorkbookImpl('c', 'C').attachCollab(new InMemoryProvider(), identity('C'), { roomId: 'o-gate' })).rejects.toThrow(CollabSchemaVersionError);
    [ha, hb].forEach((h) => h.detach());
  });

  it.each([['B then C', [0, 1]], ['C then B', [1, 0]]] as Array<[string, number[]]>)('two peers join a version 7 room that holds a drawing, released %s: both stamp 8, both read the room the same, and an object written by the creator is read by both', async (_order, release) => {
    const gates = [new GatedProvider(), new GatedProvider()];
    const a = await opened();
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: `o-join-${release.join('')}` });
    ha.ydoc.getMap('meta').set('schemaVersion', 7);
    const peers = [new WorkbookImpl('b', 'B'), new WorkbookImpl('c', 'C')];
    const handles = [await peers[0].attachCollab(gates[0], identity('B'), { roomId: `o-join-${release.join('')}` }), await peers[1].attachCollab(gates[1], identity('C'), { roomId: `o-join-${release.join('')}` })];
    gates.forEach((g) => g.gate());
    release.forEach((i) => gates[i].release());
    await waitFor('both peers stamped 8 and read the room as a does', () => {
      for (const h of [ha, ...handles]) expect(readSchemaVersion(h.ydoc)).toBe(COLLAB_SCHEMA_VERSION);
      expect(where(peers[0])).toEqual(where(a));
      expect(where(peers[1])).toEqual(where(a));
    });
    await sameWhere([a, ...peers]);
    [ha, ...handles].forEach((h) => h.detach());
  });

  it.each([['A then B', [0, 1]], ['B then A', [1, 0]]] as Array<[string, number[]]>)('two peers open different files with objects at the same moment, released %s: every peer has one file’s objects, whole, none of the other’s', async (_order, release) => {
    const gates = [new GatedProvider(), new GatedProvider()];
    const a = new WorkbookImpl('room', 'WB');
    a.setCellValue(undefined, 0, 0, 'room');
    const ha = await a.attachCollab(gates[0], identity('A'), { roomId: `o-open-${release.join('')}` });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(gates[1], identity('B'), { roomId: `o-open-${release.join('')}` });
    await sameNames([a, b]);
    gates.forEach((g) => g.gate());
    await importFromXlsx(load('grid-objects.xlsx'), a);
    await importFromXlsx(load('images.xlsx'), b);
    release.forEach((i) => gates[i].release());
    await sameWhere([a, b]);
    expect(where(b)).toEqual(where(a));
    const names = sheetOf(a).getObjects().map((o) => o.name);
    expect(names.includes('Red square') !== names.includes('png')).toBe(true);
    expect(names.length === 8 || names.length === 5).toBe(true);
    // the room holds the objects of the file that won and no others: one flat key for each, in the roots of the current generation
    for (const h of [ha, hb]) {
      const sheets = getWorkbookYTypes(h.ydoc).sheets;
      expect(sheets.size).toBe(1);
      expect(objectKeys(getSheetYTypes([...sheets.values()][0]).meta)).toHaveLength(names.length);
    }
    [ha, hb].forEach((h) => h.detach());
  });
});

describe('what a file opened into a room carries is bounded by the room’s caps', () => {
  it('leaves the objects over the cap out of the shared sheet (counted as anchors that stay, in both copies) and says so under xlsx.package.sizeLimit', async () => {
    const a = new WorkbookImpl('room', 'WB');
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'o-caps' });
    await importFromXlsx(load('grid-objects.xlsx'), a);
    expect(a._capObjectsForRoom(5)).toEqual({ count: 3, where: ['Grid'] });
    expect(sheetOf(a).getObjects()).toHaveLength(5);
    expect(sheetOf(a).config.objectsRest).toBe(3);
    a._mirrorLoadToRoom();
    const meta = getSheetYTypes(getWorkbookYTypes(ha.ydoc).sheets.get(sheetOf(a).id) as Y.Map<unknown>).meta;
    expect(objectKeys(meta)).toHaveLength(5);
    expect(meta.get(OBJECTS_REST_KEY)).toBe(3);
    expect(a._capObjectsForRoom(5)).toBeUndefined();
    const item = roomObjectsItem({ count: 3, where: ['Grid'] }, 5);
    expect(item).toMatchObject({ id: 'xlsx.package.sizeLimit', state: 'kept', count: 3, where: ['Grid'] });
    expect(item.effect).toMatch(/at most 5 drawing objects/);
    expect(roomObjectsItem({ count: 1, where: [] }).effect).toContain(`${MAX_ROOM_OBJECTS}`);
    ha.detach();
    // a workbook that is not shared is not cut
    const alone = await opened();
    expect(alone._capObjectsForRoom(1)).toBeUndefined();
    expect(sheetOf(alone).getObjects()).toHaveLength(8);
  });
});

describe('a file opened into a room whose objects are over the room’s cap', () => {
  it('reports the objects it left out under xlsx.package.sizeLimit with the other items of the open', async () => {
    const a = new WorkbookImpl('room', 'WB');
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'o-report' });
    jest.spyOn(a, '_capObjectsForRoom').mockReturnValue({ count: 3, where: ['Grid'] });
    const { loss } = await importFromXlsx(load('grid-objects.xlsx'), a);
    expect(loss.items.find((i) => i.id === 'xlsx.package.sizeLimit' && /shared workbook/.test(i.label))).toMatchObject({ count: 3, state: 'kept', where: ['Grid'] });
    ha.detach();
    jest.restoreAllMocks();
  });
});

describe('getCollabBlockers: objects and kept parts above what a room carries', () => {
  const sheetWith = (n: number): { config: { objects: SheetObject[] } } => ({ config: { objects: Array.from({ length: n }, (_, i) => ({ id: `o${i}` }) as SheetObject) } });
  const caps = { partBytes: 100, totalBytes: 250, parts: 3, objects: 4 };

  it('lists nothing for a workbook within the caps, and each cap as its own blocker with how many', () => {
    expect(getCollabBlockers({ sheets: [] })).toEqual([]);
    expect(getCollabBlockers({ sheets: [sheetWith(2), sheetWith(2)] as never, opaqueParts: [{ hash: 'h', contentType: 'x', bytes: new Uint8Array(100) }] }, caps)).toEqual([]);
    expect(getCollabBlockers({ sheets: [sheetWith(3), sheetWith(2), { config: {} }] as never }, caps)).toEqual([expect.objectContaining({ id: 'collab.objectsOverCap', count: 5 })]);
    const part = (n: number) => ({ hash: `h${n}`, contentType: 'x', bytes: new Uint8Array(n) });
    expect(getCollabBlockers({ sheets: [], opaqueParts: [part(101)] }, caps)).toEqual([expect.objectContaining({ id: 'collab.keptPartsOverCap', count: 1 })]);
    expect(getCollabBlockers({ sheets: [], opaqueParts: [part(100), part(100), part(100)] }, caps)).toEqual([expect.objectContaining({ id: 'collab.keptPartsOverCap', count: 1 })]);
    expect(getCollabBlockers({ sheets: [], opaqueParts: [part(1), part(1), part(1), part(1)] }, caps)).toEqual([expect.objectContaining({ id: 'collab.keptPartsOverCap', count: 1 })]);
    expect(getCollabBlockers({ sheets: [], opaqueParts: [part(101), part(101)] }, caps)).toEqual([expect.objectContaining({ count: 2 })]);
  });

  it('refuses to attach a workbook whose kept parts are over a part’s cap, with the blocker, and attaches one that is within', async () => {
    const wb = await opened();
    const big = new Uint8Array(MAX_OPAQUE_PART_BYTES + 1);
    wb.setData({ ...wb.getData(), opaqueParts: [...wb.opaqueParts.values(), { hash: 'c'.repeat(64), contentType: 'application/octet-stream', bytes: big }] });
    await expect(wb.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'o-blocked' })).rejects.toThrow(CollabBlockedError);
    const ok = await opened();
    const h = await ok.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'o-fine' });
    expect(h).toBeDefined();
    h.detach();
  });
});
