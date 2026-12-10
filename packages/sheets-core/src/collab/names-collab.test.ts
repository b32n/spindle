import * as Y from 'yjs';
import { InMemoryProvider, __resetInMemoryRooms, type CollabIdentity } from '@b32nio/spindle-shared';
import { WorkbookImpl } from '../workbook';
import { nameKey } from '../defined-names';
import {
  COLLAB_SCHEMA_VERSION,
  CollabSchemaVersionError,
  getWorkbookYTypes,
  hydrateYDocFromData,
  readNames,
  readSchemaVersion,
  serializeYDocToData,
} from './y-schema';
import { getCollabBlockers } from './blockers';
import type { CollabHandle } from './binding';

// Schema 5 (S8): defined names are flat keys `w:<NAME>` / `s:<sheetId>:<NAME>` of the top-level `names` map. Nothing is a lazily created nested map.

const identity = (name: string): CollabIdentity => ({ userId: name, displayName: name, color: '#123456' });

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

const listed = (wb: WorkbookImpl) => wb.getDefinedNames().map((n) => `${n.scope ?? '*'}|${n.name}|${n.refersTo}`);

describe('schema 5: defined names in the Y layout', () => {
  afterEach(() => __resetInMemoryRooms());

  it('is version 10; a hydrated room holds the names as flat keys, a version 4 client refuses it, and nothing is a nested map', () => {
    expect(COLLAB_SCHEMA_VERSION).toBe(10);
    const wb = new WorkbookImpl('r', 'R');
    const s1 = wb.activeSheetId;
    wb.addDefinedName({ name: 'Total', refersTo: 'Sheet1!$A$1', comment: 'sum' });
    wb.addDefinedName({ name: 'Local', refersTo: '2', scope: s1 });
    wb.setPrintArea(s1, 'Sheet1!$A$1:$B$2');
    const ydoc = new Y.Doc();
    hydrateYDocFromData(ydoc, wb.getData());
    expect(readSchemaVersion(ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    const names = getWorkbookYTypes(ydoc).names;
    expect([...names.keys()].sort()).toEqual([`s:${s1}:LOCAL`, `s:${s1}:_XLNM.PRINT_AREA`, 'w:TOTAL']);
    for (const v of names.values()) expect(v instanceof Y.AbstractType).toBe(false);
    expect(names.get('w:TOTAL')).toEqual({ name: 'Total', refersTo: 'Sheet1!$A$1', comment: 'sum' });
    // (read in key order; the workbook lists them in its own order again)
    expect(serializeYDocToData(ydoc).names).toHaveLength(3);
    const copy = new WorkbookImpl('c', 'C');
    copy.setData(serializeYDocToData(ydoc));
    expect(listed(copy)).toEqual(listed(wb));
    expect(getCollabBlockers(copy.getData())).toEqual([]);
    expect(serializeYDocToData(new Y.Doc()).names).toBeUndefined();
  });

  it('reads only valid names under their own keys, sorted by key, at most MAX_DEFINED_NAMES, whatever the peer wrote', () => {
    const ydoc = new Y.Doc();
    const map = getWorkbookYTypes(ydoc).names;
    map.set('w:B', { name: 'B', refersTo: '2' });
    map.set('w:A', { name: 'A', refersTo: '1' });
    map.set('w:WRONG', { name: 'Right', refersTo: '1' }); // a key that is not the name's own
    map.set('s:x:Y', { name: 'Y', refersTo: '1', scope: 'z' }); // the scope is not the key's
    map.set('w:A1', { name: 'A1', refersTo: '1' });
    map.set('w:C', 'not an object');
    map.set('w:D', null);
    map.set('w:E', ['E']);
    map.set('w:F', { name: 'F', refersTo: 7 });
    map.set('__proto__', { name: '__proto__', refersTo: '1' });
    map.set('w:__PROTO__', { name: '__proto__', refersTo: '3' });
    expect(readNames(map)?.map((n) => n.name)).toEqual(['A', 'B', '__proto__']);
    expect(readNames(new Y.Doc().getMap('x'))).toBeUndefined();
    const big = new Y.Doc().getMap<unknown>('names');
    big.doc?.transact(() => {
      for (let i = 0; i < 25_000; i++) big.set(nameKey(`n_${i}`), { name: `n_${i}`, refersTo: '1' });
    });
    expect(readNames(big)).toHaveLength(20_000);
  });

  it('a client stamps a version 4 room before its first write of a name, and on attach; an older room loads, a newer one is refused', async () => {
    const a = new WorkbookImpl('room', 'WB');
    a.setCellValue(undefined, 0, 0, 'hello');
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'v4' });
    expect(readSchemaVersion(ha.ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    ha.ydoc.getMap('meta').set('schemaVersion', 4);
    a.addDefinedName({ name: 'Total', refersTo: 'Sheet1!$A$1' });
    expect(readSchemaVersion(ha.ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    // a joiner of a version 4 room (which holds no names) stamps it on attach and loads the old state
    ha.ydoc.getMap('meta').set('schemaVersion', 4);
    getWorkbookYTypes(ha.ydoc).names.clear();
    const c = new WorkbookImpl('c', 'C');
    const hc = await c.attachCollab(new InMemoryProvider(), identity('C'), { roomId: 'v4' });
    expect(readSchemaVersion(hc.ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    expect(c.getCell(undefined, 0, 0)?.value).toBe('hello');
    // a newer room is refused
    const d = new WorkbookImpl('d', 'D');
    ha.ydoc.getMap('meta').set('schemaVersion', COLLAB_SCHEMA_VERSION + 1);
    await expect(d.attachCollab(new InMemoryProvider(), identity('D'), { roomId: 'v4' })).rejects.toThrow(CollabSchemaVersionError);
    ha.detach();
    hc.detach();
  });

  it('a version 4 client is refused a room once a name was written (it would not read the names)', async () => {
    const a = new WorkbookImpl('room', 'WB');
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'gate' });
    ha.ydoc.getMap('meta').set('schemaVersion', 4);
    a.addDefinedName({ name: 'N', refersTo: '1' });
    expect(readSchemaVersion(ha.ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    const old = new Y.Doc();
    old.getMap('meta').set('schemaVersion', readSchemaVersion(ha.ydoc));
    // what a version 4 client does on connecting: it asserts its own version against the room's
    expect(() => {
      const version = readSchemaVersion(old);
      if (version > 4) throw new CollabSchemaVersionError(version, 4);
    }).toThrow(CollabSchemaVersionError);
    ha.detach();
  });
});

describe('peers see each other\'s names', () => {
  afterEach(() => __resetInMemoryRooms());

  it('add, edit, rename, delete, scope, print area, and the formulas that use them, on every peer', async () => {
    const a = new WorkbookImpl('room', 'WB');
    const s1 = a.getSheet().id;
    const s2 = a.addSheet('Data').id;
    a.setCellValue(s1, 0, 0, 10);
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'live-names' });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'live-names' });

    a.addDefinedName({ name: 'Total', refersTo: 'Sheet1!$A$1' });
    a.setFormula(s1, 0, 2, '=Total+1');
    expect(listed(b)).toEqual(['*|Total|Sheet1!$A$1']);
    expect(b.getCellCalculatedValue(s1, 0, 2)).toBe(11);
    b.setCellValue(s1, 0, 0, 20);
    expect(a.getCellCalculatedValue(s1, 0, 2)).toBe(21);

    b.addDefinedName({ name: 'Local', refersTo: 'Data!$A$1', scope: s2 });
    b.setPrintArea(s1, 'Sheet1!$A$1:$C$3');
    expect(listed(a)).toEqual(['*|Total|Sheet1!$A$1', `${s1}|_xlnm.Print_Area|Sheet1!$A$1:$C$3`, `${s2}|Local|Data!$A$1`]);

    a.updateDefinedName('Total', undefined, { name: 'Sum_', refersTo: 'Sheet1!$A$1*2' });
    expect(listed(b)[0]).toBe('*|Sum_|Sheet1!$A$1*2');
    expect(b.getCell(s1, 0, 2)?.formula).toBe('=Sum_+1');
    expect(b.getCellCalculatedValue(s1, 0, 2)).toBe(41);

    // the text of a name follows rows inserted by the other peer, and a sheet rename
    b.recordHistory();
    b.getSheet(s1).insertRows(0, 1);
    expect(a.getDefinedName('Sum_')?.refersTo).toBe('Sheet1!$A$2*2');
    expect(a.getDefinedName('_xlnm.Print_Area', s1)?.refersTo).toBe('Sheet1!$A$2:$C$4');
    a.renameSheet(s2, 'Info');
    expect(b.getDefinedName('Local', s2)?.refersTo).toBe('Info!$A$1');

    // deleting a sheet takes its names on every peer, and turns the others' references into #REF!
    b.addDefinedName({ name: 'OnInfo', refersTo: 'Info!$A$1' });
    a.deleteSheet(s2);
    expect(listed(b)).toEqual([`*|OnInfo|#REF!`, '*|Sum_|Sheet1!$A$2*2', `${s1}|_xlnm.Print_Area|Sheet1!$A$2:$C$4`]);
    expect(Array.from(getWorkbookYTypes(ha.ydoc).names.keys()).some((k) => k.startsWith(`s:${s2}:`))).toBe(false);

    b.deleteDefinedName('Sum_');
    expect(a.getDefinedName('Sum_')).toBeUndefined();
    expect(String(a.getCellCalculatedValue(s1, 1, 2))).toMatch(/^#NAME/);
    ha.detach();
    hb.detach();
  });

  it('a name over cells nobody has written works on every peer once they are written (the ids of formula references are mirrored; a name is read again from its text by each peer)', async () => {
    const a = new WorkbookImpl('room', 'WB');
    const s1 = a.getSheet().id;
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'live-empty' });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'live-empty' });
    a.addDefinedName({ name: 'Far', refersTo: 'Sheet1!$C$9' });
    a.addDefinedName({ name: 'Block', refersTo: 'Sheet1!$E$20:$E$22' });
    // (a sheet that is not there cannot be typed into a name)
    expect(() => a.addDefinedName({ name: 'Later', refersTo: 'Gone!$A$1' })).toThrow('There is no sheet named "Gone".');
    a.setFormula(s1, 0, 0, '=Far+1');
    a.setFormula(s1, 1, 0, '=SUM(Block)');
    expect([0, 1].map((r) => b.getCellCalculatedValue(s1, r, 0))).toEqual([1, 0]);
    // the peer that did not define them writes the cells
    b.setCellValue(s1, 8, 2, 5);
    b.setCellValue(s1, 20, 4, 7);
    expect([0, 1].map((r) => a.getCellCalculatedValue(s1, r, 0))).toEqual([6, 7]);
    ha.detach();
    hb.detach();
  });

  it('undo in a shared workbook takes a name back (the names map is under the undo manager) and redo restores it', async () => {
    const a = new WorkbookImpl('room', 'WB');
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'undo-names' });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'undo-names' });
    a.addDefinedName({ name: 'One', refersTo: '1' });
    expect(listed(b)).toEqual(['*|One|1']);
    expect(a.undo()).toBe(true);
    expect(listed(a)).toEqual([]);
    expect(listed(b)).toEqual([]);
    expect(a.redo()).toBe(true);
    expect(listed(b)).toEqual(['*|One|1']);
    ha.detach();
    hb.detach();
  });

  it('a hostile peer value is data: it never throws, never reaches a formula, and the editor goes on', async () => {
    const a = new WorkbookImpl('room', 'WB');
    const s1 = a.getSheet().id;
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'hostile-names' });
    a.addDefinedName({ name: 'Ok', refersTo: '5' });
    const map = getWorkbookYTypes(ha.ydoc).names;
    ha.ydoc.transact(() => {
      map.set('w:EVIL', { name: 'Evil', refersTo: '1+', scope: undefined });
      map.set('w:CONSTRUCTOR', { name: 'constructor', refersTo: '6' });
      map.set('w:HUGE', { name: 'Huge', refersTo: 'x'.repeat(100_000) });
      map.set('s:gone:LOST', { name: 'Lost', refersTo: '1', scope: 'gone' });
      map.set('w:A1', { name: 'A1', refersTo: '1' });
      map.set('w:ARRAY', [1, 2, 3]);
    }, 'remote');
    // (the update came from this client, so reload the way a remote one would)
    const data = serializeYDocToData(ha.ydoc, undefined, s1);
    a._reloadFromCollab(data);
    expect(listed(a)).toEqual(['*|constructor|6', '*|Evil|1+', '*|Ok|5']);
    a.setFormula(s1, 0, 0, '=constructor+Ok');
    expect(a.getCellCalculatedValue(s1, 0, 0)).toBe(11);
    a.setFormula(s1, 1, 0, '=Evil');
    expect(String(a.getCellCalculatedValue(s1, 1, 0))).toMatch(/^#NAME/);
    ha.detach();
  });
});

// Two peers write the first names of a room while neither has seen the other's write: every write survives (each name is its own key of an
// existing map), whichever order the writes reach the others.
describe.each([['B then C'], ['C then B']])('concurrent first writes of names into a version 4 room (released %s)', (order) => {
  afterEach(() => __resetInMemoryRooms());

  it('keeps every name, a same-name write is last-writer-wins and converges, and the room is at the current version', async () => {
    const a = new WorkbookImpl('room', 'WB');
    const s1 = a.getSheet().id;
    const s2 = a.addSheet('Two').id;
    a.setCellValue(s1, 0, 0, 3);
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'race-names' });
    ha.ydoc.getMap('meta').set('schemaVersion', 4);

    const pb = new GatedProvider();
    const pc = new GatedProvider();
    const b = new WorkbookImpl('b', 'B');
    const c = new WorkbookImpl('c', 'C');
    const hb = await b.attachCollab(pb, identity('B'), { roomId: 'race-names' });
    const hc = await c.attachCollab(pc, identity('C'), { roomId: 'race-names' });
    ha.ydoc.getMap('meta').set('schemaVersion', 4);
    pb.gate();
    pc.gate();

    b.addDefinedName({ name: 'FromB', refersTo: 'Sheet1!$A$1' });
    c.addDefinedName({ name: 'FromC', refersTo: '7' });
    b.addDefinedName({ name: 'Same', refersTo: '1' });
    c.addDefinedName({ name: 'SAME', refersTo: '2' });
    b.addDefinedName({ name: 'Local', refersTo: '10', scope: s2 });
    c.addDefinedName({ name: 'Local', refersTo: '20', scope: s1 });
    c.setPrintArea(s2, 'Two!$A$1:$B$2');

    const firstP = order === 'B then C' ? pb : pc;
    const secondP = order === 'B then C' ? pc : pb;
    firstP.release();
    secondP.release();

    const winner = a.getDefinedName('same')?.refersTo as string;
    expect(['1', '2']).toContain(winner);
    for (const wb of [b, c]) expect(listed(wb)).toEqual(listed(a));
    const shape = listed(a).map((l) => l.replace(/^[^|]*\|/, ''));
    expect(shape.filter((l) => /^same\|/i.test(l))).toHaveLength(1);
    expect(shape).toEqual(expect.arrayContaining(['FromB|Sheet1!$A$1', 'FromC|7', 'Local|10', 'Local|20', '_xlnm.Print_Area|Two!$A$1:$B$2']));
    expect(a.getDefinedName('Local', s1)?.refersTo).toBe('20');
    expect(a.getDefinedName('Local', s2)?.refersTo).toBe('10');
    expect(readSchemaVersion(ha.ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    expect(readSchemaVersion(hb.ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    expect(readSchemaVersion(hc.ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    ha.detach();
    hb.detach();
    hc.detach();
  });

  it('a peer that renames a name while another deletes it, and one that edits what the other deletes, converge', async () => {
    const a = new WorkbookImpl('room', 'WB');
    a.addDefinedName({ name: 'Shared', refersTo: '1' });
    a.addDefinedName({ name: 'Other', refersTo: '2' });
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'race-edit' });
    const pb = new GatedProvider();
    const pc = new GatedProvider();
    const b = new WorkbookImpl('b', 'B');
    const c = new WorkbookImpl('c', 'C');
    const hb = await b.attachCollab(pb, identity('B'), { roomId: 'race-edit' });
    const hc = await c.attachCollab(pc, identity('C'), { roomId: 'race-edit' });
    pb.gate();
    pc.gate();
    b.updateDefinedName('Shared', undefined, { name: 'Renamed' });
    c.deleteDefinedName('Shared');
    b.updateDefinedName('Other', undefined, { refersTo: '22' });
    c.deleteDefinedName('Other');
    const firstP = order === 'B then C' ? pb : pc;
    const secondP = order === 'B then C' ? pc : pb;
    firstP.release();
    secondP.release();
    const shape = (wb: WorkbookImpl) => listed(wb).sort();
    expect(shape(b)).toEqual(shape(a));
    expect(shape(c)).toEqual(shape(a));
    // the rename wrote a new key, so it survives the delete of the old one; the edit and the delete of 'Other' share a key
    expect(shape(a)).toContain('*|Renamed|1');
    ha.detach();
    hb.detach();
    hc.detach();
  });
});

/** Three gated peers (B and C held back, A the relay of the room) of a workbook with `Sheet1`, `Two`, and the first cells set; each test releases B and C in the order given. */
async function threePeers(room: string, setup: (a: WorkbookImpl, s1: string, s2: string) => void) {
  const a = new WorkbookImpl('room', 'WB');
  const s1 = a.getSheet().id;
  const s2 = a.addSheet('Two').id;
  setup(a, s1, s2);
  const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: room });
  const pb = new GatedProvider();
  const pc = new GatedProvider();
  const b = new WorkbookImpl('b', 'B');
  const c = new WorkbookImpl('c', 'C');
  const hb = await b.attachCollab(pb, identity('B'), { roomId: room });
  const hc = await c.attachCollab(pc, identity('C'), { roomId: room });
  pb.gate();
  pc.gate();
  const release = (order: string): void => {
    const [first, second] = order === 'B then C' ? [pb, pc] : [pc, pb];
    first.release();
    second.release();
  };
  const join = async (): Promise<{ d: WorkbookImpl; hd: CollabHandle }> => {
    const d = new WorkbookImpl('d', 'D');
    return { d, hd: await d.attachCollab(new InMemoryProvider(), identity('D'), { roomId: room }) };
  };
  return { a, b, c, s1, s2, ha, hb, hc, release, join, detach: (...more: CollabHandle[]) => [ha, hb, hc, ...more].forEach((h) => h.detach()) };
}

describe.each([['B then C'], ['C then B']])('a sheet renamed while a name is added that uses the old sheet name (released %s)', (order) => {
  afterEach(() => __resetInMemoryRooms());

  it('every peer, and a peer that joins afterwards, ends with the name and the formulas that use it at #REF! (the same, whatever the order)', async () => {
    const { a, b, c, s1, ha, release, join, detach } = await threePeers('race-rename', (w, id) => w.setCellValue(id, 2, 2, 5));
    b.renameSheet(s1, 'Main');
    c.addDefinedName({ name: 'Nm', refersTo: 'Sheet1!$C$3' });
    c.addDefinedName({ name: 'Rng', refersTo: 'Sheet1!$A$1:$B$2+Two!$A$1' });
    c.setFormula(s1, 0, 5, '=Nm');
    c.setFormula(s1, 1, 5, '=Nm+1');
    release(order);
    const { d, hd } = await join();
    for (const wb of [a, b, c, d]) {
      expect(wb.getSheet(s1).name).toBe('Main');
      expect(listed(wb)).toEqual(['*|Nm|#REF!', '*|Rng|#REF!+Two!$A$1']);
      expect(wb.getCellCalculatedValue(s1, 0, 5)).toBe('#REF!');
      expect(wb.getCellCalculatedValue(s1, 1, 5)).toBe(b.getCellCalculatedValue(s1, 1, 5));
    }
    // (the engine gives an error literal as an operand `#VALUE!`, with or without a name)
    b.setFormula(s1, 5, 5, '=#REF!+1');
    expect(a.getCellCalculatedValue(s1, 1, 5)).toBe(b.getCellCalculatedValue(s1, 5, 5));
    // the room holds the text as the writer had it; every peer derives the same
    expect(getWorkbookYTypes(ha.ydoc).names.get('w:NM')).toMatchObject({ refersTo: 'Sheet1!$C$3' });
    detach(hd);
  });

  it('a name edited while its sheet is renamed: one of the two writes wins on every peer, and a reference to a sheet that is gone is #REF!', async () => {
    const { a, b, c, s1, release, join, detach } = await threePeers('race-rename-edit', (w, id) => {
      w.addDefinedName({ name: 'Nm', refersTo: 'Sheet1!$C$3' });
      w.setCellValue(id, 2, 2, 5);
      w.setCellValue(id, 3, 3, 8);
      w.setFormula(id, 0, 5, '=Nm');
    });
    b.renameSheet(s1, 'Main'); // rewrites the name as Main!$C$3
    c.updateDefinedName('Nm', undefined, { refersTo: 'Sheet1!$D$4' }); // names the old sheet
    release(order);
    const { d, hd } = await join();
    const text = listed(a)[0].replace(/^[^|]*\|Nm\|/, '');
    expect(['Main!$C$3', '#REF!']).toContain(text);
    for (const wb of [b, c, d]) expect(listed(wb)).toEqual(listed(a));
    const value = text === 'Main!$C$3' ? 5 : '#REF!';
    for (const wb of [a, b, c, d]) expect(wb.getCellCalculatedValue(s1, 0, 5)).toBe(value);
    detach(hd);
  });
});

describe.each([['B then C'], ['C then B']])('a sheet deleted while a name local to it is added (released %s)', (order) => {
  afterEach(() => __resetInMemoryRooms());

  it('no peer lists the name, and the key left in the room is removed by the next write of a name and by a joiner', async () => {
    const { a, b, c, s2, ha, hb, hc, release, join, detach } = await threePeers('race-delete', (w, id) => {
      w.addDefinedName({ name: 'Keep', refersTo: 'Sheet1!$A$1' });
      w.setCellValue(id, 0, 0, 1);
    });
    b.deleteSheet(s2);
    c.addDefinedName({ name: 'Loc', refersTo: '7', scope: s2 });
    c.addDefinedName({ name: 'Print', refersTo: 'Two!$A$1:$B$2', scope: s2 });
    release(order);
    for (const wb of [a, b, c]) {
      expect([...wb.sheets.keys()]).toHaveLength(1);
      expect(listed(wb)).toEqual(['*|Keep|Sheet1!$A$1']);
    }
    const orphans = (h: CollabHandle): string[] => [...getWorkbookYTypes(h.ydoc).names.keys()].filter((k) => k.startsWith(`s:${s2}:`));
    // the delete removed the keys it knew; the two the other peer added are in the room in either order of arrival
    expect([ha, hb, hc].map((h) => orphans(h).length)).toEqual([2, 2, 2]);
    // the next write of a name by any peer sweeps them, on every peer
    a.addDefinedName({ name: 'Later', refersTo: '1' });
    for (const h of [ha, hb, hc]) expect(orphans(h)).toEqual([]);
    for (const wb of [b, c]) expect(listed(wb)).toEqual(listed(a));
    // a joiner of a room that still holds one removes it at attach (the keys are written by hand: the sweep on write has run)
    getWorkbookYTypes(ha.ydoc).names.set(`s:${s2}:GHOST`, { name: 'Ghost', refersTo: '1', scope: s2 });
    const { d, hd } = await join();
    expect(orphans(hd)).toEqual([]);
    expect(orphans(ha)).toEqual([]);
    expect(listed(d)).toEqual(listed(a));
    detach(hd);
  });
});
