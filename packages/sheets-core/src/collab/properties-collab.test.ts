import * as Y from 'yjs';
import { InMemoryProvider, __resetInMemoryRooms, type CollabIdentity } from '@b32nio/spindle-shared';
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
  writeSheetProperties,
  writeWorkbookProperties,
  hasSheetProperties,
} from './y-schema';
import { getCollabBlockers } from './blockers';

// Schema 4 (S7): visibility, tab colour, zoom and rtl are flat keys of each sheet's meta map; date1904 and calcSettings flat keys of the
// workbook meta map. Nothing is a lazily created nested map.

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

function withProperties(): WorkbookImpl {
  const wb = new WorkbookImpl('room', 'WB');
  wb.setCellValue(undefined, 0, 0, 'x');
  const hidden = wb.getSheet(wb.addSheet('Hidden').id);
  hidden.setVisibility('hidden');
  hidden.setTabColor('#ff8800');
  hidden.setZoom(150);
  hidden.setRtl(true);
  wb.setDate1904(true);
  wb.setCalcSettings({ calcMode: 'manual', iterate: true, iterateCount: 20, iterateDelta: 0.5 });
  return wb;
}

describe('schema 4: sheet and workbook properties in the Y layout', () => {
  afterEach(() => __resetInMemoryRooms());

  it('is stamped on a hydrated room (the current version, 4 or later); a version 3 client refuses it', () => {
    expect(COLLAB_SCHEMA_VERSION).toBeGreaterThanOrEqual(4);
    const ydoc = new Y.Doc();
    hydrateYDocFromData(ydoc, withProperties().getData());
    expect(readSchemaVersion(ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    expect(() => assertSchemaVersion(ydoc, 3)).toThrow(CollabSchemaVersionError);
    expect(() => assertSchemaVersion(ydoc, COLLAB_SCHEMA_VERSION)).not.toThrow();
  });

  it('keeps every property through hydrate and serialize, as flat keys of existing maps', () => {
    const wb = withProperties();
    const ydoc = new Y.Doc();
    hydrateYDocFromData(ydoc, wb.getData());
    const types = getWorkbookYTypes(ydoc);
    expect(types.meta.get('date1904')).toBe(true);
    expect(types.meta.get('calcSettings')).toEqual({ calcMode: 'manual', iterate: true, iterateCount: 20, iterateDelta: 0.5 });
    const hiddenId = types.sheetIds.toArray()[1];
    const meta = getSheetYTypes(types.sheets.get(hiddenId) as Y.Map<unknown>).meta;
    expect([meta.get('visibility'), meta.get('tabColor'), meta.get('zoom'), meta.get('rtl')]).toEqual(['hidden', '#ff8800', 150, true]);
    for (const v of meta.values()) expect(v instanceof Y.AbstractType).toBe(false);
    const back = serializeYDocToData(ydoc);
    expect(back.date1904).toBe(true);
    expect(back.calcSettings).toEqual(wb.getData().calcSettings);
    expect(back.sheets[1].config).toMatchObject({ visibility: 'hidden', tabColor: '#ff8800', zoom: 150, rtl: true });
    expect(back.sheets[0].config.visibility).toBeUndefined();
    const copy = new WorkbookImpl('c', 'C');
    copy.setData(back);
    expect(copy.getHiddenSheetIds()).toHaveLength(1);
    expect(getCollabBlockers(copy.getData())).toEqual([]);
  });

  it('sanitises what a peer wrote: hostile values never reach the model', () => {
    const ydoc = new Y.Doc();
    hydrateYDocFromData(ydoc, new WorkbookImpl('r', 'R').getData());
    const types = getWorkbookYTypes(ydoc);
    const meta = getSheetYTypes(types.sheets.get(types.sheetIds.get(0)) as Y.Map<unknown>).meta;
    meta.set('visibility', '__proto__');
    meta.set('tabColor', 'javascript:alert(1)');
    meta.set('zoom', 1e9);
    meta.set('rtl', 'true');
    meta.set('showGridLines', 'no');
    types.meta.set('date1904', 'true');
    types.meta.set('calcSettings', { calcMode: 'bogus', iterateCount: NaN, iterateDelta: -1, __proto__: { iterate: true } });
    const data = serializeYDocToData(ydoc);
    expect(data.sheets[0].config).toMatchObject({ visibility: undefined, tabColor: undefined, zoom: undefined, rtl: undefined, showGridLines: undefined });
    expect(data.date1904).toBeUndefined();
    expect(data.calcSettings).toBeUndefined();
    meta.set('visibility', 'visible');
    expect(serializeYDocToData(ydoc).sheets[0].config.visibility).toBeUndefined();
    types.meta.set('calcSettings', ['manual']);
    expect(serializeYDocToData(ydoc).calcSettings).toBeUndefined();
  });

  it('writeSheetProperties and writeWorkbookProperties write only what changed and remove what is gone', () => {
    const ydoc = new Y.Doc();
    const meta = ydoc.getMap<unknown>('meta');
    expect(hasSheetProperties({})).toBe(false);
    expect(hasSheetProperties({ zoom: 120 })).toBe(true);
    writeSheetProperties(meta, { visibility: 'veryHidden', tabColor: '#AABBCC', zoom: 120, rtl: true });
    expect([meta.get('visibility'), meta.get('tabColor'), meta.get('zoom'), meta.get('rtl')]).toEqual(['veryHidden', '#aabbcc', 120, true]);
    let updates = 0;
    ydoc.on('update', () => updates++);
    writeSheetProperties(meta, { visibility: 'veryHidden', tabColor: '#aabbcc', zoom: 120, rtl: true });
    expect(updates).toBe(0);
    writeSheetProperties(meta, { visibility: 'visible', tabColor: 'bad', zoom: 5 });
    expect([...meta.keys()]).toEqual([]);
    writeWorkbookProperties(meta, { date1904: true, calcSettings: { iterate: true } });
    writeWorkbookProperties(meta, { date1904: true, calcSettings: { iterate: true } });
    expect(meta.get('calcSettings')).toEqual({ iterate: true });
    writeWorkbookProperties(meta, { calcSettings: { iterate: 'x' } as never });
    expect([...meta.keys()]).toEqual([]);
  });

  it('a client stamps a version 3 room before its first write of a property, and on attach', async () => {
    const a = new WorkbookImpl('room', 'WB');
    a.setCellValue(undefined, 0, 0, 'hello');
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'v3' });
    ha.ydoc.getMap('meta').set('schemaVersion', 3);
    a.getSheet(undefined).setZoom(125);
    expect(readSchemaVersion(ha.ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    ha.ydoc.getMap('meta').set('schemaVersion', 3);
    a.setDate1904(true);
    expect(readSchemaVersion(ha.ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    ha.ydoc.getMap('meta').set('schemaVersion', 3);
    a.setCalcSettings({ iterate: true });
    expect(readSchemaVersion(ha.ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    ha.ydoc.getMap('meta').set('schemaVersion', 3);
    a.getSheet(undefined).setVisibility('visible');
    a.addSheet('B');
    const b = a.getSheet(a.getSheetIdByName('B'));
    b.setTabColor('#112233');
    expect(readSchemaVersion(ha.ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    // a joiner of an old (version 3) room stamps it on attach, the old state loads, a newer room is refused
    const c = new WorkbookImpl('c', 'C');
    ha.ydoc.getMap('meta').set('schemaVersion', 3);
    const hc = await c.attachCollab(new InMemoryProvider(), identity('C'), { roomId: 'v3' });
    expect(readSchemaVersion(hc.ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    expect(c.getCell(undefined, 0, 0)?.value).toBe('hello');
    expect(c.date1904).toBe(true);
    const d = new WorkbookImpl('d', 'D');
    ha.ydoc.getMap('meta').set('schemaVersion', COLLAB_SCHEMA_VERSION + 1);
    await expect(d.attachCollab(new InMemoryProvider(), identity('D'), { roomId: 'v3' })).rejects.toThrow(CollabSchemaVersionError);
    ha.detach();
    hc.detach();
  });

  it('peers see each other\'s hide, tab colour, zoom, date system and settings, and a peer\'s all-hidden race leaves a sheet', async () => {
    const a = new WorkbookImpl('room', 'WB');
    const first = a.getSheet(undefined).id;
    const second = a.addSheet('Two').id;
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'live' });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'live' });
    a.setSheetVisibility(second, 'hidden');
    a.getSheet(first).setTabColor('#123456');
    a.getSheet(first).setZoom(80);
    a.setDate1904(true);
    a.setCalcSettings({ calcMode: 'autoNoTable' });
    expect(b.getHiddenSheetIds()).toEqual([second]);
    expect(b.getSheet(first).getTabColor()).toBe('#123456');
    expect(b.getSheet(first).getZoom()).toBe(80);
    expect(b.date1904).toBe(true);
    expect(b.calcSettings).toEqual({ calcMode: 'autoNoTable' });
    b.setSheetVisibility(second, 'visible');
    expect(a.getHiddenSheetIds()).toEqual([]);
    ha.detach();
    hb.detach();
  });
});

// Two peers write the first property of a room still at the previous version while neither has seen the other's write: every write survives
// (flat keys of existing maps), whichever order the writes reach the others.
describe.each([['B then C'], ['C then B']])('concurrent first writes into a version 3 room (released %s)', (order) => {
  afterEach(() => __resetInMemoryRooms());

  it('keeps every property; a same-key write is last-writer-wins and converges; the room is at the current version', async () => {
    const a = new WorkbookImpl('room', 'WB');
    const s1 = a.getSheet(undefined).id;
    const s2 = a.addSheet('Two').id;
    a.setCellValue(undefined, 0, 0, 'seed');
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'race4' });
    ha.ydoc.getMap('meta').set('schemaVersion', 3);

    const pb = new GatedProvider();
    const pc = new GatedProvider();
    const b = new WorkbookImpl('b', 'B');
    const c = new WorkbookImpl('c', 'C');
    const hb = await b.attachCollab(pb, identity('B'), { roomId: 'race4' });
    const hc = await c.attachCollab(pc, identity('C'), { roomId: 'race4' });
    ha.ydoc.getMap('meta').set('schemaVersion', 3);
    pb.gate();
    pc.gate();

    b.getSheet(s1).setZoom(90);
    c.getSheet(s1).setTabColor('#00ff00');
    b.setSheetVisibility(s2, 'hidden');
    c.setDate1904(true);
    b.setCalcSettings({ iterate: true });
    b.getSheet(s1).setRtl(true);
    c.getSheet(s2).setZoom(200);
    b.getSheet(s2).setZoom(300);

    const firstP = order === 'B then C' ? pb : pc;
    const secondP = order === 'B then C' ? pc : pb;
    firstP.release();
    secondP.release();

    for (const wb of [a, b, c]) {
      expect(wb.getSheet(s1).getZoom()).toBe(90);
      expect(wb.getSheet(s1).getTabColor()).toBe('#00ff00');
      expect(wb.getSheet(s1).isRtl()).toBe(true);
      expect(wb.getHiddenSheetIds()).toEqual([s2]);
      expect(wb.date1904).toBe(true);
      expect(wb.calcSettings).toEqual({ iterate: true });
      expect([200, 300]).toContain(wb.getSheet(s2).getZoom());
    }
    const winner = a.getSheet(s2).getZoom();
    expect(b.getSheet(s2).getZoom()).toBe(winner);
    expect(c.getSheet(s2).getZoom()).toBe(winner);
    expect(readSchemaVersion(ha.ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    expect(readSchemaVersion(hb.ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    ha.detach();
    hb.detach();
    hc.detach();
  });

  it('two peers hiding different sheets at once: every peer still has a sheet to show', async () => {
    const a = new WorkbookImpl('room', 'WB');
    const s1 = a.getSheet(undefined).id;
    const s2 = a.addSheet('Two').id;
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'allhidden' });
    const pb = new GatedProvider();
    const pc = new GatedProvider();
    const b = new WorkbookImpl('b', 'B');
    const c = new WorkbookImpl('c', 'C');
    const hb = await b.attachCollab(pb, identity('B'), { roomId: 'allhidden' });
    const hc = await c.attachCollab(pc, identity('C'), { roomId: 'allhidden' });
    pb.gate();
    pc.gate();
    b.setSheetVisibility(s1, 'hidden');
    c.setSheetVisibility(s2, 'hidden');
    const firstP = order === 'B then C' ? pb : pc;
    const secondP = order === 'B then C' ? pc : pb;
    firstP.release();
    secondP.release();
    for (const wb of [a, b, c]) {
      expect(wb.getVisibleSheetIds().length).toBeGreaterThanOrEqual(1);
      expect(wb.isSheetVisible(wb.activeSheetId)).toBe(true);
    }
    ha.detach();
    hb.detach();
    hc.detach();
  });
});
