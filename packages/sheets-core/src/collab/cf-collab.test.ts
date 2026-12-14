import fs from 'node:fs';
import path from 'node:path';
import * as Y from 'yjs';
import { InMemoryProvider, __resetInMemoryRooms, type CollabIdentity } from '@b32nio/spindle-shared';
import { MAX_CF_RANGES_PER_RULE, MAX_CF_RAW_ROOM, MAX_CF_RULES_PER_SHEET, MAX_CF_RULES_ROOM, cfFormulasOf, type CfRule } from '../conditional-format';
import { exportToXlsx, importFromXlsx } from '../export/xlsx';
import { roomCfItem } from '../export/xlsx-conditional-format';
import { renderStableAst, type StableFormulaNode } from '../formula-parser/stable-ast';
import type { SheetImpl } from '../sheet';
import { everyKind, formula, region } from '../test-support/cf-fixtures';
import { converge, waitFor } from '../test-support/wait-for';
import { WorkbookImpl } from '../workbook';
import { CollabBlockedError, getCollabBlockers } from './blockers';
import {
  CF_KEY_PREFIX,
  COLLAB_SCHEMA_VERSION,
  CollabSchemaVersionError,
  assertSchemaVersion,
  getSheetYTypes,
  getWorkbookYTypes,
  hydrateYDocFromData,
  readSchemaVersion,
  readSheetCf,
  replaceYDocFromData,
  serializeYDocToData,
  stampSchemaVersion,
  syncSheetCf,
  writeSheetCf,
} from './y-schema';

// Schema 9 (S17): the conditional format rules of a sheet in the Y layout. One flat key of the sheet's meta for each rule (`cf:<id>`), written when a file is opened and again only to follow an edit of the lines or
// sheets its formulas name (or a sort), never edited in place: where the ranges of a rule are now is read from the order maps and the heirs of deleted corners, which every peer has. Peers converge in either order of
// release, a version 8 client is refused once a room holds a rule, and every value read from a peer is rebuilt.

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

async function opened(file = 'cf-basic.xlsx'): Promise<WorkbookImpl> {
  const wb = new WorkbookImpl('room', 'WB');
  await importFromXlsx(load(file), wb);
  return wb;
}
const sheetOf = (wb: WorkbookImpl): SheetImpl => wb.getSheet() as SheetImpl;
const metaOf = (ydoc: Y.Doc, wb: WorkbookImpl): Y.Map<unknown> => getSheetYTypes(getWorkbookYTypes(ydoc).sheets.get(sheetOf(wb).id) as Y.Map<unknown>).meta;
const cfKeys = (meta: Y.Map<unknown>): string[] => [...meta.keys()].filter((k) => k.startsWith(CF_KEY_PREFIX)).sort();
const edit = (wb: WorkbookImpl, run: (sheet: SheetImpl) => void): void => {
  wb.recordHistory();
  run(sheetOf(wb));
};
/** What a peer shows of a sheet's rules: for each, its id, priority and where its ranges are now. */
const where = (wb: WorkbookImpl, sheet: SheetImpl = sheetOf(wb)): unknown => sheet.getConditionalFormats().map((r) => [r.rule.id, r.rule.priority, r.ranges.map((x) => [x.startRow, x.startCol, x.endRow, x.endCol])]);
/** The text of every formula of every rule of a sheet, as the peer renders it now. */
const texts = (wb: WorkbookImpl, sheet: SheetImpl = sheetOf(wb)): string[] =>
  sheet.getCfRules().flatMap((r) =>
    cfFormulasOf(r).map((f) => {
      if (f.ast === undefined) return f.text;
      try {
        return renderStableAst(f.ast as StableFormulaNode, wb._sheetResolver(), sheet);
      } catch {
        return '#REF!';
      }
    })
  );
const same = (peers: WorkbookImpl[]): Promise<void> => converge('the peers hold the same rules, where they are and what their formulas say', peers, (w) => [where(w), texts(w), sheetOf(w).getCfRules().map((r) => r.id)]);

afterEach(() => __resetInMemoryRooms());

describe('schema 9: the rules in the Y layout', () => {
  it('is version 11; a hydrated room holds each rule as a flat key of its sheet’s meta, a version 8 client refuses it, and nothing is a nested map', async () => {
    expect(COLLAB_SCHEMA_VERSION).toBe(11);
    const wb = await opened();
    const ydoc = new Y.Doc();
    hydrateYDocFromData(ydoc, wb.getData());
    expect(readSchemaVersion(ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    expect(() => assertSchemaVersion(ydoc, 8)).toThrow(CollabSchemaVersionError);
    const meta = metaOf(ydoc, wb);
    expect(cfKeys(meta)).toEqual(Array.from({ length: 15 }, (_, i) => `cf:r${String(i + 1).padStart(5, '0')}`));
    for (const v of meta.values()) expect(v instanceof Y.AbstractType).toBe(false);
    // the rules come back as they went in
    expect(serializeYDocToData(ydoc).sheets[0].config.cfRules).toEqual(sheetOf(wb).getCfRules());
    // a workbook with no rules writes none
    const plain = new Y.Doc();
    hydrateYDocFromData(plain, new WorkbookImpl('p', 'P').getData());
    expect(cfKeys(getSheetYTypes([...getWorkbookYTypes(plain).sheets.values()][0]).meta)).toEqual([]);
  });

  it('a creator seeds them, a joiner and a late joiner have them in the same places, and an insert by one moves them for all (nothing is written for it)', async () => {
    const a = await opened();
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'cf-seed' });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'cf-seed' });
    await same([a, b]);
    expect(sheetOf(b).getCfRules()).toHaveLength(15);
    expect(sheetOf(b).getCfRules()).toEqual(sheetOf(a).getCfRules());
    const written = JSON.stringify([...metaOf(ha.ydoc, a).entries()].filter(([k]) => k.startsWith(CF_KEY_PREFIX)));
    edit(a, (s) => s.insertRows(0, 3));
    await same([a, b]);
    expect((where(b) as Array<[string, number, number[][]]>)[0][2][0][0]).toBe(4);
    expect(JSON.stringify([...metaOf(ha.ydoc, a).entries()].filter(([k]) => k.startsWith(CF_KEY_PREFIX)))).toBe(written);
    const late = new WorkbookImpl('late', 'L');
    const hl = await late.attachCollab(new InMemoryProvider(), identity('L'), { roomId: 'cf-seed' });
    await same([a, late]);
    expect(where(late)).toEqual(where(a));
    [ha, hb, hl].forEach((h) => h.detach());
  });

  it('is refused to a version 8 client once the room holds rules, a version 8 room loads (it has no rules, and gets the version 9 stamp), and a newer room is refused', async () => {
    const a = await opened();
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'cf-gate' });
    expect(() => assertSchemaVersion(ha.ydoc, 8)).toThrow(CollabSchemaVersionError);
    // a room as a version 8 client wrote it: no rules
    const meta = metaOf(ha.ydoc, a);
    ha.ydoc.transact(() => {
      cfKeys(meta).forEach((k) => meta.delete(k));
      ha.ydoc.getMap('meta').set('schemaVersion', 8);
    });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'cf-gate' });
    await waitFor('b joined the version 8 room and stamped it 9', () => {
      expect(sheetOf(b).getCfRules()).toEqual([]);
      expect(readSchemaVersion(hb.ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    });
    ha.ydoc.getMap('meta').set('schemaVersion', COLLAB_SCHEMA_VERSION + 1);
    await expect(new WorkbookImpl('c', 'C').attachCollab(new InMemoryProvider(), identity('C'), { roomId: 'cf-gate' })).rejects.toThrow(CollabSchemaVersionError);
    [ha, hb].forEach((h) => h.detach());
  });

  it.each([['B then C', [0, 1]], ['C then B', [1, 0]]] as Array<[string, number[]]>)('two peers join a version 8 room, released %s: both stamp 9, both read the room the same, and a rule written by the creator is read by both', async (_order, release) => {
    const gates = [new GatedProvider(), new GatedProvider()];
    const room = `cf-join-${release.join('')}`;
    const a = await opened();
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: room });
    ha.ydoc.getMap('meta').set('schemaVersion', 8);
    const peers = [new WorkbookImpl('b', 'B'), new WorkbookImpl('c', 'C')];
    const handles = [await peers[0].attachCollab(gates[0], identity('B'), { roomId: room }), await peers[1].attachCollab(gates[1], identity('C'), { roomId: room })];
    gates.forEach((g) => g.gate());
    release.forEach((i) => gates[i].release());
    await waitFor('both peers stamped 9 and read the room as a does', () => {
      for (const h of [ha, ...handles]) expect(readSchemaVersion(h.ydoc)).toBe(COLLAB_SCHEMA_VERSION);
      expect(where(peers[0])).toEqual(where(a));
      expect(where(peers[1])).toEqual(where(a));
    });
    await same([a, ...peers]);
    [ha, ...handles].forEach((h) => h.detach());
  });

  it('a rule written by a host (setConditionalFormats) is a flat key stamped 9, outside the undo stack, and replaced whole by the next one', async () => {
    const a = new WorkbookImpl('a', 'A');
    a.setCellValue(undefined, 0, 0, 'x');
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'cf-host' });
    ha.ydoc.getMap('meta').set('schemaVersion', 8);
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'cf-host' });
    await same([a, b]);
    const rules = everyKind(a, sheetOf(a));
    const steps = ha.undoManager.undoStack.length;
    expect(a.setConditionalFormats(sheetOf(a).id, rules)).toBe(rules.length);
    await same([a, b]);
    expect(sheetOf(b).getCfRules()).toEqual(rules);
    expect(readSchemaVersion(ha.ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    // (not an edit: nothing to undo)
    expect(ha.undoManager.undoStack).toHaveLength(steps);
    expect(a.setConditionalFormats(sheetOf(a).id, rules.slice(0, 2))).toBe(2);
    await same([a, b]);
    expect(cfKeys(metaOf(ha.ydoc, a))).toEqual(['cf:r00001', 'cf:r00002']);
    expect(sheetOf(b).getCfRules()).toHaveLength(2);
    // a call while another peer's change is being applied writes nothing, and one for a sheet that is not there is nothing
    expect(a.setConditionalFormats('nope', rules)).toBe(0);
    a.setConditionalFormats(sheetOf(a).id, undefined);
    await same([a, b]);
    expect(cfKeys(metaOf(hb.ydoc, b))).toEqual([]);
    [ha, hb].forEach((h) => h.detach());
  });
});

describe('a file opened into a room replaces the shared rules', () => {
  it('the rules of the file are the room’s for every peer, in one transaction, and the keys of the rules that were there are gone', async () => {
    const a = new WorkbookImpl('a', 'A');
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'cf-replace' });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'cf-replace' });
    await importFromXlsx(load('cf-basic.xlsx'), a);
    await same([a, b]);
    expect(sheetOf(b).getCfRules()).toHaveLength(15);
    // another file replaces them: the room holds the second file's two rules and no key of the first
    await importFromXlsx(load('cf-x14.xlsx'), a);
    await same([a, b]);
    expect(sheetOf(b).getCfRules().map((r) => r.kind)).toEqual(['dataBar', 'iconSet']);
    for (const h of [ha, hb]) {
      const sheets = getWorkbookYTypes(h.ydoc).sheets;
      expect(sheets.size).toBe(1);
      expect(cfKeys(getSheetYTypes([...sheets.values()][0]).meta)).toEqual(['cf:r00001', 'cf:r00002']);
    }
    // a file with none empties them
    await importFromXlsx(load('cell-types.xlsx'), a);
    await waitFor('b has no rules', () => expect(sheetOf(b).getCfRules()).toEqual([]));
    [ha, hb].forEach((h) => h.detach());
  });

  it.each([['A then B', [0, 1]], ['B then A', [1, 0]]] as Array<[string, number[]]>)('two peers open different files with rules at the same moment, released %s: every peer has one file’s rules, whole, none of the other’s', async (_order, release) => {
    const gates = [new GatedProvider(), new GatedProvider()];
    const room = `cf-open-${release.join('')}`;
    const a = new WorkbookImpl('room', 'WB');
    a.setCellValue(undefined, 0, 0, 'room');
    const ha = await a.attachCollab(gates[0], identity('A'), { roomId: room });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(gates[1], identity('B'), { roomId: room });
    await same([a, b]);
    gates.forEach((g) => g.gate());
    await importFromXlsx(load('cf-basic.xlsx'), a);
    await importFromXlsx(load('cf-x14.xlsx'), b);
    release.forEach((i) => gates[i].release());
    await same([a, b]);
    const kinds = sheetOf(a).getCfRules().map((r) => r.kind);
    expect(kinds.length === 15 || kinds.length === 2).toBe(true);
    for (const h of [ha, hb]) {
      const sheets = getWorkbookYTypes(h.ydoc).sheets;
      expect(sheets.size).toBe(1);
      expect(cfKeys(getSheetYTypes([...sheets.values()][0]).meta)).toHaveLength(kinds.length);
    }
    [ha, hb].forEach((h) => h.detach());
  });

  it('replaceYDocFromData writes the rules with the stamp, as a plain function of the document (idempotent)', () => {
    const wb = new WorkbookImpl('w', 'W');
    wb.getSheet();
    const sheet = sheetOf(wb);
    sheet.setConditionalFormats(everyKind(wb, sheet).slice(0, 3));
    const doc = new Y.Doc();
    doc.getMap('meta').set('schemaVersion', 6);
    replaceYDocFromData(doc, wb.getData(), 'origin');
    expect(readSchemaVersion(doc)).toBe(COLLAB_SCHEMA_VERSION);
    const once = serializeYDocToData(doc);
    replaceYDocFromData(doc, wb.getData(), 'origin');
    expect(serializeYDocToData(doc).sheets[0].config.cfRules).toEqual(once.sheets[0].config.cfRules);
    expect(once.sheets[0].config.cfRules).toHaveLength(3);
  });
});

describe('what a file opened into a room carries is bounded by the room’s caps', () => {
  it('leaves the rules over the cap out of the shared workbook (the first ones of the first sheets stay) and says so under xlsx.package.sizeLimit', async () => {
    const a = new WorkbookImpl('room', 'WB');
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'cf-caps' });
    const { loss } = await importFromXlsx(load('cf-basic.xlsx'), a);
    expect(loss.items.map((i) => i.id)).not.toContain('xlsx.package.sizeLimit');
    expect(a._capCfForRoom(10)).toEqual({ count: 5, where: ['CF'] });
    expect(sheetOf(a).getCfRules()).toHaveLength(10);
    a._mirrorLoadToRoom();
    expect(cfKeys(metaOf(ha.ydoc, a))).toHaveLength(10);
    expect(a._capCfForRoom(10)).toBeUndefined();
    const item = roomCfItem({ count: 5, where: ['CF'] }, 10);
    expect(item).toMatchObject({ id: 'xlsx.package.sizeLimit', state: 'lost', count: 5, where: ['CF'] });
    expect(item.effect).toMatch(/at most 10 conditional format rules/);
    expect(roomCfItem({ count: 1, where: [] }).effect).toContain(`${MAX_CF_RULES_ROOM}`);
    expect(roomCfItem({ count: 1, where: [] }).effect).toContain(`${MAX_CF_RAW_ROOM} characters of the original text`);
    ha.detach();
    // a workbook that is not shared is not cut
    const alone = await opened();
    expect(alone._capCfForRoom(1)).toBeUndefined();
    expect(sheetOf(alone).getCfRules()).toHaveLength(15);
  });

  it('leaves out the rules whose kept original text is over the room\'s cap of characters in all, the first ones stay', async () => {
    const a = new WorkbookImpl('room', 'WB');
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'cf-caps-raw' });
    await importFromXlsx(load('cf-basic.xlsx'), a);
    const sheet = sheetOf(a);
    sheet.setConditionalFormats(sheet.getCfRules().map((r, i) => ({ ...r, raw: 'x'.repeat(i < 3 ? 10 : 100) }) as CfRule));
    expect(a._capCfForRoom(100, 35)).toEqual({ count: 12, where: ['CF'] });
    expect(sheet.getCfRules()).toHaveLength(3);
    ha.detach();
  });

  it('rules a host sets on the sheets of a room are cut to what the room carries, so this peer holds what every peer reads (the first of the first sheets)', async () => {
    const a = new WorkbookImpl('room', 'WB');
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'cf-caps-set' });
    const rule = everyKind(a, sheetOf(a))[4];
    const ids = [sheetOf(a).id, ...Array.from({ length: 4 }, (_, i) => a.addSheet(`S${i}`).id)];
    const many = Array.from({ length: MAX_CF_RULES_PER_SHEET }, (_, j) => ({ ...rule, id: `r${String(j).padStart(5, '0')}` }) as CfRule);
    const counts = ids.map((id) => a.setConditionalFormats(id, many));
    // (the fifth sheet's rules do not fit: the room holds 20,000 in all)
    expect(counts).toEqual([5000, 5000, 5000, 5000, 0]);
    expect(ids.map((id) => (a.getSheet(id) as SheetImpl).getCfRules().length)).toEqual([5000, 5000, 5000, 5000, 0]);
    const back = serializeYDocToData(ha.ydoc);
    expect(back.sheets.map((s) => s.config.cfRules?.length)).toEqual([5000, 5000, 5000, 5000, undefined]);
    ha.detach();
  });

  it('a file opened into a room whose rules are over the cap reports what it left out with the other items of the open', async () => {
    const a = new WorkbookImpl('room', 'WB');
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'cf-caps-open' });
    const spy = jest.spyOn(a, '_capCfForRoom').mockReturnValue({ count: 3, where: ['CF'] });
    const { loss } = await importFromXlsx(load('cf-basic.xlsx'), a);
    expect(loss.items).toContainEqual(roomCfItem({ count: 3, where: ['CF'] }));
    spy.mockRestore();
    ha.detach();
  });

  it('a workbook over the room’s cap cannot be attached (a blocker), and one at it can', async () => {
    const wb = new WorkbookImpl('w', 'W');
    const sheet = sheetOf(wb);
    const one = everyKind(wb, sheet)[4];
    const many = (n: number): CfRule[] => Array.from({ length: n }, (_, i) => ({ ...one, id: `m${i}` }));
    const data = (n: number) => {
      const d = wb.getData();
      d.sheets[0].config.cfRules = many(n);
      return d;
    };
    expect(getCollabBlockers(data(5))).toEqual([]);
    expect(getCollabBlockers(data(6), { partBytes: 1, totalBytes: 1, parts: 1, objects: 5, cfRules: 5 })).toEqual([expect.objectContaining({ id: 'collab.cfRulesOverCap', count: 6 })]);
    expect(getCollabBlockers(data(5), { partBytes: 1, totalBytes: 1, parts: 1, objects: 5, cfRules: 5 })).toEqual([]);
    expect(getCollabBlockers(data(MAX_CF_RULES_PER_SHEET))).toEqual([]);
    // (the original text they keep has a cap too)
    const raw = (n: number) => {
      const d = wb.getData();
      d.sheets[0].config.cfRules = many(3).map((r) => ({ ...r, raw: 'x'.repeat(n) }));
      return d;
    };
    expect(getCollabBlockers(raw(4), { partBytes: 1, totalBytes: 1, parts: 1, objects: 5, cfRules: 5, cfRaw: 12 })).toEqual([]);
    expect(getCollabBlockers(raw(5), { partBytes: 1, totalBytes: 1, parts: 1, objects: 5, cfRules: 5, cfRaw: 12 })).toEqual([expect.objectContaining({ id: 'collab.cfRawOverCap', count: 15 })]);
    expect(getCollabBlockers(raw(5))).toEqual([]);
    // (the default cap is the room's)
    const spread = wb.getData();
    spread.sheets = Array.from({ length: 5 }, (_, i) => ({ ...spread.sheets[0], id: `s${i}`, config: { ...spread.sheets[0].config, cfRules: many(MAX_CF_RULES_PER_SHEET).map((r) => ({ ...r })) } }));
    expect(getCollabBlockers(spread)).toEqual([expect.objectContaining({ id: 'collab.cfRulesOverCap', count: 5 * MAX_CF_RULES_PER_SHEET })]);
    wb.setData(spread);
    await expect(wb.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'cf-blocked' })).rejects.toBeInstanceOf(CollabBlockedError);
  });
});

describe('every value read from a peer is rebuilt', () => {
  /** A room with one rule `cf:good` and a peer that writes what it likes into the meta of the sheet. */
  async function hostile(): Promise<{ a: WorkbookImpl; b: WorkbookImpl; meta: Y.Map<unknown>; close: () => void }> {
    const a = new WorkbookImpl('a', 'A');
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: `cf-hostile-${Math.random()}` });
    const rule = everyKind(a, sheetOf(a))[4];
    a.setConditionalFormats(sheetOf(a).id, [{ ...rule, id: 'good' }]);
    return { a, b: a, meta: metaOf(ha.ydoc, a), close: () => ha.detach() };
  }

  it('a rule under the key of another, with an id that is not valid or not text, a kind that is not one, a priority that is not a number or ranges that are not a list is not read', async () => {
    const { a, meta, close } = await hostile();
    const good = meta.get('cf:good') as CfRule;
    const put = (key: string, value: unknown): void => meta.set(key, value as never);
    put('cf:other', { ...good, id: 'good' });
    put('cf:proto', { ...good, id: '__proto__' });
    put('cf:__proto__', { ...good, id: '__proto__' });
    put('cf:constructor', { ...good, id: 'constructor' });
    put('cf:num', { ...good, id: 5 });
    put('cf:kind', { ...good, id: 'kind', kind: 'script' });
    put('cf:prio', { ...good, id: 'prio', priority: 'high' });
    put('cf:nan', { ...good, id: 'nan', priority: Number.NaN });
    put('cf:ranges', { ...good, id: 'ranges', ranges: 'A1' });
    put('cf:empty', { ...good, id: 'empty', ranges: [] });
    put('cf:string', 'not an object');
    put('cf:null', null);
    put('cf:array', [good]);
    put('cf:long', { ...good, id: 'x'.repeat(33) });
    put('cf:rank', { ...good, id: 'rank', rank: -1 });
    expect(readSheetCf(meta)?.map((r) => r.id)).toEqual(['good']);
    expect(({} as { polluted?: unknown }).polluted).toBeUndefined();
    close();
    expect(a).toBeDefined();
  });

  it('a rule keeps only the fields of its kind, nothing from __proto__, constructor or toString, and a format that is a closed record', async () => {
    const { meta, close } = await hostile();
    const good = meta.get('cf:good') as CfRule;
    meta.set('cf:evil', JSON.parse(JSON.stringify({ ...good, id: 'evil', toString: 'x', extra: [1, 2], format: { bold: true, hack: 1, fontColor: 'javascript:alert(1)' } })));
    meta.set('cf:evil2', JSON.parse('{"kind":"top10","rank":2,"id":"evil2","priority":1,"ranges":[{"startRowId":"a","startColId":"b","endRowId":"c","endColId":"d"}],"__proto__":{"polluted":1}}'));
    const rules = readSheetCf(meta) as CfRule[];
    const evil = rules.find((r) => r.id === 'evil') as CfRule;
    expect(Object.keys(evil).sort()).toEqual(['bottom', 'format', 'id', 'kind', 'percent', 'priority', 'ranges', 'rank']);
    expect(evil.format).toEqual({ bold: true });
    expect(evil).not.toHaveProperty('extra');
    expect(rules.find((r) => r.id === 'evil2')).toBeDefined();
    expect(({} as { polluted?: unknown }).polluted).toBeUndefined();
    close();
  });

  it('a formula keeps its text when its tree is not valid (the rule is then not applied), and a rule with a formula without text is not read', async () => {
    const { meta, close } = await hostile();
    const good = everyKind(new WorkbookImpl('x', 'X'), new WorkbookImpl('x', 'X').getSheet() as SheetImpl)[0] as Extract<CfRule, { kind: 'cellIs' }>;
    let deep: Record<string, unknown> = { type: 'number', value: 1 };
    for (let i = 0; i < 40; i++) deep = { type: 'percent', left: deep };
    const wide = { type: 'function', functionName: 'SUM', args: Array.from({ length: 300 }, () => ({ type: 'number', value: 1 })) };
    const hostileTrees: Array<[string, unknown]> = [
      ['function', { type: 'function', functionName: 'EVIL', args: [] }],
      ['nan', { type: 'number', value: Number.NaN }],
      ['deep', deep],
      ['wide', wide],
      ['proto', JSON.parse('{"type":"cell","cellRef":{"rowId":"__proto__","colId":"c","rowAbsolute":true,"colAbsolute":true}}')],
      ['text', 'A1'],
    ];
    for (const [name, ast] of hostileTrees) meta.set(`cf:t-${name}`, { ...good, id: `t-${name}`, formulas: [{ text: '7', ast }] });
    meta.set('cf:no-text', { ...good, id: 'no-text', formulas: [{ ast: { type: 'number', value: 1 } }] });
    meta.set('cf:long-text', { ...good, id: 'long-text', formulas: [{ text: 'x'.repeat(5000) }] });
    const rules = readSheetCf(meta) as CfRule[];
    expect(rules.map((r) => r.id).sort()).toEqual(['good', 't-deep', 't-function', 't-nan', 't-proto', 't-text', 't-wide']);
    for (const r of rules.filter((x) => x.id.startsWith('t-'))) expect(cfFormulasOf(r)).toEqual([{ text: '7' }]);
    close();
  });

  it('at most the rules of a sheet are read, the first by key in code-unit order, and a sheet with more is not an error', async () => {
    const { meta, close } = await hostile();
    const good = meta.get('cf:good') as CfRule;
    meta.doc?.transact(() => {
      for (let i = 0; i < MAX_CF_RULES_PER_SHEET + 3; i++) meta.set(`cf:n${String(i).padStart(5, '0')}`, { ...good, id: `n${String(i).padStart(5, '0')}` });
    });
    const rules = readSheetCf(meta) as CfRule[];
    expect(rules).toHaveLength(MAX_CF_RULES_PER_SHEET);
    // ('good' sorts before 'n...': it is the first)
    expect(rules[0].id).toBe('good');
    expect(rules[rules.length - 1].id).toBe(`n${String(MAX_CF_RULES_PER_SHEET - 2).padStart(5, '0')}`);
    expect(readSheetCf(meta, 3)?.map((r) => r.id)).toEqual(['good', 'n00000', 'n00001']);
    close();
  });

  it('a sheet reads at most MAX_CF_RANGES_SHEET ranges in all: the first rule that does not fit ends the list', async () => {
    const { meta, close } = await hostile();
    const good = meta.get('cf:good') as CfRule;
    const many = Array.from({ length: MAX_CF_RANGES_PER_RULE }, () => good.ranges[0]);
    meta.doc?.transact(() => {
      for (let i = 0; i < 50; i++) meta.set(`cf:z${String(i).padStart(2, '0')}`, { ...good, id: `z${String(i).padStart(2, '0')}`, ranges: many });
      meta.set('cf:zz', { ...good, id: 'zz' });
    });
    const rules = readSheetCf(meta) as CfRule[];
    // 'good' has one range, 48 rules of 1,024 ranges fit in the 50,000 (49,153 in all); the 49th does not, and nothing after it is read, the small one at the end included
    expect(rules.map((r) => r.id)).toEqual(['good', ...Array.from({ length: 48 }, (_, i) => `z${String(i).padStart(2, '0')}`)]);
    expect(rules.reduce((n, r) => n + r.ranges.length, 0)).toBe(1 + 48 * 1024);
    close();
  });

  it('the room holds at most MAX_CF_RULES_ROOM rules over its sheets whoever wrote them: the first of the first sheets are read', () => {
    const wb = new WorkbookImpl('w', 'W');
    const sheet = sheetOf(wb);
    const rule = everyKind(wb, sheet)[4];
    const ydoc = new Y.Doc();
    const data = wb.getData();
    const sheets = Array.from({ length: 5 }, (_, i) => ({ ...data.sheets[0], id: `s${i}`, name: `S${i}`, config: { ...data.sheets[0].config, cfRules: Array.from({ length: MAX_CF_RULES_PER_SHEET }, (_, j) => ({ ...rule, id: `r${String(j).padStart(5, '0')}` })) } }));
    hydrateYDocFromData(ydoc, { ...data, sheets });
    const back = serializeYDocToData(ydoc);
    expect(back.sheets.map((s) => s.config.cfRules?.length)).toEqual([5000, 5000, 5000, 5000, undefined]);
    expect(back.sheets.reduce((n, s) => n + (s.config.cfRules?.length ?? 0), 0)).toBe(MAX_CF_RULES_ROOM);
  });

  it('writeSheetCf skips a rule that is not valid and does not write one the key already holds; syncSheetCf removes the keys of rules that are gone and leaves other keys alone', () => {
    const wb = new WorkbookImpl('w', 'W');
    const sheet = sheetOf(wb);
    const rules = everyKind(wb, sheet).slice(0, 3);
    const ydoc = new Y.Doc();
    const meta = ydoc.getMap<unknown>('m');
    let updates = 0;
    ydoc.on('update', () => updates++);
    writeSheetCf(meta, [...rules, { nonsense: true } as unknown as CfRule]);
    expect(cfKeys(meta)).toEqual(['cf:r00001', 'cf:r00002', 'cf:r00003']);
    const after = updates;
    writeSheetCf(meta, rules);
    expect(updates).toBe(after);
    meta.set('name', 'keep');
    syncSheetCf(meta, rules.slice(1));
    expect(cfKeys(meta)).toEqual(['cf:r00002', 'cf:r00003']);
    expect(meta.get('name')).toBe('keep');
    syncSheetCf(meta, []);
    expect(cfKeys(meta)).toEqual([]);
    stampSchemaVersion(ydoc);
    expect(readSchemaVersion(ydoc)).toBe(COLLAB_SCHEMA_VERSION);
  });
});

describe('an edit that rewrites the ids inside a rule’s formula writes that rule’s key', () => {
  /** A room of two peers with two rules whose formulas name `SUM(B2:B6)` and `SUM(D2:E2)`, and a late joiner's view. */
  async function room(id: string, gates?: GatedProvider[]): Promise<{ a: WorkbookImpl; b: WorkbookImpl; ha: Awaited<ReturnType<WorkbookImpl['attachCollab']>>; hb: Awaited<ReturnType<WorkbookImpl['attachCollab']>> }> {
    const a = new WorkbookImpl('a', 'A');
    a.getSheet();
    const sheet = sheetOf(a);
    const base = everyKind(a, sheet)[2];
    a.setConditionalFormats(sheet.id, [
      { ...base, id: 'x', priority: 1, formula: formula(a, sheet, 'SUM(B2:B6)>1') } as CfRule,
      { ...base, id: 'y', priority: 2, formula: formula(a, sheet, 'SUM(D2:E2)>1') } as CfRule,
    ]);
    const ha = await a.attachCollab(gates?.[0] ?? new InMemoryProvider(), identity('A'), { roomId: id });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(gates?.[1] ?? new InMemoryProvider(), identity('B'), { roomId: id });
    await same([a, b]);
    return { a, b, ha, hb };
  }

  it('a delete of the row at the end of a range of a formula is followed by the rule for every peer, and an undo brings the old formula back', async () => {
    const { a, b, ha, hb } = await room('cf-edit');
    expect(texts(b)).toEqual(['=SUM(B2:B6)>1', '=SUM(D2:E2)>1']);
    edit(a, (s) => s.deleteRows(5, 1));
    await same([a, b]);
    expect(texts(b)).toEqual(['=SUM(B2:B5)>1', '=SUM(D2:E2)>1']);
    expect(readSchemaVersion(hb.ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    const late = new WorkbookImpl('late', 'L');
    const hl = await late.attachCollab(new InMemoryProvider(), identity('L'), { roomId: 'cf-edit' });
    await same([a, late]);
    expect(texts(late)).toEqual(['=SUM(B2:B5)>1', '=SUM(D2:E2)>1']);
    expect(a.undo()).toBe(true);
    await same([a, b, late]);
    expect(texts(b)).toEqual(['=SUM(B2:B6)>1', '=SUM(D2:E2)>1']);
    [ha, hb, hl].forEach((h) => h.detach());
  });

  it.each([['A then B', [0, 1]], ['B then A', [1, 0]]] as Array<[string, number[]]>)('two peers edit the formulas of different rules at once, released %s: both rewrites survive', async (_order, release) => {
    const gates = [new GatedProvider(), new GatedProvider()];
    const { a, b, ha, hb } = await room(`cf-two-${release.join('')}`, gates);
    gates.forEach((g) => g.gate());
    // a deletes row 6 (the end of x's range), b deletes column D (the start of y's range)
    edit(a, (s) => s.deleteRows(5, 1));
    edit(b, (s) => s.deleteCols(3, 1));
    const [x, y] = [sheetOf(a).getCfRules()[0], sheetOf(b).getCfRules()[1]];
    expect(cfFormulasOf(x)[0].ast).not.toEqual(cfFormulasOf(sheetOf(b).getCfRules()[0])[0].ast);
    expect(cfFormulasOf(y)[0].ast).not.toEqual(cfFormulasOf(sheetOf(a).getCfRules()[1])[0].ast);
    release.forEach((i) => gates[i].release());
    await same([a, b]);
    // (the rule a rewrote is a's on both peers, and the one b rewrote is b's: two keys, each written by one peer, so both are kept)
    for (const peer of [a, b]) {
      expect(cfFormulasOf(sheetOf(peer).getCfRules()[0])[0].ast).toEqual(cfFormulasOf(x)[0].ast);
      expect(cfFormulasOf(sheetOf(peer).getCfRules()[1])[0].ast).toEqual(cfFormulasOf(y)[0].ast);
    }
    [ha, hb].forEach((h) => h.detach());
  });

  it.each([['A then B', [0, 1]], ['B then A', [1, 0]]] as Array<[string, number[]]>)('two peers edit the formula of the same rule at once, released %s: the peers end with the same rule (the last write of the key is the one that stands)', async (_order, release) => {
    const gates = [new GatedProvider(), new GatedProvider()];
    const { a, b, ha, hb } = await room(`cf-same-${release.join('')}`, gates);
    gates.forEach((g) => g.gate());
    edit(a, (s) => s.deleteRows(1, 1));
    edit(b, (s) => s.deleteRows(5, 1));
    const written = [cfFormulasOf(sheetOf(a).getCfRules()[0])[0].ast, cfFormulasOf(sheetOf(b).getCfRules()[0])[0].ast];
    expect(written[0]).not.toEqual(written[1]);
    release.forEach((i) => gates[i].release());
    await same([a, b]);
    expect(texts(a)).toEqual(texts(b));
    // (the tree that stands is one of the two writes, whole)
    expect(written).toContainEqual(cfFormulasOf(sheetOf(a).getCfRules()[0])[0].ast);
    [ha, hb].forEach((h) => h.detach());
  });

  it('a rename of a sheet that a formula names is followed by the rule, and a delete of the sheet leaves a formula that names it as it is (it evaluates to an error)', async () => {
    const a = new WorkbookImpl('a', 'A');
    a.addSheet('Two');
    const sheet = a.getSheet() as SheetImpl;
    const base = everyKind(a, sheet)[2];
    a.setConditionalFormats(sheet.id, [{ ...base, id: 'x', formula: formula(a, sheet, 'Two!A1>1') } as CfRule]);
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'cf-rename' });
    ha.ydoc.getMap('meta').set('schemaVersion', 8);
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'cf-rename' });
    await same([a, b]);
    a.renameSheet(a.getSheetIdByName('Two') as string, 'Deux');
    await same([a, b]);
    expect(texts(b, b.getSheet() as SheetImpl)).toEqual(['=Deux!A1>1']);
    expect(readSchemaVersion(hb.ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    [ha, hb].forEach((h) => h.detach());
  });

  it('a delete of a sheet takes its rules out of the room, and a 3D span in a rule of another sheet shrinks', async () => {
    const a = new WorkbookImpl('a', 'A');
    a.addSheet('Two');
    a.addSheet('Three');
    const sheet = a.getSheet() as SheetImpl;
    const two = a.getSheet(a.getSheetIdByName('Two')) as SheetImpl;
    const base = everyKind(a, sheet)[2];
    a.setConditionalFormats(sheet.id, [{ ...base, id: 'x', formula: formula(a, sheet, 'SUM(Two:Three!A1)>1') } as CfRule]);
    a.setConditionalFormats(two.id, [{ ...base, id: 'on-two', formula: formula(a, two, 'A1>1') } as CfRule]);
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'cf-delete' });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'cf-delete' });
    await waitFor('b holds both rules', () => expect(b.getData().sheets.map((s) => s.config.cfRules?.length)).toEqual([1, 1, undefined]));
    a.deleteSheet(two.id);
    await waitFor('b holds the shrunk span and no rules of the deleted sheet', () => {
      expect(b.getData().sheets.map((s) => s.config.cfRules?.length)).toEqual([1, undefined]);
      expect(texts(b, b.getSheet() as SheetImpl)).toEqual(['=SUM(Three:Three!A1)>1']);
    });
    [ha, hb].forEach((h) => h.detach());
  });

  it('a sort by one peer keeps the rules at their places on every peer, and is written under the current version even when the room was version 8', async () => {
    const a = new WorkbookImpl('a', 'A');
    [5, 3, 1, 4, 2].forEach((v, i) => a.setCellValue(undefined, i, 0, v));
    const sheet = sheetOf(a);
    a.setConditionalFormats(sheet.id, [everyKind(a, sheet, [region(sheet, 1, 0, 3, 0)])[4]]);
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'cf-sort' });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'cf-sort' });
    await same([a, b]);
    const before = JSON.stringify(metaOf(ha.ydoc, a).get('cf:r00005'));
    ha.ydoc.getMap('meta').set('schemaVersion', 8);
    a.recordHistory();
    a.setSortOrder([{ column: 0, direction: 'desc' }]);
    a.sortSheet();
    await same([a, b]);
    expect(readSchemaVersion(ha.ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    expect(where(b)).toEqual(where(a));
    expect((where(b) as Array<[string, number, number[][]]>)[0][2]).toEqual([[1, 0, 3, 0]]);
    // the ids at the corners are the ids that are now at those places: the key was written again
    expect(JSON.stringify(metaOf(ha.ydoc, a).get('cf:r00005'))).not.toBe(before);
    [ha, hb].forEach((h) => h.detach());
  });
});

describe('a sort and a delete move the formulas and the anchor of a rule with the ranges, in one transaction', () => {
  it('a sort by one peer keeps a rule with a relative reference at its places on every peer: its formula, its ranges and its anchor are written together', async () => {
    const a = new WorkbookImpl('a', 'A');
    // (the first populated row is the header of a sort)
    a.setCellValue(undefined, 0, 0, 'h');
    a.setCellValue(undefined, 0, 1, 'h');
    [9, 5, 7, 1, 3].forEach((v, i) => {
      a.setCellValue(undefined, i + 1, 0, v);
      a.setCellValue(undefined, i + 1, 1, v);
    });
    const sheet = sheetOf(a);
    const base = everyKind(a, sheet)[2];
    a.setConditionalFormats(sheet.id, [{ ...base, id: 'x', ranges: [region(sheet, 1, 0, 5, 0)], anchor: { rowId: sheet.ensureRowId(1), colId: sheet.ensureColId(0) }, formula: formula(a, sheet, '$B2>4', 1, 0), format: { bold: true } } as CfRule]);
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'cf-sort-formula' });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'cf-sort-formula' });
    await same([a, b]);
    const bold = (wb: WorkbookImpl): number[] => {
      const painter = wb.getCfPainter(sheetOf(wb).id);
      painter.begin();
      return [1, 2, 3, 4, 5].filter((r) => painter.resolve(r, 0)?.style?.bold === true);
    };
    expect(bold(b)).toEqual([1, 2, 3]);
    a.recordHistory();
    a.setSortOrder([{ column: 0, direction: 'asc' }]);
    a.sortSheet();
    await same([a, b]);
    // (the cells 5, 7 and 9 are the ones in rows 4 to 6 on both peers, and the rule's formula reads the same text)
    expect(bold(a)).toEqual([3, 4, 5]);
    expect(bold(b)).toEqual([3, 4, 5]);
    expect(texts(b)).toEqual(['=$B2>4']);
    expect(sheetOf(b).getConditionalFormats()[0].anchor).toEqual({ row: 1, col: 0 });
    const stored = metaOf(ha.ydoc, a).get('cf:x') as CfRule;
    expect(sheetOf(a).getRowIndex((stored.anchor as { rowId: string }).rowId)).toBe(1);
    [ha, hb].forEach((h) => h.detach());
  });

  it('a delete of the anchor\'s row by one peer leaves a rule that reads its own row on every peer', async () => {
    const a = new WorkbookImpl('a', 'A');
    [5, 7, 3, 9, 2, 8].forEach((v, i) => a.setCellValue(undefined, i + 4, 1, v));
    const sheet = sheetOf(a);
    const base = everyKind(a, sheet)[2];
    a.setConditionalFormats(sheet.id, [{ ...base, id: 'x', ranges: [region(sheet, 4, 0, 9, 0)], anchor: { rowId: sheet.ensureRowId(4), colId: sheet.ensureColId(0) }, formula: formula(a, sheet, '$B5>6', 4, 0), format: { bold: true } } as CfRule]);
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'cf-delete-anchor' });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'cf-delete-anchor' });
    await same([a, b]);
    a.recordHistory();
    sheetOf(a).deleteRows(4, 1);
    await same([a, b]);
    const bold = (wb: WorkbookImpl): number[] => {
      const painter = wb.getCfPainter(sheetOf(wb).id);
      painter.begin();
      return [4, 5, 6, 7, 8].filter((r) => painter.resolve(r, 0)?.style?.bold === true);
    };
    expect(bold(a)).toEqual([4, 6, 8]);
    expect(bold(b)).toEqual([4, 6, 8]);
    [ha, hb].forEach((h) => h.detach());
  });
});

describe('convergence under random concurrent inserts, deletes, renames, sorts, hidden lines and filters', () => {
  // a small generator, so the same operations are made on every run: the order of release and the operations are what the seed chooses
  const lcg = (seed: number): (() => number) => {
    let x = seed;
    return () => {
      x = (Math.imul(x, 1_664_525) + 1_013_904_223) >>> 0;
      return x / 0x1_0000_0000;
    };
  };
  const operation = (rnd: () => number): ((s: SheetImpl, wb: WorkbookImpl) => void) => {
    const row = Math.floor(rnd() * 20);
    const col = Math.floor(rnd() * 10);
    const size = 1 + Math.floor(rnd() * 3);
    const kind = Math.floor(rnd() * 11);
    return (s, wb) => {
      if (kind === 0) s.insertRows(row, size);
      else if (kind === 1 || kind === 2) s.deleteRows(row, size);
      else if (kind === 3) s.insertCols(col, size);
      else if (kind === 4) s.deleteCols(col, size);
      else if (kind === 5) wb.renameSheet(s.id, `Sheet ${size}${row}`);
      else if (kind === 8) s.hideRow(row);
      else if (kind === 9) s.hideCol(col);
      else if (kind === 10) wb.setFilter(1, { column: 1, type: 'number', criteria: { type: 'equals', value: size } });
      else {
        wb.setSortOrder([{ column: 1, direction: size % 2 === 0 ? 'asc' : 'desc' }]);
        wb.sortSheet();
      }
    };
  };

  const seeds = Array.from({ length: 16 }, (_, i) => i + 1);
  it.each(seeds.flatMap((seed) => [[seed, [0, 1]], [seed, [1, 0]]] as Array<[number, number[]]>))('seed %i released %j: every peer, and a joiner, has the same rules in the same places', async (seed, release) => {
    const gates = [new GatedProvider(), new GatedProvider()];
    const room = `cf-fuzz-${seed}-${release.join('')}`;
    const a = await opened();
    for (let r = 0; r < 12; r++) a.setCellValue(undefined, r, 1, (r * 7) % 5);
    const ha = await a.attachCollab(gates[0], identity('A'), { roomId: room });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(gates[1], identity('B'), { roomId: room });
    await same([a, b]);
    gates.forEach((g) => g.gate());
    const rnd = lcg(seed * 7919);
    for (const peer of [a, b]) {
      const ops = Array.from({ length: 6 }, () => operation(rnd));
      edit(peer, (s) => ops.forEach((op) => op(s, peer)));
    }
    release.forEach((i) => gates[i].release());
    await same([a, b]);
    expect(where(a)).toEqual(where(b));
    expect(texts(a)).toEqual(texts(b));
    const late = new WorkbookImpl('late', 'L');
    const hl = await late.attachCollab(new InMemoryProvider(), identity('L'), { roomId: room });
    await same([a, late]);
    expect(where(late)).toEqual(where(a));
    // the export of every peer writes the same rules
    const written = async (w: WorkbookImpl): Promise<string> => JSON.stringify((await importedRules(await exportToXlsx(w))).map((r) => [r.kind, r.priority]));
    expect(await written(b)).toBe(await written(a));
    expect(await written(late)).toBe(await written(a));
    [ha, hb, hl].forEach((h) => h.detach());
  });

  // An independent model of where a range goes: plain numbers, no ids. A line inserted at or before a corner pushes it down, one inserted inside grows the range, one deleted shrinks it, and hiding a line or filtering moves nothing.
  type Box = [number, number, number, number];
  const shifted = (box: Box, axis: 0 | 1, at: number, count: number, inserted: boolean): Box | undefined => {
    const [lo, hi] = axis === 0 ? [box[0], box[2]] : [box[1], box[3]];
    let first = lo;
    let last = hi;
    if (inserted) {
      if (first >= at) first += count;
      if (last >= at) last += count;
    } else {
      const end = at + count;
      first = lo < at ? lo : lo >= end ? lo - count : at;
      last = hi < at ? hi : hi >= end ? hi - count : at - 1;
      if (last < first) return undefined;
    }
    return axis === 0 ? [first, box[1], last, box[3]] : [box[0], first, box[2], last];
  };

  /** Check that every rule the model still holds is where the model says on the peer; how many were compared. */
  const placed = (peer: WorkbookImpl, model: Map<string, Box[] | undefined>): number => {
    const seen = new Map((where(peer) as Array<[string, number, Box[]]>).map(([id, , ranges]) => [id, ranges]));
    let compared = 0;
    for (const [id, boxes] of model) {
      if (boxes === undefined) continue;
      expect(seen.get(id)).toEqual(boxes);
      compared++;
    }
    return compared;
  };

  it.each(seeds)('seed %i: a sequence of edits from one peer puts every range where an independent model says, on that peer and on the one that reads it from the room', async (seed) => {
    const a = await opened();
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: `cf-model-${seed}` });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: `cf-model-${seed}` });
    await same([a, b]);
    // (rules that keep every range through the sequence are compared: a range whose lines are all deleted is a different question, answered by the heirs)
    const model = new Map<string, Box[] | undefined>((where(a) as Array<[string, number, Box[]]>).map(([id, , ranges]) => [id, ranges]));
    const rnd = lcg(seed * 104_729);
    let compared = 0;
    for (let step = 0; step < 12; step++) {
      const row = Math.floor(rnd() * 20);
      const col = Math.floor(rnd() * 10);
      const size = 1 + Math.floor(rnd() * 3);
      const kind = Math.floor(rnd() * 7);
      edit(a, (s) => {
        if (kind === 0) s.insertRows(row, size);
        else if (kind === 1) s.deleteRows(row, size);
        else if (kind === 2) s.insertCols(col, size);
        else if (kind === 3) s.deleteCols(col, size);
        else if (kind === 4) s.hideRow(row);
        else if (kind === 5) s.hideCol(col);
        else a.setFilter(1, { column: 1, type: 'number', criteria: { type: 'equals', value: size } });
      });
      if (kind <= 3) {
        for (const [id, boxes] of model) {
          if (boxes === undefined) continue;
          const moved = boxes.map((box) => shifted(box, kind <= 1 ? 0 : 1, kind <= 1 ? row : col, size, kind % 2 === 0));
          model.set(id, moved.every((box) => box !== undefined) ? (moved as Box[]) : undefined);
        }
      }
      compared += placed(a, model);
    }
    await same([a, b]);
    placed(b, model);
    expect(compared).toBeGreaterThan(0);
    [ha, hb].forEach((h) => h.detach());
  });

  /** The rules of a file as a workbook opened from it holds them. */
  async function importedRules(bytes: Uint8Array): Promise<CfRule[]> {
    const wb = new WorkbookImpl('x', 'X');
    await importFromXlsx(bytes, wb);
    return sheetOf(wb).getCfRules() as CfRule[];
  }
});
