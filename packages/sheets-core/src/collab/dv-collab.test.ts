import fs from 'node:fs';
import path from 'node:path';
import * as Y from 'yjs';
import { InMemoryProvider, __resetInMemoryRooms, type CollabIdentity } from '@b32nio/spindle-shared';
import { MAX_DV_RANGES_SHEET, MAX_DV_RULES_PER_SHEET, MAX_DV_RULES_ROOM, dvFormulasOf, sanitizeDvRule, type DvRule } from '../data-validation';
import { importFromXlsx } from '../export/xlsx';
import { roomDvItem } from '../export/xlsx-data-validation';
import { renderStableAst, type StableFormulaNode } from '../formula-parser/stable-ast';
import type { SheetImpl } from '../sheet';
import { DvFixture } from '../test-support/dv-fixtures';
import { converge, waitFor } from '../test-support/wait-for';
import { WorkbookImpl } from '../workbook';
import { CollabBlockedError, getCollabBlockers } from './blockers';
import {
  COLLAB_SCHEMA_VERSION,
  CollabSchemaVersionError,
  DV_KEY_PREFIX,
  DV_SETTINGS_KEY,
  assertSchemaVersion,
  getSheetYTypes,
  getWorkbookYTypes,
  hydrateYDocFromData,
  readSchemaVersion,
  readSheetDv,
  replaceYDocFromData,
  serializeYDocToData,
  stampSchemaVersion,
  syncSheetDv,
  writeSheetDv,
  writeSheetDvSettings,
} from './y-schema';

// Schema 10 (S18): the data validation rules of a sheet in the Y layout. One flat key of the sheet's meta for each rule (`dv:<id>`) and one for the attributes of the element (`dvSettings`), written when a file is opened and
// again only to follow an edit of the lines or sheets its formulas name (or a sort), never edited in place: where the ranges of a rule are now is read from the order maps and the heirs of deleted corners, which every peer has.
// Peers converge in either order of release, a version 9 client is refused once a room holds a rule, and every value read from a peer is rebuilt.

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

const SHOW = { showErrorMessage: true } as const;
const sheetOf = (wb: WorkbookImpl): SheetImpl => wb.getSheet() as SheetImpl;
const metaOf = (ydoc: Y.Doc, wb: WorkbookImpl): Y.Map<unknown> => getSheetYTypes(getWorkbookYTypes(ydoc).sheets.get(sheetOf(wb).id) as Y.Map<unknown>).meta;
const dvKeys = (meta: Y.Map<unknown>): string[] => [...meta.keys()].filter((k) => k.startsWith(DV_KEY_PREFIX)).sort();
const edit = (wb: WorkbookImpl, run: (sheet: SheetImpl) => void): void => {
  wb.recordHistory();
  run(sheetOf(wb));
};
/** What a peer shows of a sheet's rules: for each, its id and where its ranges are now. */
const where = (wb: WorkbookImpl, sheet: SheetImpl = sheetOf(wb)): unknown => sheet.getDataValidations().map((r) => [r.rule.id, r.ranges.map((x) => [x.startRow, x.startCol, x.endRow, x.endCol])]);
/** The text of every formula of every rule of a sheet, as the peer renders it now. */
const texts = (wb: WorkbookImpl, sheet: SheetImpl = sheetOf(wb)): string[] =>
  sheet.getDvRules().flatMap((r) =>
    dvFormulasOf(r).map((f) => {
      if (f.ast === undefined) return f.text;
      try {
        return renderStableAst(f.ast as StableFormulaNode, wb._sheetResolver(), sheet);
      } catch {
        return '#REF!';
      }
    })
  );
const same = (peers: WorkbookImpl[]): Promise<void> => converge('the peers hold the same rules, where they are and what their formulas say', peers, (w) => [where(w), texts(w), sheetOf(w).getDvRules().map((r) => r.id), sheetOf(w).getDvSettings()]);

/** A workbook with a list, a whole number rule with bounds in cells, and a custom rule with a relative reference. */
function book(): WorkbookImpl {
  const fx = new DvFixture().put(2, ['a', 'b', 'c']).put(4, [1, 9]);
  fx.add('list', { f1: '$C$1:$C$3', ranges: [[0, 0, 4, 0]], flags: SHOW });
  fx.add('whole', { f1: 'E1', f2: 'E2', ranges: [[0, 1, 4, 1]], flags: { ...SHOW, error: 'Between E1 and E2' } });
  fx.add('custom', { f1: 'ISNUMBER(D1)', ranges: [[0, 3, 4, 3]], flags: SHOW });
  fx.wb.setDataValidations(fx.sheet.id, fx.rules, { disablePrompts: true, xWindow: 10, yWindow: 20 });
  return fx.wb;
}
const ids = (wb: WorkbookImpl): string[] => sheetOf(wb).getDvRules().map((r) => r.id);

afterEach(() => __resetInMemoryRooms());

describe('schema 10: the rules in the Y layout', () => {
  it('is version 11; a hydrated room holds each rule as a flat key of its sheet’s meta, a version 9 client refuses it, and nothing is a nested map', () => {
    expect(COLLAB_SCHEMA_VERSION).toBe(11);
    const wb = book();
    const ydoc = new Y.Doc();
    hydrateYDocFromData(ydoc, wb.getData());
    expect(readSchemaVersion(ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    expect(() => assertSchemaVersion(ydoc, 9)).toThrow(CollabSchemaVersionError);
    const meta = metaOf(ydoc, wb);
    expect(dvKeys(meta)).toEqual(['dv:v00001', 'dv:v00002', 'dv:v00003']);
    expect(meta.get(DV_SETTINGS_KEY)).toEqual({ disablePrompts: true, xWindow: 10, yWindow: 20 });
    for (const v of meta.values()) expect(v instanceof Y.AbstractType).toBe(false);
    // the rules come back as they went in
    const back = serializeYDocToData(ydoc).sheets[0].config;
    expect(back.dvRules).toEqual(sheetOf(wb).getDvRules());
    expect(back.dvSettings).toEqual({ disablePrompts: true, xWindow: 10, yWindow: 20 });
    // a workbook with no rules writes none
    const plain = new Y.Doc();
    hydrateYDocFromData(plain, new WorkbookImpl('p', 'P').getData());
    const plainMeta = getSheetYTypes([...getWorkbookYTypes(plain).sheets.values()][0]).meta;
    expect(dvKeys(plainMeta)).toEqual([]);
    expect(plainMeta.has(DV_SETTINGS_KEY)).toBe(false);
  });

  it('a creator seeds them, a joiner and a late joiner have them in the same places, and an insert by one moves them for all (nothing is written for it)', async () => {
    const a = book();
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'dv-seed' });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'dv-seed' });
    await same([a, b]);
    expect(sheetOf(b).getDvRules()).toEqual(sheetOf(a).getDvRules());
    expect(sheetOf(b).getDvSettings()).toEqual({ disablePrompts: true, xWindow: 10, yWindow: 20 });
    const written = JSON.stringify([...metaOf(ha.ydoc, a).entries()].filter(([k]) => k.startsWith(DV_KEY_PREFIX)));
    edit(a, (s) => s.insertRows(0, 3));
    await same([a, b]);
    expect((where(b) as Array<[string, number[][]]>)[0][1][0][0]).toBe(3);
    expect(JSON.stringify([...metaOf(ha.ydoc, a).entries()].filter(([k]) => k.startsWith(DV_KEY_PREFIX)))).toBe(written);
    const late = new WorkbookImpl('late', 'L');
    const hl = await late.attachCollab(new InMemoryProvider(), identity('L'), { roomId: 'dv-seed' });
    await same([a, late]);
    expect(where(late)).toEqual(where(a));
    [ha, hb, hl].forEach((h) => h.detach());
  });

  it('is refused to a version 9 client once the room holds rules, a version 9 room loads (it has no rules, and gets the version 10 stamp), and a newer room is refused', async () => {
    const a = book();
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'dv-gate' });
    expect(() => assertSchemaVersion(ha.ydoc, 9)).toThrow(CollabSchemaVersionError);
    // a room as a version 9 client wrote it: no rules
    const meta = metaOf(ha.ydoc, a);
    ha.ydoc.transact(() => {
      dvKeys(meta).forEach((k) => meta.delete(k));
      meta.delete(DV_SETTINGS_KEY);
      ha.ydoc.getMap('meta').set('schemaVersion', 9);
    });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'dv-gate' });
    await waitFor('b joined the version 9 room and stamped it 10', () => {
      expect(sheetOf(b).getDvRules()).toEqual([]);
      expect(readSchemaVersion(hb.ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    });
    ha.ydoc.getMap('meta').set('schemaVersion', COLLAB_SCHEMA_VERSION + 1);
    await expect(new WorkbookImpl('c', 'C').attachCollab(new InMemoryProvider(), identity('C'), { roomId: 'dv-gate' })).rejects.toThrow(CollabSchemaVersionError);
    [ha, hb].forEach((h) => h.detach());
  });

  it.each([['B then C', [0, 1]], ['C then B', [1, 0]]] as Array<[string, number[]]>)('two peers join a version 9 room, released %s: both stamp 10, both read the room the same, and a rule written by the creator is read by both', async (_order, release) => {
    const gates = [new GatedProvider(), new GatedProvider()];
    const room = `dv-join-${release.join('')}`;
    const a = book();
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: room });
    ha.ydoc.getMap('meta').set('schemaVersion', 9);
    const peers = [new WorkbookImpl('b', 'B'), new WorkbookImpl('c', 'C')];
    const handles = [await peers[0].attachCollab(gates[0], identity('B'), { roomId: room }), await peers[1].attachCollab(gates[1], identity('C'), { roomId: room })];
    gates.forEach((g) => g.gate());
    release.forEach((i) => gates[i].release());
    await waitFor('both peers stamped 10 and read the room as a does', () => {
      for (const h of [ha, ...handles]) expect(readSchemaVersion(h.ydoc)).toBe(COLLAB_SCHEMA_VERSION);
      expect(where(peers[0])).toEqual(where(a));
      expect(where(peers[1])).toEqual(where(a));
    });
    await same([a, ...peers]);
    [ha, ...handles].forEach((h) => h.detach());
  });

  it('a rule written by a host (setDataValidations) is a flat key stamped 10, outside the undo stack, and replaced whole by the next one; the settings follow', async () => {
    const a = new WorkbookImpl('a', 'A');
    a.setCellValue(undefined, 0, 0, 'x');
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'dv-host' });
    ha.ydoc.getMap('meta').set('schemaVersion', 9);
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'dv-host' });
    await same([a, b]);
    const fx = new DvFixture();
    const rules = book().getSheet().getDvRules();
    const steps = ha.undoManager.undoStack.length;
    expect(a.setDataValidations(sheetOf(a).id, rules, { disablePrompts: true })).toBe(3);
    void fx;
    await same([a, b]);
    expect(sheetOf(b).getDvRules().map((r) => r.id)).toEqual(['v00001', 'v00002', 'v00003']);
    expect(sheetOf(b).getDvSettings()).toEqual({ disablePrompts: true });
    expect(readSchemaVersion(ha.ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    // (not an edit: nothing to undo)
    expect(ha.undoManager.undoStack).toHaveLength(steps);
    expect(a.setDataValidations(sheetOf(a).id, rules.slice(0, 2))).toBe(2);
    await same([a, b]);
    expect(dvKeys(metaOf(ha.ydoc, a))).toEqual(['dv:v00001', 'dv:v00002']);
    expect(metaOf(ha.ydoc, a).has(DV_SETTINGS_KEY)).toBe(false);
    // a sheet that is not there is nothing, and clearing leaves no key
    expect(a.setDataValidations('nope', rules)).toBe(0);
    a.setDataValidations(sheetOf(a).id, undefined);
    await same([a, b]);
    expect(dvKeys(metaOf(hb.ydoc, b))).toEqual([]);
    [ha, hb].forEach((h) => h.detach());
  });

  it('replaceYDocFromData writes the rules with the stamp, as a plain function of the document (idempotent)', () => {
    const ydoc = new Y.Doc();
    ydoc.getMap('meta').set('schemaVersion', 9);
    const wb = book();
    replaceYDocFromData(ydoc, wb.getData(), 'origin');
    expect(readSchemaVersion(ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    const first = serializeYDocToData(ydoc).sheets[0].config.dvRules;
    replaceYDocFromData(ydoc, wb.getData(), 'origin');
    expect(serializeYDocToData(ydoc).sheets[0].config.dvRules).toEqual(first);
    stampSchemaVersion(ydoc);
    stampSchemaVersion(ydoc);
    expect(readSchemaVersion(ydoc)).toBe(COLLAB_SCHEMA_VERSION);
  });
});

describe('a file opened into a room replaces the shared rules', () => {
  const FIXTURES = path.resolve(__dirname, '../../../../fixtures/xlsx');
  const load = (name: string): Uint8Array => new Uint8Array(fs.readFileSync(path.join(FIXTURES, name)));

  it('the rules of the file are the room’s for every peer, in one transaction, the keys of the rules that were there are gone, and the stamp is 10', async () => {
    const a = book();
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'dv-replace' });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'dv-replace' });
    await same([a, b]);
    expect(dvKeys(metaOf(ha.ydoc, a))).toHaveLength(3);
    ha.ydoc.getMap('meta').set('schemaVersion', 9);
    await importFromXlsx(load('dv-rules.xlsx'), a);
    await same([a, b]);
    expect(sheetOf(b).getDvRules()).toHaveLength(15);
    expect(sheetOf(b).getDvRules()).toEqual(sheetOf(a).getDvRules());
    expect(readSchemaVersion(hb.ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    // (the old keys are gone with the old generation: what the room holds is the file's rules and nothing else)
    expect(dvKeys(metaOf(hb.ydoc, b))).toHaveLength(15);
    expect(sheetOf(b).getDvSettings()).toEqual({ xWindow: 12, yWindow: 34 });
    expect(b.getDvChecker(sheetOf(b).id).check(1, 0, 'Perhaps').ok).toBe(false);
    [ha, hb].forEach((h) => h.detach());
  });

  it('a file opened into a room whose rules are over the room’s cap says what it left out with the other items of the open', async () => {
    const rule = (n: number) => ({ ranges: [{ startRow: n, startCol: 0, endRow: n, endCol: 0 }], type: 'none' as const });
    const sheets = Array.from({ length: 5 }, (_, i) => ({ name: `S${i}`, cells: new Map(), dataValidations: Array.from({ length: 4001 }, (_, n) => rule(n)) }));
    const { exportXlsx } = await import('@b32nio/spindle-io/xlsx');
    const bytes = await exportXlsx({ sheets });
    const a = new WorkbookImpl('a', 'A');
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'dv-open-over' });
    const { loss } = await importFromXlsx(bytes, a);
    expect(loss.items.find((i) => i.id === 'xlsx.package.sizeLimit' && /shared workbook/.test(i.label))).toMatchObject({ count: 5, where: ['S4'], state: 'lost' });
    expect([...a.sheets.values()].map((s) => (s as SheetImpl).getDvRules().length)).toEqual([4001, 4001, 4001, 4001, 3996]);
    ha.detach();
  });

  it('leaves the rules over the cap out of the shared workbook (the first ones of the first sheets stay) and says so under xlsx.package.sizeLimit', async () => {
    const a = new WorkbookImpl('a', 'A');
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'dv-cap-open' });
    const { loss } = await importFromXlsx(load('dv-rules.xlsx'), a);
    expect(loss.items.some((i) => i.id === 'xlsx.package.sizeLimit' && /shared workbook/.test(i.label))).toBe(false);
    // (the cap is the room's: 20,000; a small one is given to the helper that makes the item)
    const left = a._capDvForRoom(10);
    expect(left).toEqual({ count: 6, where: ['Rules', 'Quiet'] });
    expect(roomDvItem(left as { count: number; where: string[] }, 10)).toMatchObject({ id: 'xlsx.package.sizeLimit', count: 6, state: 'lost' });
    expect(sheetOf(a).getDvRules()).toHaveLength(10);
    ha.detach();
  });
});

describe('what a room carries is bounded by its caps', () => {
  it('a workbook over the room’s cap cannot be attached (a blocker), and one at it can', async () => {
    const wb = new WorkbookImpl('w', 'W');
    const rule = sanitizeDvRule({ id: 'v00001', ranges: [{ startRowId: 'r', startColId: 'c', endRowId: 'r', endColId: 'c' }], type: 'none' }) as DvRule;
    const many = (n: number): DvRule[] => Array.from({ length: n }, (_, i) => ({ ...rule, id: `m${i}` }));
    const data = (n: number) => {
      const d = wb.getData();
      d.sheets[0].config.dvRules = many(n);
      return d;
    };
    const caps = { partBytes: 1, totalBytes: 1, parts: 1, objects: 5, dvRules: 5 };
    expect(getCollabBlockers(data(5))).toEqual([]);
    expect(getCollabBlockers(data(6), caps)).toEqual([expect.objectContaining({ id: 'collab.dvRulesOverCap', count: 6 })]);
    expect(getCollabBlockers(data(5), caps)).toEqual([]);
    expect(getCollabBlockers(data(MAX_DV_RULES_PER_SHEET))).toEqual([]);
    // (the default cap is the room's)
    const spread = wb.getData();
    spread.sheets = Array.from({ length: 5 }, (_, i) => ({ ...spread.sheets[0], id: `s${i}`, config: { ...spread.sheets[0].config, dvRules: many(MAX_DV_RULES_PER_SHEET).map((r) => ({ ...r })) } }));
    expect(getCollabBlockers(spread)).toEqual([expect.objectContaining({ id: 'collab.dvRulesOverCap', count: 5 * MAX_DV_RULES_PER_SHEET })]);
    wb.setData(spread);
    await expect(wb.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'dv-blocked' })).rejects.toBeInstanceOf(CollabBlockedError);
  });

  it('rules a host sets on the sheets of a room are cut to what the room carries, so this peer holds what every peer reads (the first of the first sheets)', async () => {
    const a = new WorkbookImpl('a', 'A');
    a.addSheet('Two');
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'dv-cap' });
    const fx = new DvFixture();
    const rules = Array.from({ length: 5 }, (_, i) => ({ ...(fx.add('none').rules[i] as DvRule), id: `v0000${i + 1}` }));
    const [one, two] = [...a.sheets.keys()];
    expect(a._capDvForRoom(3)).toBeUndefined();
    a.setDataValidations(one, rules.slice(0, 2));
    a.setDataValidations(two, rules.slice(0, 3));
    expect(a._capDvForRoom(3)).toEqual({ count: 2, where: ['Two'] });
    expect(sheetOf(a).getDvRules()).toHaveLength(2);
    expect((a.getSheet(two) as SheetImpl).getDvRules()).toHaveLength(1);
    expect(new WorkbookImpl('free', 'F')._capDvForRoom(1)).toBeUndefined();
    ha.detach();
  });

  it('reads at most the rules a sheet and a room hold, the first by key in code-unit order, and a sheet with more is not an error', () => {
    const ydoc = new Y.Doc();
    hydrateYDocFromData(ydoc, new WorkbookImpl('p', 'P').getData());
    const meta = getSheetYTypes([...getWorkbookYTypes(ydoc).sheets.values()][0]).meta;
    const range = { startRowId: 'r1', startColId: 'c1', endRowId: 'r2', endColId: 'c1' };
    ydoc.transact(() => {
      for (let i = 0; i < 12; i++) meta.set(`${DV_KEY_PREFIX}k${String(i).padStart(2, '0')}`, { id: `k${String(i).padStart(2, '0')}`, ranges: [range], type: 'none' });
    });
    expect(readSheetDv(meta, 5)?.map((r) => r.id)).toEqual(['k00', 'k01', 'k02', 'k03', 'k04']);
    expect(readSheetDv(meta)).toHaveLength(12);
    expect(MAX_DV_RULES_ROOM).toBeGreaterThan(MAX_DV_RULES_PER_SHEET);
    // (a sheet reads at most MAX_DV_RANGES_SHEET ranges in all: the first rule that does not fit ends the list)
    ydoc.transact(() => {
      for (let i = 0; i < 12; i++) meta.delete(`${DV_KEY_PREFIX}k${String(i).padStart(2, '0')}`);
      const wide = Array.from({ length: 1024 }, () => range);
      for (let i = 0; i < 60; i++) meta.set(`${DV_KEY_PREFIX}w${String(i).padStart(2, '0')}`, { id: `w${String(i).padStart(2, '0')}`, ranges: wide, type: 'none' });
    });
    expect(readSheetDv(meta)).toHaveLength(Math.floor(MAX_DV_RANGES_SHEET / 1024));
  });
});

describe('every value read from a peer is rebuilt', () => {
  const room = (): { meta: Y.Map<unknown>; ydoc: Y.Doc } => {
    const ydoc = new Y.Doc();
    hydrateYDocFromData(ydoc, new WorkbookImpl('p', 'P').getData());
    return { ydoc, meta: getSheetYTypes([...getWorkbookYTypes(ydoc).sheets.values()][0]).meta };
  };
  const R = { startRowId: 'r1', startColId: 'c1', endRowId: 'r2', endColId: 'c1' };

  it('a rule under the key of another, with an id that is not valid or not text, a type that is not one, ranges that are not a list or a missing bound is not read', () => {
    const { meta } = room();
    const good = { id: 'v00001', ranges: [R], type: 'whole', operator: 'between', formula1: { text: '1' }, formula2: { text: '2' } };
    meta.set('dv:v00001', good);
    meta.set('dv:other', { ...good, id: 'v00002' });
    meta.set('dv:v00003', { ...good, id: 'v00003', type: 'bogus' });
    meta.set('dv:v00004', { ...good, id: 'v00004', ranges: 'x' });
    meta.set('dv:v00005', { ...good, id: 'v00005', formula2: undefined });
    meta.set('dv:v00006', 'a string');
    meta.set('dv:v00007', null);
    meta.set('dv:bad id', { ...good, id: 'bad id' });
    expect(readSheetDv(meta)?.map((r) => r.id)).toEqual(['v00001']);
  });

  it('a rule keeps only its own fields, nothing from __proto__, constructor or toString, and its messages are bounded', () => {
    const { meta } = room();
    meta.set('dv:v00001', JSON.parse(`{"id":"v00001","ranges":[${JSON.stringify(R)}],"type":"none","showErrorMessage":true,"error":"${'x'.repeat(300)}","errorTitle":"ok","extra":{"evil":true},"toString":"x","__proto__":{"polluted":1}}`));
    const [rule] = readSheetDv(meta) as DvRule[];
    expect(rule).toEqual({ id: 'v00001', ranges: [R], type: 'none', showErrorMessage: true, errorTitle: 'ok' });
    expect(Object.keys(rule)).not.toContain('extra');
    expect(({} as Record<string, unknown>).polluted).toBeUndefined();
  });

  it('a formula keeps its text when its tree is not valid (the rule is then not enforced), and a rule with a formula without text is not read', () => {
    const { meta } = room();
    meta.set('dv:v00001', { id: 'v00001', ranges: [R], type: 'custom', formula1: { text: 'A1>0', ast: { type: 'function', functionName: 'NOSUCHFUNCTION', args: [] } } });
    meta.set('dv:v00002', { id: 'v00002', ranges: [R], type: 'custom', formula1: { ast: { type: 'number', value: 1 } } });
    const rules = readSheetDv(meta) as DvRule[];
    expect(rules.map((r) => r.id)).toEqual(['v00001']);
    expect(rules[0].formula1).toEqual({ text: 'A1>0' });
  });

  it('the settings are rebuilt: a number out of its range, a flag that is not true and a value that is not an object are left out', () => {
    const { ydoc, meta } = room();
    const read = (): unknown => serializeYDocToData(ydoc).sheets[0].config.dvSettings;
    meta.set(DV_SETTINGS_KEY, { disablePrompts: 'yes', xWindow: -4, yWindow: 7, extra: 1 });
    expect(read()).toEqual({ yWindow: 7 });
    meta.set(DV_SETTINGS_KEY, 'junk');
    expect(read()).toBeUndefined();
    meta.set(DV_SETTINGS_KEY, { disablePrompts: true });
    expect(read()).toEqual({ disablePrompts: true });
  });

  it('writeSheetDv skips a rule that is not valid and does not write one the key already holds; syncSheetDv removes the keys of rules that are gone and leaves other keys alone; settings go and come', () => {
    const { ydoc, meta } = room();
    const ok = sanitizeDvRule({ id: 'v00001', ranges: [R], type: 'none' }) as DvRule;
    ydoc.transact(() => {
      writeSheetDv(meta, [ok, { ...ok, id: 'v00002', type: 'nope' } as never]);
      meta.set('other', 1);
    });
    expect(dvKeys(meta)).toEqual(['dv:v00001']);
    let writes = 0;
    ydoc.on('update', () => writes++);
    ydoc.transact(() => writeSheetDv(meta, [ok]));
    expect(writes).toBe(0);
    ydoc.transact(() => syncSheetDv(meta, [{ ...ok, id: 'v00003' }], { xWindow: 5 }));
    expect(dvKeys(meta)).toEqual(['dv:v00003']);
    expect(meta.get('other')).toBe(1);
    expect(meta.get(DV_SETTINGS_KEY)).toEqual({ xWindow: 5 });
    ydoc.transact(() => writeSheetDvSettings(meta, { xWindow: 5 }));
    expect(writes).toBe(1);
    ydoc.transact(() => syncSheetDv(meta, []));
    expect(dvKeys(meta)).toEqual([]);
    expect(meta.has(DV_SETTINGS_KEY)).toBe(false);
    ydoc.transact(() => writeSheetDvSettings(meta, undefined));
    expect(meta.has(DV_SETTINGS_KEY)).toBe(false);
  });
});

describe('an edit that rewrites the ids inside a rule’s formula writes that rule’s key', () => {
  /** A room of two peers with two rules whose formulas name `SUM(B2:B6)>1` and `SUM(D2:E2)>1` (custom), and a late joiner's view. */
  async function room(id: string, gates?: GatedProvider[]): Promise<{ a: WorkbookImpl; b: WorkbookImpl; ha: Awaited<ReturnType<WorkbookImpl['attachCollab']>>; hb: Awaited<ReturnType<WorkbookImpl['attachCollab']>> }> {
    const fx = new DvFixture();
    fx.add('custom', { id: 'x', f1: 'SUM(B2:B6)>1', ranges: [[0, 0, 4, 0]], flags: SHOW });
    fx.add('custom', { id: 'y', f1: 'SUM(D2:E2)>1', ranges: [[0, 2, 4, 2]], flags: SHOW });
    fx.checker();
    const a = fx.wb;
    const ha = await a.attachCollab(gates?.[0] ?? new InMemoryProvider(), identity('A'), { roomId: id });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(gates?.[1] ?? new InMemoryProvider(), identity('B'), { roomId: id });
    await same([a, b]);
    return { a, b, ha, hb };
  }

  it('a delete of the row at the end of a range of a formula is followed by the rule for every peer, and an undo brings the old formula back', async () => {
    const { a, b, ha, hb } = await room('dv-edit');
    expect(texts(b)).toEqual(['=SUM(B2:B6)>1', '=SUM(D2:E2)>1']);
    edit(a, (s) => s.deleteRows(5, 1));
    await same([a, b]);
    expect(texts(b)).toEqual(['=SUM(B2:B5)>1', '=SUM(D2:E2)>1']);
    expect(readSchemaVersion(hb.ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    const late = new WorkbookImpl('late', 'L');
    const hl = await late.attachCollab(new InMemoryProvider(), identity('L'), { roomId: 'dv-edit' });
    await same([a, late]);
    expect(texts(late)).toEqual(['=SUM(B2:B5)>1', '=SUM(D2:E2)>1']);
    expect(a.undo()).toBe(true);
    await same([a, b, late]);
    expect(texts(b)).toEqual(['=SUM(B2:B6)>1', '=SUM(D2:E2)>1']);
    [ha, hb, hl].forEach((h) => h.detach());
  });

  it.each([['A then B', [0, 1]], ['B then A', [1, 0]]] as Array<[string, number[]]>)('two peers edit the formulas of different rules at once, released %s: both rewrites survive', async (_order, release) => {
    const gates = [new GatedProvider(), new GatedProvider()];
    const { a, b, ha, hb } = await room(`dv-two-${release.join('')}`, gates);
    gates.forEach((g) => g.gate());
    // a deletes row 6 (the end of x's range), b deletes column D (the start of y's range)
    edit(a, (s) => s.deleteRows(5, 1));
    edit(b, (s) => s.deleteCols(3, 1));
    const [x, y] = [dvFormulasOf(sheetOf(a).getDvRules()[0])[0].ast, dvFormulasOf(sheetOf(b).getDvRules()[1])[0].ast];
    expect(x).not.toEqual(dvFormulasOf(sheetOf(b).getDvRules()[0])[0].ast);
    expect(y).not.toEqual(dvFormulasOf(sheetOf(a).getDvRules()[1])[0].ast);
    release.forEach((i) => gates[i].release());
    await same([a, b]);
    // (the rule a rewrote is a's on both peers, and the one b rewrote is b's: two keys, each written by one peer, so both are kept)
    for (const peer of [a, b]) {
      expect(dvFormulasOf(sheetOf(peer).getDvRules()[0])[0].ast).toEqual(x);
      expect(dvFormulasOf(sheetOf(peer).getDvRules()[1])[0].ast).toEqual(y);
    }
    [ha, hb].forEach((h) => h.detach());
  });

  it.each([['A then B', [0, 1]], ['B then A', [1, 0]]] as Array<[string, number[]]>)('two peers edit the formula of the same rule at once, released %s: the peers end with the same rule (the last write of the key is the one that stands)', async (_order, release) => {
    const gates = [new GatedProvider(), new GatedProvider()];
    const { a, b, ha, hb } = await room(`dv-same-${release.join('')}`, gates);
    gates.forEach((g) => g.gate());
    edit(a, (s) => s.deleteRows(1, 1));
    edit(b, (s) => s.deleteRows(5, 1));
    const written = [dvFormulasOf(sheetOf(a).getDvRules()[0])[0].ast, dvFormulasOf(sheetOf(b).getDvRules()[0])[0].ast];
    expect(written[0]).not.toEqual(written[1]);
    release.forEach((i) => gates[i].release());
    await same([a, b]);
    expect(texts(a)).toEqual(texts(b));
    // (the tree that stands is one of the two writes, whole)
    expect(written).toContainEqual(dvFormulasOf(sheetOf(a).getDvRules()[0])[0].ast);
    [ha, hb].forEach((h) => h.detach());
  });

  it.each([['A then B', [0, 1]], ['B then A', [1, 0]]] as Array<[string, number[]]>)('one peer sets rules while another inserts rows, released %s: both peers end with the rule in the same place', async (_order, release) => {
    const gates = [new GatedProvider(), new GatedProvider()];
    const a = new WorkbookImpl('a', 'A');
    a.setCellValue(undefined, 9, 0, 'x');
    const ha = await a.attachCollab(gates[0], identity('A'), { roomId: `dv-set-${release.join('')}` });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(gates[1], identity('B'), { roomId: `dv-set-${release.join('')}` });
    await same([a, b]);
    gates.forEach((g) => g.gate());
    const fx = new DvFixture();
    fx.add('list', { items: ['p', 'q'], ranges: [[2, 0, 4, 0]] });
    // (the rule's ids are those of a's lines: a peer finds them by the order maps the rule's write carries)
    const rule = ((): DvRule => {
      const s = sheetOf(a);
      const [r1, r2] = [s.ensureRowId(2), s.ensureRowId(4)];
      const c = s.ensureColId(0);
      return { ...fx.rules[0], ranges: [{ startRowId: r1, startColId: c, endRowId: r2, endColId: c }], anchor: { rowId: r1, colId: c } };
    })();
    a.setDataValidations(sheetOf(a).id, [rule]);
    sheetOf(b).insertRows(0, 2);
    release.forEach((i) => gates[i].release());
    await waitFor('both peers hold the rule', () => {
      expect(sheetOf(a).getDvRules()).toHaveLength(1);
      expect(sheetOf(b).getDvRules()).toHaveLength(1);
    });
    await same([a, b]);
    // (the lines a made for the rule were not known to b when it inserted: they are where a put them, on both)
    expect(where(b)).toEqual(where(a));
    expect((where(a) as Array<[string, number[][]]>)[0][1]).toHaveLength(1);
    [ha, hb].forEach((h) => h.detach());
  });

  it('a rename of a sheet that a formula names is followed by the rule, and the version is stamped before the write', async () => {
    const fx = new DvFixture();
    fx.wb.addSheet('Two');
    fx.add('list', { f1: 'Two!$A$1:$A$3', flags: SHOW });
    fx.checker();
    const a = fx.wb;
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'dv-rename' });
    ha.ydoc.getMap('meta').set('schemaVersion', 9);
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'dv-rename' });
    await same([a, b]);
    a.renameSheet(a.getSheetIdByName('Two') as string, 'Deux');
    await same([a, b]);
    expect(texts(b)).toEqual(['=Deux!$A$1:$A$3']);
    expect(readSchemaVersion(hb.ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    [ha, hb].forEach((h) => h.detach());
  });

  it('a delete of a sheet takes its rules out of the room, and a 3D span in a rule of another sheet shrinks', async () => {
    const fx = new DvFixture();
    fx.wb.addSheet('Two');
    fx.wb.addSheet('Three');
    fx.add('custom', { f1: 'SUM(Two:Three!A1)>1', flags: SHOW });
    fx.checker();
    const a = fx.wb;
    const two = a.getSheet(a.getSheetIdByName('Two')) as SheetImpl;
    a.setDataValidations(two.id, [{ ...fx.rules[0], id: 'on-two' }]);
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'dv-delete' });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'dv-delete' });
    await waitFor('b holds both rules', () => expect(b.getData().sheets.map((s) => s.config.dvRules?.length)).toEqual([1, 1, undefined]));
    a.deleteSheet(two.id);
    await waitFor('b holds the shrunk span and no rules of the deleted sheet', () => {
      expect(b.getData().sheets.map((s) => s.config.dvRules?.length)).toEqual([1, undefined]);
      expect(texts(b, b.getSheet() as SheetImpl)).toEqual(['=SUM(Three:Three!A1)>1']);
    });
    [ha, hb].forEach((h) => h.detach());
  });

  it('a sort by one peer keeps the rules and the references of their formulas at their places on every peer, and is written under the current version even when the room was version 9', async () => {
    const a = new WorkbookImpl('a', 'A');
    a.setCellValue(undefined, 0, 0, 'h');
    a.setCellValue(undefined, 0, 1, 'h');
    [9, 5, 7, 1, 3].forEach((v, i) => {
      a.setCellValue(undefined, i + 1, 0, v);
      a.setCellValue(undefined, i + 1, 1, v);
    });
    const fx = new DvFixture();
    const sheet = sheetOf(a);
    fx.add('custom', { f1: '$B2>4', ranges: [[1, 0, 5, 0]], flags: SHOW });
    const base = fx.rules[0];
    const ranges = [{ startRowId: sheet.ensureRowId(1), startColId: sheet.ensureColId(0), endRowId: sheet.ensureRowId(5), endColId: sheet.ensureColId(0) }];
    const { formula } = await import('../test-support/cf-fixtures');
    a.setDataValidations(sheet.id, [{ ...base, id: 'x', ranges, anchor: { rowId: ranges[0].startRowId, colId: ranges[0].startColId }, formula1: formula(a, sheet, '$B2>4', 1, 0) }]);
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'dv-sort' });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'dv-sort' });
    await same([a, b]);
    const allowed = (wb: WorkbookImpl): number[] => {
      const checker = wb.getDvChecker(sheetOf(wb).id);
      return [1, 2, 3, 4, 5].filter((r) => checker.check(r, 0, 'q').ok === false);
    };
    // (the rule is true where the row's B is over 4: those rows allow what they get)
    const before = JSON.stringify(metaOf(ha.ydoc, a).get('dv:x'));
    ha.ydoc.getMap('meta').set('schemaVersion', 9);
    a.recordHistory();
    a.setSortOrder([{ column: 0, direction: 'asc' }]);
    a.sortSheet();
    await same([a, b]);
    expect(readSchemaVersion(ha.ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    expect(allowed(a)).toEqual(allowed(b));
    expect(texts(b)).toEqual(['=$B2>4']);
    expect(sheetOf(b).getDataValidations()[0].anchor).toEqual({ row: 1, col: 0 });
    expect(JSON.stringify(metaOf(ha.ydoc, a).get('dv:x'))).not.toBe(before);
    [ha, hb].forEach((h) => h.detach());
  });
});

describe('convergence under random concurrent structural edits', () => {
  const lcg = (seed: number): (() => number) => {
    let x = seed;
    return () => {
      x = (Math.imul(x, 1_664_525) + 1_013_904_223) >>> 0;
      return x / 0x1_0000_0000;
    };
  };

  const seeds = [1, 2, 3, 4, 5, 6];
  const orders: Array<[number, number]> = [[0, 1], [1, 0]];
  it.each(seeds.flatMap((seed) => orders.map((order) => [seed, order] as const)))('seed %i, release order %j: three peers make inserts, deletes, sorts, hides and filters on gated links, and after the release every peer reads the same rules, ranges and formulas', async (seed, order) => {
    const rnd = lcg(seed);
    const gates = [new GatedProvider(), new GatedProvider()];
    const fx = new DvFixture();
    for (let i = 0; i < 6; i++) fx.add('whole', { id: `v0000${i + 1}`, f1: `B${(i % 3) + 1}`, f2: `SUM(D1:D${i + 2})`, ranges: [[i * 2, i % 4, i * 2 + 3, (i % 4) + 1]], flags: SHOW });
    // (values to sort: the sort moves rows under the rules)
    for (let c = 0; c < 4; c++) fx.put(c, Array.from({ length: 14 }, (_, r) => ((r * 7 + c * 3 + seed) % 11) + 1));
    fx.checker();
    const a = fx.wb;
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: `dv-random-${seed}-${order.join('')}` });
    const peers = [new WorkbookImpl('b', 'B'), new WorkbookImpl('c', 'C')];
    const handles = [await peers[0].attachCollab(gates[0], identity('B'), { roomId: `dv-random-${seed}-${order.join('')}` }), await peers[1].attachCollab(gates[1], identity('C'), { roomId: `dv-random-${seed}-${order.join('')}` })];
    await same([a, ...peers]);
    gates.forEach((g) => g.gate());
    for (let n = 0; n < 8; n++) {
      for (const wb of [a, ...peers]) {
        const row = Math.floor(rnd() * 14);
        const col = Math.floor(rnd() * 6);
        const size = 1 + Math.floor(rnd() * 2);
        const kind = Math.floor(rnd() * 9);
        edit(wb, (s) => {
          if (kind === 0) s.insertRows(row, size);
          else if (kind === 1) s.deleteRows(row, size);
          else if (kind === 2) s.insertCols(col, size);
          else if (kind === 3) s.deleteCols(col, size);
          else if (kind === 4 || kind === 5) {
            wb.setSortOrder([{ column: col % 4, direction: kind === 4 ? 'asc' : 'desc' }]);
            wb.sortSheet();
          } else if (kind === 6) s.hideRow(row);
          else if (kind === 7) s.hideCol(col);
          else s.setAutoFilter({ startRow: row % 4, startCol: 0, endRow: (row % 4) + 6, endCol: 3 });
        });
      }
    }
    order.forEach((i) => gates[i].release());
    await same([a, ...peers]);
    expect(ids(peers[0])).toEqual(ids(a));
    [ha, ...handles].forEach((h) => h.detach());
  });
});
