import * as Y from 'yjs';
import { InMemoryProvider, __resetInMemoryRooms, type CollabIdentity } from '@b32nio/spindle-shared';
import { WorkbookImpl } from '../workbook';
import {
  COLLAB_SCHEMA_VERSION,
  CollabSchemaVersionError,
  assertSchemaVersion,
  getSheetYTypes,
  readLineFormats,
  stampSchemaVersion,
  syncLineFormats,
  getWorkbookYTypes,
  hydrateYDocFromData,
  readSchemaVersion,
  serializeYDocToData,
} from './y-schema';
import { getCollabBlockers } from './blockers';

// S6 added the column / row default formats (flat keys of the sheet's meta map) and style fields, so the layout was at version 3 (S7 raised it to 4:
// these tests hold for any version from 3 on, so they read the current one).

const identity = (name: string): CollabIdentity => ({ userId: name, displayName: name, color: '#123456' });

function formatted(): WorkbookImpl {
  const wb = new WorkbookImpl('room', 'WB');
  wb.setCellValue(undefined, 0, 0, 'x');
  const sheet = wb.getSheet(undefined)!;
  const style = wb.getStylePool().getOrCreate({ bold: true, borderTop: '1px dashed #000000', borderTopKind: 'dashDot', fillPattern: 'darkGray', patternColor: '#112233', indent: 1 });
  const format = wb.getFormatPool().getOrCreate({ type: 'percentage', decimalPlaces: 1 });
  sheet.setColFormat(2, { styleId: style, formatId: format });
  sheet.setRowFormat(5, { styleId: style });
  return wb;
}

describe('column and row formats in the Y layout (schema version 3)', () => {
  afterEach(() => __resetInMemoryRooms());

  it('is at least version 3, stamped on a hydrated room, and a version 2 client refuses it', () => {
    expect(COLLAB_SCHEMA_VERSION).toBeGreaterThanOrEqual(3);
    const ydoc = new Y.Doc();
    hydrateYDocFromData(ydoc, formatted().getData());
    expect(readSchemaVersion(ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    expect(() => assertSchemaVersion(ydoc, 2)).toThrow(CollabSchemaVersionError);
    expect(() => assertSchemaVersion(ydoc, COLLAB_SCHEMA_VERSION)).not.toThrow();
    try {
      assertSchemaVersion(ydoc, 2);
    } catch (e) {
      expect(e).toMatchObject({ roomVersion: COLLAB_SCHEMA_VERSION, supportedVersion: 2 });
      expect((e as Error).message).toMatch(new RegExp(`version ${COLLAB_SCHEMA_VERSION}.*only supports up to version 2`));
    }
  });

  it('a workbook with column and row formats is not blocked from collaboration', () => {
    expect(getCollabBlockers(formatted().getData())).toEqual([]);
  });

  it('hydrates and serializes the formats and the style fields', () => {
    const ydoc = new Y.Doc();
    hydrateYDocFromData(ydoc, formatted().getData());
    const copy = new WorkbookImpl('copy', 'Copy');
    copy.setData(serializeYDocToData(ydoc));
    const sheet = copy.getSheet(undefined)!;
    const col = sheet.getColFormat(2)!;
    expect(copy.getStylePool().get(col.styleId!)).toMatchObject({ borderTopKind: 'dashDot', fillPattern: 'darkGray', patternColor: '#112233', indent: 1 });
    expect(copy.getFormatPool().get(col.formatId!)).toMatchObject({ type: 'percentage' });
    expect(sheet.getRowFormat(5)?.styleId).toBe(col.styleId);
    expect(sheet.getColFormat(1)).toBeUndefined();
  });

  it('an old room (schema 2, sheets without the maps) loads, edits, and takes a format', async () => {
    const a = new WorkbookImpl('room', 'WB');
    a.setCellValue(undefined, 0, 0, 'hello');
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'old' });
    ha.ydoc.getMap('meta').set('schemaVersion', 2);
    const sheetMap = getWorkbookYTypes(ha.ydoc).sheets.get(a.getSheet(undefined)!.id)!;
    expect(readLineFormats(getSheetYTypes(sheetMap).meta, 'col')).toEqual([]);

    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'old' });
    expect(b.getCell(undefined, 0, 0)?.value).toBe('hello');
    b.setCellValue(undefined, 1, 0, 'edit');
    expect(a.getCell(undefined, 1, 0)?.value).toBe('edit');
    // setting a format on the old sheet adds the maps and reaches the other client
    const style = b.getStylePool().getOrCreate({ bold: true });
    b.getSheet(undefined)!.setColFormat(3, { styleId: style });
    expect(readLineFormats(getSheetYTypes(getWorkbookYTypes(hb.ydoc).sheets.get(b.getSheet(undefined)!.id)!).meta, 'col')).toHaveLength(1);
    expect(a.getSheet(undefined)!.getColFormat(3)?.styleId).toBe(style);
    expect(a.getStylePool().get(style)).toMatchObject({ bold: true });
    ha.detach();
    hb.detach();
  });

  it('two clients converge on column and row formats, including their removal and the style pool', async () => {
    const a = formatted();
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'room' });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'room' });
    const sa = a.getSheet(undefined)!;
    const sb = b.getSheet(undefined)!;
    expect(sb.getColFormat(2)).toEqual(sa.getColFormat(2));
    expect(b.getStylePool().get(sb.getColFormat(2)!.styleId!)).toMatchObject({ bold: true, fillPattern: 'darkGray' });

    const other = b.getStylePool().getOrCreate({ italic: true });
    b.getSheet(undefined)!.setRowFormat(7, { styleId: other });
    a.getSheet(undefined)!.setColFormat(2, undefined);
    // (a remote change reloads the sheets, so they are fetched again)
    for (const [name, wb] of [['a', a], ['b', b]] as const) {
      const s = wb.getSheet(undefined)!;
      expect([name, s.getColFormat(2)]).toEqual([name, undefined]);
      expect([name, s.getRowFormat(7)?.styleId]).toEqual([name, other]);
      expect(s.getRowFormat(7)?.styleId).toBe(other);
      expect(s.getRowFormat(5)).toBeDefined();
    }
    expect(a.getStylePool().get(other)).toMatchObject({ italic: true });
    // a cell typed into the formatted row starts with its format on both
    b.setCellValue(undefined, 5, 1, 9);
    expect(a.getCell(undefined, 5, 1)?.styleId).toBe(b.getSheet(undefined)!.getRowFormat(5)!.styleId);
    ha.detach();
    hb.detach();
  });

  it('puts only the styles and number formats a format names, and that exist, into the shared pools', async () => {
    const a = new WorkbookImpl('room', 'WB');
    a.setCellValue(undefined, 0, 0, 'x');
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'pools' });
    const sheet = a.getSheet(undefined)!;
    const format = a.getFormatPool().getOrCreate({ type: 'percentage', decimalPlaces: 2 });
    const style = a.getStylePool().getOrCreate({ bold: true });
    const pools = getWorkbookYTypes(ha.ydoc);
    // a number format alone; a style and a format the pools do not have (nothing to share); then the ones that are there, twice
    sheet.setColFormat(1, { formatId: format });
    expect(pools.formatPool.has(format)).toBe(true);
    sheet.setColFormat(2, { styleId: 'style_ghost', formatId: 'format_ghost' });
    expect(pools.stylePool.has('style_ghost')).toBe(false);
    expect(pools.formatPool.has('format_ghost')).toBe(false);
    sheet.setRowFormat(3, { styleId: style, formatId: format });
    sheet.setRowFormat(4, { styleId: style, formatId: format });
    expect(pools.stylePool.get(style)).toMatchObject({ bold: true });
    ha.detach();
  });

  it('keeps the formats as flat keys of the sheet meta map: no nested map is ever created', () => {
    const ydoc = new Y.Doc();
    hydrateYDocFromData(ydoc, formatted().getData());
    const sheetMap = [...getWorkbookYTypes(ydoc).sheets.values()][0]!;
    expect(sheetMap.has('colStyles')).toBe(false);
    expect(sheetMap.has('rowStyles')).toBe(false);
    const meta = getSheetYTypes(sheetMap).meta;
    expect([...meta.keys()].filter((k) => k.startsWith('colFormat:') || k.startsWith('rowFormat:'))).toHaveLength(2);
    expect(readLineFormats(meta, 'col')).toHaveLength(1);
    expect(readLineFormats(meta, 'row')).toHaveLength(1);
  });

  it('readLineFormats ignores unsafe ids and non-objects; syncLineFormats writes only what differs and removes the rest', () => {
    const meta = new Y.Doc().getMap<unknown>('m');
    meta.set('colFormat:__proto__', { styleId: 'x' });
    meta.set('colFormat:', { styleId: 'x' });
    meta.set('colFormat:c1', 'nope');
    meta.set('colFormat:c2', { styleId: 's' });
    meta.set('name', 'unrelated');
    expect(readLineFormats(meta, 'col')).toEqual([['c2', { styleId: 's' }]]);
    syncLineFormats(meta, 'col', new Map([['c2', { styleId: 's' }], ['c3', { formatId: 'f' }]]));
    expect(readLineFormats(meta, 'col').sort()).toEqual([['c2', { styleId: 's' }], ['c3', { formatId: 'f' }]]);
    syncLineFormats(meta, 'col', undefined);
    expect(readLineFormats(meta, 'col')).toEqual([]);
    expect(meta.get('name')).toBe('unrelated');
  });

  it('stampSchemaVersion raises 1 and 2 to the current version, is idempotent and never lowers a newer version', () => {
    const ydoc = new Y.Doc();
    stampSchemaVersion(ydoc);
    expect(readSchemaVersion(ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    ydoc.getMap('meta').set('schemaVersion', 2);
    stampSchemaVersion(ydoc);
    expect(readSchemaVersion(ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    ydoc.getMap('meta').set('schemaVersion', COLLAB_SCHEMA_VERSION + 1);
    stampSchemaVersion(ydoc);
    expect(readSchemaVersion(ydoc)).toBe(COLLAB_SCHEMA_VERSION + 1);
  });

  it('a current client stamps a version 2 room on attach: a version 2 client is then refused, an old state still loads, a newer room is refused', async () => {
    const a = new WorkbookImpl('room', 'WB');
    a.setCellValue(undefined, 0, 0, 'hello');
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'v2' });
    ha.ydoc.getMap('meta').set('schemaVersion', 2);
    expect(readSchemaVersion(ha.ydoc)).toBe(2);
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'v2' });
    expect(b.getCell(undefined, 0, 0)?.value).toBe('hello');
    expect(readSchemaVersion(hb.ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    expect(readSchemaVersion(ha.ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    expect(() => assertSchemaVersion(hb.ydoc, 2)).toThrow(CollabSchemaVersionError);
    expect(getCollabBlockers(b.getData())).toEqual([]);
    const c = new WorkbookImpl('c', 'C');
    ha.ydoc.getMap('meta').set('schemaVersion', COLLAB_SCHEMA_VERSION + 1);
    await expect(c.attachCollab(new InMemoryProvider(), identity('C'), { roomId: 'v2' })).rejects.toThrow(CollabSchemaVersionError);
    ha.detach();
    hb.detach();
  });

  it('the first format written into a room still at version 2 stamps it (before any attach-time stamp could)', async () => {
    const a = new WorkbookImpl('room', 'WB');
    a.setCellValue(undefined, 0, 0, 'x');
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'first' });
    ha.ydoc.getMap('meta').set('schemaVersion', 2);
    a.getSheet(undefined)!.setColFormat(1, { styleId: a.getStylePool().getOrCreate({ bold: true }) });
    expect(readSchemaVersion(ha.ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    ha.detach();
  });
});

// Two peers write the first column / row formats of a room written before schema 3 while neither has seen the other's write.
// The formats are flat keys of an existing map, so every write survives (a lazily created nested map kept only one peer's).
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

describe.each([['B then C'], ['C then B']])('concurrent first writes into a pre-v3 room (released %s)', (order) => {
  afterEach(() => __resetInMemoryRooms());

  it('keeps every column and row format; same-column writes are last-writer-wins and converge', async () => {
    const a = new WorkbookImpl('room', 'WB');
    a.setCellValue(undefined, 0, 0, 'seed');
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'race' });
    ha.ydoc.getMap('meta').set('schemaVersion', 2);

    const pb = new GatedProvider();
    const pc = new GatedProvider();
    const b = new WorkbookImpl('b', 'B');
    const c = new WorkbookImpl('c', 'C');
    const hb = await b.attachCollab(pb, identity('B'), { roomId: 'race' });
    const hc = await c.attachCollab(pc, identity('C'), { roomId: 'race' });
    pb.gate();
    pc.gate();

    const sb = b.getSheet(undefined)!;
    const sc = c.getSheet(undefined)!;
    const bold = b.getStylePool().getOrCreate({ bold: true });
    // (pool ids are allocated per client: give the two peers different ids so the test is about the formats, not about id clashes)
    c.getStylePool().getOrCreate({ fontSize: 99 });
    const italic = c.getStylePool().getOrCreate({ italic: true });
    expect(italic).not.toBe(bold);
    sb.setColFormat(1, { styleId: bold });
    sc.setColFormat(2, { styleId: italic });
    sb.setRowFormat(4, { styleId: bold });
    sc.setRowFormat(6, { styleId: italic });
    sb.setColFormat(3, { styleId: bold });
    sc.setColFormat(3, { styleId: italic });

    const first = order === 'B then C' ? pb : pc;
    const second = order === 'B then C' ? pc : pb;
    first.release();
    second.release();

    const wbs = [a, b, c];
    for (const wb of wbs) {
      const s = wb.getSheet(undefined)!;
      expect(s.getColFormat(1)?.styleId).toBe(bold);
      expect(s.getColFormat(2)?.styleId).toBe(italic);
      expect(s.getRowFormat(4)?.styleId).toBe(bold);
      expect(s.getRowFormat(6)?.styleId).toBe(italic);
      expect([bold, italic]).toContain(s.getColFormat(3)?.styleId);
      expect(wb.getStylePool().get(bold)).toMatchObject({ bold: true });
      expect(wb.getStylePool().get(italic)).toMatchObject({ italic: true });
    }
    const winner = a.getSheet(undefined)!.getColFormat(3)?.styleId;
    expect(b.getSheet(undefined)!.getColFormat(3)?.styleId).toBe(winner);
    expect(c.getSheet(undefined)!.getColFormat(3)?.styleId).toBe(winner);
    expect(readSchemaVersion(ha.ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    ha.detach();
    hb.detach();
    hc.detach();
  });
});
