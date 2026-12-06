import fs from 'node:fs';
import path from 'node:path';
import * as entry from './index';
import { MAX_KEPT_WARNINGS } from './opaque';
import { KEPT_ANCHOR_ID, keptAnchorLine, partText, resolveEnv, resolveKept, unfollowedKept, type KeptNoteAt } from './kept-resolve';
import { importFromXlsx } from './export/xlsx';
import type { SheetImpl } from './sheet';
import { WorkbookImpl } from './workbook';

const FIXTURES = path.resolve(__dirname, '../../../fixtures/xlsx');
async function opened(name: string): Promise<WorkbookImpl> {
  const wb = new WorkbookImpl('wb', 'WB');
  await importFromXlsx(new Uint8Array(fs.readFileSync(path.join(FIXTURES, name))), wb);
  return wb;
}

describe('partText', () => {
  it('is the UTF-8 text of the bytes, a byte order mark kept as a character so the places in it stay valid, and the same text for the same bytes', () => {
    const bytes = new Uint8Array([0xef, 0xbb, 0xbf, 0x3c, 0x61, 0x2f, 0x3e]);
    expect(partText(bytes)).toBe('﻿<a/>');
    expect(partText(bytes)).toBe('﻿<a/>');
    expect(partText(new TextEncoder().encode('é<b/>'))).toBe('é<b/>');
  });
  it('is undefined for bytes that are not UTF-8 text (and stays so)', () => {
    const bad = new Uint8Array([0xff, 0xfe, 0x3c, 0x00]);
    expect(partText(bad)).toBeUndefined();
    expect(partText(bad)).toBeUndefined();
  });
});

describe('MAX_KEPT_WARNINGS', () => {
  it('is one constant: the export tells that many lines one by one and the indicator (sheets-react) lists that many, and the package entry exports it', async () => {
    expect(entry.MAX_KEPT_WARNINGS).toBe(20);
    expect(entry.MAX_KEPT_WARNINGS).toBe(MAX_KEPT_WARNINGS);
  });
});

describe('keptAnchorLine', () => {
  const note: KeptNoteAt = { where: 'sheet "Data"', what: 'tables', range: 'A1:C5', reason: 'size' };
  it('begins with the id, then where, what and the range, and why', () => {
    expect(keptAnchorLine(note)).toBe(`${KEPT_ANCHOR_ID}: sheet "Data", tables A1:C5: it would change size (a table or a pivot table does not grow or shrink here), so it stays where the file had it.`);
  });
  it('leaves out an empty range, and cuts a long one', () => {
    expect(keptAnchorLine({ ...note, range: '', reason: 'stays' })).toBe(`${KEPT_ANCHOR_ID}: sheet "Data", tables: its anchors are inside a drawing or a legacy drawing the editor does not read or cannot write again, and stay where the file had them.`);
    const long = keptAnchorLine({ ...note, range: `X${'1'.repeat(100)}`, reason: 'notPlain' });
    expect(long).toContain(` X${'1'.repeat(62)}…:`);
  });
  it('has a sentence for every reason', () => {
    for (const reason of ['deleted', 'sheet', 'notPlain', 'size', 'dropped', 'absent', 'absentDropped', 'stays'] as const) expect(keptAnchorLine({ ...note, reason })).toMatch(/\.$/);
  });
  it('says a line that is not in the sheet but was not deleted is not in the sheet, and not that it was deleted', () => {
    const absent = keptAnchorLine({ ...note, reason: 'absent' });
    const dropped = keptAnchorLine({ ...note, reason: 'absentDropped' });
    expect(absent).toBe(`${KEPT_ANCHOR_ID}: sheet "Data", tables A1:C5: the rows or columns the range covered are no longer in the sheet (none of them was deleted: two peers changed the same place at once, and the order of the lines kept one change), so it stays where the file had it.`);
    expect(dropped).toContain('is no longer in the sheet (it was not deleted');
    for (const text of [absent, dropped]) expect(text).not.toMatch(/were all deleted|row or column was deleted/);
    expect(keptAnchorLine({ ...note, reason: 'dropped' })).toContain('its row or column was deleted, so it is not written');
  });
});

describe('resolveKept', () => {
  it('names a sheet with a long name shortened, and takes the names the file will have', async () => {
    const wb = await opened('sparklines.xlsx');
    const sheet = wb.getSheet() as SheetImpl;
    // the sparklines' sheet name is the file's: the data refs say so
    expect(resolveKept(wb, new Map([[sheet.id, 'Renamed']])).sheets.get(sheet.id)?.fragments[0].xml).toContain('Renamed!B2:E2');
    wb.renameSheet(sheet.id, 'S'.repeat(80));
    sheet.deleteCols(1, 4); // the data of every sparkline
    expect(resolveKept(wb).notes[0].where).toBe(`sheet "${'S'.repeat(63)}…"`);
    expect(resolveKept(wb, new Map([[sheet.id, 'Renamed']])).notes[0].where).toBe('sheet "Renamed"');
  });

  it('skips a part whose bytes the workbook does not hold (a host that could not verify them) or that is not text, and a part the graph does not name', async () => {
    const wb = await opened('tables.xlsx');
    (wb.getSheet() as SheetImpl).insertRows(0, 1);
    expect(resolveKept(wb).partTexts.size).toBe(1);
    const hash = wb.opaque?.parts.find((p) => p.name.includes('table'))?.hash as string;
    const bytes = wb.opaqueParts.get(hash);
    wb.opaqueParts.delete(hash);
    expect(resolveKept(wb).partTexts.size).toBe(0);
    wb.opaqueParts.set(hash, { ...(bytes as NonNullable<typeof bytes>), bytes: new Uint8Array([0xff, 0xfe, 0x00]) });
    expect(resolveKept(wb).partTexts.size).toBe(0);
    wb.opaqueParts.set(hash, bytes as NonNullable<typeof bytes>);
    const entry = wb.opaque?.partAnchors?.[0] as NonNullable<NonNullable<typeof wb.opaque>['partAnchors']>[number];
    wb.setPartAnchors([{ ...entry, name: 'xl/tables/other.xml' }]);
    expect(resolveKept(wb).partTexts.size).toBe(0);
  });

  it('tells a part that is not a plain range once its sheet had rows or columns inserted or deleted, and one that is on no sheet always; each by what it is', async () => {
    const wb = await opened('tables.xlsx');
    const sheet = (): SheetImpl => wb.getSheet() as SheetImpl;
    const entry = wb.opaque?.partAnchors?.[0] as NonNullable<NonNullable<typeof wb.opaque>['partAnchors']>[number];
    const fixed = [{ start: 0, end: 1, fixed: 'Sales[#All]' }];
    const scopes = [['table', 'table'], ['pivotTable', 'pivot table'], ['pivotCache', 'pivot cache'], ['chart', 'chart']] as const;
    for (const [scope, what] of scopes) {
      wb.setPartAnchors([{ ...entry, scope, anchors: fixed }]);
      expect(resolveKept(wb).notes).toEqual([]);
      sheet().insertRows(0, 1);
      const [note] = resolveKept(wb).notes;
      expect(note).toMatchObject({ what, range: 'Sales[#All]', reason: 'notPlain', where: `sheet "${sheet().name}", part ${entry.name}`, sheetId: sheet().id });
      wb.setData({ ...wb.getData(), sheets: wb.getData().sheets.map((s) => ({ ...s, config: { ...s.config, opaque: s.config.opaque && { ...s.config.opaque, edits: undefined } } })) });
    }
    wb.setPartAnchors([{ name: entry.name, scope: 'chart', anchors: fixed }]);
    const [loose] = resolveKept(wb).notes;
    expect(loose).toMatchObject({ what: 'chart', where: `part ${entry.name}` });
    expect(loose.sheetId).toBeUndefined();
  });
});

describe('setPartAnchors', () => {
  it('is for a workbook that keeps parts: it sets the places and clears them with an empty list, and does nothing for one that keeps none', async () => {
    const empty = new WorkbookImpl('e', 'E');
    empty.setPartAnchors([{ name: 'x', scope: 'table', anchors: [{ start: 0, end: 1, fixed: 'x' }] }]);
    expect(empty.opaque).toBeUndefined();
    const wb = await opened('tables.xlsx');
    expect(wb.opaque?.partAnchors).toHaveLength(1);
    wb.setPartAnchors([]);
    expect(wb.opaque?.partAnchors).toBeUndefined();
    expect(wb.opaque?.parts).toHaveLength(1);
  });
});

describe('unfollowedKept', () => {
  it('counts what does not follow the rows and columns: ranges that are not plain, in elements and in parts, and the anchors inside drawings', async () => {
    const wb = await opened('charts.xlsx');
    // (the charts of the drawing are objects the editor moves: only the anchors that are not are counted)
    expect(unfollowedKept(wb)).toEqual({ count: 0, where: [] });
    (wb.getSheet() as SheetImpl).setObjects(undefined, 2);
    expect(unfollowedKept(wb)).toEqual({ count: 2, where: ['sheet "Charts"'] });
    (wb.getSheet() as SheetImpl).setObjects(undefined, undefined);
    expect(unfollowedKept(wb)).toEqual({ count: 1, where: ['sheet "Charts"'] });
    // (a document saved before objects were read says neither how many objects nor how many anchors: its drawing counts as one that stays, as it did)
    const entry = wb.opaque?.partAnchors?.[0] as NonNullable<NonNullable<typeof wb.opaque>['partAnchors']>[number];
    wb.setPartAnchors([{ name: entry.name, scope: 'chart', anchors: [{ start: 0, end: 1, fixed: 'x' }, { start: 2, end: 3, fixed: 'y' }] }, { name: 'p2', scope: 'table', sheet: wb.getSheet().id, anchors: [{ start: 0, end: 1, fixed: 'z' }] }]);
    expect(unfollowedKept(wb)).toEqual({ count: 4, where: ['sheet "Charts"', `part ${entry.name}`] });
    // a sheet that keeps nothing, and a workbook with no kept parts
    expect(unfollowedKept(new WorkbookImpl('n', 'N'))).toEqual({ count: 0, where: [] });
    const bare = await opened('sparklines.xlsx');
    expect(unfollowedKept(bare)).toEqual({ count: 0, where: [] });
  });
});

describe('a sort and the places of kept ranges', () => {
  it('moves the ids of the corners only on the sheet that was sorted, in sheets and in parts, and does nothing when no id moved or nothing is kept', async () => {
    const wb = await opened('pivots-slicers.xlsx');
    const data = wb.getSheet(wb.getSheetIdByName('Data') as string) as SheetImpl;
    const pivot = wb.getSheet(wb.getSheetIdByName('Pivot') as string) as SheetImpl;
    const cache = (): string => JSON.stringify(wb.opaque?.partAnchors);
    const before = cache();
    // an id that moved on the pivot sheet changes nothing that names Data
    pivot.notifyRowsPermuted(new Map([[1, 'x']]), new Map([[1, 'y']]));
    expect(cache()).toBe(before);
    // no id moved, an id that is not at that place now, a place the sort did not reach
    data.notifyRowsPermuted(new Map([[1, 'x']]), new Map([[1, 'x']]));
    data.notifyRowsPermuted(new Map([[1, 'x']]), new Map());
    expect(cache()).toBe(before);
    // the ids of the source's first and last row exchanged
    const ids = [data.ensureRowId(0), data.ensureRowId(5)];
    data.notifyRowsPermuted(new Map([[0, ids[0]], [5, ids[1]]]), new Map([[0, ids[1]], [5, ids[0]]]));
    expect(cache()).not.toBe(before);
    expect(JSON.parse(cache())[0].anchors.find((a: { refs?: Array<{ r1?: string; r2?: string }> }) => a.refs)?.refs[0]).toMatchObject({ r1: ids[1], r2: ids[0] });
    // a workbook that keeps nothing, and a sheet that keeps nothing, have nothing to move
    // (a sheet outside a workbook has no one to tell)
    const { SheetImpl: Bare } = await import('./sheet');
    new Bare('s', 'S').notifyRowsPermuted(new Map([[0, 'a']]), new Map([[0, 'b']]));
    const bare = new WorkbookImpl('b', 'B');
    (bare.getSheet() as SheetImpl).notifyRowsPermuted(new Map([[0, 'a']]), new Map([[0, 'b']]));
    expect(bare.opaque).toBeUndefined();
  });
});

describe('resolveEnv', () => {
  it('finds a line of a sheet that is there, and nothing for a sheet that is not (with or without a side to look at, rows and columns)', () => {
    const wb = new WorkbookImpl('wb', 'WB');
    const sheet = wb.getSheet() as SheetImpl;
    const [row, col] = [sheet.ensureRowId(3), sheet.ensureColId(2)];
    const env = resolveEnv(wb);
    expect(env.rowIndex(sheet.id, row)).toBe(3);
    expect(env.rowIndex(sheet.id, row, 'after')).toBe(3);
    expect(env.colIndex(sheet.id, col)).toBe(2);
    expect(env.colIndex(sheet.id, col, 'before')).toBe(2);
    expect(env.rowIndex(sheet.id, 'gone', 'after')).toBeUndefined();
    for (const toward of [undefined, 'after', 'before'] as const) {
      expect(env.rowIndex('no-such-sheet', row, toward)).toBeUndefined();
      expect(env.colIndex('no-such-sheet', col, toward)).toBeUndefined();
    }
    expect(env.fileName('no-such-sheet')).toBeUndefined();
  });
});
