import { readFileSync } from 'fs';
import { resolve } from 'path';
import JSZip from 'jszip';
import { exportToXlsx, importFromXlsx } from './xlsx';
import { fileAuthorId, toEditorThread, toFileThread, UNKNOWN_DATE } from './xlsx-comments';
import { InMemoryProvider, __resetInMemoryRooms } from '@b32nio/spindle-shared';
import { WorkbookImpl } from '../workbook';
import { validateNotesPackage } from '../../../io/src/xlsx/validate-notes';
import { MAX_SHARED_THREADS } from '../comments';

const fixture = (name: string): Uint8Array => new Uint8Array(readFileSync(resolve(__dirname, '../../../../fixtures/xlsx', name)));
const cellsOf = (wb: WorkbookImpl) => {
  const sheet = wb.getSheet();
  return sheet.comments.getThreads().map((t) => [sheet.getRowIndex(t.anchor.rowId), sheet.getColIndex(t.anchor.colId), t.status, t.comments.map((c) => [c.authorName, c.body, c.createdAt])]);
};

describe('comments through XLSX', () => {
  afterEach(() => __resetInMemoryRooms());

  it('takes every note into a workbook that is not shared, and reports what a shared one leaves out (xlsx.package.sizeLimit with the count)', async () => {
    const source = new WorkbookImpl('s', 'S');
    const sheet = source.getSheet();
    source.getSheet().comments.addImported(
      Array.from({ length: MAX_SHARED_THREADS + 7 }, (_, i) => ({ ...toEditorThread({ row: i, col: 0, kind: 'note', comments: [{ author: 'A', text: `n${i}` }] }), anchor: { rowId: sheet.ensureRowId(i), colId: sheet.ensureColId(0) } })),
    );
    const bytes = await exportToXlsx(source);
    const local = new WorkbookImpl('l', 'L');
    const plain = await importFromXlsx(bytes, local);
    expect(local.getSheet().comments.getThreads()).toHaveLength(MAX_SHARED_THREADS + 7);
    expect(plain.loss.items.filter((i) => i.label.startsWith('comment thread(s) over the limit'))).toEqual([]);

    const shared = new WorkbookImpl('w', 'W');
    const handle = await shared.attachCollab(new InMemoryProvider(), { userId: 'A', displayName: 'A', color: '#123456' }, { roomId: 'xlsx-threads-cap' });
    const { loss } = await importFromXlsx(bytes, shared);
    expect(shared.getSheet().comments.getThreads()).toHaveLength(MAX_SHARED_THREADS);
    expect(loss.items.filter((i) => i.id === 'xlsx.package.sizeLimit' && i.label.startsWith('comment thread(s) over the limit'))).toMatchObject([{ count: 7, state: 'lost' }]);
    // the report says exactly what happens: the limit, that the notes are in this copy only, and that a peer's change replaces it
    const effect = loss.items.find((i) => i.count === 7)?.effect ?? '';
    expect(effect).toContain('at most 10,000 comment threads, 20,000 comments and 4,000,000 characters');
    expect(effect).toContain('in your copy only (they are not shared with the others, and the next change by another collaborator replaces your copy with the shared state)');
    handle.detach();
  }, 60_000);

  it('imports the notes and the threaded comment of a file as threads, and nothing is reported as lost for them', async () => {
    const wb = new WorkbookImpl('w', 'W');
    const { loss } = await importFromXlsx(fixture('comments.xlsx'), wb);
    expect(loss.items.map((i) => i.id)).not.toContain('xlsx.comments');
    expect(cellsOf(wb)).toEqual([
      [1, 0, 'open', [['Reviewer One', 'Plain note on the first region.', UNKNOWN_DATE]]],
      [2, 1, 'open', [['Reviewer Two', 'Second note, with <markup> & an ampersand.', UNKNOWN_DATE]]],
      [3, 2, 'open', [['Reviewer One', 'Please confirm this figure.', '2026-01-15T09:00:00.000Z'], ['Reviewer Two', 'Confirmed.', '2026-01-15T09:30:00.000Z']]],
    ]);
    const thread = wb.getSheet().comments.getThreads()[2];
    expect(thread.comments[0].authorId).toBe('xlsx:{00000000-0000-0000-0000-000000000001}');
    expect(thread.createdAt).toBe('2026-01-15T09:00:00.000Z');
  });

  it('keeps the threads across an export and a re-import (the thread as one note), stable from then on', async () => {
    const wb = new WorkbookImpl('w', 'W');
    await importFromXlsx(fixture('comments.xlsx'), wb);
    const warnings: string[] = [];
    const bytes = await exportToXlsx(wb, { onWarning: (m) => warnings.push(m) });
    expect(warnings).toHaveLength(1);
    expect(warnings[0]).toMatch(/1 comment thread\(s\) were saved as notes/);
    const back = new WorkbookImpl('b', 'B');
    await importFromXlsx(bytes, back);
    const first = cellsOf(back).map(([r, c, s, comments]) => [r, c, s, (comments as string[][]).map((x) => x.slice(0, 2))]);
    expect(first[2]).toEqual([3, 2, 'open', [['Reviewer One', 'Reviewer One:\nPlease confirm this figure.\n\nReviewer Two:\nConfirmed.']]]);
    // second generation: identical
    const again = new WorkbookImpl('c', 'C');
    await importFromXlsx(await exportToXlsx(back), again);
    expect(cellsOf(again)).toEqual(cellsOf(back));
  });

  it('does not write a thread whose row was deleted', async () => {
    const wb = new WorkbookImpl('w', 'W');
    const id = wb.activeSheetId;
    wb.setCellValue(id, 0, 0, 'x');
    const keep = wb.getSheet().comments.addThread({ rowId: wb.getSheet().ensureRowId(0), colId: wb.getSheet().ensureColId(0) }, 'kept', { id: 'u', name: 'U' });
    const lost = wb.getSheet().comments.addThread({ rowId: wb.getSheet().ensureRowId(4), colId: wb.getSheet().ensureColId(1) }, 'gone', { id: 'u', name: 'U' });
    wb.getSheet().deleteRows(4, 1);
    const back = new WorkbookImpl('b', 'B');
    const warnings: string[] = [];
    await importFromXlsx(await exportToXlsx(wb, { onWarning: (m) => warnings.push(m) }), back);
    expect(cellsOf(back).map((t) => t[3])).toEqual([[['U', 'kept', UNKNOWN_DATE]]]);
    // the thread that was dropped is told, once and counted; the store still holds it
    expect(warnings.filter((m) => m.includes('are not in the file'))).toEqual([expect.stringMatching(/^1 comment thread\(s\) are not in the file: the row or column/)]);
    expect(wb.getSheet().comments.getThreads()).toHaveLength(2);
    expect(keep.id).not.toBe(lost.id);
  });

  it('extends the sheet to a note far from the data, and the cells are untouched', async () => {
    const wb = new WorkbookImpl('w', 'W');
    const id = wb.activeSheetId;
    wb.setCellValue(id, 0, 0, 'x');
    const s = wb.getSheet();
    s.comments.addThread({ rowId: s.ensureRowId(2500), colId: s.ensureColId(150) }, 'far', { id: 'u', name: 'U' });
    const back = new WorkbookImpl('b', 'B');
    await importFromXlsx(await exportToXlsx(wb), back);
    expect(cellsOf(back)[0].slice(0, 2)).toEqual([2500, 150]);
    expect(back.getSheet().rowCount).toBeGreaterThan(2500);
    expect(back.getCellValue(id === back.activeSheetId ? id : back.activeSheetId, 0, 0)).toBe('x');
  });

  it('writes the notes into the package parts', async () => {
    const wb = new WorkbookImpl('w', 'W');
    await importFromXlsx(fixture('comments.xlsx'), wb);
    const zip = await JSZip.loadAsync(await exportToXlsx(wb));
    expect(zip.file('xl/comments1.xml')).not.toBeNull();
    expect(zip.file('xl/drawings/vmlDrawing1.vml')).not.toBeNull();
    expect(await validateNotesPackage(await exportToXlsx(wb))).toEqual([]);
  });

  it('writes a package the structural check accepts from hostile threads that have a cell: control characters, lone surrogates, huge text, odd authors, two threads on one cell', async () => {
    const wb = new WorkbookImpl('w', 'W');
    const s = wb.getSheet();
    const at = (r: number, c: number) => ({ rowId: s.ensureRowId(r), colId: s.ensureColId(c) });
    const c = (authorName: string, body: string) => ({ id: `c${authorName.length}${body.length}`, authorId: 'x', authorName, body, createdAt: 'x' });
    s.comments.loadJSON([
      { id: 'a', anchor: at(0, 0), status: 'open', createdAt: 'x', comments: [c('__proto__', 'a\u0001b\ud800c\r\nd'), c('constructor', 'x'.repeat(40_000))] },
      { id: 'b', anchor: at(0, 0), status: 'resolved', createdAt: 'x', comments: [c('', 'second thread on the cell')] },
      { id: 'd', anchor: at(1048575, 16383), status: 'open', createdAt: 'x', comments: [c('Z'.repeat(400), '<&>')] },
    ]);
    const bytes = await exportToXlsx(wb);
    expect(await validateNotesPackage(bytes)).toEqual([]);
    const back = new WorkbookImpl('b', 'B');
    await importFromXlsx(bytes, back);
    expect(back.getSheet().comments.getThreads()).toHaveLength(2);
  });

  it('survives hostile peer threads on export: values that are not strings are left out, nothing is thrown', async () => {
    const wb = new WorkbookImpl('w', 'W');
    const s = wb.getSheet();
    wb.setCellValue(wb.activeSheetId, 0, 0, 1);
    s.comments.loadJSON([
      { id: 't', anchor: { rowId: s.ensureRowId(0), colId: s.ensureColId(0) }, status: 'open', createdAt: 'x', comments: [{ id: 'c', authorId: '__proto__', authorName: 5 as unknown as string, body: {} as unknown as string, createdAt: 'x' }] },
      { id: 't2', anchor: { rowId: 'nope', colId: 'nope' }, status: 'open', createdAt: 'x', comments: [] },
    ]);
    const warnings: string[] = [];
    await exportToXlsx(wb, { onWarning: (m) => warnings.push(m) });
    // t2's anchor names no row or column of the sheet: it is counted as an orphan thread too
    expect(warnings).toEqual([expect.stringMatching(/^1 comment thread\(s\) are not in the file/), '2 comment(s) were left out of the file: no cell of the sheet, or no text.']);
  });
});

describe('thread conversion', () => {
  it('names an author with no name, takes the person id for the author id and the first date for the thread', () => {
    expect(fileAuthorId('Ann', undefined)).toBe('xlsx:Ann');
    expect(fileAuthorId('Ann', '{p}')).toBe('xlsx:{p}');
    const t = toEditorThread({ row: 0, col: 0, kind: 'threaded', resolved: true, comments: [{ author: '', text: 'a', date: '2024-01-01T00:00:00.000Z' }, { author: 'B', text: 'b' }] });
    expect(t.status).toBe('resolved');
    // the file does not say when a thread was resolved: nothing is made up
    expect(t).not.toHaveProperty('resolvedAt');
    expect(t).not.toHaveProperty('resolvedBy');
    expect(t.comments.map((c) => [c.authorName, c.createdAt])).toEqual([['Unknown author', '2024-01-01T00:00:00.000Z'], ['B', UNKNOWN_DATE]]);
    expect(new Set([t.id, ...t.comments.map((c) => c.id)]).size).toBe(3);
    // an empty author name: the name shown and the author id agree (what a save and re-open gives)
    expect(t.comments[0].authorId).toBe('xlsx:Unknown author');
    expect(t.comments[1].authorId).toBe('xlsx:B');
    expect(toEditorThread({ row: 0, col: 0, kind: 'note', comments: [] })).toMatchObject({ createdAt: UNKNOWN_DATE, status: 'open' });
  });

  it('turns a thread back into the file shape, leaving the unknown date out', () => {
    const thread = { id: 't', anchor: { rowId: 'r', colId: 'c' }, status: 'resolved' as const, createdAt: 'x', comments: [{ id: 'a', authorId: 'u', authorName: 'A', body: 'one', createdAt: UNKNOWN_DATE }, { id: 'b', authorId: 'u', authorName: 'B', body: 'two', createdAt: '2024-01-01T00:00:00.000Z' }] };
    expect(toFileThread(thread, 3, 4)).toEqual({ row: 3, col: 4, kind: 'threaded', resolved: true, comments: [{ author: 'A', text: 'one' }, { author: 'B', text: 'two', date: '2024-01-01T00:00:00.000Z' }] });
    // the unknown date of an undated note is never written, nor is anything of a resolved state beyond the flag
    const undated = toEditorThread({ row: 0, col: 0, kind: 'threaded', resolved: true, comments: [{ author: 'A', text: 'x' }, { author: 'B', text: 'y' }] });
    expect(JSON.stringify(toFileThread({ ...undated, anchor: thread.anchor }, 0, 0))).not.toMatch(/1970|resolvedAt|date/);
    expect(toFileThread({ ...thread, status: 'open', comments: [thread.comments[0]] }, 0, 0)).toEqual({ row: 0, col: 0, kind: 'note', comments: [{ author: 'A', text: 'one' }] });
  });
});
