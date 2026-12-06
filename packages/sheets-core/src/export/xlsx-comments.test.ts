import { readFileSync } from 'fs';
import { resolve } from 'path';
import JSZip from 'jszip';
import { exportToXlsx, importFromXlsx } from './xlsx';
import { fileAuthorId, toEditorThread, toFileThread, UNKNOWN_DATE } from './xlsx-comments';
import { InMemoryProvider, __resetInMemoryRooms } from '@b32nio/spindle-shared';
import { WorkbookImpl } from '../workbook';
// Deliberately the io package's source, not its build: the structural check of the notes the writer produces is a test aid (io/src/xlsx/validate-package.ts, imported by tests only; it is in no bundle and is left out of the io tsconfig, so not even its declaration ships), and the
// round trips here are where the sheets-core export meets the real writer. A copy would drift from the writer's own tests; the package does not export it.
import { validateXlsxPackage } from '../../../io/src/xlsx/validate-package';
import { MAX_SHARED_THREADS } from '../comments';
import { getWorkbookYTypes } from '../collab/y-schema';
import { columnIndexToLabel } from '../formula-parser/cell-reference';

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
    // the report says exactly what happens: the limit, and that the file replaces the shared workbook so only its own threads are counted
    const effect = loss.items.find((i) => i.count === 7)?.effect ?? '';
    expect(effect).toContain('at most 10,000 comment threads, 20,000 comments and 4,000,000 characters');
    expect(effect).toContain('the file replaces the shared workbook, so what the room held before is not counted');
    expect(effect).toContain('are not in the shared workbook');
    // and they are the room's: a peer has the threads the file brought, up to the limit
    expect(getWorkbookYTypes(handle.ydoc).threads.size).toBe(MAX_SHARED_THREADS);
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

  it('keeps the threads across an export and a re-import (a thread with replies is written as a threaded comment, with its dates), stable from then on', async () => {
    const wb = new WorkbookImpl('w', 'W');
    await importFromXlsx(fixture('comments.xlsx'), wb);
    const warnings: string[] = [];
    const bytes = await exportToXlsx(wb, { onWarning: (m) => warnings.push(m) });
    // nothing is lost: the threaded comment is written as one, with its replies and dates
    expect(warnings).toEqual([]);
    const back = new WorkbookImpl('b', 'B');
    await importFromXlsx(bytes, back);
    expect(cellsOf(back)).toEqual(cellsOf(wb));
    const first = cellsOf(back).map(([r, c, s, comments]) => [r, c, s, (comments as string[][]).map((x) => x.slice(0, 2))]);
    expect(first[2]).toEqual([3, 2, 'open', [['Reviewer One', 'Please confirm this figure.'], ['Reviewer Two', 'Confirmed.']]]);
    // second generation: identical
    const again = new WorkbookImpl('c', 'C');
    await importFromXlsx(await exportToXlsx(back), again);
    expect(cellsOf(again)).toEqual(cellsOf(back));
  });

  // A note on a cell of a merged range that is not the range's top-left cell (the plan's risk "comment on a merged cell"). Decision: the note stays at its
  // own `ref`, as the file has it (nothing moves it to the anchor on import or export); a note Excel itself creates on a merged range is on the top-left cell
  // as far as is known, which is not checked against the app (D8).
  describe('a note on a merged cell that is not its anchor', () => {
    const withMerge = async (): Promise<Uint8Array> => {
      const zip = await JSZip.loadAsync(fixture('comments.xlsx'));
      const sheetPart = 'xl/worksheets/sheet1.xml';
      const xml = await zip.file(sheetPart)!.async('string');
      // A2:C3 holds the note of A2 (the anchor) and the note of B3 (inside the range, not the anchor); C4 is outside
      zip.file(sheetPart, xml.replace('</sheetData>', '</sheetData><mergeCells count="1"><mergeCell ref="A2:C3"/></mergeCells>'));
      return zip.generateAsync({ type: 'uint8array' });
    };
    const refsOf = async (bytes: Uint8Array): Promise<string[]> => [...(await JSZip.loadAsync(bytes).then((z) => z.file('xl/comments1.xml')!.async('string'))).matchAll(/<comment ref="([A-Z]+\d+)"/g)].map((m) => m[1]);

    it('is imported at its own cell, lists under that cell, is written at its own ref, and a re-open gives the same threads and the same merge', async () => {
      const wb = new WorkbookImpl('w', 'W');
      const { loss } = await importFromXlsx(await withMerge(), wb);
      expect(loss.items.map((i) => i.id)).not.toContain('xlsx.comments');
      const sheet = wb.getSheet();
      expect(sheet.getMergedRegions()).toEqual([{ startRow: 1, startCol: 0, endRow: 2, endCol: 2 }]);
      // imported: the anchor's note and the inner cell's note are both there, each on its own cell (B3 is row 2, column 1)
      expect(cellsOf(wb).map((t) => [t[0], t[1]])).toEqual([[1, 0], [2, 1], [3, 2]]);
      // the panel's listing (`useComments`: the label from the anchor's row and column indexes, "This cell" from the cell's ids) names B3 and finds it by B3
      const labels = sheet.comments.getThreads().map((t) => `${columnIndexToLabel(sheet.getColIndex(t.anchor.colId)!)}${sheet.getRowIndex(t.anchor.rowId)! + 1}`);
      expect(labels).toEqual(['A2', 'B3', 'C4']);
      expect(sheet.comments.getThreadsForCell(sheet.getRowId(2)!, sheet.getColId(1)!).map((t) => t.comments[0].body)).toEqual(['Second note, with <markup> & an ampersand.']);
      // exported: at its own ref, the merge as it was
      const bytes = await exportToXlsx(wb);
      expect(await refsOf(bytes)).toEqual(['A2', 'B3', 'C4']);
      expect(await validateXlsxPackage(bytes)).toEqual([]);
      // re-open: the same threads (the thread with replies as a threaded comment), the same merge, and the same again one generation later
      const back = new WorkbookImpl('b', 'B');
      await importFromXlsx(bytes, back);
      expect(back.getSheet().getMergedRegions()).toEqual(sheet.getMergedRegions());
      expect(cellsOf(back).map((t) => [t[0], t[1], t[2]])).toEqual(cellsOf(wb).map((t) => [t[0], t[1], t[2]]));
      const again = new WorkbookImpl('c', 'C');
      await importFromXlsx(await exportToXlsx(back), again);
      expect(cellsOf(again)).toEqual(cellsOf(back));
      expect(again.getSheet().getMergedRegions()).toEqual(sheet.getMergedRegions());
    });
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
    // (a comment made in the editor has its date, which a threaded comment keeps: the dates of a note were not written)
    expect(cellsOf(back).map((t) => t[3])).toEqual([[['U', 'kept', keep.comments[0].createdAt]]]);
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
    expect(await validateXlsxPackage(await exportToXlsx(wb))).toEqual([]);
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
    expect(await validateXlsxPackage(bytes)).toEqual([]);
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

  it('writes a thread made in the editor, with a date, as a threaded comment, and a person read from a file keeps its id', () => {
    const person = '{96837D53-A728-458C-8C68-E1B2C928C3E5}';
    const comment = (authorId: unknown, createdAt: string) => ({ id: 'a', authorId: authorId as string, authorName: 'A', body: 'x', createdAt });
    const thread = (c: ReturnType<typeof comment>) => ({ id: 't', anchor: { rowId: 'r', colId: 'c' }, status: 'open' as const, createdAt: 'x', comments: [c] });
    // an editor comment has a date (a note has none): one comment is a threaded comment then, and the author of the editor has no person id of the file
    expect(toFileThread(thread(comment('user-1', '2026-01-01T00:00:00.000Z')), 0, 0)).toEqual({ row: 0, col: 0, kind: 'threaded', comments: [{ author: 'A', text: 'x', date: '2026-01-01T00:00:00.000Z' }] });
    // a person of a file: the id the file had goes back (the `xlsx:` prefix is the editor's)
    expect(toFileThread(thread(comment(fileAuthorId('A', person), UNKNOWN_DATE)), 0, 0).comments).toEqual([{ author: 'A', text: 'x', authorId: person }]);
    // an author id that is no text (a peer can send anything) is no person id
    expect(toFileThread(thread(comment(42, UNKNOWN_DATE)), 0, 0).comments).toEqual([{ author: 'A', text: 'x' }]);
  });
});
