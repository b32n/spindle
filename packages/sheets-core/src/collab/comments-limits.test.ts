import { readFileSync } from 'fs';
import { resolve } from 'path';
import JSZip from 'jszip';
import { InMemoryProvider, __resetInMemoryRooms, type CollabIdentity } from '@b32nio/spindle-shared';
import { WorkbookImpl } from '../workbook';
import { importFromXlsx } from '../export/xlsx';
import { toEditorThread } from '../export/xlsx-comments';
import {
  MAX_SHARED_COMMENTS,
  MAX_SHARED_COMMENT_CHARS,
  MAX_SHARED_COMMENTS_PER_THREAD,
  MAX_SHARED_THREADS,
  sharedHolding,
  takeWithinSharedLimits,
} from '../comments';
import { getWorkbookYTypes } from './y-schema';

// What a file open adds to a shared workbook is bounded in threads, comments and characters, and a file opened into a shared workbook
// writes nothing to the shared state for a sheet the room does not hold (which is every sheet of a file).

const identity = (name: string): CollabIdentity => ({ userId: name, displayName: name, color: '#123456' });
const by = { id: 'u', name: 'U' };
const thread = (row: number, texts: string[]) => ({ row, col: 0, thread: toEditorThread({ row, col: 0, kind: 'threaded', comments: texts.map((text) => ({ author: 'Ann', text })) }) });
const note = (row: number, text = `n${row}`) => thread(row, [text]);
const replies = (n: number) => Array.from({ length: n }, (_, i) => `c${i}`);
const fixture = (name: string): Uint8Array => new Uint8Array(readFileSync(resolve(__dirname, '../../../../fixtures/xlsx', name)));

describe('takeWithinSharedLimits and sharedHolding', () => {
  it('holds nothing of a peer thread that has no list of comments or comments without text', () => {
    expect(sharedHolding([{ comments: 'x' }, {}, { comments: [{ body: 'abc' }, { body: 7 }, null] }])).toEqual({ threads: 3, comments: 3, chars: 3 });
  });

  it('keeps a thread whole or leaves it out whole, cuts a long one to its first comments, and lets a later small thread fit where a big one did not', () => {
    const none = { threads: 0, comments: 0, chars: 0 };
    const long = thread(0, replies(MAX_SHARED_COMMENTS_PER_THREAD + 3));
    const out = takeWithinSharedLimits([long], none);
    expect(out.commentsCut).toBe(3);
    expect(out.taken[0].thread.comments.map((c) => c.body)).toEqual(replies(MAX_SHARED_COMMENTS_PER_THREAD));
    expect(long.thread.comments).toHaveLength(MAX_SHARED_COMMENTS_PER_THREAD + 3); // the file's thread is not changed
    const full = takeWithinSharedLimits([note(0), note(1)], { threads: MAX_SHARED_THREADS - 1, comments: 0, chars: 0 });
    expect([full.taken.length, full.threadsLeftOut]).toEqual([1, 1]);
    const bigText = 'x'.repeat(32_000);
    const nearChars = { threads: 0, comments: 0, chars: MAX_SHARED_COMMENT_CHARS - 1_000 };
    const chars = takeWithinSharedLimits([note(0, bigText), note(1, 'small')], nearChars);
    expect([chars.taken.map((e) => e.row), chars.threadsLeftOut]).toEqual([[1], 1]);
    const nearComments = takeWithinSharedLimits([thread(0, replies(5)), thread(1, replies(2))], { threads: 0, comments: MAX_SHARED_COMMENTS - 3, chars: 0 });
    expect([nearComments.taken.map((e) => e.row), nearComments.threadsLeftOut]).toEqual([[1], 1]);
  });
});

describe('the limits of a shared workbook on a file open', () => {
  afterEach(() => __resetInMemoryRooms());

  it('cuts a thread to its first comments in the room and in this copy, and takes it whole in a workbook that is not shared', async () => {
    const entries = [thread(0, replies(150))];
    const local = new WorkbookImpl('l', 'L');
    expect(local.importThreads(local.getSheet().id, entries)).toEqual({ threadsLeftOut: 0, commentsCut: 0 });
    expect(local.getSheet().comments.getThreads()[0].comments).toHaveLength(150);

    const wb = new WorkbookImpl('w', 'W');
    const id = wb.getSheet().id;
    const h = await wb.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'limits-per-thread' });
    expect(wb.importThreads(id, entries)).toEqual({ threadsLeftOut: 0, commentsCut: 50 });
    expect(wb.getSheet(id).comments.getThreads()[0].comments).toHaveLength(MAX_SHARED_COMMENTS_PER_THREAD);
    expect([...getWorkbookYTypes(h.ydoc).threads.values()][0].comments).toHaveLength(MAX_SHARED_COMMENTS_PER_THREAD);
    h.detach();
  });

  it('the limits are for the whole file, over its sheets, and what the room holds counts first', async () => {
    const wb = new WorkbookImpl('w', 'W');
    const s1 = wb.getSheet().id;
    const s2 = wb.addSheet('Two').id;
    const h = await wb.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'limits-file' });
    const rows = (n: number) => Array.from({ length: n }, (_, i) => note(i));
    const left = wb.importThreadsOfSheets([
      { sheetId: s1, entries: rows(6000) },
      { sheetId: s2, entries: rows(6000) },
      { sheetId: 'not a sheet', entries: rows(3) },
      { sheetId: s2, entries: [] },
    ]);
    expect(left).toEqual({ threadsLeftOut: 2000, commentsCut: 0 });
    expect([wb.getSheet(s1).comments.getThreads().length, wb.getSheet(s2).comments.getThreads().length]).toEqual([6000, 4000]);
    expect(getWorkbookYTypes(h.ydoc).threads.size).toBe(MAX_SHARED_THREADS);
    h.detach();
  }, 60_000);

  it('a peer value that is not a thread does not stop the import, and the keys of a deleted sheet are not counted', async () => {
    const wb = new WorkbookImpl('w', 'W');
    const id = wb.getSheet().id;
    const h = await wb.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'limits-hostile' });
    const shared = getWorkbookYTypes(h.ydoc).threads;
    shared.set(`${id}/bad`, { comments: 'many', status: 'open' } as never);
    // keys of a sheet the room does not hold, and a key with no sheet part, are nobody's threads and are not counted
    for (let i = 0; i < MAX_SHARED_THREADS; i++) shared.set(`gone/${i}`, thread(i, ['x']).thread as never);
    shared.set('no-slash', thread(0, ['x']).thread as never);
    expect(wb.importThreads(id, [note(0)]).threadsLeftOut).toBe(0);
    expect([...shared.keys()].sort()).toEqual([`${id}/bad`, `${id}/${wb.getSheet(id).comments.getThreads()[0].id}`].sort()); // (and its own write removed them)
    h.detach();
  });

  it('opening a file in a shared workbook leaves the shared state as it was, however often: no key under a sheet the room does not hold, and the room keeps its whole room for threads', async () => {
    const a = new WorkbookImpl('room', 'WB');
    const s1 = a.getSheet().id;
    a.importThreads(s1, [note(0, 'old')]);
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'limits-open' });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'limits-open' });
    const keys = () => [...getWorkbookYTypes(ha.ydoc).threads.keys()].sort();
    const before = keys();
    expect(before).toHaveLength(1);
    const bytes = fixture('comments.xlsx');
    for (let i = 0; i < 5; i++) {
      const { loss } = await importFromXlsx(bytes, a);
      expect(loss.items.filter((item) => item.id === 'xlsx.package.sizeLimit')).toEqual([]);
      // this copy shows the file's three threads (on the sheet the file brought), the room is as it was
      expect(a.getSheet().comments.getThreads()).toHaveLength(3);
      expect(keys()).toEqual(before);
    }
    // a reply to an imported thread stays in this copy as well
    a.getSheet().comments.addReply(a.getSheet().comments.getThreads()[0].id, 'reply', by);
    expect(keys()).toEqual(before);
    // the peer and a late joiner see the room, with its one thread
    const hd = await new WorkbookImpl('d', 'D').attachCollab(new InMemoryProvider(), identity('D'), { roomId: 'limits-open' });
    expect(b.getSheet(s1).comments.getThreads().map((t) => t.comments[0].body)).toEqual(['old']);
    expect([...getWorkbookYTypes(hd.ydoc).threads.keys()]).toEqual(before);
    // and the room still has all its room: the peer adds as many threads as it holds fewer than the limit, and one more is left out
    expect(b.importThreads(s1, Array.from({ length: MAX_SHARED_THREADS - 1 }, (_, i) => note(i + 1)))).toEqual({ threadsLeftOut: 0, commentsCut: 0 });
    expect(b.importThreads(s1, [note(0, 'one too many')]).threadsLeftOut).toBe(1);
    expect(getWorkbookYTypes(hb.ydoc).threads.size).toBe(MAX_SHARED_THREADS);
    // the next opening in the full room: the file's threads are left out of this copy and reported, the room is untouched
    const full = await importFromXlsx(bytes, a);
    expect(full.loss.items.filter((item) => item.id === 'xlsx.package.sizeLimit')).toMatchObject([{ label: 'comment thread(s) over the limit of a shared workbook, left out of this copy', count: 3, state: 'lost' }]);
    expect(getWorkbookYTypes(ha.ydoc).threads.size).toBe(MAX_SHARED_THREADS);
    ha.detach();
    hb.detach();
    hd.detach();
  }, 120_000);

  it('reports the comments cut from a long thread, with the limit and the count', async () => {
    const zip = await JSZip.loadAsync(fixture('comments.xlsx'));
    const id = (n: number) => `{5A6A8F52-3C1D-4E0B-9D55-0A1B2C3D${n.toString(16).padStart(4, '0').toUpperCase()}}`;
    const comments = Array.from({ length: 130 }, (_, n) => `<threadedComment ref="C4" dT="2026-01-15T09:00:00.00" personId="{00000000-0000-0000-0000-000000000001}" id="${id(n + 1)}"${n > 0 ? ` parentId="${id(1)}"` : ''}><text>c${n}</text></threadedComment>`);
    zip.file('xl/threadedComments/threadedComment1.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments">${comments.join('')}</ThreadedComments>`);
    const bytes = await zip.generateAsync({ type: 'uint8array' });

    const local = new WorkbookImpl('l', 'L');
    expect((await importFromXlsx(bytes, local)).loss.items.filter((i) => i.id === 'xlsx.package.sizeLimit')).toEqual([]);
    expect(local.getSheet().comments.getThreads().map((t) => t.comments.length).sort((x, y) => x - y)).toEqual([1, 1, 1, 130]); // (and the fixture's own placeholder note of C4, which names ids the replaced part no longer has)

    const wb = new WorkbookImpl('w', 'W');
    const h = await wb.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'limits-cut-report' });
    const { loss } = await importFromXlsx(bytes, wb);
    expect(loss.items.filter((i) => i.id === 'xlsx.package.sizeLimit')).toMatchObject([
      { label: 'comment(s) cut from long threads, over the limit of a shared workbook', count: 30, state: 'lost' },
    ]);
    expect(loss.items.find((i) => i.count === 30)?.effect).toContain(`at most ${MAX_SHARED_COMMENTS_PER_THREAD} comments`);
    expect(wb.getSheet().comments.getThreads().map((t) => t.comments.length).sort((x, y) => x - y)).toEqual([1, 1, 1, 100]);
    h.detach();
  });
});
