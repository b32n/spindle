import { InMemoryProvider, __resetInMemoryRooms, type CollabIdentity } from '@b32nio/spindle-shared';
import { WorkbookImpl } from '../workbook';
import { MAX_SHARED_THREADS } from '../comments';
import { toEditorThread } from '../export/xlsx-comments';
import { getWorkbookYTypes } from './y-schema';

// A comment action writes its own thread to the shared `threads` map and nothing else (it used to delete and set every thread of the sheet),
// so it costs one thread, and what a peer did to another thread at the same time is not overwritten with a stale copy.

const identity = (name: string): CollabIdentity => ({ userId: name, displayName: name, color: '#123456' });
const by = { id: 'u', name: 'U' };
const NOTHING_LEFT_OUT = { threadsLeftOut: 0, commentsCut: 0 };
const note = (row: number, text: string) => ({ row, col: 0, thread: toEditorThread({ row, col: 0, kind: 'note', comments: [{ author: 'Ann', text }] }) });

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

/** Every thread of a sheet as `status:body|body`, sorted (the order a store lists them in is the order they arrived in). */
const summary = (wb: WorkbookImpl, sheetId: string) =>
  wb.getSheet(sheetId).comments.getThreads().map((t) => `${t.status}:${t.comments.map((c) => c.body).join('|')}`).sort();

describe('mirroring comment threads to the shared document', () => {
  afterEach(() => __resetInMemoryRooms());

  it('writes only the thread an action changed: resolve, reply, edit, delete a comment, delete a thread, reopen', async () => {
    const wb = new WorkbookImpl('w', 'W');
    const id = wb.getSheet().id;
    const h = await wb.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'mirror-one' });
    expect(wb.importThreads(id, [note(0, 'a'), note(1, 'b'), note(2, 'c')])).toEqual(NOTHING_LEFT_OUT);
    const threads = getWorkbookYTypes(h.ydoc).threads;
    const [t0, t1, t2] = wb.getSheet(id).comments.getThreads();
    const changed: string[][] = [];
    threads.observe((e) => changed.push([...e.keysChanged].sort()));
    const store = wb.getSheet(id).comments;
    const key = (t: { id: string }) => `${id}/${t.id}`;
    store.resolveThread(t1.id, by);
    store.reopenThread(t1.id, by);
    const reply = store.addReply(t1.id, 'r', by);
    store.editComment(t1.id, reply?.id ?? '', 'r2');
    store.deleteComment(t1.id, reply?.id ?? '');
    store.deleteThread(t2.id);
    expect(changed).toEqual([[key(t1)], [key(t1)], [key(t1)], [key(t1)], [key(t1)], [key(t2)]]);
    expect([...threads.keys()].sort()).toEqual([key(t0), key(t1)].sort());
    h.detach();
  });

  it('the shared value is a copy: a later change of the store does not alter it behind the document', async () => {
    const wb = new WorkbookImpl('w', 'W');
    const id = wb.getSheet().id;
    const h = await wb.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'mirror-copy' });
    wb.importThreads(id, [note(0, 'a')]);
    const store = wb.getSheet(id).comments;
    const [t] = store.getThreads();
    const shared = getWorkbookYTypes(h.ydoc).threads.get(`${id}/${t.id}`);
    t.comments[0].body = 'changed in the store only';
    expect(shared?.comments[0].body).toBe('a');
    expect(store.snapshotThread('nope')).toBeUndefined();
    h.detach();
  });

  it('takes the threads of a file up to the shared limit in all, returns how many it left out, and takes all of them in a workbook that is not shared', async () => {
    const many = Array.from({ length: MAX_SHARED_THREADS + 5 }, (_, i) => note(i, `n${i}`));
    const local = new WorkbookImpl('l', 'L');
    expect(local.importThreads(local.getSheet().id, many)).toEqual(NOTHING_LEFT_OUT);
    expect(local.getSheet().comments.getThreads()).toHaveLength(MAX_SHARED_THREADS + 5);

    const wb = new WorkbookImpl('w', 'W');
    const id = wb.getSheet().id;
    const h = await wb.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'mirror-cap' });
    expect(wb.importThreads(id, many)).toEqual({ threadsLeftOut: 5, commentsCut: 0 });
    expect(wb.getSheet(id).comments.getThreads()).toHaveLength(MAX_SHARED_THREADS);
    expect(getWorkbookYTypes(h.ydoc).threads.size).toBe(MAX_SHARED_THREADS);
    // the document is full: the next file brings none, a deletion makes room for exactly that many
    expect(wb.importThreads(id, [note(0, 'x'), note(1, 'y')]).threadsLeftOut).toBe(2);
    wb.getSheet(id).comments.deleteThread(wb.getSheet(id).comments.getThreads()[0].id);
    expect(wb.importThreads(id, [note(0, 'x'), note(1, 'y')]).threadsLeftOut).toBe(1);
    expect(getWorkbookYTypes(h.ydoc).threads.size).toBe(MAX_SHARED_THREADS);
    h.detach();
  }, 60_000);
});

async function peers(room: string) {
  const a = new WorkbookImpl('room', 'WB');
  const s1 = a.getSheet().id;
  const s2 = a.addSheet('Two').id;
  a.importThreads(s1, [note(0, 'one'), note(1, 'two')]);
  a.importThreads(s2, [note(0, 'on two')]);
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
  const idOf = (wb: WorkbookImpl, sheetId: string, text: string) => wb.getSheet(sheetId).comments.getThreads().find((t) => t.comments[0].body === text)?.id ?? '';
  const join = async () => {
    const d = new WorkbookImpl('d', 'D');
    return { d, hd: await d.attachCollab(new InMemoryProvider(), identity('D'), { roomId: room }) };
  };
  return { a, b, c, s1, s2, release, idOf, join, detach: (...more: Array<{ detach(): void }>) => [ha, hb, hc, ...more].forEach((h) => h.detach()) };
}

/** The keys of the shared `threads` map a peer holds. */
const threadKeys = (wb: WorkbookImpl): string[] => [...getWorkbookYTypes((wb.getCollabHandle() as { ydoc: import('yjs').Doc }).ydoc).threads.keys()];

describe.each([['B then C'], ['C then B']])('two peers act on comments at the same time (released %s)', (order) => {
  afterEach(() => __resetInMemoryRooms());

  it('different threads: both actions survive on every peer, and on one that joins afterwards', async () => {
    const { a, b, c, s1, s2, release, idOf, join, detach } = await peers(`mirror-different-${order}`);
    b.getSheet(s1).comments.resolveThread(idOf(b, s1, 'one'), by);
    c.getSheet(s1).comments.addReply(idOf(c, s1, 'two'), 'reply from C', by);
    c.getSheet(s2).comments.deleteThread(idOf(c, s2, 'on two'));
    release(order);
    const want = ['open:two|reply from C', 'resolved:one'];
    for (const wb of [a, b, c]) {
      expect(summary(wb, s1)).toEqual(want);
      expect(summary(wb, s2)).toEqual([]);
    }
    const { d, hd } = await join();
    expect(summary(d, s1)).toEqual(want);
    detach(hd);
  });

  it('the same thread: every peer ends with the same whole thread (one of the two actions; the thread is the unit of a write)', async () => {
    const { a, b, c, s1, release, idOf, join, detach } = await peers(`mirror-same-${order}`);
    b.getSheet(s1).comments.resolveThread(idOf(b, s1, 'one'), by);
    c.getSheet(s1).comments.addReply(idOf(c, s1, 'one'), 'reply from C', by);
    release(order);
    const ended = summary(a, s1);
    expect(['resolved:one', 'open:one|reply from C']).toContain(ended.find((s) => s.includes('one')) ?? '');
    expect(summary(b, s1)).toEqual(ended);
    expect(summary(c, s1)).toEqual(ended);
    const { d, hd } = await join();
    expect(summary(d, s1)).toEqual(ended);
    detach(hd);
  });

  it('a sheet with threads is deleted by one peer while another comments on it: the sheet and its threads are gone everywhere (the model and the shared state), the other sheet keeps its threads', async () => {
    const { a, b, c, s1, s2, release, idOf, join, detach } = await peers(`mirror-sheet-${order}`);
    b.deleteSheet(s2);
    c.getSheet(s2).comments.addReply(idOf(c, s2, 'on two'), 'late', by);
    c.getSheet(s1).comments.resolveThread(idOf(c, s1, 'one'), by);
    release(order);
    for (const wb of [a, b, c]) {
      expect(wb.getVisibleSheetIds()).toEqual([s1]);
      expect(summary(wb, s1)).toEqual(['open:two', 'resolved:one']);
    }
    // C's reply arrived after the deletion and is a key nobody reads, until the next write of a thread or a join removes it
    expect(threadKeys(a).some((k) => k.startsWith(`${s2}/`))).toBe(true);
    const { d, hd } = await join();
    expect(d.getVisibleSheetIds()).toEqual([s1]);
    expect(summary(d, s1)).toEqual(['open:two', 'resolved:one']);
    for (const wb of [a, b, c, d]) expect(threadKeys(wb).every((k) => k.startsWith(`${s1}/`))).toBe(true);
    detach(hd);
  });

  it('the next write of a thread removes the keys of a deleted sheet, on every peer', async () => {
    const { a, b, c, s1, s2, release, idOf, detach } = await peers(`mirror-orphan-write-${order}`);
    b.deleteSheet(s2);
    c.getSheet(s2).comments.addReply(idOf(c, s2, 'on two'), 'late', by);
    release(order);
    expect(threadKeys(b).filter((k) => k.startsWith(`${s2}/`))).toHaveLength(1);
    a.getSheet(s1).comments.resolveThread(idOf(a, s1, 'two'), by);
    for (const wb of [a, b, c]) expect(threadKeys(wb).every((k) => k.startsWith(`${s1}/`))).toBe(true);
    expect(threadKeys(a)).toHaveLength(2);
    detach();
  });

  it('a thread is deleted by one peer while another replies to it: the thread stays, with the reply, on every peer and on one that joins afterwards (the write of the thread is the unit)', async () => {
    const { a, b, c, s1, release, idOf, join, detach } = await peers(`mirror-deleted-${order}`);
    b.getSheet(s1).comments.deleteThread(idOf(b, s1, 'one'));
    c.getSheet(s1).comments.addReply(idOf(c, s1, 'one'), 'reply from C', by);
    release(order);
    const want = ['open:one|reply from C', 'open:two'];
    for (const wb of [a, b, c]) expect(summary(wb, s1)).toEqual(want);
    const { d, hd } = await join();
    expect(summary(d, s1)).toEqual(want);
    for (const wb of [a, b, c, d]) expect(threadKeys(wb)).toHaveLength(3);
    detach(hd);
  });
});

describe('comments and undo in a shared workbook', () => {
  afterEach(() => __resetInMemoryRooms());

  it('undoing a cell edit leaves the threads, here and in the shared state', async () => {
    const wb = new WorkbookImpl('w', 'W');
    const id = wb.getSheet().id;
    const h = await wb.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'mirror-undo' });
    wb.importThreads(id, [note(0, 'a'), note(1, 'b')]);
    wb.getSheet(id).comments.resolveThread(wb.getSheet(id).comments.getThreads()[0].id, by);
    wb.setCellValue(id, 3, 3, 'x');
    expect(wb.undo()).toBe(true);
    const shared = [...getWorkbookYTypes(h.ydoc).threads.values()].map((t) => `${t.status}:${t.comments[0].body}`).sort();
    expect(shared).toEqual(['open:b', 'resolved:a']);
    expect(summary(wb, id)).toEqual(shared);
    h.detach();
  });
});
