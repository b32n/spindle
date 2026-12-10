import { InMemoryProvider, __resetInMemoryRooms, type CollabIdentity } from '@b32nio/spindle-shared';
import { WorkbookImpl } from '../workbook';
import { toEditorThread } from '../export/xlsx-comments';
import { COLLAB_SCHEMA_VERSION, getWorkbookYTypes } from './y-schema';

// S9 puts no new data in the Y document: imported notes and threaded comments are the existing `threads` of the workbook (flat keys
// "sheetId/threadId"), so the schema stays at 5. These pin that an imported thread reaches the peers, survives undo, and a late peer sees it.

const identity = (name: string): CollabIdentity => ({ userId: name, displayName: name, color: '#123456' });
const entries = () => [
  { row: 2, col: 1, thread: toEditorThread({ row: 2, col: 1, kind: 'note', comments: [{ author: 'Ann', text: 'a note' }] }) },
  { row: 3, col: 0, thread: toEditorThread({ row: 3, col: 0, kind: 'threaded', resolved: true, comments: [{ author: 'Bob', text: 'q', date: '2024-01-01T00:00:00.000Z' }, { author: 'Cy', text: 'a' }] }) },
];

describe('imported comment threads in a shared workbook', () => {
  afterEach(() => __resetInMemoryRooms());

  it('keeps the schema where it was (the current version), mirrors the threads to a peer that is there and to one that joins later, and announces them once', async () => {
    expect(COLLAB_SCHEMA_VERSION).toBe(10);
    const a = new WorkbookImpl('room', 'WB');
    const s1 = a.getSheet().id;
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'import-threads' });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'import-threads' });
    let changes = 0;
    a.on('commentChange', () => changes++);
    a.importThreads(s1, entries());
    expect(changes).toBe(1);
    const onB = b.getSheet(s1).comments.getThreads();
    expect(onB.map((t) => [t.status, t.comments.map((c) => c.body)])).toEqual([['open', ['a note']], ['resolved', ['q', 'a']]]);
    expect(b.getSheet(s1).getRowIndex(onB[0].anchor.rowId)).toBe(2);
    expect([...getWorkbookYTypes(ha.ydoc).threads.keys()].every((k) => k.startsWith(`${s1}/`))).toBe(true);
    const c = new WorkbookImpl('c', 'C');
    const hc = await c.attachCollab(new InMemoryProvider(), identity('C'), { roomId: 'import-threads' });
    expect(c.getSheet(s1).comments.getThreads()).toHaveLength(2);
    ha.detach();
    hb.detach();
    hc.detach();
  });

  it('is not an action of the user: no commentEvent, and the threads survive an edit and its undo', () => {
    const wb = new WorkbookImpl('w', 'W');
    const id = wb.getSheet().id;
    let events = 0;
    wb.on('commentEvent', () => events++);
    wb.importThreads(id, entries());
    expect(events).toBe(0);
    wb.setCellValue(id, 0, 0, 'x');
    expect(wb.undo()).toBe(true);
    expect(wb.getSheet(id).comments.getThreads()).toHaveLength(2);
    // a sheet that is not there takes nothing
    wb.importThreads('missing', entries());
    expect(wb.getSheet(id).comments.getThreads()).toHaveLength(2);
  });
});
