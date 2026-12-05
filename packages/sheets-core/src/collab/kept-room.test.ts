import fs from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { InMemoryProvider, __resetInMemoryRooms, type CollabIdentity } from '@b32nio/spindle-shared';
import { KEPT_NOT_SHARED_ID, exportToXlsx, importFromXlsx, inspectXlsx, withRoomNote } from '../export/xlsx';
import { WorkbookImpl } from '../workbook';
import { getWorkbookYTypes } from './y-schema';

// A file opened into a workbook that is in a room (S15). The room cannot carry what the file keeps: a file open writes nothing of the file to the shared state (S9: its cells
// and sheets either), and the kept content is anchored to the sheets of the file, which are not in the room. So it is said before the file is opened (the import dialog) and
// after (the report of the open), under an id of its own; the way to share it is the one that works, to open the file first and share the workbook (the room is started from it).

const identity = (name: string): CollabIdentity => ({ userId: name, displayName: name, color: '#123456' });
const FIXTURES = path.resolve(__dirname, '../../../../fixtures/xlsx');
const load = (name: string): Uint8Array => new Uint8Array(fs.readFileSync(path.join(FIXTURES, name)));
const settle = (): Promise<void> => new Promise((r) => setTimeout(r, 40));
const noted = (items: ReadonlyArray<{ id: string }>): string[] => items.filter((i) => i.id === KEPT_NOT_SHARED_ID).map((i) => i.id);

afterEach(() => __resetInMemoryRooms());

describe('a file with kept content opened into a shared workbook', () => {
  it('is told before it is opened (inspect with inRoom), only for a workbook that is in a room and a file that keeps something', async () => {
    const bytes = load('charts.xlsx');
    expect(noted((await inspectXlsx(bytes)).items)).toEqual([]);
    const report = await inspectXlsx(bytes, { inRoom: true });
    expect(noted(report.items)).toEqual([KEPT_NOT_SHARED_ID]);
    const item = report.items.find((i) => i.id === KEPT_NOT_SHARED_ID);
    expect(item).toMatchObject({ state: 'lost', count: 5 });
    expect(item?.where).toEqual(['chart(s)']);
    expect(item?.effect).toMatch(/^lost: the workbook is shared, and a file open writes nothing of the file to the shared state/);
    // (a file that keeps nothing says nothing, and the report it was made from is the same object)
    const plain = await inspectXlsx(load('cell-types.xlsx'), { inRoom: true });
    expect(noted(plain.items)).toEqual([]);
    expect(withRoomNote(plain)).toBe(plain);
  });

  it('is told after it is opened too, the room is left as it was, and a peer that exports has none of it; opened first and then shared, the peer has it', async () => {
    const bytes = load('pivots-slicers.xlsx');
    const room = new WorkbookImpl('room', 'WB');
    room.setCellValue(undefined, 0, 0, 'room');
    const ha = await room.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'kept-room' });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'kept-room' });
    await settle();
    const before = getWorkbookYTypes(ha.ydoc).meta.get('opaque');
    const { loss } = await importFromXlsx(bytes, room);
    expect(noted(loss.items)).toEqual([KEPT_NOT_SHARED_ID]);
    expect(room.opaque).toBeDefined();
    expect(getWorkbookYTypes(ha.ydoc).meta.get('opaque')).toBe(before);
    expect(getWorkbookYTypes(ha.ydoc).opaqueParts.size).toBe(0);
    await settle();
    expect(b.opaque).toBeUndefined();
    const peerFile = await JSZip.loadAsync(await exportToXlsx(b));
    expect(Object.keys(peerFile.files).filter((n) => /pivot|slicer/i.test(n))).toEqual([]);
    ha.detach();
    hb.detach();

    // the way that works: open the file in a workbook that is not shared, then share it
    const first = new WorkbookImpl('first', 'F');
    expect(noted((await importFromXlsx(bytes, first)).loss.items)).toEqual([]);
    const hf = await first.attachCollab(new InMemoryProvider(), identity('F'), { roomId: 'kept-seeded' });
    const joiner = new WorkbookImpl('j', 'J');
    const hj = await joiner.attachCollab(new InMemoryProvider(), identity('J'), { roomId: 'kept-seeded' });
    await settle();
    const joined = await JSZip.loadAsync(await exportToXlsx(joiner));
    expect(Object.keys(joined.files).some((n) => /pivotTable/.test(n))).toBe(true);
    hf.detach();
    hj.detach();
  });
});
