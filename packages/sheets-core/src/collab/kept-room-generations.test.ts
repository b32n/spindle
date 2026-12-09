import * as Y from 'yjs';
import { InMemoryProvider, __resetInMemoryRooms, type CollabIdentity } from '@b32nio/spindle-shared';
import { importFromXlsx } from '../export/xlsx';
import { WorkbookImpl } from '../workbook';
import { MAX_ROOM_GENERATIONS, RoomGenerationLimitError, readGeneration, replaceYDocFromData } from './y-schema';
import { quiesce, waitFor } from '../test-support/wait-for';

// A file opened into a shared workbook replaces the room's content under a new generation (S15). Yjs cannot remove a root type, so every replacement leaves the names of its
// eight roots in the shared document (the content of the old roots is emptied in the replacing transaction); the number of replacements is bounded, and a room that has
// been replaced as often as it can be refuses the next open with a clear message before anything of the workbook is changed.

const identity = (name: string): CollabIdentity => ({ userId: name, displayName: name, color: '#123456' });
const data = (): ReturnType<WorkbookImpl['getData']> => {
  const wb = new WorkbookImpl('w', 'W');
  wb.setCellValue(undefined, 0, 0, 'x');
  return wb.getData();
};

afterEach(() => __resetInMemoryRooms());

describe('how many times a room’s content can be replaced', () => {
  it('grows by a few bytes and eight root names a replacement, empties the roots of the old generations, and refuses the replacement after MAX_ROOM_GENERATIONS with a clear error and no change', () => {
    const doc = new Y.Doc();
    const content = data();
    const names = (): number => doc.share.size;
    replaceYDocFromData(doc, content, 'seed');
    const first = { state: Y.encodeStateAsUpdate(doc).byteLength, names: names() };
    for (let i = 1; i < MAX_ROOM_GENERATIONS; i++) replaceYDocFromData(doc, content, 'seed');
    expect(readGeneration(doc)?.n).toBe(MAX_ROOM_GENERATIONS);
    const last = { state: Y.encodeStateAsUpdate(doc).byteLength, names: names() };
    // (the bound the documentation gives: measured at 0.27 KB and eight names for each replacement of a one-cell workbook; asserted under 1 KB and under nine)
    expect((last.state - first.state) / (MAX_ROOM_GENERATIONS - 1)).toBeLessThan(1024);
    expect((last.names - first.names) / (MAX_ROOM_GENERATIONS - 1)).toBeLessThan(9);
    // every root of an older generation is empty (nothing of the old content stays in the document)
    let stale = 0;
    for (const name of doc.share.keys()) {
      if (!/@\d+\./.test(name) || name.endsWith(`@${MAX_ROOM_GENERATIONS}.${readGeneration(doc)?.id}`)) continue;
      const type = doc.share.get(name) as Y.AbstractType<unknown>;
      const size = type instanceof Y.Array ? type.length : (doc.getMap(name).size as number);
      if (name.startsWith('meta@')) continue;
      stale += size;
    }
    expect(stale).toBe(0);
    // the next replacement is refused, with the message a host can show, and the document is as it was
    const before = Y.encodeStateAsUpdate(doc);
    let error: unknown;
    try {
      replaceYDocFromData(doc, content, 'seed');
    } catch (e) {
      error = e;
    }
    expect(error).toBeInstanceOf(RoomGenerationLimitError);
    expect(error).toMatchObject({ code: 'room-generation-limit', name: 'ImportError' });
    expect((error as Error).message).toMatch(/replaced 256 times/);
    expect((error as Error).message).toMatch(/Start a new shared workbook/);
    expect(Y.encodeStateAsUpdate(doc)).toEqual(before);
  });

  it('a file opened into a room at the limit is refused before anything is read or changed: the workbook and the room are as they were', async () => {
    const a = new WorkbookImpl('room', 'WB');
    a.setCellValue(undefined, 0, 0, 'mine');
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'gen-limit' });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'gen-limit' });
    await waitFor('b holds the cell of a', () => expect(b.getSheet().getCellValue(0, 0)).toBe('mine'));
    ha.ydoc.getMap('meta').set('generation', { n: MAX_ROOM_GENERATIONS, id: 'limit1' });
    await quiesce('the room', () => Y.encodeStateAsUpdate(ha.ydoc).length);
    const before = Y.encodeStateAsUpdate(ha.ydoc);
    // (not even a file the importer would refuse is looked at: the room is the reason)
    await expect(importFromXlsx(new Uint8Array([1, 2, 3]), a)).rejects.toMatchObject({ code: 'room-generation-limit' });
    expect(a.getSheet().getCellValue(0, 0)).toBe('mine');
    expect(Y.encodeStateAsUpdate(ha.ydoc)).toEqual(before);
    // a workbook that is not shared has no such limit
    const solo = new WorkbookImpl('solo', 'S');
    expect(() => solo._assertRoomReplaceable()).not.toThrow();
    ha.detach();
    hb.detach();
  });
});
