import fs from 'node:fs';
import path from 'node:path';
import * as Y from 'yjs';
import JSZip from 'jszip';
import { InMemoryProvider, __resetInMemoryRooms, type CollabIdentity } from '@b32nio/spindle-shared';
import { exportToXlsx, importFromXlsx } from '../export/xlsx';
import { KEPT_ANCHOR_ID } from '../kept-resolve';
import { columnLetters } from '../opaque-refs';
import type { SheetImpl } from '../sheet';
import { WorkbookImpl } from '../workbook';
import { converge } from '../test-support/wait-for';
import { COLLAB_SCHEMA_VERSION, OPAQUE_EDITS_KEY, getSheetYTypes, getWorkbookYTypes, hydrateYDocFromData, readSchemaVersion, serializeYDocToData } from './y-schema';

// Kept content that names cells follows the rows and columns of a shared workbook the same way on every peer (S15): the anchors are ids of the rows and columns,
// which every peer has, the text is never edited, and what the export and the indicator tell about content that did not follow comes from the shared order maps and
// the shared count of structural edits (a flat key of the sheet's meta), so a late joiner and either side of a race say the same.

const identity = (name: string): CollabIdentity => ({ userId: name, displayName: name, color: '#123456' });
const FIXTURES = path.resolve(__dirname, '../../../../fixtures/xlsx');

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

async function opened(file: string): Promise<WorkbookImpl> {
  const wb = new WorkbookImpl('room', 'WB');
  await importFromXlsx(new Uint8Array(fs.readFileSync(path.join(FIXTURES, file))), wb);
  return wb;
}

/** What a peer's export says about the sparklines: their ranges, and the lines it tells. */
async function exported(wb: WorkbookImpl, part = 'xl/worksheets/sheet1.xml'): Promise<{ ranges: string[]; told: string[] }> {
  const told: string[] = [];
  const zip = await JSZip.loadAsync(await exportToXlsx(wb, { onWarning: (m) => told.push(m) }));
  const xml = await (zip.file(part) as JSZip.JSZipObject).async('string');
  return { ranges: [...xml.matchAll(/<xm:(?:sqref|f)>([^<]*)<\/xm:(?:sqref|f)>/g)].map((m) => m[1]), told: told.filter((m) => m.startsWith(KEPT_ANCHOR_ID)) };
}
const sheetOf = (wb: WorkbookImpl): SheetImpl => wb.getSheet() as SheetImpl;
const edit = (wb: WorkbookImpl, run: (sheet: SheetImpl) => void): void => {
  wb.recordHistory();
  run(sheetOf(wb));
};

/** Waits until the peers export the same ranges and tell the same lines, and until that no longer changes. */
const synced = (peers: WorkbookImpl[]): Promise<void> => converge('the peers export the same ranges and lines', peers, (wb) => exported(wb));

afterEach(() => __resetInMemoryRooms());

const START = ['Sparks!B2:E2', 'F2', 'Sparks!B3:E3', 'F3', 'Sparks!B4:E4', 'F4', 'Sparks!B2:E2', 'G2', 'Sparks!B3:E3', 'G3', 'Sparks!B4:E4', 'G4'];
const SHIFTED = ['Sparks!B4:E4', 'F4', 'Sparks!B5:E5', 'F5', 'Sparks!B6:E6', 'F6', 'Sparks!B4:E4', 'G4', 'Sparks!B5:E5', 'G5', 'Sparks!B6:E6', 'G6'];

describe('kept content that names cells, in a room', () => {
  it('a structural edit of one peer moves the ranges on every peer, a late joiner included, and the room holds the count of edits as a flat key', async () => {
    const a = await opened('sparklines.xlsx');
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'k-move' });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'k-move' });
    await synced([a, b]);
    expect((await exported(b)).ranges).toEqual(START);
    edit(a, (s) => s.insertRows(0, 2));
    await synced([a, b]);
    const sheetId = a.getData().sheets[0].id;
    const meta = getSheetYTypes(getWorkbookYTypes(ha.ydoc).sheets.get(sheetId) as Y.Map<unknown>).meta;
    expect(meta.get(OPAQUE_EDITS_KEY)).toBe(1);
    expect(readSchemaVersion(ha.ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    expect((await exported(a)).ranges).toEqual(SHIFTED);
    expect((await exported(b)).ranges).toEqual(SHIFTED);
    const c = new WorkbookImpl('c', 'C');
    const hc = await c.attachCollab(new InMemoryProvider(), identity('C'), { roomId: 'k-move' });
    await synced([a, b, c]);
    expect((await exported(c)).ranges).toEqual(SHIFTED);
    // an edit by the joiner moves them on the others
    edit(c, (s) => s.insertCols(0, 1));
    await synced([a, b, c]);
    expect((await exported(a)).ranges[0]).toBe('Sparks!C4:F4');
    expect((await exported(b)).ranges[0]).toBe('Sparks!C4:F4');
    for (const h of [ha, hb, hc]) h.detach();
  });

  it('what could not follow is told the same by every peer and a late joiner (derived from the shared order maps, not from a flag of one of them)', async () => {
    const a = await opened('sparklines.xlsx');
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'k-told' });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'k-told' });
    await synced([a, b]);
    expect((await exported(b)).told).toEqual([]);
    edit(b, (s) => s.deleteCols(1, 4)); // every column of the data of every sparkline
    await synced([a, b]);
    const fromA = await exported(a);
    const fromB = await exported(b);
    expect(fromA.told).toHaveLength(6);
    expect(fromB).toEqual(fromA);
    const c = new WorkbookImpl('c', 'C');
    const hc = await c.attachCollab(new InMemoryProvider(), identity('C'), { roomId: 'k-told' });
    await synced([a, b, c]);
    expect(await exported(c)).toEqual(fromA);
    // the indicator says the same lines on each
    for (const wb of [a, b, c]) expect(wb.getPreservedContent().sheets[0].told).toEqual(fromA.told);
    for (const h of [ha, hb, hc]) h.detach();
  });

  it('an undo of the edit puts the ranges back and clears what was told, on the peer that undid and on the others', async () => {
    const a = await opened('sparklines.xlsx');
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'k-undo' });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'k-undo' });
    await synced([a, b]);
    edit(a, (s) => s.deleteCols(1, 4));
    await synced([a, b]);
    expect((await exported(b)).told).toHaveLength(6);
    expect(a.undo()).toBe(true);
    await synced([a, b]);
    for (const wb of [a, b]) expect(await exported(wb)).toEqual({ ranges: START, told: [] });
    expect(a.redo()).toBe(true);
    await synced([a, b]);
    for (const wb of [a, b]) expect((await exported(wb)).told).toHaveLength(6);
    ha.detach();
    hb.detach();
  });

  it('a corner column deleted by one peer shrinks the ranges on every peer, a late joiner included, written with the delete; an undo takes both back and a redo does both again', async () => {
    const a = await opened('sparklines.xlsx');
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'k-shrink' });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'k-shrink' });
    await synced([a, b]);
    edit(a, (s) => s.insertRows(0, 2));
    await synced([a, b]);
    edit(b, (s) => s.deleteCols(1, 1)); // the first column of the data of every sparkline, after rows were inserted
    await synced([a, b]);
    const SHRUNK = ['Sparks!B4:D4', 'E4', 'Sparks!B5:D5', 'E5', 'Sparks!B6:D6', 'E6', 'Sparks!B4:D4', 'F4', 'Sparks!B5:D5', 'F5', 'Sparks!B6:D6', 'F6'];
    expect(await exported(a)).toEqual({ ranges: SHRUNK, told: [] });
    expect(await exported(b)).toEqual({ ranges: SHRUNK, told: [] });
    const c = new WorkbookImpl('c', 'C');
    const hc = await c.attachCollab(new InMemoryProvider(), identity('C'), { roomId: 'k-shrink' });
    await synced([a, b, c]);
    expect(await exported(c)).toEqual({ ranges: SHRUNK, told: [] });
    expect(b.undo()).toBe(true);
    await synced([a, b, c]);
    for (const wb of [a, b, c]) expect((await exported(wb)).ranges).toEqual(SHIFTED);
    expect(b.redo()).toBe(true);
    await synced([a, b, c]);
    for (const wb of [a, b, c]) expect(await exported(wb)).toEqual({ ranges: SHRUNK, told: [] });
    for (const h of [ha, hb, hc]) h.detach();
  });

  // The sparklines of sparklines.xlsx: data B2:E2, B3:E3, B4:E4 (columns 1 to 4), cells in F and G. The oracle is not the code under test: it takes the ids of the data columns
  // as they were before anything was edited and says that the data of a sparkline runs from the first of them that stays to the last of them that stays (in the order the file
  // had them), where the converged grid has them.
  const dataCols = (wb: WorkbookImpl): string[] => [1, 2, 3, 4].map((i) => sheetOf(wb).getColId(i) as string);
  /** The first sparkline's data range on this peer's grid (its row is `row`, an id of the row, when rows may have moved), or `undefined` when none of its columns stays. */
  const gridRange = (wb: WorkbookImpl, cols: string[], row?: string): string | undefined => {
    const at = cols.map((id) => sheetOf(wb).getColIndex(id)).filter((i): i is number => i !== undefined);
    const line = row === undefined ? 2 : (sheetOf(wb).getRowIndex(row) as number) + 1;
    return at.length === 0 || at[0] > at[at.length - 1] ? undefined : `Sparks!${columnLetters(at[0])}${line}:${columnLetters(at[at.length - 1])}${line}`;
  };

  /**
   * The range the converged grid gives the first sparkline (the oracle, read from the order maps and the heirs the room holds, not from the code under test): the corners of the data
   * (B and E in the file) are where the grid has them, a corner that is not in it is the first of its heirs (`keptHeir:c:<id>` of the sheet's meta, the line after it for the left
   * corner and before it for the right one) that is, and a range with no corner left, or whose corners crossed, is wholly deleted: `undefined`, it stays where the file had it and is told.
   */
  const cornerRange = (wb: WorkbookImpl, cols: string[]): string | undefined => {
    const handle = wb.getCollabHandle() as { ydoc: Y.Doc };
    const meta = getSheetYTypes([...getWorkbookYTypes(handle.ydoc).sheets.values()][0]).meta;
    const place = (id: string, side: 'a' | 'b'): number | undefined => {
      const queue = [id];
      for (let step = 0; step < queue.length && step < 64; step++) {
        const at = sheetOf(wb).getColIndex(queue[step]);
        if (at !== undefined) return at;
        queue.push(...(((meta.get(`keptHeir:c:${queue[step]}`) as { a?: string[]; b?: string[] } | undefined)?.[side]) ?? []));
      }
      return undefined;
    };
    const [first, last] = [place(cols[0], 'a'), place(cols[cols.length - 1], 'b')];
    if (first === undefined || last === undefined || last < first) return undefined;
    return `Sparks!${columnLetters(first)}2:${columnLetters(last)}2`;
  };

  /** Whether the converged grid still has the columns of the data in the order the file had them (a grid made of two edits in part can hold a column twice at one place, or in the wrong order). */
  const orderly = (wb: WorkbookImpl, cols: string[]): boolean => {
    const at = cols.map((id) => sheetOf(wb).getColIndex(id)).filter((i): i is number => i !== undefined);
    return at.length > 0 && at.every((i, k) => k === 0 || i > at[k - 1]);
  };
  /** The columns of the data ranges an export wrote (`B:D` of `Sparks!B2:D2`), one for each sparkline that is still there. */
  const dataColumns = (out: { ranges: string[] }): string[] => out.ranges.filter((r) => r.startsWith('Sparks!')).map((r) => r.replace(/^Sparks!/, '').replace(/\d+/g, ''));
  /** The columns of a range of the oracle (`Sparks!B2:D2` is `B:D`). */
  const columnsOf = (range: string): string => range.replace(/^Sparks!/, '').replace(/\d+/g, '');

  /** Two peers with the file, each behind a gate; `release` lets the held changes out in an order. */
  async function racing(room: string, n = 2): Promise<{ peers: WorkbookImpl[]; gates: GatedProvider[]; ydocs: Y.Doc[]; detach: () => void }> {
    const gates = Array.from({ length: n }, () => new GatedProvider());
    const first = await opened('sparklines.xlsx');
    const peers = [first];
    const handles = [await first.attachCollab(gates[0], identity('P0'), { roomId: room })];
    for (let i = 1; i < n; i++) {
      const wb = new WorkbookImpl(`p${i}`, `P${i}`);
      handles.push(await wb.attachCollab(gates[i], identity(`P${i}`), { roomId: room }));
      peers.push(wb);
    }
    await synced(peers);
    gates.forEach((g) => g.gate());
    return { peers, gates, ydocs: handles.map((h) => h.ydoc), detach: () => handles.forEach((h) => h.detach()) };
  }
  const releaseIn = async (gates: GatedProvider[], order: number[], peers: WorkbookImpl[]): Promise<void> => {
    order.forEach((i) => gates[i].release());
    await synced(peers);
  };

  it.each([
    ['the two columns next to the left corner of the data', 1, 2, ['A then B', [0, 1]], 'Sparks!B2:D2'],
    ['the two columns next to the left corner of the data', 1, 2, ['B then A', [1, 0]], 'Sparks!B2:D2'],
    ['the two columns next to the right corner of the data', 3, 4, ['A then B', [0, 1]], 'Sparks!B2:D2'],
    ['the two columns next to the right corner of the data', 3, 4, ['B then A', [1, 0]], 'Sparks!B2:D2'],
    ['the two end columns of the data', 1, 4, ['A then B', [0, 1]], 'Sparks!B2:D2'],
    ['the two end columns of the data', 1, 4, ['B then A', [1, 0]], 'Sparks!B2:D2'],
  ] as Array<[string, number, number, [string, number[]], string]>)('two peers delete %s at the same moment (%s, %s): both end with the range of the columns that stay, never a range that is wholly deleted', async (_what, colA, colB, [order, release], expected) => {
    const { peers, gates, detach } = await racing(`k-adj-${colA}-${colB}-${order}`);
    const [a, b] = peers;
    const cols = dataCols(a);
    edit(a, (s) => s.deleteCols(colA, 1));
    edit(b, (s) => s.deleteCols(colB, 1));
    await releaseIn(gates, release, peers);
    // (the order maps of a sheet are one value, rewritten whole by the peer that edits them: of two deletes at once the grid every peer has afterwards is one of them, whichever
    // was let out first, and one column of the data is gone from it. The ranges are the columns of the data that stay.)
    for (const wb of peers) {
      expect(sheetOf(wb).colCount).toBe(99);
      expect(gridRange(wb, cols)).toBe(expected);
    }
    const [fromA, fromB] = [await exported(a), await exported(b)];
    expect(fromA).toEqual(fromB);
    expect(fromA.ranges.filter((r) => r.startsWith('Sparks!'))).toEqual(['Sparks!B2:D2', 'Sparks!B3:D3', 'Sparks!B4:D4', 'Sparks!B2:D2', 'Sparks!B3:D3', 'Sparks!B4:D4']);
    // the false report that all of the range was deleted does not happen when columns of it stay
    expect(fromA.told).toEqual([]);
    detach();
  });

  it('a peer that joins after the two deletes, and a reload of the room, export the same ranges', async () => {
    const { peers, gates, detach } = await racing('k-adj-late');
    edit(peers[0], (s) => s.deleteCols(1, 1));
    edit(peers[1], (s) => s.deleteCols(2, 1));
    await releaseIn(gates, [0, 1], peers);
    const late = new WorkbookImpl('late', 'L');
    const hl = await late.attachCollab(new InMemoryProvider(), identity('L'), { roomId: 'k-adj-late' });
    await synced([peers[0], late]);
    expect(await exported(late)).toEqual(await exported(peers[0]));
    expect((await exported(late)).ranges.slice(0, 2)).toEqual(['Sparks!B2:D2', 'F2'].map((r, i) => (i === 1 ? 'E2' : r)));
    const copy = new WorkbookImpl('copy', 'C');
    copy.setData(serializeYDocToData(hl.ydoc));
    expect(await exported(copy)).toEqual(await exported(late));
    hl.detach();
    detach();
  });

  it('a delete of two columns by one peer, and two deletes one after the other, are exact for any number of lines: the range is the columns that stay (B2:C2 for the data when columns B and C go)', async () => {
    const a = await opened('sparklines.xlsx');
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'k-seq' });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'k-seq' });
    await synced([a, b]);
    const cols = dataCols(a);
    edit(a, (s) => s.deleteCols(1, 1)); // column B
    await synced([a, b]);
    edit(b, (s) => s.deleteCols(1, 1)); // what was column C
    await synced([a, b]);
    // the data was columns B to E; B and C went, D and E are B and C now
    for (const wb of [a, b]) expect(gridRange(wb, cols)).toBe('Sparks!B2:C2');
    expect((await exported(a)).ranges.slice(0, 2)).toEqual(['Sparks!B2:C2', 'D2']);
    expect(await exported(b)).toEqual(await exported(a));
    expect((await exported(a)).told).toEqual([]);
    ha.detach();
    hb.detach();
  });

  it('a block of columns deleted by one peer is exact whatever its size: the range is what stays of it (and told, kept where the file had it, when every column of it went)', async () => {
    const a = await opened('sparklines.xlsx');
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'k-block' });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'k-block' });
    await synced([a, b]);
    edit(a, (s) => s.deleteCols(0, 3)); // A, B and C: the first two data columns and the one before them
    await synced([a, b]);
    for (const wb of [a, b]) expect((await exported(wb)).ranges.slice(0, 2)).toEqual(['Sparks!A2:B2', 'C2']);
    edit(b, (s) => s.deleteCols(0, 2)); // what stays of the data: all of it
    await synced([a, b]);
    const gone = await exported(a);
    // (the cells of the sparklines were F and G: they are the first columns now)
    expect(gone.ranges.slice(0, 2)).toEqual(['Sparks!B2:E2', 'A2']);
    expect(gone.told).toHaveLength(6);
    expect(await exported(b)).toEqual(gone);
    ha.detach();
    hb.detach();
  });

  it('a range wholly deleted by two peers that each deleted part of it, one after the other, stays where the file had it and is told; at the same moment both peers end with the same export', async () => {
    const seq = await racing('k-whole-seq');
    const [a, b] = seq.peers;
    seq.gates.forEach((g) => g.release());
    await synced(seq.peers);
    edit(a, (s) => s.deleteCols(1, 2));
    await synced(seq.peers);
    edit(b, (s) => s.deleteCols(1, 2));
    await synced(seq.peers);
    for (const wb of seq.peers) {
      const out = await exported(wb);
      expect(out.ranges.slice(0, 2)).toEqual(['Sparks!B2:E2', 'B2']);
      expect(out.told[0]).toBe('xlsx.package.keptAnchor: sheet "Sparks", extensions (sparklines, slicers, conditional formats) Sparks!B2:E2: the rows or columns the range covered were all deleted, so it stays where the file had it.');
    }
    seq.detach();
    const same = await racing('k-whole-race');
    edit(same.peers[0], (s) => s.deleteCols(1, 2));
    edit(same.peers[1], (s) => s.deleteCols(3, 2));
    await releaseIn(same.gates, [0, 1], same.peers);
    // (two deletes of two columns each at once, overlapping the data: the grid every peer ends with is made of both in part, in whatever way the document keeps each key (it can hold
    // a column twice at one place, or lose all four), so no range is asserted here but the agreement: the export of the two peers is the same, and it is a file the writer accepts)
    const out = await exported(same.peers[0]);
    expect(await exported(same.peers[1])).toEqual(out);
    same.detach();
  });

  it.each([
    ['A, B, C', [0, 1, 2]],
    ['C, B, A', [2, 1, 0]],
    ['B, C, A', [1, 2, 0]],
  ] as Array<[string, number[]]>)('three peers at once (one deletes the column of the left corner, one the column next to it, one inserts rows), released %s: the same ranges on all three, the columns that stay of the data', async (_order, release) => {
    const { peers, gates, detach } = await racing(`k-three-${release.join('')}`, 3);
    const cols = dataCols(peers[0]);
    const row = sheetOf(peers[0]).ensureRowId(1);
    edit(peers[0], (s) => s.deleteCols(1, 1));
    edit(peers[1], (s) => s.deleteCols(2, 1));
    edit(peers[2], (s) => s.insertRows(0, 2));
    await releaseIn(gates, release, peers);
    const outs = [];
    for (const wb of peers) outs.push(await exported(wb));
    expect(outs[1]).toEqual(outs[0]);
    expect(outs[2]).toEqual(outs[0]);
    // (of three structures at once the grid every peer has is made of them whole or in part, the same on all three; when it still has the columns of the data in order, the data of
    // every sparkline that is still there is the columns of it that stay, from the first of them to the last, and never reported as wholly deleted while one stays)
    if (orderly(peers[0], cols)) {
      const range = gridRange(peers[0], cols, row) as string;
      for (const c of dataColumns(outs[0])) expect(c).toBe(columnsOf(range));
      expect(outs[0].told.filter((t) => t.includes('were all deleted'))).toEqual([]);
    }
    detach();
  });

  it('a delete and an insert at once, released either way: the same ranges on both, the columns that stay of the data', async () => {
    for (const release of [[0, 1], [1, 0]]) {
      const { peers, gates, detach } = await racing(`k-delins-${release.join('')}`);
      const cols = dataCols(peers[0]);
      edit(peers[0], (s) => s.deleteCols(1, 1));
      edit(peers[1], (s) => s.insertCols(0, 1));
      await releaseIn(gates, release, peers);
      const out = await exported(peers[0]);
      expect(await exported(peers[1])).toEqual(out);
      if (orderly(peers[0], cols)) {
        const range = gridRange(peers[0], cols) as string;
        for (const c of dataColumns(out)) expect(c).toBe(columnsOf(range));
        expect(out.told.filter((t) => t.includes('were all deleted'))).toEqual([]);
      }
      detach();
    }
  });

  it('an undo of the later of two deletes next to each other brings its column back and the corner is the nearest line that stays again (the heirs outlive the undo and kept it), and the redo takes it away again', async () => {
    const a = await opened('sparklines.xlsx');
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'k-undo-adj' });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'k-undo-adj' });
    await synced([a, b]);
    const cols = dataCols(a);
    edit(a, (s) => s.deleteCols(1, 1)); // B
    await synced([a, b]);
    edit(b, (s) => s.deleteCols(1, 1)); // what was C
    await synced([a, b]);
    const both = async (ranges: string): Promise<void> => {
      for (const wb of [a, b]) {
        expect(gridRange(wb, cols)).toBe(ranges);
        const out = await exported(wb);
        expect(out.ranges[0]).toBe(ranges);
        expect(out.told).toEqual([]);
      }
    };
    // B and C went: the data is D and E, which are B and C now
    await both('Sparks!B2:C2');
    // B takes its delete of C back: the corner of the data, B, is gone, and the line after it that stays is C again (the heirs of B kept C when B's delete took it)
    expect(b.undo()).toBe(true);
    await synced([a, b]);
    await both('Sparks!B2:D2');
    // and again: the redo takes C away, and the corner is the line after C that stays
    expect(b.redo()).toBe(true);
    await synced([a, b]);
    await both('Sparks!B2:C2');
    ha.detach();
    hb.detach();
  });

  // An undo of one of two deletes next to each other (A deletes column B, another peer column C), whoever undoes, whichever delete was let out first, with a third peer and a late
  // joiner: every peer's export is the range of the converged grid (the oracle looks at the order maps, not at the code under test), the same on all of them.
  // (every case is run three times: the ids of the lines are random, and which of two lines at one index the grid keeps follows them)
  it.each(
    [1, 2, 3].flatMap((round) => [
      ['sequential', 'A undoes', 0, [0, 1], round],
      ['sequential', 'B undoes', 1, [0, 1], round],
      ['at once, A released first', 'A undoes', 0, [0, 1], round],
      ['at once, A released first', 'B undoes', 1, [0, 1], round],
      ['at once, B released first', 'A undoes', 0, [1, 0], round],
      ['at once, B released first', 'B undoes', 1, [1, 0], round],
    ]) as Array<[string, string, number, number[], number]>,
  )('an undo of one of two deletes next to each other (%s, %s, round %s), with a third peer and a late joiner: every export is the range of the converged grid', async (how, who, undoer, release, round) => {
    const room = `k-undo-both-${how.replace(/\W+/g, '')}-${who.charAt(0)}-${release.join('')}-${round}`;
    const { peers, gates, detach } = await racing(room, 3);
    const [a, b] = peers;
    const cols = dataCols(a);
    const places = [5, 6].map((i) => sheetOf(a).getColId(i) as string); // the columns of the cells of the sparklines (F and G)
    if (how === 'sequential') {
      gates.forEach((g) => g.release());
      await synced(peers);
      edit(a, (s) => s.deleteCols(1, 1)); // B
      await synced(peers);
      edit(b, (s) => s.deleteCols(1, 1)); // what was C
      await synced(peers);
    } else {
      edit(a, (s) => s.deleteCols(1, 1));
      edit(b, (s) => s.deleteCols(2, 1)); // C, as the grid of each of them has it
      await releaseIn(gates, release, peers);
    }
    gates.forEach((g) => g.release());
    const late = new WorkbookImpl('late', 'LATE');
    const lateHandle = await late.attachCollab(new InMemoryProvider(), identity('LATE'), { roomId: room });
    await synced([...peers, late]);
    const all = [...peers, late];
    // the export of every peer is what its grid says (`cornerRange`), and the grid is the same on all of them. A sparkline is written where its cell is: when the order maps of a grid
    // that two edits made in part have lost the column of its cell, it is not written (and told), the data range or not.
    const agree = async (label: string): Promise<void> => {
      const grid = cornerRange(a, cols);
      for (const wb of all) {
        expect([label, cornerRange(wb, cols)]).toEqual([label, grid]);
        const out = await exported(wb);
        const written = out.ranges.filter((r) => r.startsWith('Sparks!'));
        const present = places.map((id) => sheetOf(wb).getColIndex(id)).filter((i): i is number => i !== undefined);
        expect([label, written.length]).toEqual([label, present.length * 3]);
        if (present.length > 0) {
          expect([label, written[0]]).toEqual([label, grid ?? 'Sparks!B2:E2']);
          expect([label, out.told.some((t) => t.includes('were all deleted') || t.includes('are no longer in the sheet (none of them was deleted'))]).toEqual([label, grid === undefined]);
        }
        // (nobody deleted the column of a cell, so what is told is that it is not in the sheet, never that it was deleted)
        expect([label, out.told.some((t) => t.includes('its row or column is no longer in the sheet (it was not deleted'))]).toEqual([label, present.length < 2]);
        expect([label, out.told.some((t) => t.includes('its row or column was deleted'))]).toEqual([label, false]);
      }
    };
    await agree('after the deletes');
    expect(peers[undoer].undo()).toBe(true);
    gates.forEach((g) => g.release());
    await synced([...peers, late]);
    await agree('after the undo');
    expect(peers[undoer].redo()).toBe(true);
    await synced([...peers, late]);
    await agree('after the redo');
    lateHandle.detach();
    detach();
  });

  it('rows: two peers delete the rows next to the top corner, or next to the bottom corner, of a range at once: the range is the rows that stay, whichever is let out first', async () => {
    for (const [top, bottom, label] of [[2, 3, 'top'], [4, 5, 'bottom']] as Array<[number, number, string]>) {
      for (const release of [[0, 1], [1, 0]]) {
        const base = new WorkbookImpl('wb', 'WB');
        for (let r = 0; r < 12; r++) for (let c = 0; c < 6; c++) base.setCellValue(undefined, r, c, r * 10 + c);
        const zip = await JSZip.loadAsync(await exportToXlsx(base));
        zip.file('xl/worksheets/sheet1.xml', (await zip.file('xl/worksheets/sheet1.xml')!.async('string')).replace('</sheetData>', '</sheetData><protectedRanges><protectedRange sqref="B3:D6" name="p"/></protectedRanges>'));
        const gates = [new GatedProvider(), new GatedProvider()];
        const a = new WorkbookImpl('a', 'A');
        await importFromXlsx(await zip.generateAsync({ type: 'uint8array' }), a);
        const room = `k-rows-${label}-${release.join('')}`;
        const ha = await a.attachCollab(gates[0], identity('A'), { roomId: room });
        const b = new WorkbookImpl('b', 'B');
        const hb = await b.attachCollab(gates[1], identity('B'), { roomId: room });
        await synced([a, b]);
        const rows = [2, 3, 4, 5].map((i) => sheetOf(a).ensureRowId(i));
        gates.forEach((g) => g.gate());
        edit(a, (s) => s.deleteRows(top, 1));
        edit(b, (s) => s.deleteRows(bottom, 1));
        await releaseIn(gates, release, [a, b]);
        const sqref = async (wb: WorkbookImpl): Promise<string> => {
          const xml = await (await JSZip.loadAsync(await exportToXlsx(wb))).file('xl/worksheets/sheet1.xml')!.async('string');
          return (xml.match(/<protectedRange sqref="([^"]*)"/) as RegExpMatchArray)[1];
        };
        const at = rows.map((id) => sheetOf(a).getRowIndex(id)).filter((i): i is number => i !== undefined).sort((x, y) => x - y);
        expect(await sqref(a)).toBe(`B${at[0] + 1}:D${at[at.length - 1] + 1}`);
        expect(await sqref(b)).toBe(await sqref(a));
        // (three rows of the four stay, so the range is three rows: B3:D5 whichever row went)
        expect(await sqref(a)).toBe('B3:D5');
        ha.detach();
        hb.detach();
      }
    }
  });

  it('the heirs of a corner are one key each of the sheet\u2019s meta, written with the delete, so two peers\u2019 heirs never overwrite each other; what a peer wrote there is rebuilt', async () => {
    const { peers, gates, ydocs, detach } = await racing('k-heir-keys');
    const sheetId = peers[0].getData().sheets[0].id;
    edit(peers[0], (s) => s.deleteCols(1, 1));
    edit(peers[1], (s) => s.deleteCols(4, 1));
    await releaseIn(gates, [0, 1], peers);
    const meta = getSheetYTypes(getWorkbookYTypes(ydocs[0]).sheets.get(sheetId) as Y.Map<unknown>).meta;
    const keys = [...meta.keys()].filter((k) => k.startsWith('keptHeir:'));
    expect(keys.length).toBeGreaterThanOrEqual(2);
    expect(keys.every((k) => /^keptHeir:c:/.test(k))).toBe(true);
    meta.set('keptHeir:c:x', { a: ['__proto__', 7, 'ok'], b: 'no' });
    meta.set('keptHeir:q:x', { a: ['y'] });
    meta.set('keptHeir:c:', { a: ['y'] });
    meta.set('keptHeir:c:z', 'no');
    const heirs = serializeYDocToData(ydocs[0]).sheets[0].config.keptHeirs ?? [];
    expect(heirs.find(([k]) => k === 'c:x')?.[1]).toEqual({ a: ['ok'] });
    expect(heirs.some(([k]) => k === 'q:x' || k === 'c:' || k === 'c:z')).toBe(false);
    detach();
  });

  it.each([['A then B'], ['B then A']])('two peers edit the structure at the same moment, released %s: both end with the same ranges and the same report', async (order) => {
    const pa = new GatedProvider();
    const pb = new GatedProvider();
    const a = await opened('sparklines.xlsx');
    const ha = await a.attachCollab(pa, identity('A'), { roomId: `k-race-${order}` });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(pb, identity('B'), { roomId: `k-race-${order}` });
    await synced([a, b]);
    pa.gate();
    pb.gate();
    edit(a, (s) => s.insertRows(0, 2));
    edit(b, (s) => s.deleteRows(2, 1)); // the row of the second sparkline of each group
    (order === 'A then B' ? [pa, pb] : [pb, pa]).forEach((p) => p.release());
    await synced([a, b]);
    const fromA = await exported(a);
    const fromB = await exported(b);
    expect(fromB).toEqual(fromA);
    // (the order maps of a sheet are written whole by the peer that edits them: of two edits at once the grid is made of both in part, whichever writer's value of a key the room keeps,
    // and both peers have the same: what a sparkline is worth is the grid's to say, which is why only the agreement is asserted here; the values are in the tests of adjacent deletes above)
    ha.detach();
    hb.detach();
  });

  it('a sort by one peer keeps the ranges at their places on every peer (the ids moved, the anchors with them, in one transaction), and an undo restores both', async () => {
    const a = await opened('tables.xlsx');
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'k-sort' });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'k-sort' });
    await synced([a, b]);
    const table = async (wb: WorkbookImpl): Promise<string[]> => {
      const zip = await JSZip.loadAsync(await exportToXlsx(wb));
      return ((await (zip.file('xl/tables/table1.xml') as JSZip.JSZipObject).async('string')).match(/ref="[^"]*"/g) ?? []) as string[];
    };
    const start = await table(b);
    expect(start).toEqual(['ref="A1:E6"', 'ref="A1:E5"']);
    const id = a.getSheet().id;
    a.setSortOrder([{ column: 0, direction: 'desc' }], id);
    a.getSheet().setSortRegion({ startRow: 1, startCol: 0, endRow: 4, endCol: 4 });
    await converge('the sort settings reach b', [a, b], (w) => w.getData().sheets[0].config);
    a.sortSheet(id);
    await converge('the sorted cells reach b', [a, b], (w) => [0, 1, 2, 3, 4, 5].map((r) => w.getCell(undefined, r, 0)?.value));
    expect(await table(a)).toEqual(start);
    expect(await table(b)).toEqual(start);
    expect(a.getCell(undefined, 1, 0)?.value).toBe(b.getCell(undefined, 1, 0)?.value);
    expect(a.undo()).toBe(true);
    await converge('the sorted cells reach b', [a, b], (w) => [0, 1, 2, 3, 4, 5].map((r) => w.getCell(undefined, r, 0)?.value));
    expect(await table(b)).toEqual(start);
    ha.detach();
    hb.detach();
  });

  it('a sort by one peer moves the ids in the elements of a sheet too (an x14 conditional format), written with the sort', async () => {
    const a = await opened('cf-x14.xlsx');
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'k-sort-sheet' });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'k-sort-sheet' });
    await synced([a, b]);
    const sqrefs = async (wb: WorkbookImpl): Promise<string[]> => (await exported(wb)).ranges.filter((r) => /^[A-Z]+\d+:/.test(r));
    const id = a.getSheet().id;
    const before = getSheetYTypes(getWorkbookYTypes(ha.ydoc).sheets.get(id) as Y.Map<unknown>).meta.get('opaque');
    a.setSortOrder([{ column: 0, direction: 'desc' }], id);
    await converge('the sort settings reach b', [a, b], (w) => w.getData().sheets[0].config);
    a.sortSheet(id);
    await synced([a, b]);
    expect(await sqrefs(a)).toEqual(['A2:A6', 'B2:B6']);
    expect(await sqrefs(b)).toEqual(['A2:A6', 'B2:B6']);
    expect(getSheetYTypes(getWorkbookYTypes(ha.ydoc).sheets.get(id) as Y.Map<unknown>).meta.get('opaque')).not.toEqual(before);
    ha.detach();
    hb.detach();
  });

  it('a workbook that was edited before it is shared seeds the room with the count of its edits, and a peer that joins tells the same', async () => {
    const a = await opened('sparklines.xlsx');
    edit(a, (s) => s.deleteCols(1, 4));
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'k-seed' });
    const sheetId = a.getData().sheets[0].id;
    expect(getSheetYTypes(getWorkbookYTypes(ha.ydoc).sheets.get(sheetId) as Y.Map<unknown>).meta.get(OPAQUE_EDITS_KEY)).toBe(1);
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'k-seed' });
    await synced([a, b]);
    expect(await exported(b)).toEqual(await exported(a));
    expect((await exported(b)).told).toHaveLength(6);
    ha.detach();
    hb.detach();
  });

  it('a version 6 room is stamped 7 before the count of edits is first written, so a version 6 client is refused from then on', async () => {
    const a = await opened('sparklines.xlsx');
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'k-stamp' });
    ha.ydoc.getMap('meta').set('schemaVersion', 6);
    edit(a, (s) => s.insertRows(0, 1));
    expect(readSchemaVersion(ha.ydoc)).toBe(COLLAB_SCHEMA_VERSION);
    ha.detach();
  });

  it('rebuilds what a peer wrote: a count that is not a whole number, anchors out of the text or of the wrong kind, ids that poison an object', async () => {
    const wb = await opened('sparklines.xlsx');
    const ydoc = new Y.Doc();
    hydrateYDocFromData(ydoc, wb.getData());
    const sheetId = wb.getData().sheets[0].id;
    const meta = getSheetYTypes(getWorkbookYTypes(ydoc).sheets.get(sheetId) as Y.Map<unknown>).meta;
    for (const bad of ['3', -1, 1.5, Number.NaN, Infinity, 2e9, null, {}, []]) {
      meta.set(OPAQUE_EDITS_KEY, bad);
      expect(serializeYDocToData(ydoc).sheets[0].config.opaque?.edits).toBeUndefined();
    }
    meta.set(OPAQUE_EDITS_KEY, 4);
    expect(serializeYDocToData(ydoc).sheets[0].config.opaque?.edits).toBe(4);
    // hostile anchors: every field is rebuilt, and an export with them neither throws nor writes anything but numbers it made
    const content = meta.get('opaque') as { fragments: Array<{ element: string; xml: string; anchors?: unknown }> };
    meta.set('opaque', {
      ...content,
      fragments: content.fragments.map((f) => ({
        ...f,
        anchors: [
          { start: 0, end: 5, refs: [{ text: 'A1', form: 'cell', at: [0, 0, 0, 0], r1: '__proto__', c1: 'constructor', sheet: 'prototype' }] },
          { start: -4, end: 1e12, fixed: 'x' },
          { start: 'a', end: 2 },
          { start: 10, end: 3 },
          { start: 1, end: 2, refs: [{ text: '<script>', form: 'cell', at: [0, 0, 0, 0] }] },
        ],
      })),
    });
    const copy = new WorkbookImpl('c', 'C');
    copy.setData(serializeYDocToData(ydoc));
    // (an anchor that cuts through markup makes the text not well-formed: the writer leaves the element out and says so, and what a peer wrote is never written as markup of its own)
    const told: string[] = [];
    const bytes = await exportToXlsx(copy, { onWarning: (m) => told.push(m) });
    expect(told.some((m) => m.startsWith('xlsx.package.invalidParts'))).toBe(true);
    const sheetXml = await (await JSZip.loadAsync(bytes)).file('xl/worksheets/sheet1.xml')?.async('string');
    expect(sheetXml).not.toContain('<script>');
    expect(({} as Record<string, unknown>).edits).toBeUndefined();
  });
});
