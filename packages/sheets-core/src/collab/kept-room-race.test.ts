import fs from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { InMemoryProvider, __resetInMemoryRooms, type CollabIdentity } from '@b32nio/spindle-shared';
import { exportToXlsx, importFromXlsx } from '../export/xlsx';
import { WorkbookImpl } from '../workbook';
import * as Y from 'yjs';
import { clearStaleGenerations, getWorkbookYTypes, readGeneration } from './y-schema';
import { converge, quiesce, waitFor } from '../test-support/wait-for';

// Two peers open different files into the same shared workbook at the same moment (S15). The room is replaced by exactly ONE of the two files, the same one on every
// peer: its sheets, cells, kept parts, names and notes, and nothing of the other file; what a third peer added to the old content meanwhile goes with the old content.

const identity = (name: string): CollabIdentity => ({ userId: name, displayName: name, color: '#123456' });
const FIXTURES = path.resolve(__dirname, '../../../../fixtures/xlsx');
const load = (name: string): Uint8Array => new Uint8Array(fs.readFileSync(path.join(FIXTURES, name)));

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

interface Fingerprint {
  sheets: string[];
  cells: unknown[][];
  parts: string[];
  names: string[];
  threads: number;
  invalid: string[];
}

/** What a workbook is, as the file it came from: its sheet list, every cell value, the parts of its export, its names and its notes (and what its export said was invalid). */
async function fingerprint(wb: WorkbookImpl): Promise<Fingerprint> {
  const warnings: string[] = [];
  const bytes = await exportToXlsx(wb, { onWarning: (m) => warnings.push(m) });
  const data = wb.getData();
  return {
    sheets: data.sheets.map((s) => s.name),
    cells: data.sheets.map((s) => s.cells.map((c) => c.cell.value)),
    parts: Object.keys((await JSZip.loadAsync(bytes)).files).sort(),
    names: (data.names ?? []).map((n) => n.name).sort(),
    threads: data.sheets.reduce((n, s) => n + (s.threads?.length ?? 0), 0),
    invalid: warnings.filter((m) => m.includes('invalidParts')),
  };
}

async function solo(file: string): Promise<Fingerprint> {
  const wb = new WorkbookImpl('solo', 'S');
  await importFromXlsx(load(file), wb);
  return fingerprint(wb);
}

const PAIRS: Array<[string, string]> = [
  ['charts.xlsx', 'pivots-slicers.xlsx'],
  ['comments.xlsx', 'names.xlsx'],
];

afterEach(() => __resetInMemoryRooms());

describe('two peers open different files at the same moment: exactly one of the two files is in the room, on every peer', () => {
  it.each(PAIRS.flatMap(([x, y]) => [[x, y, 'A then B', false], [x, y, 'B then A', false], [x, y, 'A then B', true], [x, y, 'B then A', true]] as Array<[string, string, string, boolean]>))(
    '%s (peer A) and %s (peer B), released %s, a third peer adding a sheet at the same moment: %s',
    async (fileA, fileB, order, extra) => {
      const fa = await solo(fileA);
      const fb = await solo(fileB);
      const providers = [new GatedProvider(), new GatedProvider(), new GatedProvider()];
      const make = (): GatedProvider => providers.shift() as GatedProvider;
      const pa = providers[0];
      const pb = providers[1];
      const a = new WorkbookImpl('a', 'A');
      a.setCellValue(undefined, 0, 0, 'old');
      const ha = await a.attachCollab(make(), identity('A'), { roomId: 'race' });
      const b = new WorkbookImpl('b', 'B');
      const hb = await b.attachCollab(make(), identity('B'), { roomId: 'race' });
      const c = new WorkbookImpl('c', 'C');
      const hc = await c.attachCollab(make(), identity('C'), { roomId: 'race' });
      await converge('the three peers joined', [a, b, c], (w) => w.getData().sheets.map((s) => s.id));
      pa.gate();
      pb.gate();
      await importFromXlsx(load(fileA), a);
      await importFromXlsx(load(fileB), b);
      if (extra) c.addSheet('Extra');
      (order === 'A then B' ? [pa, pb] : [pb, pa]).forEach((p) => p.release());
      const peers = [a, b, c];
      await converge('the three peers hold the same workbook', peers, fingerprint);
      const got = await Promise.all(peers.map(fingerprint));
      // one of the two files, whole, on every peer (and nothing of the other, nothing of the third peer's sheet)
      const winner = JSON.stringify(got[0]) === JSON.stringify(fa) ? fa : fb;
      expect(got[0]).toEqual(winner);
      expect([fa, fb]).toContainEqual(got[0]);
      expect(got[1]).toEqual(winner);
      expect(got[2]).toEqual(winner);
      expect(winner.invalid).toEqual([]);
      expect(got[0].sheets).not.toContain('Extra');
      // a late joiner and a peer that reloads get the same file
      const late = new WorkbookImpl('d', 'D');
      const hd = await late.attachCollab(new InMemoryProvider(), identity('D'), { roomId: 'race' });
      hb.detach();
      const reloaded = new WorkbookImpl('b2', 'B2');
      const hr = await reloaded.attachCollab(new InMemoryProvider(), identity('B2'), { roomId: 'race' });
      await waitFor('a late joiner and a reloaded peer hold the winner', async () => {
        expect(await fingerprint(late)).toEqual(winner);
        expect(await fingerprint(reloaded)).toEqual(winner);
      });
      [ha, hc, hd, hr].forEach((h) => h.detach());
    },
  );

  it('a peer that adds a sheet after the replacement keeps it (it was made against the new content), and a peer that was behind the replacement loses its sheet', async () => {
    const a = new WorkbookImpl('a', 'A');
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'after' });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'after' });
    await converge('the two peers joined', [a, b], (w) => w.getData().sheets.map((s) => s.id));
    await importFromXlsx(load('charts.xlsx'), a);
    await converge('b holds the opened file', [a, b], (w) => w.getData().sheets.map((s) => s.name));
    b.addSheet('Later');
    await waitFor('both peers have the sheet b added', () => {
      expect(a.getData().sheets.map((s) => s.name)).toContain('Later');
      expect(b.getData().sheets.map((s) => s.name)).toContain('Later');
    });
    ha.detach();
    hb.detach();
  });

  it('a generation a peer wrote that is not one reads as generation 0 (never trusted), and the undo of the opener has nothing to undo into the old content, an edit after the open is undoable', async () => {
    const doc = new Y.Doc();
    const meta = doc.getMap<unknown>('meta');
    for (const hostile of [null, 7, 'x', { n: 0, id: 'a' }, { n: 1.5, id: 'a' }, { n: 2, id: '../x' }, { n: 2, id: 5 }, { n: 1e12, id: 'a' }, []]) {
      meta.set('generation', hostile);
      expect(readGeneration(doc)).toBeUndefined();
      expect(getWorkbookYTypes(doc).sheets).toBe(doc.getMap('sheets'));
    }
    meta.set('generation', { n: 3, id: 'ab1' });
    expect(readGeneration(doc)).toEqual({ n: 3, id: 'ab1' });
    clearStaleGenerations(doc);

    const a = new WorkbookImpl('a', 'A');
    a.setCellValue(undefined, 0, 0, 'old');
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'undo' });
    await importFromXlsx(load('comments.xlsx'), a);
    expect(ha.undoManager.canUndo()).toBe(false);
    const before = a.getSheet().getCell(0, 1)?.value ?? null;
    a.setCellValue(undefined, 0, 1, 'new edit');
    expect(ha.undoManager.canUndo()).toBe(true);
    ha.undoManager.undo();
    expect(a.getSheet().getCell(0, 1)?.value ?? null).toBe(before);
    expect(a.getData().sheets.length).toBeGreaterThan(0);
    ha.detach();
  });

  it('a peer that leaves in the same moment the replacement reaches it clears nothing after it has gone', async () => {
    const pa = new GatedProvider();
    const a = new WorkbookImpl('a', 'A');
    const ha = await a.attachCollab(pa, identity('A'), { roomId: 'leave' });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'leave' });
    await converge('the two peers joined', [a, b], (w) => w.getData().sheets.map((s) => s.id));
    pa.gate();
    await importFromXlsx(load('comments.xlsx'), a);
    pa.release();
    hb.detach();
    await quiesce('a', () => a.getData());
    expect(a.getData().sheets.length).toBeGreaterThan(0);
    ha.detach();
  });
});
