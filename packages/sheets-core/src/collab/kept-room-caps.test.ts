import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { InMemoryProvider, __resetInMemoryRooms, type CollabIdentity } from '@b32nio/spindle-shared';
import { exportToXlsx, importFromXlsx } from '../export/xlsx';
import { MAX_OPAQUE_PART_BYTES, ROOM_CAPS, capPartsForRoom } from '../opaque';
import { roomPartsItem } from '../export/xlsx-opaque';
import { WorkbookImpl } from '../workbook';
import { getWorkbookYTypes } from './y-schema';
import { converge, quiesce, waitFor } from '../test-support/wait-for';

// The caps of the room on kept parts are authoritative when a file is opened into a shared workbook (S15): a host may raise the import limits above them, but every peer
// refuses a part over them, so the opener does not write one, says so in the report of the open (`xlsx.package.sizeLimit`, counted), and a peer's export says the part was left
// out of the shared workbook (not that it is not valid).

const identity = (name: string): CollabIdentity => ({ userId: name, displayName: name, color: '#123456' });
const FIXTURES = path.resolve(__dirname, '../../../../fixtures/xlsx');
const MIB = 1024 * 1024;

// The cap logic (at the cap, one under, one over, the total, the count, the report) is tested with small injected caps in `opaque.test.ts` and below, on tiny fixtures. This file
// keeps ONE test at the real size (a part just over the real 16 MiB cap, padded with text that does not compress, zipped, read and verified end to end): measured once,
// the work is linear in the size of the part (the pad, deflate, inflate and hash of one buffer, no loop over it) and takes this long, test body only, on an idle box:
//   Node 22.x (jest, this file alone): 1.9 s (1903 ms, 16 MiB + 1 KiB)
//   Node 24.x (jest, this file alone): 1.8 s (1800 ms, 16 MiB + 1 KiB)
//   at twice the size (32 MiB + 1 KiB, Node 24): 3.6 s, so the time doubles with the size (linear), and the part is bounded by the cap anyway
// so that test has a timeout of its own (30 s, many times that) and the others have the default.
const REAL_SIZE_TIMEOUT = 30_000;

/** charts.xlsx with the first chart part padded (an XML comment inside the chart) to `bytes` long (not padded when 0). */
async function withBigChart(bytes: number): Promise<{ file: Uint8Array; chart: string }> {
  const zip = await JSZip.loadAsync(new Uint8Array(fs.readFileSync(path.join(FIXTURES, 'charts.xlsx'))));
  const chart = Object.keys(zip.files).find((n) => /^xl\/charts\/chart\d+\.xml$/.test(n)) as string;
  const xml = await (zip.file(chart) as JSZip.JSZipObject).async('string');
  // (text that does not compress: a file whose parts shrink 200 to 1 is refused as a bomb before any limit of the kept parts is looked at)
  if (bytes === 0) return { file: await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }), chart };
  const pad = `<!--${crypto.randomBytes(Math.ceil((Math.max(0, bytes - xml.length - 7) * 3) / 4)).toString('base64').slice(0, Math.max(0, bytes - xml.length - 7)).replace(/=/g, 'A').replace(/-/g, '+')}-->`;
  zip.file(chart, xml.replace(/<\/[A-Za-z0-9:]+>\s*$/, (end) => `${pad}${end}`));
  return { file: await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }), chart };
}

async function room(id: string): Promise<{ a: WorkbookImpl; b: WorkbookImpl; detach: () => void }> {
  const a = new WorkbookImpl('room', 'WB');
  const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: id });
  const b = new WorkbookImpl('b', 'B');
  const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: id });
  await converge('the two peers joined', [a, b], (w) => w.getData().sheets.map((sh) => sh.id));
  return { a, b, detach: () => (ha.detach(), hb.detach()) };
}

afterEach(() => __resetInMemoryRooms());

describe('a kept part over what a room carries, opened into a shared workbook with the import limit raised above it', () => {
  it('(real size) is not written to the room, is counted in the report of the open, and a peer’s export says it was left out of the shared workbook', async () => {
    const { file, chart } = await withBigChart(MAX_OPAQUE_PART_BYTES + 1024);
    const { a, b, detach } = await room('caps-part');
    const { loss } = await importFromXlsx(file, a, { limits: { maxOpaquePartBytes: 32 * MIB } });
    // (b is told of the graph, not of the part: it holds the graph and nothing more arrives, seen over a quiet window of 12 polls, at least the 60 ms this waited before)
    await waitFor('b holds the graph of the kept parts', () => expect(b.opaque).toBeDefined());
    await quiesce('b', () => [b.opaque, b.opaqueParts.size]);
    // (the opener's workbook read it: the host raised the limit)
    expect([...a.opaqueParts.values()].some((p) => p.bytes.byteLength > MAX_OPAQUE_PART_BYTES)).toBe(true);
    // the room does not hold it, and the report of the open says what was left out of the shared copy
    const types = getWorkbookYTypes((a.getCollabHandle() as { ydoc: import('yjs').Doc }).ydoc);
    expect([...types.opaqueParts.values()].every((v) => v.byteLength < MAX_OPAQUE_PART_BYTES)).toBe(true);
    const item = loss.items.find((i) => i.id === 'xlsx.package.sizeLimit' && /left out of the shared workbook/.test(i.label));
    expect(item).toMatchObject({ count: 1, state: 'lost', where: [chart] });
    expect(item?.effect).toContain(`${MAX_OPAQUE_PART_BYTES}`);
    // a peer's export: the chart is not there, and the lines say it was left out of the shared workbook, never that it is not valid
    const told: string[] = [];
    const zip = await JSZip.loadAsync(await exportToXlsx(b, { onWarning: (m) => told.push(m) }));
    expect(Object.keys(zip.files)).not.toContain(chart);
    const invalid = told.filter((m) => m.startsWith('xlsx.package.invalidParts'));
    expect(invalid.length).toBeGreaterThan(0);
    expect(invalid.some((m) => m.includes('left out of the shared workbook'))).toBe(true);
    expect(invalid.some((m) => /not there or is not valid|its content type is not valid/.test(m))).toBe(false);
    detach();
  }, REAL_SIZE_TIMEOUT);

  it('a part within the caps is written, a peer has it, and nothing is reported', async () => {
    const small = await withBigChart(0);
    const { a, b, detach } = await room('caps-ok');
    const { loss } = await importFromXlsx(small.file, a);
    expect(loss.items.some((i) => /left out of the shared workbook/.test(i.label))).toBe(false);
    // (the peer verifies the part against its hash before it holds it: asynchronous, and slower on a busy machine)
    const has = async (): Promise<boolean> => Object.keys((await JSZip.loadAsync(await exportToXlsx(b))).files).includes(small.chart);
    await waitFor('the peer has the chart part', async () => expect(await has()).toBe(true));
    detach();
  });

  it('a workbook that is not shared reports nothing of it (nothing is written anywhere)', async () => {
    const { file } = await withBigChart(0);
    const wb = new WorkbookImpl('solo', 'WB');
    const { loss } = await importFromXlsx(file, wb);
    expect(loss.items.some((i) => /left out of the shared workbook/.test(i.label))).toBe(false);
  });
});

describe('the room caps are injectable: the logic with small caps and tiny parts', () => {
  const caps = { partBytes: 10, totalBytes: 25, parts: 3 };
  const part = (n: number, size: number): { hash: string; contentType: string; bytes: Uint8Array } => ({ hash: n.toString(16).padStart(64, '0'), contentType: 'application/xml', bytes: new Uint8Array(size) });
  const names = new Map([[part(1, 0).hash, 'xl/charts/chart1.xml']]);

  it('the real caps are the defaults', () => {
    expect(ROOM_CAPS).toEqual({ partBytes: MAX_OPAQUE_PART_BYTES, totalBytes: 64 * MIB, parts: 10_000 });
    expect(MAX_OPAQUE_PART_BYTES).toBe(16 * MIB);
  });

  it('a part at the cap is carried, one byte under is, one byte over is left out and counted with its size and name', () => {
    expect(capPartsForRoom([part(2, 10)], names, caps).carried).toHaveLength(1);
    expect(capPartsForRoom([part(2, 9)], names, caps).carried).toHaveLength(1);
    const over = capPartsForRoom([part(1, 11)], names, caps);
    expect(over.carried).toEqual([]);
    expect(over.left).toEqual({ count: 1, bytes: 11, where: ['xl/charts/chart1.xml'] });
  });

  it('the total cap leaves out the part that would pass it (a later small one still fits) and the part count cap leaves out the rest', () => {
    const total = capPartsForRoom([part(2, 10), part(3, 10), part(4, 6), part(5, 5)], names, caps);
    expect(total.carried.map((p) => p.bytes.byteLength)).toEqual([10, 10, 5]);
    expect(total.left).toMatchObject({ count: 1, bytes: 6 });
    const count = capPartsForRoom([part(2, 1), part(3, 1), part(4, 1), part(5, 1), part(6, 1)], names, caps);
    expect(count.carried).toHaveLength(3);
    expect(count.left).toMatchObject({ count: 2, bytes: 2, where: [part(5, 1).hash.slice(0, 12), part(6, 1).hash.slice(0, 12)] });
  });

  it('the report names the id, the count and the caps in force', () => {
    const item = roomPartsItem({ count: 2, bytes: 30, where: ['a'] }, caps);
    expect(item).toMatchObject({ id: 'xlsx.package.sizeLimit', count: 2, where: ['a'], state: 'lost' });
    expect(item.effect).toContain('at most 10 bytes for a part and 25 bytes in all');
    expect(item.effect).toContain('30 bytes were left out');
    expect(roomPartsItem({ count: 1, bytes: 1, where: [] }).effect).toContain(`${MAX_OPAQUE_PART_BYTES} bytes for a part and ${64 * MIB} bytes in all`);
  });
});
