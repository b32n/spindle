import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { InMemoryProvider, __resetInMemoryRooms, type CollabIdentity } from '@b32nio/spindle-shared';
import { exportToXlsx, importFromXlsx } from '../export/xlsx';
import { MAX_OPAQUE_PART_BYTES } from '../opaque';
import { WorkbookImpl } from '../workbook';
import { getWorkbookYTypes } from './y-schema';

// The caps of the room on kept parts are authoritative when a file is opened into a shared workbook (S15): a host may raise the import limits above them, but every peer
// refuses a part over them, so the opener does not write one, says so in the report of the open (`xlsx.package.sizeLimit`, counted), and a peer's export says the part was left
// out of the shared workbook (not that it is not valid).

const identity = (name: string): CollabIdentity => ({ userId: name, displayName: name, color: '#123456' });
const FIXTURES = path.resolve(__dirname, '../../../../fixtures/xlsx');
const settle = (ms = 60): Promise<void> => new Promise((r) => setTimeout(r, ms));
const MIB = 1024 * 1024;

// The fixtures are parts of the size of the room's cap (16 MiB, the cap itself is what is under test): they are made of text that does not compress, zipped, read, hashed and verified by the
// peer, which takes seconds on a busy machine (the default 5 s timed out on a loaded CI runner), so each test of this file has a minute.
jest.setTimeout(60_000);

/** charts.xlsx with the first chart part padded (an XML comment inside the chart) to `bytes` long. */
async function withBigChart(bytes: number): Promise<{ file: Uint8Array; chart: string }> {
  const zip = await JSZip.loadAsync(new Uint8Array(fs.readFileSync(path.join(FIXTURES, 'charts.xlsx'))));
  const chart = Object.keys(zip.files).find((n) => /^xl\/charts\/chart\d+\.xml$/.test(n)) as string;
  const xml = await (zip.file(chart) as JSZip.JSZipObject).async('string');
  // (text that does not compress: a file whose parts shrink 200 to 1 is refused as a bomb before any limit of the kept parts is looked at)
  const pad = `<!--${crypto.randomBytes(Math.ceil((Math.max(0, bytes - xml.length - 7) * 3) / 4)).toString('base64').slice(0, Math.max(0, bytes - xml.length - 7)).replace(/=/g, 'A').replace(/-/g, '+')}-->`;
  zip.file(chart, xml.replace(/<\/[A-Za-z0-9:]+>\s*$/, (end) => `${pad}${end}`));
  return { file: await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }), chart };
}

async function room(id: string): Promise<{ a: WorkbookImpl; b: WorkbookImpl; detach: () => void }> {
  const a = new WorkbookImpl('room', 'WB');
  const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: id });
  const b = new WorkbookImpl('b', 'B');
  const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: id });
  await settle();
  return { a, b, detach: () => (ha.detach(), hb.detach()) };
}

afterEach(() => __resetInMemoryRooms());

describe('a kept part over what a room carries, opened into a shared workbook with the import limit raised above it', () => {
  it('is not written to the room, is counted in the report of the open, and a peer’s export says it was left out of the shared workbook', async () => {
    const { file, chart } = await withBigChart(MAX_OPAQUE_PART_BYTES + MIB);
    const { a, b, detach } = await room('caps-part');
    const { loss } = await importFromXlsx(file, a, { limits: { maxOpaquePartBytes: 32 * MIB } });
    await settle();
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
  });

  it('a part within the caps is written, a peer has it, and nothing is reported', async () => {
    const small = await withBigChart(MAX_OPAQUE_PART_BYTES - MIB);
    const { a, b, detach } = await room('caps-ok');
    const { loss } = await importFromXlsx(small.file, a, { limits: { maxOpaquePartBytes: 32 * MIB } });
    expect(loss.items.some((i) => /left out of the shared workbook/.test(i.label))).toBe(false);
    // (the peer verifies the part against its hash before it holds it: asynchronous, and slower on a busy machine)
    const has = async (): Promise<boolean> => Object.keys((await JSZip.loadAsync(await exportToXlsx(b))).files).includes(small.chart);
    for (let i = 0; i < 400 && !(await has()); i++) await settle(50);
    expect(await has()).toBe(true);
    detach();
  });

  it('a workbook that is not shared reports nothing of it (nothing is written anywhere)', async () => {
    const { file } = await withBigChart(MAX_OPAQUE_PART_BYTES + MIB);
    const wb = new WorkbookImpl('solo', 'WB');
    const { loss } = await importFromXlsx(file, wb, { limits: { maxOpaquePartBytes: 32 * MIB } });
    expect(loss.items.some((i) => /left out of the shared workbook/.test(i.label))).toBe(false);
  });
});
