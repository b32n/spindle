import fs from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { InMemoryProvider, __resetInMemoryRooms, type CollabIdentity } from '@b32nio/spindle-shared';
import { validateXlsxPackage } from '../../../io/src/xlsx/validate-package';
import { KEPT_ANCHOR_ID, keptAnchorLine } from '../kept-resolve';
import type { SheetImpl } from '../sheet';
import { WorkbookImpl } from '../workbook';
import { exportToXlsx, importFromXlsx } from './xlsx';
import { converge } from '../test-support/wait-for';

// A corner that an insert would push past the last row (1,048,576) or column (XFD) of a sheet is not a place in a file (Excel refuses the drawing): the object stays where the file had it, whatever
// its anchor says it does with the cells (twoCell, oneCell, absolute), and the export tells it (xlsx.package.keptAnchor); and every peer of a room says the same.

const FIXTURES = path.resolve(__dirname, '../../../../fixtures/xlsx');
const LAST_ROW = 1_048_575;
const LAST_COL = 16_383;

/** grid-objects.xlsx with its anchors moved down (`axis` `row`) or right (`col`) so that the farthest corner of the drawing is on the last row or column of a sheet. */
async function atTheEdge(axis: 'row' | 'col'): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(new Uint8Array(fs.readFileSync(path.join(FIXTURES, 'grid-objects.xlsx'))));
  const text = await (zip.file('xl/drawings/drawing1.xml') as JSZip.JSZipObject).async('string');
  const pattern = new RegExp(`<xdr:${axis}>(\\d+)<`, 'g');
  const by = (axis === 'row' ? LAST_ROW : LAST_COL) - Math.max(...[...text.matchAll(pattern)].map((m) => Number(m[1])));
  zip.file('xl/drawings/drawing1.xml', text.replace(pattern, (_m, n) => `<xdr:${axis}>${Number(n) + by}<`));
  return zip.generateAsync({ type: 'uint8array' });
}

async function opened(bytes: Uint8Array): Promise<{ wb: WorkbookImpl; sheet: SheetImpl }> {
  const wb = new WorkbookImpl('wb', 'WB');
  await importFromXlsx(bytes, wb);
  return { wb, sheet: wb.getSheet() as SheetImpl };
}

async function save(wb: WorkbookImpl): Promise<{ drawing: string; told: string[] }> {
  const warnings: string[] = [];
  const bytes = await exportToXlsx(wb, { onWarning: (m) => warnings.push(m) });
  expect(await validateXlsxPackage(bytes)).toEqual([]);
  const zip = await JSZip.loadAsync(bytes);
  return { drawing: await (zip.file('xl/drawings/drawing1.xml') as JSZip.JSZipObject).async('string'), told: warnings.filter((m) => m.startsWith(KEPT_ANCHOR_ID)) };
}

/** Every row and column number written in a drawing. */
const numbers = (drawing: string): { rows: number[]; cols: number[] } => ({
  rows: [...drawing.matchAll(/<xdr:row>(\d+)</g)].map((m) => Number(m[1])),
  cols: [...drawing.matchAll(/<xdr:col>(\d+)</g)].map((m) => Number(m[1])),
});

afterEach(() => __resetInMemoryRooms());

describe('an object whose corner would pass the last row or column', () => {
  it('rows: stays where the file had it and is told, nothing is written past row 1,048,575', async () => {
    const bytes = await atTheEdge('row');
    const { wb, sheet } = await opened(bytes);
    const source = (await JSZip.loadAsync(bytes)).file('xl/drawings/drawing1.xml') as JSZip.JSZipObject;
    const original = await source.async('string');
    expect(Math.max(...numbers(original).rows)).toBeLessThanOrEqual(LAST_ROW);
    // (the kinds of anchor in the file: two-cell with all three editAs, and one-cell)
    expect(new Set(sheet.getObjects().map((o) => `${o.anchor.type}/${o.anchor.editAs ?? '-'}`))).toEqual(new Set(['oneCell/-', 'twoCell/oneCell', 'twoCell/-', 'absolute/-', 'twoCell/absolute']));
    sheet.insertRows(0, 5);
    const resolved = sheet.getResolvedObjects();
    const past = resolved.filter((r) => r.stays === 'limit');
    expect(past.length).toBeGreaterThan(0);
    // an object that has a corner that stays below the limit moved; one that would pass it stayed with both corners as the file had them
    for (const r of past) {
      expect([r.from?.row, r.to?.row]).toEqual([r.object.anchor.from?.row, r.object.anchor.to?.row]);
    }
    const out = await save(wb);
    expect(Math.max(...numbers(out.drawing).rows)).toBeLessThanOrEqual(LAST_ROW);
    expect(out.told.length).toBe(past.length);
    for (const line of out.told) expect(line).toContain('would be past the last row (1,048,576) or the last column (XFD) of a sheet');
    // each of the anchors that stayed is the file's text, byte for byte
    for (const r of past) {
      const name = r.object.name as string;
      const anchor = (t: string): string => new RegExp(`<xdr:(?:one|two|absolute)(?:Cell)?Anchor\\b(?:(?!</xdr:(?:one|two|absolute)(?:Cell)?Anchor>)[\\s\\S])*name="${name}"[\\s\\S]*?</xdr:(?:one|two|absolute)(?:Cell)?Anchor>`).exec(t)![0];
      expect(anchor(out.drawing)).toBe(anchor(original));
    }
  });

  it('each kind of anchor: a twoCell and a oneCell one are pushed past the edge by an insert, an absolute one by hiding rows above it (its distance is held, so more rows lie above it)', async () => {
    const { sheet } = await opened(await atTheEdge('row'));
    const limited = (): string[] => sheet.getResolvedObjects().filter((r) => r.stays === 'limit').map((r) => r.object.name as string);
    const kind = (name: string): string => `${sheet.getObjects().find((o) => o.name === name)?.anchor.type}/${sheet.getObjects().find((o) => o.name === name)?.anchor.editAs ?? '-'}`;
    sheet.insertRows(0, 20);
    // (Metafile is a twoCell anchor that follows its cells, Red square a oneCell anchor, Cropped photo a twoCell one that says oneCell, Sales chart a twoCell one)
    expect(['Metafile', 'Red square', 'Cropped photo', 'Sales chart'].map(kind)).toEqual(['twoCell/-', 'oneCell/-', 'twoCell/oneCell', 'twoCell/-']);
    expect(limited()).toEqual(expect.arrayContaining(['Metafile', 'Red square', 'Cropped photo', 'Sales chart']));
    // an absolute anchor does not move with an insert
    expect(kind('Callout')).toBe('twoCell/absolute');
    expect(limited()).not.toContain('Callout');
    for (let row = 0; row < 12; row++) sheet.hideRow(row);
    expect(limited()).toContain('Callout');
  });

  it('columns: the same, past column XFD', async () => {
    const bytes = await atTheEdge('col');
    const { wb, sheet } = await opened(bytes);
    sheet.insertCols(0, 10);
    const past = sheet.getResolvedObjects().filter((r) => r.stays === 'limit');
    expect(past.length).toBeGreaterThan(0);
    const out = await save(wb);
    expect(Math.max(...numbers(out.drawing).cols)).toBeLessThanOrEqual(LAST_COL);
    expect(out.told.length).toBe(past.length);
  });

  it('columns, kept size and held distance: a oneCell anchor whose later columns are hidden, and an absolute one with columns hidden before it, would pass XFD and stay', async () => {
    const { wb, sheet } = await opened(await atTheEdge('col'));
    const limited = (): string[] => sheet.getResolvedObjects().filter((r) => r.stays === 'limit').map((r) => r.object.name as string);
    const photo = sheet.getObjects().find((o) => o.name === 'Cropped photo')!;
    expect(photo.anchor.editAs).toBe('oneCell');
    const first = (photo.anchor.from as { col: number }).col;
    expect(limited()).toEqual([]);
    // the callout holds its distance: with 40 columns hidden before it, it is that many columns further along (the photo keeps its cell and its size)
    const callout = sheet.getObjects().find((o) => o.name === 'Callout')!;
    expect(callout.anchor.editAs).toBe('absolute');
    for (let col = 0; col < 40; col++) sheet.hideCol(col);
    expect(limited()).toEqual(['Callout']);
    // every column after the photo's first one is hidden: its width in distance needs more columns than the sheet has
    for (let col = first + 1; col <= LAST_COL; col++) sheet.hideCol(col);
    expect(limited()).toContain('Cropped photo');
    const out = await save(wb);
    expect(Math.max(...numbers(out.drawing).cols)).toBeLessThanOrEqual(LAST_COL);
    expect(out.told.length).toBe(limited().length);
  });

  it('an object that still fits moves, and is not told: the limit is the last row itself (1,048,575 is a place, 1,048,576 is not)', async () => {
    const { wb, sheet } = await opened(await atTheEdge('row'));
    const highest = (): number => Math.max(...sheet.getResolvedObjects().flatMap((r) => [r.from?.row ?? 0, r.to?.row ?? 0]));
    const top = highest();
    expect(top).toBeLessThanOrEqual(LAST_ROW);
    sheet.insertRows(0, LAST_ROW - top);
    expect(highest()).toBe(LAST_ROW);
    expect(sheet.getResolvedObjects().some((r) => r.stays === 'limit')).toBe(false);
    expect((await save(wb)).told).toEqual([]);
    sheet.insertRows(0, 1);
    expect(sheet.getResolvedObjects().some((r) => r.stays === 'limit')).toBe(true);
  });

  it('comes back where its cells put it when the insert is undone', async () => {
    const { wb, sheet } = await opened(await atTheEdge('row'));
    const before = await save(wb);
    wb.recordHistory();
    sheet.insertRows(0, 5);
    expect((await save(wb)).told.length).toBeGreaterThan(0);
    expect(wb.undo()).toBe(true);
    const back = await save(wb);
    expect(back.drawing).toBe(before.drawing);
    expect(back.told).toEqual([]);
  });

  it('says it in the line of the note, with the object and its range', async () => {
    const { wb, sheet } = await opened(await atTheEdge('row'));
    sheet.insertRows(0, 5);
    const [line] = (await save(wb)).told;
    expect(line).toMatch(/^xlsx\.package\.keptAnchor: sheet "[^"]*", .*: its place would be past the last row/);
    expect(keptAnchorLine({ what: 'picture "x"', range: '', reason: 'limit', where: 'sheet "S"' })).toBe('xlsx.package.keptAnchor: sheet "S", picture "x": its place would be past the last row (1,048,576) or the last column (XFD) of a sheet, which a file cannot hold, so it stays where the file had it.');
  });
});

describe('in a room, every peer says the same of an object that would pass the last row', () => {
  const identity = (name: string): CollabIdentity => ({ userId: name, displayName: name, color: '#123456' });
  it('two peers insert rows at once: both, and a late joiner, write the same drawing and tell the same lines', async () => {
    const a = new WorkbookImpl('a', 'A');
    await importFromXlsx(await atTheEdge('row'), a);
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'limit-room' });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'limit-room' });
    await converge('b holds the sheet of a', [a, b], (w) => w.getData().sheets.map((sh) => sh.id));
    (a.getSheet() as SheetImpl).insertRows(0, 30);
    (b.getSheet() as SheetImpl).insertRows(2, 30);
    await converge('a and b converge on the rows', [a, b], async (w) => (await save(w)).drawing);
    const c = new WorkbookImpl('c', 'C');
    const hc = await c.attachCollab(new InMemoryProvider(), identity('C'), { roomId: 'limit-room' });
    await converge('the late joiner holds the same drawing', [a, c], async (w) => (await save(w)).drawing);
    const [sa, sb, sc] = [await save(a), await save(b), await save(c)];
    expect(sa.told.length).toBeGreaterThan(0);
    expect(sb).toEqual(sa);
    expect(sc).toEqual(sa);
    expect(Math.max(...numbers(sa.drawing).rows)).toBeLessThanOrEqual(LAST_ROW);
    for (const h of [ha, hb, hc]) h.detach();
  });
});
