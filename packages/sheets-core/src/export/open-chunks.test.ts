import { createHash } from 'node:crypto';
import * as io from '@b32nio/spindle-io/xlsx';
import { channelWorker } from '../../../io/src/xlsx/worker/test-support';
import type { Cell } from '../types';
import { WorkbookImpl } from '../workbook';
import { HOLD_CELLS } from './xlsx-internal';
import { exportToXlsx, importFromXlsx } from './xlsx';
import { importWorkerHooks } from './xlsx-import-worker';

// The worker hands the cells of a sheet over as chunks, and the open builds the model from the chunks (`takeCellChunks`) without making the sheet's map. The model must be the one the other ways of opening
// give: on the calling thread, and in a worker with the cells held (`HOLD_CELLS`, the way a filter or a benchmark reads them).

const mockShared = (): { takeCellChunks: jest.Mock } => jest.requireMock('@b32nio/spindle-shared');
jest.mock('@b32nio/spindle-shared', () => {
  const actual = jest.requireActual('@b32nio/spindle-shared');
  return { ...actual, takeCellChunks: jest.fn(actual.takeCellChunks) };
});

/** A workbook with styles, number formats, shared strings (repeated text), formulas of the kinds the file keeps, a merge, a link and an autofilter-less second sheet, as the bytes of a file. */
async function styled(rows: number, extra?: (wb: WorkbookImpl) => void): Promise<Uint8Array> {
  const wb = new WorkbookImpl('b', 'B');
  const sheet = wb.getSheet();
  for (let r = 0; r < rows; r++) {
    wb.setCell(sheet.id, r, 0, { value: r, style: { bold: r % 3 === 0, backgroundColor: r % 2 === 0 ? '#ffeecc' : undefined, color: r % 5 === 0 ? '#cc0000' : undefined } } as Partial<Cell>);
    sheet.setCellValue(r, 1, `shared ${r % 7}`);
    wb.setCell(sheet.id, r, 2, { value: r * 0.25, format: { type: 'number', decimalPlaces: 2, useThousandsSeparator: true } } as Partial<Cell>);
    wb.setFormula(sheet.id, r, 3, `=A${r + 1}*2+C${r + 1}`);
  }
  wb.setFormula(sheet.id, 0, 5, '=SUM(A1:A5)');
  wb.setFormula(sheet.id, 1, 5, '=SEQUENCE(3,1)');
  const second = wb.addSheet('Second');
  second.setCellValue(0, 0, 'plain');
  second.setCellValue(1500, 130, 'far');
  extra?.(wb);
  return exportToXlsx(wb);
}

/** The cells of every sheet by position, in row and column order, with what the editor keeps of each, and the sheets' sizes. */
function checksum(wb: WorkbookImpl): string {
  const hash = createHash('sha256');
  for (const data of wb.getData().sheets) {
    const sheet = wb.getSheet(data.id);
    const cells = [...sheet.entries()].sort((a, b) => a[0] - b[0] || a[1] - b[1]);
    hash.update(`${data.name}|${data.rowCount}|${data.colCount}|${cells.length}\n`);
    for (const [row, col, cell] of cells) hash.update(`${row}:${col}|${JSON.stringify(cell.value)}|${cell.styleId}|${cell.formatId}|${cell.formula}\n`);
  }
  return hash.digest('hex');
}

async function open(bytes: Uint8Array, mode: 'thread' | 'worker' | 'held'): Promise<{ sum: string; written: string; loss: unknown; warnings: string[]; sizes: Array<[number, number]> }> {
  const wb = new WorkbookImpl('w', 'W');
  const base = mode === 'thread' ? {} : { createWorker: () => channelWorker((port) => io.serveImport(port, importWorkerHooks(io))), transferBytes: true, chunkCells: 7 };
  const options = mode === 'held' ? { ...base, [HOLD_CELLS]: true } : base;
  // (a copy: a worker open moves the buffer it is given)
  const { loss, warnings } = await importFromXlsx(bytes.slice(), wb, { sliceMs: 0, ...options });
  return { sizes: wb.getData().sheets.map((d) => [d.rowCount, d.colCount]), sum: checksum(wb), written: createHash('sha256').update(await exportToXlsx(wb)).digest('hex'), loss, warnings };
}

describe('the open from chunks', () => {
  beforeEach(() => mockShared().takeCellChunks.mockClear());

  it('builds the model the calling thread builds and the one a worker open that holds the cells builds, for a file with styles, shared strings, formulas, a merge and a far cell (past the default extent, so the extent is the cells own)', async () => {
    const bytes = await styled(120, (wb) => wb.mergeCells({ startRow: 0, startCol: 8, endRow: 0, endCol: 9 }));
    const thread = await open(bytes, 'thread');
    // (the calling thread's read has a map: there are no chunks to take)
    expect(mockShared().takeCellChunks.mock.results.map((r) => r.value)).toEqual([undefined, undefined]);
    mockShared().takeCellChunks.mockClear();
    const worker = await open(bytes, 'worker');
    // (the cells of both sheets were taken as chunks)
    expect(mockShared().takeCellChunks).toHaveBeenCalledTimes(2);
    for (const result of mockShared().takeCellChunks.mock.results) expect(Array.isArray(result.value)).toBe(true);
    // (and each chunk was let go as it was done with: the list the open held is left with empty slots, so the cells are not held twice)
    const lists = mockShared().takeCellChunks.mock.results.map((r) => r.value as unknown[][]);
    expect(lists[0].length).toBeGreaterThan(5);
    for (const list of lists) for (const slot of list) expect(slot).toEqual([]);
    mockShared().takeCellChunks.mockClear();
    const held = await open(bytes, 'held');
    expect(mockShared().takeCellChunks).not.toHaveBeenCalled();
    expect(worker).toEqual(thread);
    expect(held).toEqual(thread);
    expect(thread.sum).toMatch(/^[0-9a-f]{64}$/);
    // (the extent of a sheet is its cells': the far cell of the second sheet is row 1500 and column 130, the first sheet is within the default size)
    expect(thread.sizes).toEqual([[1000, 100], [1501, 131]]);
  });

  it('is the same model when the sheet has a filter (its cells are read again by the filter, so the map is made and the chunks are not taken)', async () => {
    const bytes = await styled(60, (wb) => wb.getSheet().setAutoFilter({ startRow: 0, startCol: 0, endRow: 59, endCol: 3 }));
    const thread = await open(bytes, 'thread');
    mockShared().takeCellChunks.mockClear();
    const worker = await open(bytes, 'worker');
    expect(worker).toEqual(thread);
    // (the first sheet has the filter and its cells are not asked for as chunks; the second sheet's are)
    const taken = mockShared().takeCellChunks.mock.results.map((r) => Array.isArray(r.value));
    expect(taken).toEqual([true]);
  });

  it('is the same model for a sheet with no cells and for a workbook of cells in many chunks of one', async () => {
    const empty = await styled(0);
    expect(await open(empty, 'worker')).toEqual(await open(empty, 'thread'));
    const bytes = await styled(30);
    expect(await open(bytes, 'worker')).toEqual(await open(bytes, 'thread'));
  });
});
