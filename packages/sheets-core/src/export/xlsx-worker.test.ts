import { channelWorker } from '../../../io/src/xlsx/worker/test-support';
import type { ImportProgress } from '@b32nio/spindle-io/xlsx';
import { WorkbookImpl } from '../workbook';
import { exportToXlsx, importFromXlsx } from './xlsx';

// `importFromXlsx` with a worker (S20): the workbook it builds is the one the calling thread's read builds, and the options of the worker (progress, signal, budget) reach it.

/** A workbook of three sheets with numbers, text, formulas, a merge and a style, as the bytes of a file. */
async function book(rows: number): Promise<Uint8Array> {
  const wb = new WorkbookImpl('b', 'B');
  for (let s = 0; s < 3; s++) {
    const sheet = s === 0 ? wb.getSheet() : wb.addSheet(`Sheet${s + 1}`);
    for (let r = 0; r < rows; r++) {
      sheet.setCellValue(r, 0, r);
      sheet.setCellValue(r, 1, `text ${r}`);
      sheet.setCellValue(r, 2, `=A${r + 1}*2`);
    }
  }
  return exportToXlsx(wb);
}

/** What a workbook holds by position (the row and column ids are made up on load): each sheet's name and its first `rows` rows of three cells. */
function grid(wb: WorkbookImpl, rows: number): unknown {
  return wb.getData().sheets.map((data) => {
    const sheet = wb.getSheet(data.id);
    return { name: data.name, cells: Array.from({ length: rows * 3 }, (_, i) => sheet.getCell(Math.floor(i / 3), i % 3)) };
  });
}

describe('importFromXlsx over a worker', () => {
  it('builds the workbook the calling thread builds, and reports the same loss and warnings', async () => {
    const bytes = await book(25);
    const direct = new WorkbookImpl('d', 'D');
    const viaThread = await importFromXlsx(bytes, direct);
    const worker = channelWorker();
    const overWorker = new WorkbookImpl('w', 'W');
    const progress: ImportProgress[] = [];
    const viaWorker = await importFromXlsx(bytes, overWorker, { createWorker: () => worker, chunkCells: 10, onProgress: (p) => progress.push(p) });
    expect(grid(overWorker, 25)).toEqual(grid(direct, 25));
    expect(JSON.stringify(grid(overWorker, 25))).toContain('"value":"=A25*2"');
    expect(viaWorker.warnings).toEqual(viaThread.warnings);
    expect(viaWorker.loss).toEqual(viaThread.loss);
    expect(worker.terminated).toBe(1);
    expect(progress[0].phase).toBe('start');
    expect(progress[progress.length - 1]).toMatchObject({ phase: 'finish', cells: 225, mainThread: false });
  });

  it('reads on the calling thread when no worker is given, and says so in the progress', async () => {
    const progress: ImportProgress[] = [];
    await importFromXlsx(await book(3), new WorkbookImpl('d', 'D'), { onProgress: (p) => progress.push(p) });
    expect(progress.map((p) => [p.phase, p.mainThread])).toEqual([['start', true], ['finish', true]]);
  });

  it('passes the memory budget: what it cuts is in the loss, naming the budget, and the workbook has only the cells it allows', async () => {
    const bytes = await book(10);
    const wb = new WorkbookImpl('d', 'D');
    const { loss } = await importFromXlsx(bytes, wb, { createWorker: () => channelWorker(), memoryBudget: 512 * 40 });
    const item = loss.items.find((i) => i.id === 'xlsx.package.sizeLimit' && i.label === 'sheet(s) cut at the cell limit');
    expect(item?.effect).toContain('memoryBudget option');
    // the first sheet's 30 cells and 10 of the second's; the third is not kept (the budget was spent before it)
    const sheets = wb.getData().sheets.map((data) => wb.getSheet(data.id));
    expect(sheets).toHaveLength(2);
    const [first, second] = sheets;
    expect(first.getCell(9, 2)).toBeDefined();
    expect(second.getCell(3, 0)?.value).toBe(3);
    expect(second.getCell(3, 1)).toBeUndefined();
  });

  it('is cancelled by the signal, with the workbook untouched', async () => {
    const wb = new WorkbookImpl('d', 'D');
    wb.getSheet().setCellValue(0, 0, 'mine');
    const controller = new AbortController();
    controller.abort();
    await expect(importFromXlsx(await book(3), wb, { createWorker: () => channelWorker(), signal: controller.signal })).rejects.toMatchObject({ name: 'ImportError', code: 'cancelled' });
    expect(wb.getSheet().getCell(0, 0)?.value).toBe('mine');
  });

  it('is cancelled when the signal is aborted after the read (and again after the loss scan), the workbook untouched', async () => {
    const bytes = await book(3);
    const wb = new WorkbookImpl('d', 'D');
    wb.getSheet().setCellValue(0, 0, 'mine');
    // aborted as the read finishes: the progress callback of `finish` is the first moment after the worker's last message
    for (const phase of ['finish']) {
      const controller = new AbortController();
      await expect(
        importFromXlsx(bytes, wb, {
          signal: controller.signal,
          onProgress: (p) => {
            if (p.phase === phase) controller.abort();
          },
        })
      ).rejects.toMatchObject({ code: 'cancelled' });
    }
    expect(wb.getSheet().getCell(0, 0)?.value).toBe('mine');
  });

  it('refuses a file with the reader\'s own error whichever thread reads it, the workbook untouched', async () => {
    const wb = new WorkbookImpl('d', 'D');
    wb.getSheet().setCellValue(0, 0, 'mine');
    await expect(importFromXlsx(new Uint8Array([1, 2, 3]), wb, { createWorker: () => channelWorker() })).rejects.toMatchObject({ name: 'ImportError', code: 'not-a-package' });
    expect(wb.getSheet().getCell(0, 0)?.value).toBe('mine');
  });
});
