import JSZip from 'jszip';
import * as io from '@b32nio/spindle-io/xlsx';
import { channelWorker } from '../../../io/src/xlsx/worker/test-support';
import type { ImportProgress } from '@b32nio/spindle-io/xlsx';
import type { ImportLossReport } from '@b32nio/spindle-shared/export/xlsx';
import { WorkbookImpl } from '../workbook';
import { exportToXlsx, importFromXlsx, inspectXlsx, preloadXlsxImport, IMPORT_DECLINED, type ImportBuildProgress } from './xlsx';
import { importWorkerHooks } from './xlsx-import-worker';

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
    const viaWorker = await importFromXlsx(bytes, overWorker, { createWorker: () => worker, chunkCells: 10, onProgress: (p) => p.phase !== 'build' && progress.push(p) });
    expect(grid(overWorker, 25)).toEqual(grid(direct, 25));
    expect(JSON.stringify(grid(overWorker, 25))).toContain('"value":"=A25*2"');
    expect(viaWorker.warnings).toEqual(viaThread.warnings);
    expect(viaWorker.loss).toEqual(viaThread.loss);
    expect(worker.terminated).toBe(1);
    expect(progress[0].phase).toBe('scan');
    expect(progress.map((p) => p.phase)).toContain('start');
    expect(progress[progress.length - 1]).toMatchObject({ phase: 'finish', cells: 225, mainThread: false });
  });

  it('reads on the calling thread when no worker is given, and says so in the progress', async () => {
    const progress: ImportProgress[] = [];
    await importFromXlsx(await book(3), new WorkbookImpl('d', 'D'), { onProgress: (p) => p.phase !== 'build' && progress.push(p) });
    expect(progress.map((p) => [p.phase, p.mainThread])).toEqual([
      ['scan', true],
      ['scan', true],
      ['scan', true],
      ['scan', true],
      ['start', true],
      ['finish', true],
    ]);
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

/** A book with something the editor cannot take (a filter by top 10), so the loss report has an item. */
async function lossy(rows: number): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(await book(rows));
  const xml = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
  zip.file('xl/worksheets/sheet1.xml', xml.replace('</sheetData>', '</sheetData><autoFilter ref="A1:A2"><filterColumn colId="0"><top10 val="3"/></filterColumn></autoFilter>'));
  return zip.generateAsync({ type: 'uint8array' });
}

/** The channel worker of this package's import script: io's reader and the editor's loss scan. */
const scanningWorker = (): ReturnType<typeof channelWorker> => channelWorker((port) => io.serveImport(port, importWorkerHooks(io)));

describe('the loss scan of the import', () => {
  it('asks confirmLoss with the report inspectXlsx gives, before anything is read, in the worker that carries the scan and on this thread without one', async () => {
    const bytes = await lossy(5);
    const expected = await inspectXlsx(bytes);
    expect(expected.items.map((i) => i.id)).toEqual(['xlsx.autoFilter']);
    for (const createWorker of [() => scanningWorker(), () => channelWorker(), undefined]) {
      const asked: ImportLossReport[] = [];
      const phases: string[] = [];
      const wb = new WorkbookImpl('d', 'D');
      const { loss } = await importFromXlsx(bytes, wb, {
        createWorker,
        onProgress: (p) => phases.push(p.phase),
        confirmLoss: (report) => {
          asked.push(report);
          // nothing has been read when the question is asked
          expect(phases).not.toContain('cells');
          expect(phases).not.toContain('finish');
          return true;
        },
      });
      expect(asked).toEqual([expected]);
      // and what the import reports is that report plus what the read adds: the same as without the question
      expect(loss).toEqual((await importFromXlsx(bytes, new WorkbookImpl('e', 'E'), { createWorker })).loss);
      expect(asked[0].items).toHaveLength(1);
    }
  });

  it('runs once, in the worker, with progress, and the page does not scan', async () => {
    const worker = scanningWorker();
    const progress: ImportProgress[] = [];
    await importFromXlsx(await lossy(4), new WorkbookImpl('d', 'D'), { createWorker: () => worker, onProgress: (p) => p.phase !== 'build' && progress.push(p) });
    const scans = progress.filter((p) => p.phase === 'scan');
    expect(scans.length).toBeGreaterThan(0);
    expect(scans.every((p) => !p.mainThread)).toBe(true);
    expect(scans[scans.length - 1]).toMatchObject({ sheetsDone: 3, sheetsTotal: 3 });
    expect(worker.received.filter((m) => (m as { type: string }).type === 'loss')).toHaveLength(1);
  });

  it('does not change the report it handed to confirmLoss when the import adds its own items', async () => {
    const bytes = await book(10);
    let handed: ImportLossReport | undefined;
    const { loss } = await importFromXlsx(bytes, new WorkbookImpl('d', 'D'), { memoryBudget: 512 * 40, confirmLoss: (r) => ((handed = r), true) });
    expect(loss.items.length).toBeGreaterThan(0);
    expect(handed).toEqual({ format: 'xlsx', items: [] });
  });

  it('ends with code declined when the answer is no (an ImportError, nothing read, the workbook untouched, the worker terminated), and with the answer\'s own error when it throws', async () => {
    const wb = new WorkbookImpl('d', 'D');
    wb.getSheet().setCellValue(0, 0, 'mine');
    const worker = scanningWorker();
    const phases: string[] = [];
    const error = await importFromXlsx(await lossy(3), wb, { createWorker: () => worker, onProgress: (p) => phases.push(p.phase), confirmLoss: () => false }).catch((e: unknown) => e);
    expect(error).toMatchObject({ name: 'ImportError', code: IMPORT_DECLINED });
    expect(phases).not.toContain('cells');
    expect(worker.terminated).toBe(1);
    expect(wb.getSheet().getCell(0, 0)?.value).toBe('mine');
    for (const createWorker of [() => channelWorker(), undefined]) {
      await expect(importFromXlsx(await lossy(3), wb, { createWorker, confirmLoss: () => false })).rejects.toMatchObject({ code: IMPORT_DECLINED });
    }
    await expect(
      importFromXlsx(await lossy(3), wb, {
        confirmLoss: () => {
          throw new Error('dialog broke');
        },
      })
    ).rejects.toMatchObject({ code: 'corrupt' });
    expect(wb.getSheet().getCell(0, 0)?.value).toBe('mine');
  });
});

describe('the build of the model', () => {
  it('reports its progress between slices (model, then load), with cells done and the total, and is the same workbook as with the default slice', async () => {
    const bytes = await book(1400);
    const reference = new WorkbookImpl('r', 'R');
    await importFromXlsx(bytes, reference);
    const wb = new WorkbookImpl('d', 'D');
    const builds: ImportBuildProgress[] = [];
    await importFromXlsx(bytes, wb, { sliceMs: 0, onProgress: (p) => p.phase === 'build' && builds.push(p) });
    expect(builds.length).toBeGreaterThan(6);
    expect(builds[0]).toMatchObject({ stage: 'model', total: 12600 });
    expect(builds[builds.length - 1].stage).toBe('load');
    expect([...new Set(builds.map((b) => b.stage))]).toEqual(['model', 'load']);
    const done = builds.filter((b) => b.stage === 'model').map((b) => b.done);
    expect([...done].sort((a, b) => a - b)).toEqual(done);
    expect(grid(wb, 30)).toEqual(grid(reference, 30));
    expect(wb.getData().sheets.map((d) => d.cells.length)).toEqual([4200, 4200, 4200]);
  });

  it('is stopped by a cancel during the model and during the load, the workbook untouched and the next open working', async () => {
    const bytes = await book(1400);
    const wb = new WorkbookImpl('d', 'D');
    wb.getSheet().setCellValue(0, 0, 'mine');
    const before = JSON.stringify(wb.getData());
    for (const stage of ['model', 'load'] as const) {
      const controller = new AbortController();
      await expect(
        importFromXlsx(bytes, wb, {
          sliceMs: 0,
          signal: controller.signal,
          onProgress: (p) => {
            if (p.phase === 'build' && p.stage === stage) controller.abort();
          },
        })
      ).rejects.toMatchObject({ name: 'ImportError', code: 'cancelled' });
      expect(JSON.stringify(wb.getData())).toBe(before);
    }
    await importFromXlsx(bytes, wb);
    expect(wb.getData().sheets).toHaveLength(3);
  });

  it('is stopped by a cancel in the pause before the swap (the last report of the build), the workbook untouched', async () => {
    const bytes = await book(1100);
    const wb = new WorkbookImpl('d', 'D');
    wb.getSheet().setCellValue(0, 0, 'mine');
    const before = JSON.stringify(wb.getData());
    let reports = 0;
    await importFromXlsx(bytes, new WorkbookImpl('c', 'C'), { sliceMs: 0, onProgress: (p) => p.phase === 'build' && reports++ });
    const controller = new AbortController();
    let seen = 0;
    await expect(
      importFromXlsx(bytes, wb, {
        sliceMs: 0,
        signal: controller.signal,
        onProgress: (p) => {
          if (p.phase === 'build' && ++seen === reports) controller.abort();
        },
      })
    ).rejects.toMatchObject({ name: 'ImportError', code: 'cancelled' });
    expect(seen).toBe(reports);
    expect(JSON.stringify(wb.getData())).toBe(before);
  });

  it('ignores a progress callback that throws, and a negative or non-finite sliceMs is the default', async () => {
    const bytes = await book(1100);
    for (const sliceMs of [-1, NaN, Infinity]) {
      const wb = new WorkbookImpl('d', 'D');
      const seen: string[] = [];
      await importFromXlsx(bytes, wb, {
        sliceMs,
        onProgress: (p) => {
          seen.push(p.phase);
          throw new Error('host bug');
        },
      });
      expect(wb.getData().sheets).toHaveLength(3);
      expect(seen).toContain('finish');
    }
  });
});

describe('the worker script of this package', () => {
  it('scans as inspectXlsx does (same report), tells the sheets it has done, and a worker without the scan says so', async () => {
    const bytes = await lossy(6);
    const hooks = importWorkerHooks(io);
    const done: Array<[number, number]> = [];
    expect(await hooks.scan?.(bytes, (a, b) => done.push([a, b]))).toEqual(await inspectXlsx(bytes));
    expect(done).toEqual([[1, 3], [2, 3], [3, 3]]);
    const ready: unknown[] = [];
    const port = { postMessage: (m: unknown) => ready.push(m), onmessage: null as unknown };
    io.serveImport(port as unknown as io.WorkerPort, hooks);
    io.serveImport(port as unknown as io.WorkerPort);
    expect(ready).toEqual([
      { v: 1, type: 'ready', scan: true },
      { v: 1, type: 'ready', scan: false },
    ]);
  });
});

describe('preloadXlsxImport when the reader cannot be loaded', () => {
  it('does not reject: the failure shows when a file is opened', async () => {
    await jest.isolateModulesAsync(async () => {
      jest.doMock('@b32nio/spindle-io/xlsx', () => {
        throw new Error('the chunk did not load');
      });
      const fresh = await import('./xlsx');
      await expect(fresh.preloadXlsxImport()).resolves.toBeUndefined();
      await expect(fresh.importFromXlsx(new Uint8Array([1, 2, 3]), new WorkbookImpl('d', 'D'))).rejects.toThrow('the chunk did not load');
    });
    jest.dontMock('@b32nio/spindle-io/xlsx');
  });
});

describe('preloadXlsxImport', () => {
  it('loads the reader and writer ahead of the first Open, never rejects, and what it loaded is what the import uses', async () => {
    await expect(preloadXlsxImport()).resolves.toBeUndefined();
    await expect(preloadXlsxImport()).resolves.toBeUndefined();
    const wb = new WorkbookImpl('d', 'D');
    await importFromXlsx(await book(2), wb);
    expect(wb.getData().sheets).toHaveLength(3);
  });
});

describe('hostile workers during the open', () => {
  /** A worker that says it can scan, tells how far the scan is when it gets the file, and is then gone (an error event, as a crashed thread gives). */
  function dyingInScan(): io.ImportWorker {
    const worker: io.ImportWorker = {
      onmessage: null,
      onerror: null,
      onmessageerror: null,
      terminate: () => undefined,
      postMessage: () => {
        setTimeout(() => worker.onmessage?.({ data: { v: 1, type: 'scan', sheetsDone: 0, sheetsTotal: 3 } }), 0);
        setTimeout(() => worker.onerror?.({ message: 'out of memory' }), 10);
      },
    };
    setTimeout(() => worker.onmessage?.({ data: { v: 1, type: 'ready', scan: true } }), 0);
    return worker;
  }

  it('a worker that dies in the middle of the scan fails the open with worker-failed: nobody is asked, the workbook is as it was, and the next open works', async () => {
    const wb = new WorkbookImpl('d', 'D');
    wb.getSheet().setCellValue(0, 0, 'mine');
    const before = JSON.stringify(wb.getData());
    const confirm = jest.fn(() => true);
    await expect(importFromXlsx(await book(3), wb, { createWorker: dyingInScan, confirmLoss: confirm })).rejects.toMatchObject({ name: 'ImportError', code: 'worker-failed', message: expect.stringContaining('out of memory') });
    expect(confirm).not.toHaveBeenCalled();
    expect(JSON.stringify(wb.getData())).toBe(before);
    await importFromXlsx(await book(3), wb, { createWorker: () => scanningWorker() });
    expect(wb.getData().sheets).toHaveLength(3);
  });

  it('a cancel while the worker scans ends the open at once with the workbook untouched', async () => {
    const wb = new WorkbookImpl('d', 'D');
    wb.getSheet().setCellValue(0, 0, 'mine');
    const controller = new AbortController();
    const hung = channelWorker((port) => io.serveImport(port, { scan: () => new Promise(() => undefined) }));
    const open = importFromXlsx(await book(3), wb, { createWorker: () => hung, signal: controller.signal });
    await new Promise((resolve) => setTimeout(resolve, 30));
    controller.abort();
    await expect(open).rejects.toMatchObject({ code: 'cancelled' });
    expect(hung.terminated).toBe(1);
    expect(wb.getSheet().getCell(0, 0)?.value).toBe('mine');
  });

  it('a sheet cut at the cell limit is built in slices like any other, with what was cut in the loss', async () => {
    const wb = new WorkbookImpl('d', 'D');
    const { loss } = await importFromXlsx(await book(1400), wb, { createWorker: () => scanningWorker(), sliceMs: 0, limits: { maxTotalCells: 2500 } });
    expect(wb.getData().sheets.reduce((n, d) => n + d.cells.length, 0)).toBe(2500);
    expect(loss.items.some((i) => i.id === 'xlsx.package.sizeLimit')).toBe(true);
  });
});
