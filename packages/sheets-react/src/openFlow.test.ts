import JSZip from 'jszip';
import { WorkbookImpl } from '@b32nio/spindle-sheets-core';
import { channelWorker } from './test-support/channelWorker';
import { exportWorkbookFile, type SheetsFileImportResult } from './file-io';
import { describeOpening, type OpeningState } from './importProgress';
import { isCancelled, openFile, type OpenFlow } from './openFlow';

const asFile = (data: Uint8Array | string, name: string): File => new File([typeof data === 'string' ? data : new Uint8Array(data)], name);

async function xlsxFile(rows: number): Promise<File> {
  const wb = new WorkbookImpl('b', 'Book');
  for (let r = 0; r < rows; r++) {
    wb.getSheet().setCellValue(r, 0, r);
    wb.getSheet().setCellValue(r, 1, `text ${r}`);
  }
  return asFile((await exportWorkbookFile(wb, 'xlsx')).data as Uint8Array, 'book.xlsx');
}

/** A file the editor cannot take everything of (a filter by top 10): its loss report has an item, so the question is asked. */
async function lossyFile(rows: number): Promise<File> {
  const zip = await JSZip.loadAsync(await (await xlsxFile(rows)).arrayBuffer());
  const xml = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
  zip.file('xl/worksheets/sheet1.xml', xml.replace('</sheetData>', '</sheetData><autoFilter ref="A1:A2"><filterColumn colId="0"><top10 val="3"/></filterColumn></autoFilter>'));
  return asFile(await zip.generateAsync({ type: 'uint8array' }), 'lossy.xlsx');
}

/** A flow over `file` that records what the editor is told, in order. */
function flow(file: File, over: Partial<OpenFlow> = {}) {
  const workbook = over.workbook ?? new WorkbookImpl('w', 'W');
  const told: Array<OpeningState | undefined> = [];
  const opened: Array<{ fileName: string; warnings: string[]; loss: unknown }> = [];
  const failures: Error[] = [];
  const controller = new AbortController();
  const f: OpenFlow = {
    file,
    workbook,
    controller,
    confirm: async () => true,
    options: { createWorker: () => channelWorker(), chunkCells: 10 },
    show: (state) => told.push(state),
    opened: (info) => opened.push(info),
    failed: (error) => failures.push(error),
    ...over,
  };
  return { f, told, opened, failures, controller, workbook };
}

describe('openFile', () => {
  it('opens a file in a worker: checking, the question, reading with the cells that came, building, and the workbook is the file\'s', async () => {
    const { f, told, opened, failures, workbook } = flow(await xlsxFile(30));
    expect(await openFile(f)).toBe('opened');
    expect(failures).toEqual([]);
    expect(opened).toHaveLength(1);
    expect(opened[0].fileName).toBe('book.xlsx');
    expect(workbook.getSheet().getCell(29, 1)?.value).toBe('text 29');
    expect(told[0]).toEqual({ phase: 'checking', fileName: 'book.xlsx', cells: 0 });
    // (nothing to ask: the notice is not taken away between the check and the read, it goes from checking to reading)
    const phases = told.map((s) => s?.phase);
    expect(phases.indexOf('reading')).toBeGreaterThan(phases.lastIndexOf('checking'));
    expect(told.filter((s) => s === undefined)).toHaveLength(1);
    const reading = told.filter((s) => s?.phase === 'reading').map((s) => (s as OpeningState).cells);
    expect(reading[reading.length - 1]).toBe(60);
    expect([...reading].sort((a, b) => a - b)).toEqual(reading);
    // (the last report of the build is the one before the swap: it carries the share of the build that is done)
    expect(told[told.length - 2]).toMatchObject({ phase: 'building', fileName: 'book.xlsx', cells: 60 });
    expect(told[told.length - 1]).toBeUndefined();
    expect(told.every((s) => s === undefined || describeOpening(s) !== '')).toBe(true);
  });

  it('takes the notice away while the question about what the file loses is asked, and brings the read back after it', async () => {
    const told: Array<OpeningState | undefined> = [];
    const asked: unknown[] = [];
    const reports: unknown[] = [];
    const { f } = flow(await lossyFile(2), {
      confirm: async (_file, report) => {
        asked.push(told.length);
        reports.push(report);
        return true;
      },
      show: (state) => told.push(state),
    });
    expect(await openFile(f)).toBe('opened');
    const at = asked[0] as number;
    // (the scan told its progress, then the report was asked about with the notice taken away; the read follows it)
    expect(told.slice(0, at - 1).every((s) => s?.phase === 'checking')).toBe(true);
    expect(told[at - 2]).toEqual({ phase: 'checking', fileName: 'lossy.xlsx', cells: 0 });
    expect(told[at - 1]).toBeUndefined();
    expect(told[at]).toEqual({ phase: 'reading', fileName: 'lossy.xlsx', cells: 0 });
    expect(asked).toHaveLength(1);
    expect(reports[0]).toMatchObject({ format: 'xlsx', items: [{ id: 'xlsx.autoFilter' }] });
  });

  it('scans in the worker that carries the scan, once, with the same question asked', async () => {
    const reports: unknown[] = [];
    const { f, told } = flow(await lossyFile(2), { options: { createWorker: () => channelWorker(true) }, confirm: async (_file, report) => (reports.push(report), true) });
    expect(await openFile(f)).toBe('opened');
    expect(reports).toHaveLength(1);
    expect(reports[0]).toMatchObject({ items: [{ id: 'xlsx.autoFilter' }] });
    expect(told.some((s) => s?.phase === 'checking')).toBe(true);
  });

  it('opens a file on the calling thread when no worker is given, with the same workbook', async () => {
    const file = await xlsxFile(12);
    const threaded = flow(file, { options: {} });
    expect(await openFile(threaded.f)).toBe('opened');
    const overWorker = flow(file);
    await openFile(overWorker.f);
    for (let r = 0; r < 12; r++) for (const c of [0, 1]) expect(threaded.workbook.getSheet().getCell(r, c)?.value).toBe(overWorker.workbook.getSheet().getCell(r, c)?.value);
  });

  it('is declined when the person says no to what the file would lose: the workbook is left alone and the notice is taken away', async () => {
    const { f, told, opened, failures, workbook } = flow(await lossyFile(3), { confirm: async () => false });
    workbook.getSheet().setCellValue(0, 0, 'mine');
    expect(await openFile(f)).toBe('declined');
    expect(opened).toEqual([]);
    expect(failures).toEqual([]);
    expect(workbook.getSheet().getCell(0, 0)?.value).toBe('mine');
    expect(told[told.length - 1]).toBeUndefined();
    // (nothing was read: the notice never said so)
    expect(told.some((s) => s?.phase === 'reading' && s.cells > 0)).toBe(false);
  });

  it('takes the notice away when a host declines a file that loses nothing', async () => {
    const { f, told, opened } = flow(await xlsxFile(2), { confirm: async () => false });
    expect(await openFile(f)).toBe('declined');
    expect(opened).toEqual([]);
    expect(told[0]).toEqual({ phase: 'checking', fileName: 'book.xlsx', cells: 0 });
    expect(told[told.length - 1]).toBeUndefined();
    expect(told.some((s) => s?.phase === 'reading')).toBe(false);
  });

  it('is cancelled by the person while the file is read: not an error, the workbook untouched, and the notice says so', async () => {
    const { f, told, opened, failures, controller, workbook } = flow(await xlsxFile(200), {
      show: (state) => {
        told.push(state);
        // the person presses Cancel as the first cells arrive
        if (state?.phase === 'reading' && state.cells > 0) controller.abort();
      },
    });
    workbook.getSheet().setCellValue(0, 0, 'mine');
    expect(await openFile(f)).toBe('cancelled');
    expect(failures).toEqual([]);
    expect(opened).toEqual([]);
    expect(workbook.getSheet().getCell(0, 0)?.value).toBe('mine');
    expect(told[told.length - 1]).toEqual({ phase: 'cancelled', fileName: 'book.xlsx', cells: 0 });
  });

  it('is cancelled by the person while the file is checked, before any question is asked', async () => {
    const asked = jest.fn(async () => true);
    const { f, controller, told } = flow(await xlsxFile(3), {
      confirm: asked,
      show: (state) => {
        told.push(state);
        if (state?.phase === 'checking') controller.abort();
      },
    });
    expect(await openFile(f)).toBe('cancelled');
    expect(asked).not.toHaveBeenCalled();
    expect(told[told.length - 1]?.phase).toBe('cancelled');
  });

  it('is cancelled by the person while the notice is taken away for the question: the question is not asked', async () => {
    const asked = jest.fn(async () => true);
    const { f, controller, told, opened } = flow(await lossyFile(2), {
      confirm: asked,
      show: (state) => {
        told.push(state);
        // (the notice is taken away just before the question: the person presses Cancel on it, or the canvas goes away)
        if (state === undefined) controller.abort();
      },
    });
    expect(await openFile(f)).toBe('cancelled');
    expect(asked).not.toHaveBeenCalled();
    expect(opened).toEqual([]);
    expect(told[told.length - 1]?.phase).toBe('cancelled');
  });

  it('tells the host about a file that cannot be read (the reader\'s own error), clears the notice, and leaves the workbook as it was', async () => {
    const { f, told, failures, opened, workbook } = flow(asFile(new Uint8Array([1, 2, 3, 4]), 'bad.xlsx'));
    workbook.getSheet().setCellValue(0, 0, 'mine');
    expect(await openFile(f)).toBe('failed');
    expect(opened).toEqual([]);
    expect(failures).toHaveLength(1);
    expect(failures[0]).toMatchObject({ name: 'ImportError', code: 'not-a-package' });
    expect(told[told.length - 1]).toBeUndefined();
    expect(workbook.getSheet().getCell(0, 0)?.value).toBe('mine');
  });

  it('turns anything thrown that is not an Error into one for the host', async () => {
    const { f, failures } = flow(await xlsxFile(1), {
      load: async () => {
        throw 'plain text';
      },
    });
    expect(await openFile(f)).toBe('failed');
    expect(failures[0]).toBeInstanceOf(Error);
    expect(failures[0].message).toBe('plain text');
  });

  it('asks the question and imports with inRoom for a shared workbook, and carries what it was given to the importer', async () => {
    const calls: Array<{ confirmed?: unknown; options?: Record<string, unknown> }> = [{}];
    const workbook = { getCollabHandle: () => ({}) } as unknown as WorkbookImpl;
    const result: SheetsFileImportResult = { warnings: ['w'], loss: { format: 'xlsx', items: [] } as never };
    const { f, opened } = flow(await xlsxFile(1), {
      workbook,
      options: { limits: { maxTotalCells: 5 }, memoryBudget: 1024, chunkCells: 7 },
      load: async (_wb, _file, options) => {
        calls[0].options = options as unknown as Record<string, unknown>;
        options?.onProgress?.({ phase: 'cells', sheetsDone: 0, sheetsTotal: 1, cells: 3, mainThread: false });
        options?.onProgress?.({ phase: 'build', stage: 'load', done: 1, total: 4 });
        calls[0].confirmed = await options?.confirmLoss?.({ format: 'xlsx', items: [] });
        return result;
      },
    });
    expect(await openFile(f)).toBe('opened');
    expect(calls[0].confirmed).toBe(true);
    expect(calls[0].options).toMatchObject({ limits: { maxTotalCells: 5 }, memoryBudget: 1024, chunkCells: 7, replaceSharedWorkbook: true });
    expect(calls[0].options?.signal).toBe(f.controller.signal);
    expect(opened[0]).toEqual({ fileName: 'book.xlsx', warnings: ['w'], loss: result.loss });
  });
});

describe('isCancelled', () => {
  it('is an ImportError with the code cancelled, by shape', () => {
    expect(isCancelled(Object.assign(new Error('x'), { name: 'ImportError', code: 'cancelled' }))).toBe(true);
    expect(isCancelled(Object.assign(new Error('x'), { name: 'ImportError', code: 'corrupt' }))).toBe(false);
    expect(isCancelled(Object.assign(new Error('x'), { code: 'cancelled' }))).toBe(false);
    for (const other of [null, undefined, 'cancelled', { name: 'ImportError', code: 'cancelled' }]) expect(isCancelled(other)).toBe(false);
  });

  it('hands the importer the answer it was given, a delimiter included, and a no stays a no', async () => {
    const answers: unknown[] = [];
    const asked = jest.fn(async (_file: File, _report: unknown) => ({ delimiter: ';' as const }));
    const { f } = flow(await xlsxFile(1), {
      confirm: asked,
      load: async (_wb, _file, options) => {
        answers.push(await options?.confirmLoss?.({ format: 'csv', items: [] }));
        return { warnings: [], loss: { format: 'csv', items: [] } };
      },
    });
    expect(await openFile(f)).toBe('opened');
    expect(answers).toEqual([{ delimiter: ';' }]);
  });
});
