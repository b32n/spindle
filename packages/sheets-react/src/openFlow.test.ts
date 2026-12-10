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
    // (nothing to ask: the notice is not taken away between the check and the read)
    expect(told[1]).toEqual({ phase: 'reading', fileName: 'book.xlsx', cells: 0 });
    expect(told.filter((s) => s === undefined)).toHaveLength(1);
    const reading = told.filter((s) => s?.phase === 'reading').map((s) => (s as OpeningState).cells);
    expect(reading[reading.length - 1]).toBe(60);
    expect([...reading].sort((a, b) => a - b)).toEqual(reading);
    expect(told[told.length - 2]).toEqual({ phase: 'building', fileName: 'book.xlsx', cells: 60 });
    expect(told[told.length - 1]).toBeUndefined();
    expect(told.every((s) => s === undefined || describeOpening(s) !== '')).toBe(true);
  });

  it('takes the notice away while the question about what the file loses is asked, and brings the read back after it', async () => {
    const told: Array<OpeningState | undefined> = [];
    const asked: unknown[] = [];
    const { f } = flow(await xlsxFile(2), {
      inspect: async () => ({ format: 'xlsx', items: [{ id: 'x', label: 'x', state: 'lost' }] }) as never,
      confirm: async () => {
        asked.push(told.length);
        return true;
      },
      show: (state) => told.push(state),
    });
    expect(await openFile(f)).toBe('opened');
    expect(told.slice(0, 3)).toEqual([{ phase: 'checking', fileName: 'book.xlsx', cells: 0 }, undefined, { phase: 'reading', fileName: 'book.xlsx', cells: 0 }]);
    expect(asked).toEqual([2]);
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
    const { f, told, opened, workbook } = flow(await xlsxFile(3), { confirm: async () => false, inspect: async () => ({ format: 'xlsx', items: [{ id: 'x', label: 'x', state: 'lost' }] }) as never });
    workbook.getSheet().setCellValue(0, 0, 'mine');
    expect(await openFile(f)).toBe('declined');
    expect(opened).toEqual([]);
    expect(workbook.getSheet().getCell(0, 0)?.value).toBe('mine');
    expect(told[told.length - 1]).toBeUndefined();
  });

  it('takes the notice away when a host declines a file that loses nothing', async () => {
    const { f, told, opened } = flow(await xlsxFile(2), { confirm: async () => false });
    expect(await openFile(f)).toBe('declined');
    expect(opened).toEqual([]);
    expect(told).toEqual([{ phase: 'checking', fileName: 'book.xlsx', cells: 0 }, undefined]);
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
    const { f, controller, told } = flow(await xlsxFile(3), { confirm: asked });
    f.inspect = async (...args) => {
      controller.abort();
      return (await import('./file-io')).inspectWorkbookFile(...args);
    };
    expect(await openFile(f)).toBe('cancelled');
    expect(asked).not.toHaveBeenCalled();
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
    const calls: Array<{ inspect?: unknown; options?: Record<string, unknown> }> = [{}];
    const workbook = { getCollabHandle: () => ({}) } as unknown as WorkbookImpl;
    const result: SheetsFileImportResult = { warnings: ['w'], loss: { format: 'xlsx', items: [] } as never };
    const { f, opened } = flow(await xlsxFile(1), {
      workbook,
      options: { limits: { maxTotalCells: 5 }, memoryBudget: 1024, chunkCells: 7 },
      inspect: async (_file, options) => {
        calls[0].inspect = options;
        return { format: 'xlsx', items: [] } as never;
      },
      load: async (_wb, _file, options) => {
        calls[0].options = options as unknown as Record<string, unknown>;
        options?.onProgress?.({ phase: 'cells', sheetsDone: 0, sheetsTotal: 1, cells: 3, mainThread: false });
        return result;
      },
    });
    expect(await openFile(f)).toBe('opened');
    expect(calls[0].inspect).toEqual({ inRoom: true });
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
});
