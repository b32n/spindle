import type { ImportLossReport } from '@b32nio/spindle-shared';
import type { SpreadsheetImportResult } from '@b32nio/spindle-shared/export/xlsx';
import { ImportError, toImportError, type ImportErrorCode } from '../../common/import-error';
import { resolveLimits } from '../../common/safe-zip';
import { importXlsx, withMemoryBudget, type ImportXlsxOptions } from '../reader';
import { ResultAssembler, type CellBuilder } from './assemble';
import { PROTOCOL_VERSION, SLIM_OMITTED, isCount, isLossReport, isTagged, resolveChunkCells, resolveCredit, type AckMessage, type GoMessage, type ImportRequest, type WorkerMessage } from './protocol';

/** A handler whose event parameter is compared both ways, so a web `Worker`'s `(ev: MessageEvent) => any` is one (a plain function type would not take it). */
type Handler<E> = { bivarianceHack(event: E): void }['bivarianceHack'];

/** The part of a `Worker` (the browser's, or an adapter over another kind) the import uses. A web `Worker` satisfies it as it is. */
export interface ImportWorker {
  /** `transfer`: the buffers the message hands over (a web `Worker`'s own second parameter); an adapter that cannot move them clones the message. */
  postMessage(message: unknown, transfer?: Transferable[]): void;
  terminate(): void;
  onmessage: Handler<{ data: unknown }> | null;
  onerror: Handler<{ message?: string }> | null;
  onmessageerror: Handler<unknown> | null;
}

/** What an import has done so far (`onProgress`). */
export interface ImportProgress {
  /** `start` (the read begins), `scan` (the loss scan: `sheetsDone` of `sheetsTotal` sheets scanned, once it knows), `cells` (a chunk of cells has arrived), `finish` (the result is whole). */
  phase: 'start' | 'scan' | 'cells' | 'finish';
  /** Worksheets whose cells have all arrived (the one that is arriving is not counted). */
  sheetsDone: number;
  /** The most worksheets that will be read, once the worker knows it (after the zip is open); an upper bound. */
  sheetsTotal: number | undefined;
  /** Cells received over all sheets. */
  cells: number;
  /** `true` when the calling thread does this work: it reads (no worker was supplied, or it could not start), or, for a `scan` event, it scans (the worker has no scan: `ImportScan.local`). */
  mainThread: boolean;
}

/**
 * The loss scan the import runs before it reads (`scan` option): what importing the file would lose, asked of the person before anything is read. A worker script that carries the
 * host's formula engine (`ready.scan`) runs it beside the read, off the calling thread; otherwise `local` does it on the calling thread (and so does the read when there is no worker), once.
 */
export interface ImportScan {
  /** The scan on the calling thread, for a worker that cannot run it and for a read on the calling thread. `progress` is told the sheets done of the sheets in all. Never throws. */
  local(bytes: Uint8Array, progress: (sheetsDone: number, sheetsTotal: number) => void): Promise<ImportLossReport>;
  /** Told what the scan found before anything is read; `false` ends the import (a `cancelled` `ImportError`, nothing read). While it waits the worker is held and the stall timer does not run. Absent: the import goes on. */
  confirm?(report: ImportLossReport): boolean | Promise<boolean>;
}

export interface ImportInWorkerOptions extends ImportXlsxOptions {
  /**
   * Makes the worker (`() => new Worker(new URL('@b32nio/spindle-io/xlsx/import-worker', import.meta.url), { type: 'module' })` with a bundler;
   * see `documentation/import-worker.md`). Absent, or it throws, or the worker does not start (its script fails to load, or says nothing within
   * `startTimeoutMs`): the file is read on the calling thread, with the same result. The worker is terminated when the import ends, however it ends.
   */
  createWorker?: () => ImportWorker;
  /** Called as the import advances; a throw from it is ignored. */
  onProgress?: (progress: ImportProgress) => void;
  /** Aborting it ends the import at once (`ImportError` `cancelled`, the worker terminated); on the calling thread it is checked when the read is over. */
  signal?: AbortSignal;
  /** Cells in a chunk (a whole number from 1 to 1,000,000; default 2,000). */
  chunkCells?: number;
  /** The loss scan to run before the read (see `ImportScan`). Absent: no scan. */
  scan?: ImportScan;
  /**
   * The caller gives up `bytes`: they are moved to the worker, not cloned, so the file is held once. Moving detaches the buffer (its `byteLength` becomes 0), so it is done only when
   * all of this holds: the option is `true`, `bytes` is a view of a whole `ArrayBuffer` (offset 0, the buffer's whole length: a view of a larger buffer, such as a Node `Buffer`
   * from the pool, is copied alone, and the caller's buffer is left as it is), the buffer is not shared (a resizable one moves like any other), and nothing on the calling thread needs the bytes again (the
   * worker has said it is ready, so the read cannot fall back to this thread, and a worker that cannot scan has been answered by `scan.local` first). In every other case a copy is sent. Default `false`.
   */
  transferBytes?: boolean;
  /**
   * Leave the style tables, the shared strings and the theme (`styles`, `sharedStrings`, `theme`) out of the result: for a host that reads the sheets and the workbook's facts only, as the editor does,
   * so a file with a million shared strings does not copy them across and hold them. The sheets, the workbook, the warnings and the loss are the same as without it. Default `false`.
   */
  slim?: boolean;
  /**
   * Builds the cells of a sheet as they arrive instead of holding them (the editor's open builds its model so): asked for a sheet's builder when the sheet's first chunk comes, for a sheet the worker
   * has said is plain (no merge, filter or array formula: nothing said about its cells after the last one drops a cell or changes what the model makes of the sheet). It returns `undefined` for a sheet
   * it does not build; that sheet is held as chunks, as is every sheet when the option is absent or the worker could not start (the read is then on the calling thread and its cells are the result's).
   * The sheets of the result have an empty `cells` for the ones built.
   */
  cells?: (index: number) => CellBuilder | undefined;
  /** Cell chunks the worker may have in flight before the page has taken them (1 to 1,024; default 4): the page's queue holds a few chunks, not the whole result. */
  credit?: number;
  /** How long the worker may take to start before the import falls back to the calling thread (default 10 s). */
  startTimeoutMs?: number;
  /** How long a started worker may say nothing before the import fails (`worker-failed`; default 60 s). Every message starts it again. */
  stallTimeoutMs?: number;
}

export const DEFAULT_START_TIMEOUT_MS = 10_000;
export const DEFAULT_STALL_TIMEOUT_MS = 60_000;

const CODES: ReadonlySet<string> = new Set<ImportErrorCode>(['encrypted', 'legacy-binary', 'not-a-package', 'size-limit', 'corrupt', 'cancelled', 'worker-failed']);

const cancelled = (): ImportError => new ImportError('cancelled', 'The import was cancelled.');
const duration = (value: number | undefined, fallback: number): number => (typeof value === 'number' && Number.isFinite(value) && value > 0 ? value : fallback);

/**
 * `importXlsx` in a worker (S20): the same reader, limits and result, with the parsing off the calling thread and the result delivered in
 * chunks (`protocol.ts`), so the page keeps painting and answering while a large file is read. Never throws anything but an `ImportError`: the
 * reader's own codes, `cancelled` (the `signal`), and `worker-failed` (the worker died, stalled, or broke the protocol).
 *
 * What it does not move: whatever the caller does with the result (the editor's own model is built on the calling thread).
 */
export async function importXlsxInWorker(bytes: Uint8Array, options: ImportInWorkerOptions = {}): Promise<SpreadsheetImportResult> {
  const { createWorker, onProgress, signal, chunkCells, startTimeoutMs, stallTimeoutMs, scan, transferBytes, credit, slim, cells, ...reader } = options;
  const report = (progress: Omit<ImportProgress, 'mainThread'>, mainThread: boolean): void => {
    try {
      onProgress?.({ ...progress, mainThread });
    } catch {
      // a host's callback is not the import's business
    }
  };
  try {
    if (signal?.aborted) throw cancelled();
    let worker: ImportWorker | undefined;
    try {
      worker = createWorker?.();
    } catch {
      worker = undefined;
    }
    const state: ScanState = { report: undefined };
    if (worker !== undefined) {
      const outcome = await viaWorker(worker, bytes, {
        reader,
        chunkCells,
        startTimeoutMs,
        stallTimeoutMs,
        signal,
        scan,
        state,
        transferBytes: transferBytes === true,
        credit,
        slim: slim === true,
        cells,
        report,
      });
      if (outcome !== 'unavailable') return outcome;
    }
    return await onThisThread(bytes, reader, signal, scan, state, slim === true, (p) => report(p, true));
  } catch (e) {
    throw toImportError(e);
  }
}

/** Whether the scan has been done (and what it found), shared by the worker's attempt and the read on this thread that follows it, so it is never done twice. */
interface ScanState {
  report: ImportLossReport | undefined;
}

type Report = (progress: Omit<ImportProgress, 'mainThread'>) => void;

/** The scan on this thread, then the question; throws `cancelled` when the answer is no or the signal fired. No-op when it was done already or there is no scan. */
async function scanHere(bytes: Uint8Array, scan: ImportScan | undefined, state: ScanState, signal: AbortSignal | undefined, report: Report): Promise<void> {
  if (scan === undefined || state.report !== undefined) return;
  report({ phase: 'scan', sheetsDone: 0, sheetsTotal: undefined, cells: 0 });
  const found = await scan.local(bytes, (sheetsDone, sheetsTotal) => report({ phase: 'scan', sheetsDone, sheetsTotal, cells: 0 }));
  state.report = found;
  if (signal?.aborted || (await scan.confirm?.(found)) === false) throw cancelled();
}

async function onThisThread(
  bytes: Uint8Array,
  reader: ImportXlsxOptions,
  signal: AbortSignal | undefined,
  scan: ImportScan | undefined,
  state: ScanState,
  slim: boolean,
  report: Report
): Promise<SpreadsheetImportResult> {
  await scanHere(bytes, scan, state, signal, report);
  report({ phase: 'start', sheetsDone: 0, sheetsTotal: undefined, cells: 0 });
  const result = await importXlsx(bytes, reader);
  if (slim) for (const key of SLIM_OMITTED) delete result[key];
  if (signal?.aborted) throw cancelled();
  report({
    phase: 'finish',
    sheetsDone: result.sheets.length,
    sheetsTotal: result.sheets.length,
    cells: result.sheets.reduce((n, sheet) => n + sheet.cells.size, 0),
  });
  return result;
}

interface ViaWorker {
  reader: ImportXlsxOptions;
  chunkCells: number | undefined;
  startTimeoutMs: number | undefined;
  stallTimeoutMs: number | undefined;
  signal: AbortSignal | undefined;
  scan: ImportScan | undefined;
  state: ScanState;
  transferBytes: boolean;
  credit: number | undefined;
  slim: boolean;
  cells: ((index: number) => CellBuilder | undefined) | undefined;
  report: (progress: Omit<ImportProgress, 'mainThread'>, mainThread: boolean) => void;
}

/** Whether `buffer` can be moved to a worker: an `ArrayBuffer` of any realm (a shared one is shared, not moved). */
const isMovable = (buffer: ArrayBufferLike): buffer is ArrayBuffer => Object.prototype.toString.call(buffer) === '[object ArrayBuffer]';

/** Run the import in `worker`. `'unavailable'` when it never started (an error or silence before its `ready`); every other failure is thrown. The worker is terminated before this settles. */
function viaWorker(worker: ImportWorker, bytes: Uint8Array, o: ViaWorker): Promise<SpreadsheetImportResult | 'unavailable'> {
  return new Promise((resolve, reject) => {
    const assembler = new ResultAssembler(resolveLimits(withMemoryBudget(o.reader).limits).maxTotalCells, resolveChunkCells(o.chunkCells), o.cells);
    const startMs = duration(o.startTimeoutMs, DEFAULT_START_TIMEOUT_MS);
    const stallMs = duration(o.stallTimeoutMs, DEFAULT_STALL_TIMEOUT_MS);
    let started = false;
    let sent = false;
    let over = false;
    /** The page, not the worker, is being waited for (the scan on this thread, the person's answer): no timer runs. */
    let waiting = false;
    /** The worker runs the scan (so the report and the progress are its to send). */
    let scanning = false;
    let chunks = 0;
    let timer: ReturnType<typeof setTimeout> | undefined;

    // (the handlers, the timer and the abort listener are all taken away here, so nothing can settle a second time)
    const settle = (end: () => void): void => {
      if (over) return;
      over = true;
      clearTimeout(timer);
      o.signal?.removeEventListener('abort', onAbort);
      worker.onmessage = null;
      worker.onerror = null;
      worker.onmessageerror = null;
      try {
        worker.terminate();
      } catch {
        // a worker that is gone already cannot be stopped again
      }
      end();
    };
    const fail = (error: ImportError): void => settle(() => reject(error));
    const arm = (): void => {
      clearTimeout(timer);
      if (waiting) return;
      timer = setTimeout(
        () => {
          if (!started) settle(() => resolve('unavailable'));
          else
            fail(
              new ImportError(
                'worker-failed',
                `The import worker did not answer for ${Math.round(stallMs / 1000)} seconds, so the import was stopped. The file may be fine: try again, or open it without the worker.`
              )
            );
        },
        started ? stallMs : startMs
      );
    };
    const onAbort = (): void => fail(cancelled());
    const wait = (): void => {
      waiting = true;
      clearTimeout(timer);
    };
    const resume = (): void => {
      waiting = false;
      arm();
    };

    /** The worker has said it is ready: ask the scan of this thread when the worker cannot, then send the file. */
    const begin = async (canScan: boolean): Promise<void> => {
      const asked = o.scan !== undefined && o.state.report === undefined;
      if (asked && !canScan) {
        wait();
        await scanHere(bytes, o.scan, o.state, o.signal, (p) => o.report(p, true));
        if (over) return;
        resume();
      }
      scanning = asked && canScan;
      // a view of a larger buffer is copied alone (a clone of a view carries its whole buffer; `slice` of a Node `Buffer` is a view of its pool, a `Uint8Array` copy is not); the copy is the worker's to keep
      const whole = bytes.byteOffset === 0 && bytes.byteLength === bytes.buffer.byteLength;
      const own = whole ? bytes : new Uint8Array(bytes);
      const move = isMovable(own.buffer) && (!whole || o.transferBytes);
      const request: ImportRequest = {
        v: PROTOCOL_VERSION,
        type: 'import',
        bytes: own,
        options: {
          limits: o.reader.limits,
          memoryBudget: o.reader.memoryBudget,
          chunkCells: resolveChunkCells(o.chunkCells),
          credit: resolveCredit(o.credit),
          ...(o.slim ? { slim: true } : {}),
          ...(o.cells !== undefined ? { direct: true } : {}),
          ...(scanning ? { scan: true, hold: o.scan?.confirm !== undefined } : {}),
        },
      };
      // (`start` is where the read begins: when the worker scans first, the person is still being asked what the file loses)
      o.report(scanning ? { phase: 'scan', sheetsDone: 0, sheetsTotal: undefined, cells: 0 } : { phase: 'start', sheetsDone: 0, sheetsTotal: undefined, cells: 0 }, false);
      try {
        worker.postMessage(request, move ? [own.buffer] : undefined);
        sent = true;
      } catch {
        // the request could not be sent (a clone that fails, a worker already gone): as if it had never started
        settle(() => resolve('unavailable'));
      }
    };

    const handle = (data: unknown): void => {
      if (!isTagged(data)) throw new ImportError('worker-failed', 'The import worker sent something that is not a message of the protocol.');
      const message = data as WorkerMessage;
      if (message.type === 'ready') {
        if (sent || started) throw new ImportError('worker-failed', 'The import worker said it was ready twice.');
        started = true;
        arm();
        void begin(message.scan === true).catch((e: unknown) => fail(toImportError(e)));
        return;
      }
      if (!sent) throw new ImportError('worker-failed', 'The import worker spoke before it was sent a file.');
      switch (message.type) {
        case 'scan':
          if (!scanning || !isCount(message.sheetsDone) || !isCount(message.sheetsTotal))
            throw new ImportError('worker-failed', 'The import worker sent progress of a scan nobody asked for.');
          o.report({
            phase: 'scan',
            sheetsDone: message.sheetsDone,
            sheetsTotal: message.sheetsTotal,
            cells: 0,
          }, false);
          return;
        case 'loss': {
          if (!scanning || o.state.report !== undefined || !isLossReport(message.report)) throw new ImportError('worker-failed', 'The import worker sent a loss report that is not one.');
          o.state.report = message.report;
          if (o.scan?.confirm === undefined) {
            o.report({ phase: 'start', sheetsDone: 0, sheetsTotal: undefined, cells: 0 }, false);
            return;
          }
          // the worker holds for the answer (the person may take as long as they like)
          wait();
          const confirm = o.scan.confirm.bind(o.scan);
          void Promise.resolve()
            .then(() => confirm(message.report))
            .then(
              (go) => {
                if (over) return;
                if (!go) return fail(cancelled());
                try {
                  worker.postMessage({ v: PROTOCOL_VERSION, type: 'go' } satisfies GoMessage);
                } catch (e) {
                  // (no timer runs while the person is asked, so a worker that cannot be answered would hold the import for good)
                  return fail(new ImportError('worker-failed', `The import worker could not be answered: ${String(e)}`));
                }
                o.report({ phase: 'start', sheetsDone: 0, sheetsTotal: undefined, cells: 0 }, false);
                resume();
              },
              (e: unknown) => fail(toImportError(e))
            );
          return;
        }
        case 'begin':
          assembler.begin(message);
          return;
        case 'strings':
          assembler.addStrings(message);
          return;
        case 'plan':
          assembler.plan(message);
          return;
        case 'cells':
        case 'columns':
          if (message.type === 'columns') assembler.columnsChunk(message);
          else assembler.cellsChunk(message);
          o.report({
            phase: 'cells',
            sheetsDone: assembler.sheetsDone,
            sheetsTotal: assembler.total,
            cells: assembler.cellsReceived,
          }, false);
          // (the page has the chunk: the worker may send another)
          worker.postMessage({
            v: PROTOCOL_VERSION,
            type: 'ack',
            chunks: ++chunks,
          } satisfies AckMessage);
          return;
        case 'patch':
          assembler.patch(message);
          // (a patch is taken as a chunk is: the worker may send another)
          worker.postMessage({ v: PROTOCOL_VERSION, type: 'ack', chunks: ++chunks } satisfies AckMessage);
          return;
        case 'sheet':
          assembler.sheet(message);
          return;
        case 'done': {
          const result = assembler.done(message);
          o.report({
            phase: 'finish',
            sheetsDone: assembler.sheetsDone,
            sheetsTotal: assembler.sheetsDone,
            cells: assembler.cellsReceived,
          }, false);
          settle(() => resolve(result));
          return;
        }
        case 'error':
          fail(new ImportError(CODES.has(message.code) ? message.code : 'corrupt', typeof message.message === 'string' ? message.message : 'The file could not be read.'));
          return;
        default:
          throw new ImportError('worker-failed', 'The import worker sent a message of a type the protocol does not have.');
      }
    };

    worker.onmessage = (event) => {
      arm();
      try {
        handle(event.data);
      } catch (e) {
        fail(e instanceof ImportError ? e : new ImportError('worker-failed', 'The import worker sent something unexpected.'));
      }
    };
    worker.onerror = (event) => {
      if (!started) settle(() => resolve('unavailable'));
      else fail(new ImportError('worker-failed', `The import worker failed${typeof event?.message === 'string' && event.message !== '' ? `: ${event.message.slice(0, 200)}` : ''}.`));
    };
    worker.onmessageerror = () => fail(new ImportError('worker-failed', 'The import worker sent a message that could not be read.'));
    o.signal?.addEventListener('abort', onAbort);

    arm();
  });
}
