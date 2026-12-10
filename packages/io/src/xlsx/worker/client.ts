import type { SpreadsheetImportResult } from '@b32nio/spindle-shared/export/xlsx';
import { ImportError, toImportError, type ImportErrorCode } from '../../common/import-error';
import { resolveLimits } from '../../common/safe-zip';
import { importXlsx, withMemoryBudget, type ImportXlsxOptions } from '../reader';
import { ResultAssembler } from './assemble';
import { PROTOCOL_VERSION, isTagged, resolveChunkCells, type ImportRequest, type WorkerMessage } from './protocol';

/** A handler whose event parameter is compared both ways, so a web `Worker`'s `(ev: MessageEvent) => any` is one (a plain function type would not take it). */
type Handler<E> = { bivarianceHack(event: E): void }['bivarianceHack'];

/** The part of a `Worker` (the browser's, or an adapter over another kind) the import uses. A web `Worker` satisfies it as it is. */
export interface ImportWorker {
  postMessage(message: unknown): void;
  terminate(): void;
  onmessage: Handler<{ data: unknown }> | null;
  onerror: Handler<{ message?: string }> | null;
  onmessageerror: Handler<unknown> | null;
}

/** What an import has done so far (`onProgress`). */
export interface ImportProgress {
  /** `start` (the file is handed over), `cells` (a chunk of cells has arrived), `finish` (the result is whole). */
  phase: 'start' | 'cells' | 'finish';
  /** Worksheets whose cells have all arrived (the one that is arriving is not counted). */
  sheetsDone: number;
  /** The most worksheets that will be read, once the worker knows it (after the zip is open); an upper bound. */
  sheetsTotal: number | undefined;
  /** Cells received over all sheets. */
  cells: number;
  /** `true` when the import runs on the calling thread (no worker was supplied, or it could not start). */
  mainThread: boolean;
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
  /** Cells in a chunk (a whole number from 1 to 1,000,000; default 20,000). */
  chunkCells?: number;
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
  const { createWorker, onProgress, signal, chunkCells, startTimeoutMs, stallTimeoutMs, ...reader } = options;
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
    if (worker !== undefined) {
      const outcome = await viaWorker(worker, bytes, { reader, chunkCells, startTimeoutMs, stallTimeoutMs, signal, report: (p) => report(p, false) });
      if (outcome !== 'unavailable') return outcome;
    }
    return await onThisThread(bytes, reader, signal, (p) => report(p, true));
  } catch (e) {
    throw toImportError(e);
  }
}

async function onThisThread(bytes: Uint8Array, reader: ImportXlsxOptions, signal: AbortSignal | undefined, report: (p: Omit<ImportProgress, 'mainThread'>) => void): Promise<SpreadsheetImportResult> {
  report({ phase: 'start', sheetsDone: 0, sheetsTotal: undefined, cells: 0 });
  const result = await importXlsx(bytes, reader);
  if (signal?.aborted) throw cancelled();
  report({ phase: 'finish', sheetsDone: result.sheets.length, sheetsTotal: result.sheets.length, cells: result.sheets.reduce((n, sheet) => n + sheet.cells.size, 0) });
  return result;
}

interface ViaWorker {
  reader: ImportXlsxOptions;
  chunkCells: number | undefined;
  startTimeoutMs: number | undefined;
  stallTimeoutMs: number | undefined;
  signal: AbortSignal | undefined;
  report: (progress: Omit<ImportProgress, 'mainThread'>) => void;
}

/** Run the import in `worker`. `'unavailable'` when it never started (an error or silence before its `ready`); every other failure is thrown. The worker is terminated before this settles. */
function viaWorker(worker: ImportWorker, bytes: Uint8Array, o: ViaWorker): Promise<SpreadsheetImportResult | 'unavailable'> {
  return new Promise((resolve, reject) => {
    const assembler = new ResultAssembler(resolveLimits(withMemoryBudget(o.reader).limits).maxTotalCells);
    const startMs = duration(o.startTimeoutMs, DEFAULT_START_TIMEOUT_MS);
    const stallMs = duration(o.stallTimeoutMs, DEFAULT_STALL_TIMEOUT_MS);
    let started = false;
    let timer: ReturnType<typeof setTimeout> | undefined;

    // (the handlers, the timer and the abort listener are all taken away here, so nothing can settle a second time)
    const settle = (end: () => void): void => {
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
      timer = setTimeout(() => {
        if (!started) settle(() => resolve('unavailable'));
        else fail(new ImportError('worker-failed', `The import worker did not answer for ${Math.round(stallMs / 1000)} seconds, so the import was stopped. The file may be fine: try again, or open it without the worker.`));
      }, started ? stallMs : startMs);
    };
    const onAbort = (): void => fail(cancelled());

    const handle = (data: unknown): void => {
      if (!isTagged(data)) throw new ImportError('worker-failed', 'The import worker sent something that is not a message of the protocol.');
      const message = data as WorkerMessage;
      switch (message.type) {
        case 'ready':
          started = true;
          return;
        case 'begin':
          assembler.begin(message);
          return;
        case 'strings':
          assembler.addStrings(message);
          return;
        case 'cells':
          assembler.cellsChunk(message);
          o.report({ phase: 'cells', sheetsDone: assembler.sheetsDone, sheetsTotal: assembler.total, cells: assembler.cellsReceived });
          return;
        case 'sheet':
          assembler.sheet(message);
          return;
        case 'done': {
          const result = assembler.done(message);
          o.report({ phase: 'finish', sheetsDone: assembler.sheetsDone, sheetsTotal: assembler.sheetsDone, cells: assembler.cellsReceived });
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
      // a message that is not a ready is also proof the script runs (a worker that skips it is not unavailable)
      started = true;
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
    try {
      // a view of a larger buffer is copied alone (a clone of a view carries its whole buffer; `slice` of a Node `Buffer` is a view of its pool, a `Uint8Array` copy is not)
      const own = bytes.byteOffset === 0 && bytes.byteLength === bytes.buffer.byteLength ? bytes : new Uint8Array(bytes);
      const request: ImportRequest = {
        v: PROTOCOL_VERSION,
        type: 'import',
        bytes: own,
        options: { limits: o.reader.limits, memoryBudget: o.reader.memoryBudget, chunkCells: resolveChunkCells(o.chunkCells) },
      };
      o.report({ phase: 'start', sheetsDone: 0, sheetsTotal: undefined, cells: 0 });
      worker.postMessage(request);
    } catch {
      // the request could not be sent (a clone that fails, a worker already gone): as if it had never started
      settle(() => resolve('unavailable'));
    }
  });
}
