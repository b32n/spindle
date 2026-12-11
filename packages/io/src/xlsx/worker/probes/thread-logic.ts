import { importXlsx } from '../../reader';
import { importXlsxInWorker, type ImportWorker } from '../client';
import { digestOf } from '../test-support';

// The logic of `thread-probe.ts` (which only reads its arguments, makes the real thread and prints), here so that jest runs and measures it.

export interface ThreadOutcome {
  same: boolean;
  ms: number;
  stallMs: number;
  cells: number;
}

export interface ThreadDeps {
  makeWorker: () => ImportWorker;
  now?: () => number;
  every?: (tick: () => void, ms: number) => ReturnType<typeof setInterval>;
  stop?: (timer: ReturnType<typeof setInterval>) => void;
}

/** Imports `bytes` on the calling thread and through the worker, and says whether the results are the same, how long the worker's took and the longest the calling thread was kept from its event loop meanwhile. */
export async function compareThread(bytes: Uint8Array, chunkCells: number | undefined, deps: ThreadDeps): Promise<ThreadOutcome> {
  const now = deps.now ?? Date.now;
  const direct = digestOf(await importXlsx(bytes));
  let last = now();
  let stallMs = 0;
  const every: (tick: () => void, ms: number) => ReturnType<typeof setInterval> = deps.every ?? setInterval;
  const ticker = every(() => {
    stallMs = Math.max(stallMs, now() - last);
    last = now();
  }, 1);
  const started = now();
  const result = await importXlsxInWorker(bytes, { chunkCells, createWorker: deps.makeWorker });
  const ms = now() - started;
  const stop: (timer: ReturnType<typeof setInterval>) => void = deps.stop ?? clearInterval;
  stop(ticker);
  return { same: digestOf(result) === direct, ms, stallMs, cells: result.sheets.reduce((n, s) => n + s.cells.size, 0) };
}
