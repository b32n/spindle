import type { SpreadsheetImportResult } from '@b32nio/spindle-shared/export/xlsx';

// The logic of `scripts/xlsx-fidelity/bench-import.mts` (the script only reads the arguments, makes the worker and prints): what is measured and how a report is made, here so jest runs it.

/** Measures the longest time the calling thread went without returning to its event loop: a timer that asks for 1 ms and records the largest gap between two of its calls (so a block of the thread shows as a gap at least as long). */
export class LagMeter {
  private last: number;
  private max = 0;
  private timer: ReturnType<typeof setInterval> | undefined;

  constructor(
    private readonly now: () => number = () => performance.now(),
    private readonly every: (tick: () => void, ms: number) => ReturnType<typeof setInterval> = setInterval,
    private readonly stop: (timer: ReturnType<typeof setInterval>) => void = clearInterval
  ) {
    this.last = now();
  }

  start(): void {
    this.last = this.now();
    this.timer = this.every(() => {
      const at = this.now();
      this.max = Math.max(this.max, at - this.last);
      this.last = at;
    }, 1);
  }

  /** The longest gap seen, in milliseconds; also takes the time since the last call, so a block that ends the run is counted. */
  finish(): number {
    if (this.timer !== undefined) this.stop(this.timer);
    this.timer = undefined;
    return Math.max(this.max, this.now() - this.last);
  }
}

/** `main` and `worker`: the open as this checkout does it, on the calling thread or in a worker; `legacy`: the open as it was before the worker became the default (the dialog's pre-check scan, then the import with its own scan and its own copy of the file's bytes, all on the calling thread), the baseline the memory of `worker` is compared with. */
export type BenchMode = 'main' | 'worker' | 'legacy';

export interface BenchReport {
  mode: BenchMode;
  file: string;
  bytes: number;
  cells: number;
  sheets: number;
  /** Wall time of the run, ms. */
  ms: number;
  /** The longest the calling thread was kept from its event loop during the run, ms (`LagMeter`). */
  longestTaskMs: number;
  /** Peak resident size of the whole process (the worker thread included), MB, as the OS reports it (`maxRSS`). */
  peakRssMb: number;
  /** Peak of the calling thread's own heap (`heapUsed` and `external`, which holds the buffers), MB, sampled every few milliseconds while the run goes (a worker thread has a heap of its own, not counted here). */
  peakHeapMb: number;
  /** Only when the run settles the heap (`settle`): the largest heap the calling thread held after a forced collection at the run's checkpoints (what it keeps alive, `heapUsed` and `external`), MB. Unlike `peakHeapMb` it does not depend on when the collector happened to run. */
  peakRetainedMb?: number;
}

/** What a run gave, counted (the reader's result, or whatever the run is: the editor's open gives no cells, so its bench says how many there were). */
export interface BenchCounts {
  cells: number;
  sheets: number;
}

export interface BenchDeps<T = SpreadsheetImportResult> {
  mode: BenchMode;
  file: string;
  bytes: Uint8Array;
  /** Runs the import (or the open) in the mode; `checkpoint` is called at the points where the heap is read settled (a no-op when the run does not settle). */
  run: (bytes: Uint8Array, checkpoint: () => void) => Promise<T>;
  /** The cells and sheets of what `run` gave; by default `run` gave the reader's result. */
  count?: (result: T) => BenchCounts;
  now?: () => number;
  meter?: LagMeter;
  /** Peak resident size in KB (`process.resourceUsage().maxRSS`). */
  maxRssKb: () => number;
  /** The calling thread's heap now, in bytes (default `heapUsed` and `external` of `process.memoryUsage()`). */
  heapBytes?: () => number;
  /** Forces a collection (`global.gc`, which needs `--expose-gc`); given, the run reads the heap after one at each checkpoint and at the end and reports the largest as `peakRetainedMb`. */
  settle?: () => void;
  /** How often the heap is sampled, ms (default 5), and the timers that do it (default `setInterval`, `clearInterval`). */
  heapEveryMs?: number;
  every?: (tick: () => void, ms: number) => ReturnType<typeof setInterval>;
  stop?: (timer: ReturnType<typeof setInterval>) => void;
}

const readersCount = (result: SpreadsheetImportResult): BenchCounts => ({ cells: result.sheets.reduce((n, s) => n + s.cells.size, 0), sheets: result.sheets.length });
const processHeap = (): number => {
  const usage = process.memoryUsage();
  return usage.heapUsed + usage.external;
};

/** Run one import (or open) and report it. */
export async function runBench<T = SpreadsheetImportResult>(deps: BenchDeps<T>): Promise<BenchReport> {
  const now = deps.now ?? (() => performance.now());
  const meter = deps.meter ?? new LagMeter();
  const heapBytes = deps.heapBytes ?? processHeap;
  let peakHeap = heapBytes();
  const sample = (): void => {
    peakHeap = Math.max(peakHeap, heapBytes());
  };
  let retained: number | undefined;
  const checkpoint = (): void => {
    if (deps.settle === undefined) return;
    deps.settle();
    retained = Math.max(retained ?? 0, heapBytes());
  };
  checkpoint();
  const every: (tick: () => void, ms: number) => ReturnType<typeof setInterval> = deps.every ?? setInterval;
  const timer = every(sample, deps.heapEveryMs ?? 5);
  meter.start();
  const started = now();
  const result = await deps.run(deps.bytes, checkpoint);
  const ms = now() - started;
  const longestTaskMs = meter.finish();
  const stop: (timer: ReturnType<typeof setInterval>) => void = deps.stop ?? clearInterval;
  stop(timer);
  sample();
  checkpoint();
  const { cells, sheets } = (deps.count ?? (readersCount as unknown as (r: T) => BenchCounts))(result);
  return {
    mode: deps.mode,
    file: deps.file,
    bytes: deps.bytes.length,
    cells,
    sheets,
    ms: Math.round(ms),
    longestTaskMs: Math.round(longestTaskMs),
    peakRssMb: Math.round(deps.maxRssKb() / 1024),
    peakHeapMb: Math.round(peakHeap / 1048576),
    ...(retained === undefined ? {} : { peakRetainedMb: Math.round(retained / 1048576) }),
  };
}

/** The mode from an argument, one of `modes` (default `main` and `worker`); anything else is an error to print. */
export function parseMode(arg: string | undefined, modes: readonly BenchMode[] = ['main', 'worker']): BenchMode {
  const found = modes.find((mode) => mode === arg);
  if (found !== undefined) return found;
  throw new Error(`usage: <file.xlsx> <${modes.join('|')}> [chunkCells]`);
}
