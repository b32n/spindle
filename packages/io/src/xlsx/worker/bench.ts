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

export interface BenchReport {
  mode: 'main' | 'worker';
  file: string;
  bytes: number;
  cells: number;
  sheets: number;
  /** Wall time of the import, ms. */
  ms: number;
  /** The longest the calling thread was kept from its event loop during the import, ms (`LagMeter`). */
  longestTaskMs: number;
  /** Peak resident size of the whole process (the worker thread included), MB, as the OS reports it (`maxRSS`). */
  peakRssMb: number;
}

export interface BenchDeps {
  mode: 'main' | 'worker';
  file: string;
  bytes: Uint8Array;
  /** Runs the import in the mode. */
  run: (bytes: Uint8Array) => Promise<SpreadsheetImportResult>;
  now?: () => number;
  meter?: LagMeter;
  /** Peak resident size in KB (`process.resourceUsage().maxRSS`). */
  maxRssKb: () => number;
}

/** Run one import and report it. */
export async function runBench(deps: BenchDeps): Promise<BenchReport> {
  const now = deps.now ?? (() => performance.now());
  const meter = deps.meter ?? new LagMeter();
  meter.start();
  const started = now();
  const result = await deps.run(deps.bytes);
  const ms = now() - started;
  const longestTaskMs = meter.finish();
  return {
    mode: deps.mode,
    file: deps.file,
    bytes: deps.bytes.length,
    cells: result.sheets.reduce((n, s) => n + s.cells.size, 0),
    sheets: result.sheets.length,
    ms: Math.round(ms),
    longestTaskMs: Math.round(longestTaskMs),
    peakRssMb: Math.round(deps.maxRssKb() / 1024),
  };
}

/** The mode from an argument: `main` or `worker`; anything else is an error to print. */
export function parseMode(arg: string | undefined): 'main' | 'worker' {
  if (arg === 'main' || arg === 'worker') return arg;
  throw new Error('usage: bench-import.mts <file.xlsx> <main|worker> [chunkCells]');
}
