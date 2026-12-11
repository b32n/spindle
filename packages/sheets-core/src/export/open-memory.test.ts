import { spawnSync } from 'node:child_process';
import { existsSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { exportXlsx } from '../../../io/src/xlsx/writer';
import { benchModel } from '../../../io/src/xlsx/write/hostile/shapes';
import { describeHeavy, lastJson, MB, withSlot } from '../../../io/src/xlsx/read/hostile/child';
import type { BenchReport } from '../../../io/src/xlsx/worker/bench';

// The memory and the longest task of the editor's open (L10), measured the way the benchmark script measures them (`scripts/xlsx-fidelity/bench-open.mts`, its logic `bench.ts` of io, which jest runs):
// the open of a file of a million cells in a process of its own, on the calling thread and in a worker thread, three of each, and the medians compared. A fresh process each time, because a process's
// peak size is not undone. What is measured:
//   `peakHeapMb`  the calling thread's own heap (what the page's thread must hold),
//   `peakRssMb`   the whole process as the OS counts it, the worker thread's heap included,
//   `longestTaskMs`  the longest the calling thread was kept from its event loop (a timer that asks for 1 ms; the worker's messages reach the page one to a task, as in a browser).
// What is asserted: against what the editor did before the worker was the default (`legacy`: the dialog's pre-check scan, then the import with its own scan, all on the calling thread; `bench-open.mts` runs it with
// `SPINDLE_CORE_DIST` pointing at an older checkout's build, which is how the baseline below was taken), the open with a worker takes LESS of the calling thread's heap (at most 90% of the baseline) and LESS of the whole
// process (at most 80% of the baseline, the worker's own heap included). The baseline is the median of five runs of the same file, one process each, on the commit before the worker became the default (`MASTER_HEAP_MB`, `MASTER_RSS_MB`);
// the factors leave room for the machine's noise (the collector's timing moves the heap by a few percent between runs and with the memory of the box), and they are tightened from the runs, never loosened for a red build.
// Also asserted: the open stays under a ceiling per cell in both modes, and the longest task is within the launch bar with a worker and seconds without.

/** What the editor's open of this file took before the worker was the default (MB, medians of five runs: the calling thread's heap, and the process's peak size). */
const MASTER_HEAP_MB = 747;
const MASTER_RSS_MB = 1_282;
const HEAP_FACTOR = 0.9;
const RSS_FACTOR = 0.8;
/** The most the open of a million cells may take of the whole process (MB): 1.1 KB a cell. */
const CEILING_MB = 1_100;
const ROOT = resolve(__dirname, '../../../..');
const SCRIPT = join(ROOT, 'scripts/xlsx-fidelity/bench-open.mts');
const BUILT = [join(ROOT, 'packages/sheets-core/dist/index.esm.js'), join(ROOT, 'packages/sheets-core/dist/import-worker.js'), join(ROOT, 'packages/io/dist/xlsx/index.esm.js')];

type Run = BenchReport & { baselineRssMb: number; usedWorker: boolean };

function open(file: string, mode: 'main' | 'worker'): Run {
  const child = withSlot(() => spawnSync(process.execPath, ['--max-old-space-size=4000', '--import', 'tsx', SCRIPT, file, mode], { cwd: ROOT, encoding: 'utf8', timeout: 600_000, maxBuffer: 16 * MB }), 1);
  expect({ mode, status: child.status, signal: child.signal, stderr: child.status === 0 ? '' : child.stderr.slice(0, 1_000) }).toEqual({ mode, status: 0, signal: null, stderr: '' });
  return lastJson<Run>(child.stdout);
}

const median = (values: number[]): number => [...values].sort((a, b) => a - b)[Math.floor(values.length / 2)];

describeHeavy('the open of a file of a million cells, on the calling thread and in a worker thread', () => {
  it('takes less of the calling thread\'s heap and of the process than the editor did before the worker, stays under the ceiling in both modes, and never keeps the calling thread from its event loop for more than 200 ms with a worker', async () => {
    expect({ built: BUILT.map((p) => existsSync(p)) }).toEqual({ built: [true, true, true] });
    const dir = mkdtempSync(join(tmpdir(), 'spindle-open-'));
    try {
      const file = join(dir, 'million.xlsx');
      writeFileSync(file, await exportXlsx(benchModel(1_000_000, 20)));
      const runs: Record<'main' | 'worker', Run[]> = { main: [], worker: [] };
      for (let i = 0; i < 3; i++) for (const mode of ['worker', 'main'] as const) runs[mode].push(open(file, mode));
      for (const run of runs.worker) expect({ cells: run.cells, sheets: run.sheets, usedWorker: run.usedWorker }).toEqual({ cells: 1_000_000, sheets: 1, usedWorker: true });
      for (const run of runs.main) expect({ cells: run.cells, sheets: run.sheets, usedWorker: run.usedWorker }).toEqual({ cells: 1_000_000, sheets: 1, usedWorker: false });
      const heap = (mode: 'main' | 'worker'): number => median(runs[mode].map((r) => r.peakHeapMb));
      const rss = (mode: 'main' | 'worker'): number => median(runs[mode].map((r) => r.peakRssMb));
      const gap = (mode: 'main' | 'worker'): number[] => runs[mode].map((r) => r.longestTaskMs);
      console.log(`[open-memory] heap ${heap('worker')} vs ${heap('main')} MB, process ${rss('worker')} vs ${rss('main')} MB, longest task ${gap('worker')} vs ${gap('main')} ms (worker vs calling thread, medians of 3)`);
      expect(rss('worker')).toBeLessThanOrEqual(CEILING_MB);
      expect(rss('main')).toBeLessThanOrEqual(CEILING_MB);
      expect(heap('worker')).toBeLessThanOrEqual(HEAP_FACTOR * MASTER_HEAP_MB);
      expect(rss('worker')).toBeLessThanOrEqual(RSS_FACTOR * MASTER_RSS_MB);
      expect(Math.max(...gap('worker'))).toBeLessThanOrEqual(200);
      // (the same meter sees the calling thread's own blocks: the scan alone is seconds)
      expect(Math.min(...gap('main'))).toBeGreaterThan(1_000);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  }, 900_000);
});
