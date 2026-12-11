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
// What is asserted is what holds on every machine and Node version: the whole open stays under a ceiling per cell (letting the cells go as they are taken is what keeps it there), the
// page's heap with a worker is no more than a quarter above the calling thread's, and the longest task is within the launch bar with a worker and seconds without. What is not asserted is that the worker's
// peak is lower than the calling thread's: it is the model's size in both (the cells the editor holds at the end), and which of the two is a little higher depends on when the collector runs, which moves with the
// memory of the machine; the worker's gain is that the zip, the sheet's text, the scan and the reader's cells are never on the page's heap (documentation/import-worker.md).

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
  it('stays under the memory ceiling in both, holds no more than a quarter more on the calling thread with a worker, and never keeps the calling thread from its event loop for more than 200 ms with a worker', async () => {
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
      expect(heap('worker')).toBeLessThanOrEqual(1.25 * heap('main'));
      expect(Math.max(...gap('worker'))).toBeLessThanOrEqual(200);
      // (the same meter sees the calling thread's own blocks: the scan alone is seconds)
      expect(Math.min(...gap('main'))).toBeGreaterThan(1_000);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  }, 900_000);
});
