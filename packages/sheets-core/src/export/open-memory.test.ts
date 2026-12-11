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
//   `peakHeapMb`  the calling thread's own heap (what the page's thread must hold: the zip, the sheet's text, the scan and the reader's cells are the worker's when there is one),
//   `peakRssMb`   the whole process as the OS counts it, the worker thread's heap included,
//   `longestTaskMs`  the longest the calling thread was kept from its event loop (a timer that asks for 1 ms; the worker's messages reach the page one to a task, as in a browser).
// The bounds are tightened from the numbers the box gives (the worker's heap is about 0.73 of the calling thread's, its process about 0.81; the longest task about 60 ms against 5,500), with a margin
// for the collector's timing, which moves a run by a tenth. They are about this size of file: below about 600,000 cells the worker's own heap costs more than the page's saves, so the
// process as a whole is larger with a worker (documentation/import-worker.md says so).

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
  it('holds less on the calling thread and in the process, and never keeps the calling thread from its event loop for more than 150 ms, with a worker', async () => {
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
      expect(heap('worker')).toBeLessThanOrEqual(0.9 * heap('main'));
      expect(rss('worker')).toBeLessThanOrEqual(0.95 * rss('main'));
      expect(Math.max(...gap('worker'))).toBeLessThanOrEqual(150);
      // (the same meter sees the calling thread's own blocks: the scan alone is seconds)
      expect(Math.min(...gap('main'))).toBeGreaterThan(1_000);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  }, 900_000);
});
