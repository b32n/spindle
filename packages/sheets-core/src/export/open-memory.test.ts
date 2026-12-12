import { spawnSync } from 'node:child_process';
import { existsSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { exportXlsx } from '../../../io/src/xlsx/writer';
import { benchModel } from '../../../io/src/xlsx/write/hostile/shapes';
import { describeHeavy, HEAVY, lastJson, skippedOnCi, MB, withSlot } from '../../../io/src/xlsx/read/hostile/child';
import type { BenchReport } from '../../../io/src/xlsx/worker/bench';

// The memory and the longest task of the editor's open (L10), measured the way the benchmark script measures them (`scripts/xlsx-fidelity/bench-open.mts`, its logic `bench.ts` of io, which jest runs):
// the open of a file of a million cells in a process of its own (a fresh one each time, because a process's peak size is not undone). The baseline is what the editor did before the worker became the default, kept in the
// benchmark as the mode `legacy` (the dialog's pre-check scan, then the import with its own scan, each on its own copy of the bytes, all on the calling thread), measured in THIS run on THIS machine, alternated
// with the worker's open, five of each: no number from another machine or another day is in this file.
// The memory is read in children that run with `--expose-gc`, which force a collection before every reading (at the start, at the first event of each phase of the open, at each quarter million cells of the read and
// each quarter of the build, at the moment the model is whole and the data it was made from is not yet let go, and at the end): the heap the calling thread kept alive after a collection (`peakRetainedMb`, `heapUsed` and
// `external`, the buffers included: the largest of those readings). The legacy open holds the file's cells and the built data until the model is made, so at that moment it holds both with the model; the worker's open
// has taken the cells into the model as they came and holds the model. The reading does not depend on when the collector ran, so it is the same in every run of a mode and on every Node version, and it is what is asserted.
// The heap sampled while the open goes (`peakHeapMb`) moves with the collector, so it is printed and not asserted. On the medians of the five of each:
//   what the calling thread holds at its peak with the worker is at most `HEAP_FACTOR` of the legacy open's,
//   the whole process's peak (page and worker thread, as the OS counts it) is at most `RSS_FACTOR` of the legacy open's: the worker thread has a heap of its own, so the process does not fall by what the page's does.
// The longest task of the calling thread (a timer that asks for 1 ms; the worker's messages reach the page one to a task, as in a browser) is read in runs that do not collect, three of each mode: within the launch bar
// with the worker, and seconds without. The bounds are tightened from the runs, never loosened for a red build.

/** What the calling thread holds at its peak (after a collection) with the worker, at most this much of the legacy open's: the readings of a mode differ by less than a megabyte, the two modes by about a fifth. */
const HEAP_FACTOR = 0.9;
/** The whole process's peak (the worker thread included), at most this much of the legacy open's. */
const RSS_FACTOR = 1.1;
/** The most the open of a million cells may take of the whole process (MB): 1.1 KB a cell. */
const CEILING_MB = 1_100;
const REPS = 5;
const ROOT = resolve(__dirname, '../../../..');
const SCRIPT = join(ROOT, 'scripts/xlsx-fidelity/bench-open.mts');
const BUILT = [join(ROOT, 'packages/sheets-core/dist/index.esm.js'), join(ROOT, 'packages/sheets-core/dist/import-worker.js'), join(ROOT, 'packages/io/dist/xlsx/index.esm.js')];

type Run = BenchReport & { baselineRssMb: number; usedWorker: boolean };

function open(file: string, mode: 'main' | 'worker' | 'legacy', settled: boolean): Run {
  const args = ['--max-old-space-size=4000', ...(settled ? ['--expose-gc'] : []), '--import', 'tsx', SCRIPT, file, mode];
  const env = settled ? { ...process.env, SPINDLE_BENCH_SETTLE: '1' } : process.env;
  const child = withSlot(() => spawnSync(process.execPath, args, { cwd: ROOT, env, encoding: 'utf8', timeout: 600_000, maxBuffer: 16 * MB }), 1);
  expect({ mode, status: child.status, signal: child.signal, stderr: child.status === 0 ? '' : child.stderr.slice(0, 1_000) }).toEqual({ mode, status: 0, signal: null, stderr: '' });
  return lastJson<Run>(child.stdout);
}

if (!HEAVY) console.warn('open-memory: the memory test of the open is SKIPPED on this machine (below 6 GB, little free memory, or XLSX_SKIP_HOSTILE): the worker open has not been shown to hold less of the page heap.');

it('does not go unrun on a CI runner (the memory test below is skipped on a small machine only)', () => {
  expect(skippedOnCi(HEAVY, process.env.CI)).toBe(false);
});

const median = (values: number[]): number => [...values].sort((a, b) => a - b)[Math.floor(values.length / 2)];

describeHeavy('the open of a file of a million cells, in a worker thread and as the editor did before', () => {
  it('holds less of the calling thread\'s heap at its peak than the legacy open of the same run, takes no more than a tenth over of the process, and never keeps the calling thread from its event loop for more than 200 ms', async () => {
    expect({ built: BUILT.map((p) => existsSync(p)) }).toEqual({ built: [true, true, true] });
    const dir = mkdtempSync(join(tmpdir(), 'spindle-open-'));
    try {
      const file = join(dir, 'million.xlsx');
      writeFileSync(file, await exportXlsx(benchModel(1_000_000, 20)));
      const counted = (run: Run, usedWorker: boolean): void => expect({ cells: run.cells, sheets: run.sheets, usedWorker: run.usedWorker }).toEqual({ cells: 1_000_000, sheets: 1, usedWorker });
      // the memory: settled runs, the two modes alternated
      const settled: Record<'legacy' | 'worker', Run[]> = { legacy: [], worker: [] };
      for (let i = 0; i < REPS; i++) for (const mode of ['legacy', 'worker'] as const) settled[mode].push(open(file, mode, true));
      for (const run of settled.legacy) counted(run, false);
      for (const run of settled.worker) counted(run, true);
      const per = (mode: 'legacy' | 'worker', pick: (r: Run) => number): number[] => settled[mode].map(pick);
      const heap = (mode: 'legacy' | 'worker'): number => median(per(mode, (r) => r.peakHeapMb));
      const kept = (mode: 'legacy' | 'worker'): number => median(per(mode, (r) => r.peakRetainedMb as number));
      const rss = (mode: 'legacy' | 'worker'): number => median(per(mode, (r) => r.peakRssMb));
      console.log(
        `[open-memory] worker vs legacy, medians of ${REPS} alternated runs: held at the peak after collection ${kept('worker')} vs ${kept('legacy')} MB, process ${rss('worker')} vs ${rss('legacy')} MB, page heap sampled ${heap('worker')} vs ${heap('legacy')} MB; ` +
          `per run, kept ${per('worker', (r) => r.peakRetainedMb as number)} vs ${per('legacy', (r) => r.peakRetainedMb as number)}, sampled ${per('worker', (r) => r.peakHeapMb)} vs ${per('legacy', (r) => r.peakHeapMb)}, process ${per('worker', (r) => r.peakRssMb)} vs ${per('legacy', (r) => r.peakRssMb)}`
      );
      expect(rss('worker')).toBeLessThanOrEqual(CEILING_MB);
      expect(rss('legacy')).toBeLessThanOrEqual(CEILING_MB);
      expect(kept('worker')).toBeLessThanOrEqual(HEAP_FACTOR * kept('legacy'));
      expect(rss('worker')).toBeLessThanOrEqual(RSS_FACTOR * rss('legacy'));
      // the longest task: runs that do not collect, so the collections do not stretch them
      const timed: Record<'main' | 'worker', Run[]> = { main: [], worker: [] };
      for (let i = 0; i < 3; i++) for (const mode of ['worker', 'main'] as const) timed[mode].push(open(file, mode, false));
      for (const run of timed.worker) counted(run, true);
      for (const run of timed.main) counted(run, false);
      const gap = (mode: 'main' | 'worker'): number[] => timed[mode].map((r) => r.longestTaskMs);
      console.log(`[open-memory] longest task ${gap('worker')} (worker) vs ${gap('main')} (calling thread) ms`);
      expect(Math.max(...gap('worker'))).toBeLessThanOrEqual(200);
      // (the same meter sees the calling thread's own blocks: the scan alone is seconds)
      expect(Math.min(...gap('main'))).toBeGreaterThan(1_000);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  }, 1_500_000);
});
