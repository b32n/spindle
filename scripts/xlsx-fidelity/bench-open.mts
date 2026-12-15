// Time, longest task and memory of the editor's open of an .xlsx in this process (`importFromXlsx` of sheets-core: the loss scan, the read and the build of the model), on the calling thread or in a
// worker thread, for the memory and the 200 ms bars of L10.
//
//   npm run build && node --max-old-space-size=6000 --import tsx scripts/xlsx-fidelity/bench-open.mts <file.xlsx> <main|worker|legacy> [chunkCells]
//
// With `SPINDLE_BENCH_SETTLE=1` and `--expose-gc` the run also reads the calling thread's heap after a forced collection, at the start, once the scan is done (`legacy`: between the two scans), at the first event of each phase or stage and of each
// quarter million cells of the read, each quarter of the build and the moment the model is whole and the data it was made from is not yet let go (the workbook's `workbookChange`: where an open that holds its data holds the most), and at the end, and reports the largest as `peakRetainedMb`: what the calling thread kept alive at the worst of those points, which does not depend on when the collector happened to run (the
// sampled `peakHeapMb` does). The collections stretch the run, so `longestTaskMs` and `ms` of a settled run are not to be read.
//
// Prints one line of JSON (`BenchReport` of `packages/io/src/xlsx/worker/bench.ts`, plus `baselineRssMb`: what the process had taken before the open, so the cost of the open itself is `peakRssMb`
// minus it, and `usedWorker`: whether the worker really read the file, which a worker that cannot start does not). The worker is sheets-core's own script (`dist/import-worker.js`) in a `worker_threads`
// thread, each of its messages delivered to the page in a task of its own, as a browser does, so `longestTaskMs` is the longest block of the calling thread as a page would see it.
// `legacy` is the open as it was before the worker became the default: the dialog's pre-check scan (`inspectXlsx`), then `importFromXlsx` with its own scan, each on its own copy of the file's bytes, all on the calling thread, holding the file's cells and the built data until the model is made (an internal option of the import). It is
// the baseline the memory of `worker` is compared with (`open-memory.test.ts`); to measure it on an older checkout, build that checkout and give its `packages/sheets-core/dist/index.esm.js` in `SPINDLE_CORE_DIST`, this script
// being the same for both. Numbers depend on the machine and on the Node version: compare two runs of the same script on the same box (a fresh process for each), never against a number from another.
// `bench-open-compiled.mjs` runs the same glue with plain `node`, no tsx loader: it compiles this file, `bench.ts` and `node-adapter.ts` (the three files here that are TypeScript and not in the shipped build) to a temporary directory and runs them there against the built
// `dist/` of the packages (`node --max-old-space-size=6000 scripts/xlsx-fidelity/bench-open-compiled.mjs <file.xlsx> <main|worker|legacy> [chunkCells]`; run it and the tsx command on the same file and give both figures, the loader adds to the process's memory and start-up).
// The logic (what is measured, how the report is made) is `packages/io/src/xlsx/worker/bench.ts`, which jest runs; this file is the glue only.
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { pathToFileURL } from 'node:url';

// (`SPINDLE_BENCH_COMPILED` names the directory with the compiled `bench.mjs` and `node-adapter.mjs`, `SPINDLE_BENCH_ROOT` the checkout, both set by `bench-open-compiled.mjs`; absent, the sources are loaded as they are, by tsx)
const compiled = process.env.SPINDLE_BENCH_COMPILED;
const root = process.env.SPINDLE_BENCH_ROOT ?? resolve(import.meta.dirname, '../..');
const { parseMode, runBench } = (await import(compiled === undefined ? '../../packages/io/src/xlsx/worker/bench' : pathToFileURL(resolve(compiled, 'bench.mjs')).href)) as typeof import('../../packages/io/src/xlsx/worker/bench');
const { fromNodeWorker } = (await import(compiled === undefined ? '../../packages/io/src/xlsx/worker/node-adapter' : pathToFileURL(resolve(compiled, 'node-adapter.mjs')).href)) as typeof import('../../packages/io/src/xlsx/worker/node-adapter');

const core = await import(process.env.SPINDLE_CORE_DIST ?? pathToFileURL(resolve(root, 'packages/sheets-core/dist/index.esm.js')).href);
const file = process.argv[2];
const mode = parseMode(process.argv[3], ['main', 'worker', 'legacy']);
const chunkCells = process.argv[4] === undefined ? undefined : Number(process.argv[4]);
const bootstrap = resolve(root, 'packages/io/src/xlsx/worker/node-bootstrap.mjs');
const entry = resolve(root, 'packages/sheets-core/dist/import-worker.js');
const baselineRssMb = Math.round(process.resourceUsage().maxRSS / 1024);
let usedWorker = false;
const steps = new Set<string>();
const workbook = new core.WorkbookImpl('bench', 'Bench');

const settle = process.env.SPINDLE_BENCH_SETTLE === '1' ? (globalThis as unknown as { gc: () => void }).gc : undefined;
if (process.env.SPINDLE_BENCH_SETTLE === '1' && settle === undefined) throw new Error('SPINDLE_BENCH_SETTLE needs node --expose-gc');

const report = await runBench({
  mode,
  file,
  bytes: new Uint8Array(readFileSync(file)),
  settle,
  run: async (bytes: Uint8Array, checkpoint: () => void) => {
    // (the model is whole and the data it was made from is not yet let go: the point where an open that holds its data holds the most)
    workbook.on('workbookChange', checkpoint);
    const onProgress = (p: { phase: string; stage?: string; cells?: number; done?: number; total?: number; mainThread?: boolean }): void => {
      if (p.phase === 'cells') usedWorker = p.mainThread === false;
      // (the scan's and the read's events interleave: a step counts once, the cells of a quarter of a million are one step, and so is each quarter of the build of the model, where the read's result and the model being made are both alive)
      const step =
        p.phase === 'cells'
          ? `cells/${Math.floor((p.cells ?? 0) / 250_000)}`
          : p.phase === 'build'
            ? `build/${p.stage}/${Math.floor((4 * (p.done ?? 0)) / Math.max(1, p.total ?? 1))}`
            : `${p.phase}/`;
      if (!steps.has(step)) checkpoint();
      steps.add(step);
    };
    if (mode === 'legacy') {
      await core.inspectXlsx(bytes.slice(), {});
      checkpoint();
      return core.importFromXlsx(bytes.slice(), workbook, { confirmLoss: () => true, [Symbol.for('spindle.sheets.import.holdCells')]: true, onProgress });
    }
    return core.importFromXlsx(bytes, workbook, {
      confirmLoss: () => true,
      onProgress,
      ...(mode === 'worker' ? { createWorker: () => fromNodeWorker(bootstrap, entry, { execArgv: [] }), transferBytes: true, chunkCells } : {}),
    });
  },
  count: () => ({ cells: [...workbook.sheets.values()].reduce((n, sheet) => n + (sheet as unknown as { cells: { size: number } }).cells.size, 0), sheets: workbook.sheets.size }),
  maxRssKb: () => process.resourceUsage().maxRSS,
});
// With `SPINDLE_BENCH_CHECKSUM=1` the line also has `checksum`: the first 16 hex digits of a sha256 over every cell of the built model (the sheets in order, each sheet's cells by row then column: position, value, style id, format id, formula), read after the measurement is taken, so two builds of the code give the same model when they give the same checksum.
let checksum: string | undefined;
if (process.env.SPINDLE_BENCH_CHECKSUM === '1') {
  const { createHash } = await import('node:crypto');
  const hash = createHash('sha256');
  for (const sheet of workbook.sheets.values() as Iterable<{ name: string; entries: () => Iterable<[number, number, { value?: unknown; styleId?: string; formatId?: string; formula?: string }]> }>) {
    const cells = [...sheet.entries()].sort((a, b) => a[0] - b[0] || a[1] - b[1]);
    hash.update(`${sheet.name}|${cells.length}\n`);
    for (const [row, col, cell] of cells) hash.update(`${row}:${col}|${JSON.stringify(cell.value ?? null)}|${cell.styleId}|${cell.formatId}|${cell.formula}\n`);
  }
  checksum = hash.digest('hex').slice(0, 16);
}
console.log(JSON.stringify({ ...report, baselineRssMb, usedWorker, ...(checksum === undefined ? {} : { checksum }) }));
