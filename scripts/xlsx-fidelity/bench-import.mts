// Time, longest task and memory of an .xlsx import in this process, on the calling thread or in a worker thread, for the 1M-cell baseline of S20.
//
//   npm run build && node --max-old-space-size=6000 --import tsx scripts/xlsx-fidelity/bench-import.mts <file.xlsx> <main|worker> [chunkCells]
//
// Prints one line of JSON (`BenchReport`, plus `usedWorker`: whether the worker really read the file, which a worker that cannot start does not). Make the file with `bench-export.mts`'s model
// (`benchModel`, ten columns) or any other. Numbers depend on the machine and on the Node version: compare two runs of the same script on the same box (a fresh process for each), never against
// a number from another. The worker is the BUILT script (`dist/xlsx/import-worker.js`) in a `worker_threads` thread, started without the options of this process (a `--import tsx` of the parent
// would be loaded in the thread too, and the thread would not start), each of its messages delivered in a task of its own, as a browser does. This measures the read; `bench-open.mts` measures the editor's open.
// The logic (what is measured, how the report is made) is `packages/io/src/xlsx/worker/bench.ts`, which jest runs; this file is the glue only.
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { parseMode, runBench } from '../../packages/io/src/xlsx/worker/bench';
import { fromNodeWorker } from '../../packages/io/src/xlsx/worker/node-adapter';

const { importXlsx, importXlsxInWorker } = await import('../../packages/io/dist/xlsx/index.esm.js');
const file = process.argv[2];
const mode = parseMode(process.argv[3]);
const chunkCells = process.argv[4] === undefined ? undefined : Number(process.argv[4]);
const bootstrap = resolve(import.meta.dirname, '../../packages/io/src/xlsx/worker/node-bootstrap.mjs');
const entry = resolve(import.meta.dirname, '../../packages/io/dist/xlsx/import-worker.js');

let usedWorker = false;
const report = await runBench({
  mode,
  file,
  bytes: new Uint8Array(readFileSync(file)),
  run: (bytes) =>
    mode === 'main'
      ? importXlsx(bytes)
      : importXlsxInWorker(bytes, { chunkCells, createWorker: () => fromNodeWorker(bootstrap, entry, { execArgv: [] }), onProgress: (p: { phase: string; mainThread: boolean }) => void (p.phase === 'cells' && (usedWorker = !p.mainThread)) }),
  maxRssKb: () => process.resourceUsage().maxRSS,
});
console.log(JSON.stringify({ ...report, usedWorker }));
