import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { importXlsx } from '../../reader';
import { importXlsxInWorker } from '../client';
import { fromNodeWorker } from '../node-adapter';
import { digestOf } from '../test-support';

// Run by `thread.test.ts` in a child process: imports the file at argv[2] on the calling thread and in a real worker thread (`worker_threads`, the worker script
// `entry.ts` through `tsx`, structured clone between two heaps) and prints whether the results are the same, with what each took and the longest the calling
// thread was kept from its event loop while the worker read (`stallMs`).
const dir = resolve(process.argv[1], '..', '..');
const file = process.argv[2];
const chunkCells = process.argv[3] === undefined ? undefined : Number(process.argv[3]);

async function main(): Promise<void> {
  const bytes = new Uint8Array(readFileSync(file));
  const direct = digestOf(await importXlsx(bytes));
  let last = Date.now();
  let stallMs = 0;
  const ticker = setInterval(() => {
    stallMs = Math.max(stallMs, Date.now() - last);
    last = Date.now();
  }, 1);
  const started = Date.now();
  const result = await importXlsxInWorker(bytes, {
    chunkCells,
    createWorker: () => fromNodeWorker(resolve(dir, 'node-bootstrap.mjs'), resolve(dir, 'entry.ts'), { execArgv: ['--import', 'tsx'] }),
  });
  const ms = Date.now() - started;
  clearInterval(ticker);
  console.log(JSON.stringify({ same: digestOf(result) === direct, ms, stallMs, cells: result.sheets.reduce((n, s) => n + s.cells.size, 0) }));
}

void main();
