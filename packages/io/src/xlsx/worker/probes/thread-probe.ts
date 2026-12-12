import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { fromNodeWorker } from '../node-adapter';
import { compareThread } from './thread-logic';

// Run by `thread.test.ts` in a child process (and by `probes.test.ts`, in process, for one small file): imports the file at argv[2] on the calling thread and in a real worker thread (`worker_threads`, the worker script
// `entry.ts` through `tsx`, structured clone between two heaps) and prints whether the results are the same, with what each took and the longest the calling thread was kept from its event loop while the worker
// read (`stallMs`). argv[3] is the `chunkCells`. The logic is `thread-logic.ts`, which jest runs and measures.
const dir = resolve(process.argv[1], '..', '..');

export const done = (async (): Promise<void> => {
  const out = await compareThread(new Uint8Array(readFileSync(process.argv[2])), process.argv[3] === undefined ? undefined : Number(process.argv[3]), {
    makeWorker: () => fromNodeWorker(resolve(dir, 'node-bootstrap.mjs'), resolve(dir, 'entry.ts'), { execArgv: ['--import', 'tsx'] }),
  });
  console.log(JSON.stringify(out));
})();
