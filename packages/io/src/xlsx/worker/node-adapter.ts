import { Worker, type WorkerOptions } from 'node:worker_threads';
import { pathToFileURL } from 'node:url';
import type { ImportWorker } from './client';

/**
 * A `worker_threads` worker (Node) as an `ImportWorker`, for the tests and the benchmark: a real thread with its own heap, running `entry` through `bootstrap` (the path of `node-bootstrap.mjs`): the built
 * `import-worker.js`, or `entry.ts` with `execArgv: ['--import', 'tsx']`, as a web worker script, the same chunk protocol and structured clone between
 * the two. Not part of any package entry (the browser bundles must not reach `node:worker_threads`).
 */
export function fromNodeWorker(bootstrap: string, entry: string, options: Omit<WorkerOptions, 'workerData'> = {}): ImportWorker {
  const worker = new Worker(bootstrap, { ...options, workerData: { entry: pathToFileURL(entry).href } });
  let stopped = false;
  const adapter: ImportWorker = {
    postMessage: (message, transfer) => worker.postMessage(message, (transfer ?? []) as readonly ArrayBuffer[]),
    terminate: () => {
      stopped = true;
      void worker.terminate();
    },
    onmessage: null,
    onerror: null,
    onmessageerror: null,
  };
  worker.on('message', (data) => adapter.onmessage?.({ data }));
  worker.on('error', (error: Error) => adapter.onerror?.({ message: error.message }));
  // a thread that ends by itself (a crash, an exit) is an error; one the caller stopped is not
  worker.on('exit', (code) => {
    if (!stopped) adapter.onerror?.({ message: `the worker exited with code ${code}` });
  });
  worker.on('messageerror', (error: unknown) => adapter.onmessageerror?.(error));
  return adapter;
}
