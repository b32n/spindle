import { Worker, type WorkerOptions } from 'node:worker_threads';
import type { ImportWorker } from './client';

/**
 * A `worker_threads` worker (Node) as an `ImportWorker`, for the tests and the benchmark: a real thread with its own heap, the same chunk protocol, structured
 * clone between the two. Not part of any package entry (the browser bundles must not reach `node:worker_threads`).
 */
export function fromNodeWorker(file: string | URL, options: WorkerOptions = {}): ImportWorker {
  const worker = new Worker(file, options);
  const adapter: ImportWorker = {
    postMessage: (message) => worker.postMessage(message),
    terminate: () => void worker.terminate(),
    onmessage: null,
    onerror: null,
    onmessageerror: null,
  };
  worker.on('message', (data) => adapter.onmessage?.({ data }));
  worker.on('error', (error: Error) => adapter.onerror?.({ message: error.message }));
  worker.on('messageerror', (error: unknown) => adapter.onmessageerror?.(error));
  return adapter;
}
