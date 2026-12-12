// The script of a `worker_threads` worker that stands in for a web worker (the tests and the benchmark: `node-adapter.ts`): gives the worker the scope a web worker has (`self` is the global object,
// `postMessage` goes to the page, `onmessage` gets what the page sends) and loads the entry named in `workerData` (the built `import-worker.js`, or `entry.ts` through `tsx`).
// `self` is the global object, not the port: libraries that look at `self` (jszip's `setimmediate`, tsx's own loader) expect the scope of a worker, and a port is not one.
import { parentPort, workerData } from 'node:worker_threads';

globalThis.self = globalThis;
globalThis.postMessage = (message, transfer) => parentPort.postMessage(message, transfer);
parentPort.on('message', (data) => globalThis.onmessage?.({ data }));
await import(workerData.entry);
