// The script of a `worker_threads` worker that stands in for a web worker (the tests and the benchmark: `node-adapter.ts`): gives the worker
// its `self` (what `entry.ts` serves on) and loads the entry named in `workerData` (the built `import-worker.js`, or `entry.ts` through `tsx`).
import { parentPort, workerData } from 'node:worker_threads';

globalThis.self = parentPort;
await import(workerData.entry);
