// A worker script that says it can scan, starts the scan (it tells how far it is) and dies in the middle of it (an out-of-memory kill, a crash).
import { parentPort } from 'node:worker_threads';

parentPort.postMessage({ v: 1, type: 'ready', scan: true });
parentPort.on('message', () => {
  parentPort.postMessage({ v: 1, type: 'scan', sheetsDone: 0, sheetsTotal: 2 });
  setTimeout(() => process.exit(3), 20);
});
