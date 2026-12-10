// A worker script that is ready and then dies as soon as it is given work (an out-of-memory kill, a crash).
import { parentPort } from 'node:worker_threads';

parentPort.postMessage({ v: 1, type: 'ready' });
parentPort.on('message', () => process.exit(3));
