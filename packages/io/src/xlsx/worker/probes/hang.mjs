// A worker script that says it is ready and then never answers (a hung reader): the import must fail by its stall timeout, not wait.
import { parentPort } from 'node:worker_threads';

parentPort.postMessage({ v: 1, type: 'ready' });
parentPort.on('message', () => {
  for (;;);
});
