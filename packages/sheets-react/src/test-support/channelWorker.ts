import { MessageChannel } from 'node:worker_threads';
import { serveImport, type ImportWorker, type WorkerPort } from '@b32nio/spindle-io/xlsx';
import { inspectXlsx } from '@b32nio/spindle-sheets-core';

/**
 * A worker on a `MessageChannel` (real structured clone, a turn of the event loop between the two sides): `serveImport` on one end, the page's `ImportWorker` on the other. `terminate` closes
 * both ports. With `scan` the worker carries the editor's loss scan, as the script of sheets-core does (the same answers: `inspectXlsx`); without it it is io's plain worker.
 */
export function channelWorker(scan = false): ImportWorker {
  const { port1, port2 } = new MessageChannel();
  const worker: ImportWorker = {
    postMessage: (message, transfer) => port1.postMessage(message, (transfer ?? []) as unknown as ArrayBuffer[]),
    terminate: () => {
      port1.close();
      port2.close();
    },
    onmessage: null,
    onerror: null,
    onmessageerror: null,
  };
  port1.on('message', (data) => worker.onmessage?.({ data }));
  const scope = { postMessage: (message: unknown, transfer?: ArrayBuffer[]) => port2.postMessage(message, transfer ?? []), onmessage: null as WorkerPort['onmessage'] };
  port2.on('message', (data) => scope.onmessage?.({ data }));
  serveImport(scope, scan ? { scan: (bytes) => inspectXlsx(bytes) } : {});
  return worker;
}
