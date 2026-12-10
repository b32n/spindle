import { MessageChannel } from 'node:worker_threads';
import { serveImport, type ImportWorker, type WorkerPort } from '@b32nio/spindle-io/xlsx';

/** A worker on a `MessageChannel` (real structured clone, a turn of the event loop between the two sides): `serveImport` on one end, the page's `ImportWorker` on the other. `terminate` closes both ports. */
export function channelWorker(): ImportWorker {
  const { port1, port2 } = new MessageChannel();
  const worker: ImportWorker = {
    postMessage: (message) => port1.postMessage(message),
    terminate: () => {
      port1.close();
      port2.close();
    },
    onmessage: null,
    onerror: null,
    onmessageerror: null,
  };
  port1.on('message', (data) => worker.onmessage?.({ data }));
  const scope = { postMessage: (message: unknown) => port2.postMessage(message), onmessage: null as WorkerPort['onmessage'] };
  port2.on('message', (data) => scope.onmessage?.({ data }));
  serveImport(scope);
  return worker;
}
