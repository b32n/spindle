import type { ImportLossReport } from '@b32nio/spindle-shared';
import { toImportError } from '../../common/import-error';
import { encodeColumns } from './columns';
import { StringTable } from './intern';
import { importXlsxInto } from '../reader';
import {
  PROTOCOL_VERSION,
  resolveChunkCells,
  resolveCredit,
  SLIM_OMITTED,
  isByteView,
  isTagged,
  type AckMessage,
  type ErrorMessage,
  type ImportRequest,
  type WorkerMessage,
} from './protocol';

/** The part of a worker's global scope (`self`, or a `MessagePort`) the import uses. */
export interface WorkerPort {
  /** `transfer`: the buffers the message hands over (a worker scope's own second parameter): a `columns` message moves its buffer. */
  postMessage(message: unknown, transfer?: ArrayBuffer[]): void;
  onmessage: ((event: { data: unknown }) => void) | null;
}

/** What a worker script adds to the plain reader. */
export interface ServeHooks {
  /**
   * The loss scan of the host (`detectXlsxLoss` with the host's engine callbacks: they cannot cross to a worker, so the script that has them carries them here). Given the package
   * and a callback that is told how many sheets the scan has done of how many; it never throws (a scan that fails reports what it found), and if it does the import fails with `corrupt`.
   * Absent: the worker says in `ready` that it cannot scan, and the page does it.
   */
  scan?: (bytes: Uint8Array, progress: (sheetsDone: number, sheetsTotal: number) => void) => Promise<ImportLossReport>;
}

/**
 * Serve import requests on `port` (the worker side of the protocol, `protocol.ts`): one `import` request is read with the same reader and the same limits as
 * `importXlsx` (it is the same function), the cells of a sheet are posted in chunks while the sheet is scanned (the scan waits where the page is behind), so the worker holds the one chunk it is filling and the row and column of each cell it has sent, not the sheet,
 * and the outcome is `done` or `error`. Before the read the request may ask for the loss scan (`hooks.scan`): its report is posted as `loss`, and with `hold` the worker waits for `go`.
 * The cells go out at most `credit` chunks ahead of what the page has acknowledged. Never throws: whatever goes wrong is an `error` message with an `ImportError`'s code. A second
 * request on the same port is answered with an error (a worker takes one file; the caller terminates it after).
 */
export function serveImport(port: WorkerPort, hooks: ServeHooks = {}): void {
  let busy = false;
  const post = (message: WorkerMessage, transfer?: ArrayBuffer[]): void => (transfer === undefined ? port.postMessage(message) : port.postMessage(message, transfer));
  /** What the page has said it holds: the chunks it has taken, and whether it has said `go`. */
  const flow: Flow = { acked: 0, go: false, wake: undefined };
  port.onmessage = (event) => {
    const request = event.data;
    if (isTagged(request) && request.type === 'go') {
      flow.go = true;
      flow.wake?.();
      return;
    }
    if (isTagged(request) && request.type === 'ack') {
      const chunks = (request as unknown as AckMessage).chunks;
      if (typeof chunks === 'number' && chunks > flow.acked) flow.acked = chunks;
      flow.wake?.();
      return;
    }
    if (!isTagged(request) || request.type !== 'import' || !isByteView((request as Partial<ImportRequest>).bytes)) {
      post(failure('corrupt', 'The import worker was sent something that is not an import request.'));
      return;
    }
    if (busy) {
      post(failure('corrupt', 'The import worker takes one file; it is busy.'));
      return;
    }
    busy = true;
    // (the bytes as this realm's own `Uint8Array` over the same memory, whichever realm cloned them)
    const view = (request as unknown as ImportRequest).bytes;
    void run({ ...(request as unknown as ImportRequest), bytes: new Uint8Array(view.buffer, view.byteOffset, view.byteLength) }, post, hooks, flow);
  };
  post({ v: PROTOCOL_VERSION, type: 'ready', scan: hooks.scan !== undefined });
}

interface Flow {
  acked: number;
  go: boolean;
  /** Resumes whatever waits for the page (a `go` or an `ack`). */
  wake: (() => void) | undefined;
}

const failure = (code: ErrorMessage['code'], message: string): ErrorMessage => ({ v: PROTOCOL_VERSION, type: 'error', code, message });

/** Waits until `ready()` holds, being woken by the page's messages. */
function until(flow: Flow, ready: () => boolean): Promise<void> {
  if (ready()) return Promise.resolve();
  return new Promise((resolve) => {
    flow.wake = () => {
      if (!ready()) return;
      flow.wake = undefined;
      resolve();
    };
  });
}

async function run(request: ImportRequest, post: (message: WorkerMessage, transfer?: ArrayBuffer[]) => void, hooks: ServeHooks, flow: Flow): Promise<void> {
  const options = typeof request.options === 'object' && request.options !== null ? request.options : { chunkCells: undefined };
  const wanted = options as Partial<ImportRequest['options']>;
  const chunkCells = resolveChunkCells(wanted.chunkCells);
  const credit = resolveCredit(wanted.credit);
  // the cells sent for each sheet, and the long strings sent so far (each goes once, in batches: `intern.ts`)
  const counts: number[] = [];
  // what `plan` was told for each sheet, and whether the page has been told (`direct`: the page asked, and is told before the first chunk of a sheet)
  const plain: boolean[] = [];
  const told = new Set<number>();
  const table = new StringTable();
  let chunks = 0;
  /** Posts `message` after the strings that it names (its payload is encoded first), moving the buffers in `transfer` with it. */
  const send = (message: WorkerMessage, transfer?: ArrayBuffer[]): void => {
    for (let fresh = table.take(); fresh !== undefined; fresh = table.take()) post({ v: PROTOCOL_VERSION, type: 'strings', first: fresh.first, list: fresh.list });
    post(message, transfer);
  };
  /**
   * Posts a `cells` or `patch` message once the page has taken enough (never more than `credit` of them ahead of its `ack`): `undefined` when it went, else the promise the reader waits for (the scan
   * stops where it is, holding the one chunk it has made, and goes on when the page has caught up: back-pressure).
   */
  const data = (message: WorkerMessage, transfer?: ArrayBuffer[]): Promise<void> | undefined => {
    if (chunks - flow.acked < credit) {
      chunks++;
      send(message, transfer);
      return undefined;
    }
    return until(flow, () => chunks - flow.acked < credit).then(() => {
      chunks++;
      send(message, transfer);
    });
  };
  try {
    if (wanted.scan === true && hooks.scan !== undefined) {
      const report = await hooks.scan(request.bytes, (sheetsDone, sheetsTotal) => post({ v: PROTOCOL_VERSION, type: 'scan', sheetsDone, sheetsTotal }));
      post({ v: PROTOCOL_VERSION, type: 'loss', report });
      if (wanted.hold === true) await until(flow, () => flow.go);
    }
    const result = await importXlsxInto(
      request.bytes,
      { limits: wanted.limits, memoryBudget: wanted.memoryBudget },
      {
        begin: (sheetsTotal) => post({ v: PROTOCOL_VERSION, type: 'begin', sheetsTotal }),
        stream: {
          chunkCells,
          ...(wanted.direct === true ? { plan: (index: number, isPlain: boolean) => void (plain[index] = isPlain) } : {}),
          chunk: (index, entries) => {
            if (wanted.direct === true && !told.has(index)) {
              told.add(index);
              send({ v: PROTOCOL_VERSION, type: 'plan', index, plain: plain[index] });
            }
            // (the cells of a plain sheet go as columns to a page that builds as it goes (`plain` is filled only when the request had `direct`); a chunk the columns cannot carry goes as pairs)
            const columns = plain[index] ? encodeColumns(index, entries, table) : undefined;
            if (columns !== undefined) return data(columns.message, [columns.buffer]);
            return data({ v: PROTOCOL_VERSION, type: 'cells', index, entries: table.encode(entries) });
          },
          patch: (index, patch) => data({ v: PROTOCOL_VERSION, type: 'patch', index, patch: table.encode(patch) }),
          end: (index, cells) => {
            counts[index] = cells;
          },
        },
      }
    );
    // the sheets are final now: each one, without cells (an empty map in the same place, so its keys keep their order)
    result.sheets.forEach((sheet, index) => send({ v: PROTOCOL_VERSION, type: 'sheet', index, cellCount: counts[index], sheet: table.encode(sheet) }));
    const { sheets: kept, ...rest } = result;
    // (a slim result leaves out the tables the host does not read: they are a message of their own size to copy, and a million shared strings held on the page for nothing)
    if (wanted.slim === true) for (const key of SLIM_OMITTED) delete rest[key];
    send({ v: PROTOCOL_VERSION, type: 'done', result: table.encode(rest), sheets: kept.length, cells: counts.reduce((n, c) => n + c, 0) });
  } catch (e) {
    const error = toImportError(e);
    post(failure(error.code, error.message));
  }
}
