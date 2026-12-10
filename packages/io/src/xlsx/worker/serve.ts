import { toImportError } from '../../common/import-error';
import { StringTable } from './intern';
import { importXlsxInto } from '../reader';
import {
  PROTOCOL_VERSION,
  resolveChunkCells,
  isByteView,
  isTagged,
  type CellsMessage,
  type ErrorMessage,
  type ImportRequest,
  type WorkerMessage,
} from './protocol';

/** The part of a worker's global scope (`self`, or a `MessagePort`) the import uses. */
export interface WorkerPort {
  postMessage(message: unknown): void;
  onmessage: ((event: { data: unknown }) => void) | null;
}

/**
 * Serve import requests on `port` (the worker side of the protocol, `protocol.ts`): one `import` request is read with the same reader and the same limits as
 * `importXlsx` (it is the same function), each finished sheet is posted as it is read and then let go, so the worker holds one sheet's cells at a time,
 * and the outcome is `done` or `error`. Never throws: whatever goes wrong is an `error` message with an `ImportError`'s code. A second request on the
 * same port is answered with an error (a worker takes one file; the caller terminates it after).
 */
export function serveImport(port: WorkerPort): void {
  let busy = false;
  const post = (message: WorkerMessage): void => port.postMessage(message);
  port.onmessage = (event) => {
    const request = event.data;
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
    void run({ ...(request as unknown as ImportRequest), bytes: new Uint8Array(view.buffer, view.byteOffset, view.byteLength) }, post);
  };
  post({ v: PROTOCOL_VERSION, type: 'ready' });
}

const failure = (code: ErrorMessage['code'], message: string): ErrorMessage => ({ v: PROTOCOL_VERSION, type: 'error', code, message });

async function run(request: ImportRequest, post: (message: WorkerMessage) => void): Promise<void> {
  const options = typeof request.options === 'object' && request.options !== null ? request.options : { chunkCells: undefined };
  const chunkCells = resolveChunkCells(options.chunkCells);
  // the cells sent for each sheet, and the long strings sent so far (each goes once, in batches: `intern.ts`)
  const counts: number[] = [];
  const table = new StringTable();
  /** Posts `message` after the strings that it names (its payload is encoded first). */
  const send = (message: WorkerMessage): void => {
    for (let fresh = table.take(); fresh !== undefined; fresh = table.take()) post({ v: PROTOCOL_VERSION, type: 'strings', first: fresh.first, list: fresh.list });
    post(message);
  };
  try {
    const result = await importXlsxInto(
      request.bytes,
      { limits: (options as ImportRequest['options']).limits, memoryBudget: (options as ImportRequest['options']).memoryBudget },
      {
        begin: (sheetsTotal) => post({ v: PROTOCOL_VERSION, type: 'begin', sheetsTotal }),
        cells: (index, cells) => {
          // a post copies what it is given before it returns, so a chunk is let go when the next one is made
          let entries: CellsMessage['entries'] = [];
          for (const entry of cells) {
            entries.push(entry);
            if (entries.length >= chunkCells) {
              send({ v: PROTOCOL_VERSION, type: 'cells', index, entries: table.encode(entries) });
              entries = [];
            }
          }
          if (entries.length > 0) send({ v: PROTOCOL_VERSION, type: 'cells', index, entries: table.encode(entries) });
          counts[index] = cells.size;
        },
      }
    );
    // the sheets are final now: each one, without cells (an empty map in the same place, so its keys keep their order)
    result.sheets.forEach((sheet, index) => send({ v: PROTOCOL_VERSION, type: 'sheet', index, cellCount: counts[index], sheet: table.encode(sheet) }));
    const { sheets: kept, ...rest } = result;
    send({ v: PROTOCOL_VERSION, type: 'done', result: table.encode(rest), sheets: kept.length, cells: counts.reduce((n, c) => n + c, 0) });
  } catch (e) {
    const error = toImportError(e);
    post(failure(error.code, error.message));
  }
}
