import { toImportError } from '../../common/import-error';
import { importXlsxInto } from '../reader';
import {
  PROTOCOL_VERSION,
  resolveChunkCells,
  isByteView,
  isTagged,
  type CellsMessage,
  type ErrorMessage,
  type ImportRequest,
  type SheetMessage,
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
  let sheets = 0;
  let cells = 0;
  try {
    const result = await importXlsxInto(
      request.bytes,
      { limits: (options as ImportRequest['options']).limits, memoryBudget: (options as ImportRequest['options']).memoryBudget },
      {
        begin: (sheetsTotal) => post({ v: PROTOCOL_VERSION, type: 'begin', sheetsTotal }),
        sheet: (index, sheet) => {
          // the sheet goes without its cells (an empty map in the same place, so the keys keep their order), then the cells in chunks;
          // a post copies what it is given before it returns, so the sheet is let go when this returns
          const head: SheetMessage = { v: PROTOCOL_VERSION, type: 'sheet', index, cellCount: sheet.cells.size, sheet: { ...sheet, cells: new Map() } };
          post(head);
          let entries: CellsMessage['entries'] = [];
          for (const entry of sheet.cells) {
            entries.push(entry);
            if (entries.length >= chunkCells) {
              post({ v: PROTOCOL_VERSION, type: 'cells', index, entries });
              entries = [];
            }
          }
          if (entries.length > 0) post({ v: PROTOCOL_VERSION, type: 'cells', index, entries });
          sheets++;
          cells += sheet.cells.size;
        },
      }
    );
    const { sheets: none, ...rest } = result;
    void none;
    post({ v: PROTOCOL_VERSION, type: 'done', result: rest, sheets, cells });
  } catch (e) {
    const error = toImportError(e);
    post(failure(error.code, error.message));
  }
}
