import type { SpreadsheetCell, SpreadsheetImportResult, SpreadsheetSheet } from '@b32nio/spindle-shared/export/xlsx';
import type { ImportErrorCode } from '../../common/import-error';
import type { ImportLimits } from '../../common/safe-zip';

// ---------------------------------------------------------------------------
// The chunk protocol of the import worker (S20). Every message is a plain, structured-cloneable object (objects, arrays, `Map`, `Set`,
// `Uint8Array`, strings, numbers, booleans: no function and no class instance), tagged with `v` (the protocol version) and `type`.
//
//   main -> worker   `import`   the package and its options; one per worker
//   worker -> main   `ready`    the script has loaded and its handler is installed (before any other message)
//                    `begin`    the zip is open and the workbook read: the most worksheets that will follow
//                    `strings`  long strings, each sent once (`intern.ts`): the messages that follow carry `{ "\0s": number }` where one of them stood
//                    `cells`    the next chunk of one worksheet's cells, at most `chunkCells` of them, as `[key, cell]` pairs in the reader's order; sent as soon as
//                               the sheet is read, so the worker holds one sheet's cells at a time
//                    `sheet`    one worksheet without its cells (`sheet.cells` is an empty `Map`) and how many cells it had (`cellCount`); all of them come after
//                               the last `cells`, because a sheet is final only when the whole package has been read (the kept content gives it its `sheetId` last)
//                    `done`     everything that is not a sheet (workbook, styles, strings, theme, warnings, loss, kept parts) and the totals
//                    `error`    the import failed: an `ImportError`'s code and message (the only way a worker reports a failure)
//
// `cells` messages carry a sheet index that never goes down; the sheets then follow in order, 0 up; `done` is last. The assembled result (`assemble.ts`)
// is the one `importXlsx` gives: key for key and `Map` entry for entry (each sheet's `cells` map is the one in its head, filled).
// ---------------------------------------------------------------------------

export const PROTOCOL_VERSION = 1;

/** Cells in one `cells` message unless the caller says otherwise: 20,000 pairs are a few MB of structured clone, a few milliseconds on each side. */
export const DEFAULT_CHUNK_CELLS = 20_000;
/** What `chunkCells` is kept between (a cut-down, not an error). */
export const MIN_CHUNK_CELLS = 1;
export const MAX_CHUNK_CELLS = 1_000_000;

export interface WorkerImportOptions {
  limits?: Partial<ImportLimits>;
  memoryBudget?: number;
  chunkCells: number;
}

export interface ImportRequest {
  v: typeof PROTOCOL_VERSION;
  type: 'import';
  bytes: Uint8Array;
  options: WorkerImportOptions;
}

export interface ReadyMessage {
  v: typeof PROTOCOL_VERSION;
  type: 'ready';
}

export interface BeginMessage {
  v: typeof PROTOCOL_VERSION;
  type: 'begin';
  sheetsTotal: number;
}

export interface SheetMessage {
  v: typeof PROTOCOL_VERSION;
  type: 'sheet';
  index: number;
  cellCount: number;
  sheet: SpreadsheetSheet;
}

export interface StringsMessage {
  v: typeof PROTOCOL_VERSION;
  type: 'strings';
  /** The number of the first string of `list` (the table grows by `list.length` each time, from 0). */
  first: number;
  list: string[];
}

export interface CellsMessage {
  v: typeof PROTOCOL_VERSION;
  type: 'cells';
  index: number;
  entries: Array<[string, SpreadsheetCell]>;
}

export interface DoneMessage {
  v: typeof PROTOCOL_VERSION;
  type: 'done';
  /** What the reader returned besides `sheets`. */
  result: Omit<SpreadsheetImportResult, 'sheets'>;
  sheets: number;
  cells: number;
}

export interface ErrorMessage {
  v: typeof PROTOCOL_VERSION;
  type: 'error';
  code: ImportErrorCode;
  message: string;
}

export type WorkerMessage = ReadyMessage | BeginMessage | StringsMessage | SheetMessage | CellsMessage | DoneMessage | ErrorMessage;

/** `chunkCells` as a whole number from `MIN_CHUNK_CELLS` to `MAX_CHUNK_CELLS`; anything else (absent, `NaN`, not a number) is the default. */
export function resolveChunkCells(value: unknown): number {
  if (typeof value !== 'number' || !Number.isFinite(value)) return DEFAULT_CHUNK_CELLS;
  return Math.min(MAX_CHUNK_CELLS, Math.max(MIN_CHUNK_CELLS, Math.floor(value)));
}

/** The one thing both sides of the protocol need to be told: whether `value` is a message of this version with a `type`. */
export function isTagged(value: unknown): value is { v: number; type: string } {
  return typeof value === 'object' && value !== null && (value as { v?: unknown }).v === PROTOCOL_VERSION && typeof (value as { type?: unknown }).type === 'string';
}

/** A `Map` or `Set` by its tag, not `instanceof`: a message from another realm (a worker, a frame, a test's sandbox) carries its own `Map`. */
export const isMap = (value: unknown): value is Map<unknown, unknown> => Object.prototype.toString.call(value) === '[object Map]';

/** A typed array or view over bytes, whichever realm made it (`Uint8Array` of another realm is not `instanceof` this one's). */
export const isByteView = (value: unknown): value is ArrayBufferView => ArrayBuffer.isView(value);
