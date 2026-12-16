import type { SpreadsheetCell, SpreadsheetCellStyle, SpreadsheetImportResult, SpreadsheetLink, SpreadsheetNumberFormat, SpreadsheetSheet } from '@b32nio/spindle-shared/export/xlsx';
import type { ImportLossReport } from '@b32nio/spindle-shared';
import type { ImportErrorCode } from '../../common/import-error';
import type { CellPatch } from '../read/stream-cells';
import type { ImportLimits } from '../../common/safe-zip';

// ---------------------------------------------------------------------------
// The chunk protocol of the import worker (S20). Every message is a plain, structured-cloneable object (objects, arrays, `Map`, `Set`,
// `Uint8Array`, strings, numbers, booleans: no function and no class instance), tagged with `v` (the protocol version) and `type`.
//
//   main -> worker   `import`   the package and its options; one per worker, sent once the worker has said `ready` (the bytes are then moved, not cloned, when the caller gives them up)
//                    `go`       after a `loss` the worker was told to hold for (`hold`): the person said yes, read the file
//                    `ack`      the page has taken this many `cells` messages (a count, never down): the worker posts at most `credit` more than that
//   worker -> main   `ready`    the script has loaded and its handler is installed (before any other message); says whether this worker can run the loss scan (`scan`)
//                    `scan`     the loss scan has finished this many of the sheets it has (progress only; the scan runs before the read when the request asks for it)
//                    `loss`     the loss report of the scan (what the file holds that the editor cannot take); the worker then waits for `go` when it was told to hold
//                    `begin`    the zip is open and the workbook read: the most worksheets that will follow
//                    `plan`     only when the request asked for it (`direct`), before the first `cells` of a sheet: whether the sheet's cells can be built into a model as they come (`plain`: no merge, filter or array
//                               formula, so no patch will drop a cell or change what a cell makes of the sheet); a page that builds them as they come holds the other sheets' chunks as before
//                    `strings`  long strings, each sent once (`intern.ts`): the messages that follow carry `{ "\0s": number }` where one of them stood
//                    `cells`    the next chunk of one worksheet's cells, at most `chunkCells` of them, as `[key, cell]` pairs in the reader's order; sent while the sheet is
//                               read (the worker holds one chunk of it, never the sheet), a key at most once for a sheet
//                    `columns`  (protocol 4) the same cells of a plain sheet as columns in one transferred buffer (`cell-columns.ts`), when the page builds the sheet as the chunks arrive and the chunk is one the columns carry; a `cells` message otherwise
//                    `patch`    a change to cells of the sheet whose chunks have been sent (the reader's merges, links and repeated cell references are known only when the sheet has been read):
//                               `replace` cells by ordinal (the place of a cell among the cells sent, from 0), `drop` cells by ordinal, `link` cells by ordinal; sent after the cells they
//                               name and before the last chunk of the sheet (which holds no cell they name), at most `chunkCells` entries each; the page holds a patch to that (`assemble.ts`): a cell is replaced, or
//                               linked, once, `replace` and `link` come before the first `drop`, and a cell that was linked is not dropped
//                    `sheet`    one worksheet without its cells (`sheet.cells` is an empty `Map`) and how many cells it had (`cellCount`); all of them come after
//                               the last `cells`, because a sheet is final only when the whole package has been read (the kept content gives it its `sheetId` last)
//                    `done`     everything that is not a sheet (workbook, styles, strings, theme, warnings, loss, kept parts) and the totals
//                    `error`    the import failed: an `ImportError`'s code and message (the only way a worker reports a failure)
//
// A `cells`, `columns` or `patch` message counts as one against the credit (`ack`). `cells`, `columns` and `patch` messages carry a sheet index that never goes down; the sheets then follow in order, 0 up; `done` is last. The assembled result (`assemble.ts`)
// is the one `importXlsx` gives: key for key and `Map` entry for entry (each sheet's `cells` map is the one in its head, filled).
// ---------------------------------------------------------------------------

export const PROTOCOL_VERSION = 4;

/**
 * Cells in one `cells` message unless the caller says otherwise. The page takes a message in one task (the browser makes the copy, the assembler checks and files the cells), which costs about
 * 5 microseconds a cell on a desktop: 2,000 cells are a task of about 10 ms on a desktop and under 50 ms on a runner four times slower (a chunk of 5,000 was 85 to 130 ms at that slowness, and a chunk of 20,000 was 100 ms and more on a desktop).
 */
export const DEFAULT_CHUNK_CELLS = 2_000;
/** What `chunkCells` is kept between (a cut-down, not an error). */
export const MIN_CHUNK_CELLS = 1;
export const MAX_CHUNK_CELLS = 1_000_000;

/** Cell chunks the worker may have posted that the page has not acknowledged, unless the caller says otherwise: a few chunks wait in the page's queue, not the whole result. */
export const DEFAULT_CREDIT = 4;
export const MAX_CREDIT = 1024;

export interface WorkerImportOptions {
  limits?: Partial<ImportLimits>;
  memoryBudget?: number;
  chunkCells: number;
  /** Run the loss scan first (when the worker can) and post its report as `loss`. */
  scan?: boolean;
  /** After the report wait for `go` before reading: the person is asked in between, and a no costs the read nothing. */
  hold?: boolean;
  /** Cell chunks in flight (see `DEFAULT_CREDIT`). */
  credit?: number;
  /** Tell the page, before each sheet's cells, whether they can be built into a model as they come (the `plan` message): the page that builds them so asks. */
  direct?: boolean;
  /** Leave the style tables, the shared strings and the theme out of the result (`SLIM_OMITTED`). */
  slim?: boolean;
}

/** What a `slim` result leaves out: the tables of the file that the cells already carry the meaning of (each cell has its own style, number format and text), and that a host which reads the sheets only never looks at. */
export const SLIM_OMITTED = ['styles', 'sharedStrings', 'theme'] as const;

export interface ImportRequest {
  v: typeof PROTOCOL_VERSION;
  type: 'import';
  bytes: Uint8Array;
  options: WorkerImportOptions;
}

export interface ReadyMessage {
  v: typeof PROTOCOL_VERSION;
  type: 'ready';
  /** This worker script can run the loss scan (`options.scan` of the request); an io worker cannot (the scan takes the editor's formula engine), a sheets-core worker can. */
  scan?: boolean;
}

export interface ScanMessage {
  v: typeof PROTOCOL_VERSION;
  type: 'scan';
  sheetsDone: number;
  sheetsTotal: number;
}

export interface LossMessage {
  v: typeof PROTOCOL_VERSION;
  type: 'loss';
  report: ImportLossReport;
}

/** The page says the person agreed: read the file (only after a `loss` the request asked to hold for). */
export interface GoMessage {
  v: typeof PROTOCOL_VERSION;
  type: 'go';
}

/** The page has taken `chunks` `cells` messages in all. */
export interface AckMessage {
  v: typeof PROTOCOL_VERSION;
  type: 'ack';
  chunks: number;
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

export interface PlanMessage {
  v: typeof PROTOCOL_VERSION;
  type: 'plan';
  index: number;
  plain: boolean;
}

export interface CellsMessage {
  v: typeof PROTOCOL_VERSION;
  type: 'cells';
  index: number;
  entries: Array<[string, SpreadsheetCell]>;
}

/**
 * A chunk of cells as columns (L10-D2): for a sheet the worker has said is plain, to a page that builds the sheet as the chunks arrive (`direct`), in place of the pairs of a `cells` message. `buffer` holds
 * `count` cells in the columns of `cell-columns.ts` (`columnBytes(count)` bytes, moved from the worker, not cloned), `text` the texts of the cells, `styles` and `formats` the lists their places name, `links` the cells of
 * the chunk that have one (by place in it, rising). It counts as a `cells` message does (the order, the credit, the cell limit, the ordinals that a patch names), a chunk that the columns cannot carry goes as `cells`.
 */
export interface ColumnsMessage {
  v: typeof PROTOCOL_VERSION;
  type: 'columns';
  index: number;
  count: number;
  buffer: ArrayBuffer;
  text: string;
  styles: SpreadsheetCellStyle[];
  formats: SpreadsheetNumberFormat[];
  links: Array<[number, string | SpreadsheetLink]>;
}

export interface PatchMessage {
  v: typeof PROTOCOL_VERSION;
  type: 'patch';
  index: number;
  patch: CellPatch;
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

export type WorkerMessage = ReadyMessage | ScanMessage | LossMessage | BeginMessage | StringsMessage | SheetMessage | PlanMessage | CellsMessage | ColumnsMessage | PatchMessage | DoneMessage | ErrorMessage;
export type PageMessage = ImportRequest | GoMessage | AckMessage;

/** `chunkCells` as a whole number from `MIN_CHUNK_CELLS` to `MAX_CHUNK_CELLS`; anything else (absent, `NaN`, not a number) is the default. */
export function resolveChunkCells(value: unknown): number {
  if (typeof value !== 'number' || !Number.isFinite(value)) return DEFAULT_CHUNK_CELLS;
  return Math.min(MAX_CHUNK_CELLS, Math.max(MIN_CHUNK_CELLS, Math.floor(value)));
}

/** `credit` as a whole number from 1 to `MAX_CREDIT`; anything else (absent, `NaN`, not a number) is `DEFAULT_CREDIT`. */
export function resolveCredit(value: unknown): number {
  if (typeof value !== 'number' || !Number.isFinite(value)) return DEFAULT_CREDIT;
  return Math.min(MAX_CREDIT, Math.max(1, Math.floor(value)));
}

/** The one thing both sides of the protocol need to be told: whether `value` is a message of this version with a `type`. */
export function isTagged(value: unknown): value is { v: number; type: string } {
  return typeof value === 'object' && value !== null && (value as { v?: unknown }).v === PROTOCOL_VERSION && typeof (value as { type?: unknown }).type === 'string';
}

/** A `Map` or `Set` by its tag, not `instanceof`: a message from another realm (a worker, a frame, a test's sandbox) carries its own `Map`. */
export const isMap = (value: unknown): value is Map<unknown, unknown> => Object.prototype.toString.call(value) === '[object Map]';

/** A typed array or view over bytes, whichever realm made it (`Uint8Array` of another realm is not `instanceof` this one's). */
export const isByteView = (value: unknown): value is ArrayBufferView => ArrayBuffer.isView(value);

/** A count: a whole number from 0 up. */
export const isCount = (value: unknown): value is number => typeof value === 'number' && Number.isInteger(value) && value >= 0;

/** Whether `value` has the shape of an `ImportLossReport` (a format and items with their text and count): a report from a worker is shown to the person, so its shape is checked, not trusted. */
export function isLossReport(value: unknown): value is ImportLossReport {
  if (typeof value !== 'object' || value === null) return false;
  const { format, items } = value as { format?: unknown; items?: unknown };
  if (typeof format !== 'string' || !Array.isArray(items)) return false;
  return items.every((item: unknown) => {
    if (typeof item !== 'object' || item === null) return false;
    const i = item as Record<string, unknown>;
    return typeof i.id === 'string' && typeof i.label === 'string' && typeof i.effect === 'string' && isCount(i.count) && (i.where === undefined || (Array.isArray(i.where) && i.where.every((w) => typeof w === 'string')));
  });
}
