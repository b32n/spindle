import {
  WorkbookImpl,
  exportToCSV,
  exportToXlsx,
  importFromCSV,
  importFromXlsx,
  DEFAULT_CSV_MAX_CHARS,
  csvTooLargeError,
  type ExportCsvOptions,
  CSV_DELIMITERS,
  decodeCsvBytes,
  type CsvDelimiter,
  inspectCsv,
  inspectXlsx,
  withRoomNote,
  IMPORT_DECLINED,
} from '@b32nio/spindle-sheets-core';
import { fileExtension, sanitizeFileName, stripExtension } from '@b32nio/spindle-shared/react';
import type { ImportLossReport } from '@b32nio/spindle-shared';

/** Formats the toolbar's Download menu can produce. */
export type SheetsExportFormat = 'xlsx' | 'csv' | 'csv-semicolon' | 'csv-quoted' | 'tsv';

export interface SheetsExportFormatInfo {
  id: SheetsExportFormat;
  label: string;
  extension: string;
  mimeType: string;
  /** The text formats: how the active sheet is written (UTF-8, no byte order mark). */
  csv?: ExportCsvOptions;
}

export const SHEETS_EXPORT_FORMATS: readonly SheetsExportFormatInfo[] = [
  {
    id: 'xlsx',
    label: 'Microsoft Excel (.xlsx)',
    extension: 'xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  },
  { id: 'csv', label: 'Comma-separated values (.csv)', extension: 'csv', mimeType: 'text/csv;charset=utf-8', csv: {} },
  { id: 'csv-semicolon', label: 'Semicolon-separated values (.csv)', extension: 'csv', mimeType: 'text/csv;charset=utf-8', csv: { delimiter: ';' } },
  { id: 'csv-quoted', label: 'CSV with every field quoted (.csv)', extension: 'csv', mimeType: 'text/csv;charset=utf-8', csv: { quoteAll: true } },
  { id: 'tsv', label: 'Tab-separated values (.tsv)', extension: 'tsv', mimeType: 'text/tab-separated-values;charset=utf-8', csv: { delimiter: '\t' } },
];

/** `accept` value for the Open file input. */
export const SHEETS_IMPORT_ACCEPT = '.xlsx,.csv,.tsv';

export interface SheetsFileImportResult {
  warnings: string[];
  /** What the file contained that could not be imported (empty `items` = nothing lost). */
  loss: ImportLossReport;
}

export interface SheetsFileExport {
  data: Uint8Array | string;
  fileName: string;
  mimeType: string;
}

/** What `exportWorkbookFile` takes besides the workbook and the format. */
export interface SheetsFileExportOptions {
  /**
   * Told about what an .xlsx export left out: a spilled array formula result over the export's caps is written as its first rows
   * only (Excel recalculates the formula and spills it in full). Called once for each of the first 20 results cut, then once with the
   * count of the others; not called when nothing was cut. Not used for `.csv`.
   */
  onWarning?: (message: string) => void;
  /** The text formats: the delimiter and quoting, over what the chosen format says (`csv-semicolon`, `tsv`, `csv-quoted`). */
  csv?: ExportCsvOptions;
}

/**
 * Build the downloadable file for `format`. XLSX covers every sheet; CSV is
 * inherently single-sheet and exports the active one.
 */
export async function exportWorkbookFile(
  workbook: WorkbookImpl,
  format: SheetsExportFormat,
  baseName: string = workbook.name,
  options: SheetsFileExportOptions = {}
): Promise<SheetsFileExport> {
  const info = SHEETS_EXPORT_FORMATS.find((f) => f.id === format);
  if (!info) throw new Error(`Unsupported export format: ${String(format)}`);
  const fileName = `${sanitizeFileName(baseName, 'Workbook')}.${info.extension}`;
  const data = format === 'xlsx' ? await exportToXlsx(workbook, { onWarning: options.onWarning }) : exportToCSV(workbook, undefined, { ...info.csv, ...options.csv });
  return { data, fileName, mimeType: info.mimeType };
}

/** Extensions that go to the XLSX reader. `.xls` is not importable, but it is answered with the reader's clear "legacy binary" error rather than "unsupported type". */
const XLSX_READER_EXTENSIONS = ['xlsx', 'xls'];

/** Extensions that go to the text importer; a `.tsv` is tab-separated unless the host says otherwise. */
const TEXT_EXTENSIONS = ['csv', 'tsv'];
const ACCEPTED_FILES = 'Open an .xlsx, .csv or .tsv file.';

const defaultDelimiter = (ext: string): CsvDelimiter => (ext === 'tsv' ? '\t' : ',');

/** A CSV over the importers' size limit is refused before it is read into memory (an error with `code` `size-limit`, like the XLSX reader's `ImportError`). */
function assertCsvSize(file: File): void {
  if (file.size > DEFAULT_CSV_MAX_CHARS) {
    throw csvTooLargeError(DEFAULT_CSV_MAX_CHARS);
  }
}

/** The text of a CSV or TSV file: the encoding is chosen by its byte order mark (see `decodeCsvBytes`), never a throw for bytes that are not valid in it. */
async function readCsvText(file: File): Promise<string> {
  return decodeCsvBytes(new Uint8Array(await file.arrayBuffer())).text;
}

type XlsxImportOptions = NonNullable<Parameters<typeof importFromXlsx>[2]>;

/**
 * What an .xlsx import can do in a worker (S20; see `documentation/import-worker.md`): `createWorker` makes the worker that reads the file off the page's thread
 * (without it the file is read on the calling thread), `onProgress` hears how far the read is, `signal` cancels it (an `ImportError` with `code` `cancelled`,
 * the workbook untouched), `memoryBudget` bounds what the read spends on cells (bytes; what it cuts is in `loss`), `applyChange` runs the swap of the workbook (the editor hands it React's `startTransition`, so the render that follows is cut into slices), and the others tune the chunks and the timeouts.
 */
export type SheetsWorkerImportOptions = Pick<XlsxImportOptions, 'createWorker' | 'onProgress' | 'signal' | 'memoryBudget' | 'chunkCells' | 'credit' | 'sliceMs' | 'applyChange' | 'startTimeoutMs' | 'stallTimeoutMs'>;

/** What `importWorkbookFile` takes besides the file. */
export interface SheetsFileImportOptions extends SheetsWorkerImportOptions {
  /**
   * The XLSX reader's limits (a partial `ImportLimits`: `maxTotalCells`, `maxSheets`, `maxScannedElements`, `maxRanges`...; see the
   * type in `@b32nio/spindle-io` and `documentation/import-loss.md`) over the defaults. What a limit cuts from the file is in the
   * `loss` the import returns (id `xlsx.package.sizeLimit`), which names the option that raises it. Not used for `.csv`.
   */
  limits?: NonNullable<Parameters<typeof importFromXlsx>[2]>['limits'];
  /**
   * The most cells the array formulas of one sheet may cover on load (default 1,000,000): past it a formula is kept as its saved
   * result and the `loss` says so (`xlsx.package.sizeLimit`). Raising it costs memory and time in proportion (see
   * `documentation/import-loss.md`). Not used for `.csv`.
   */
  maxArrayCells?: number;
  /**
   * The most distinct cell formats, and as many number formats, an .xlsx import puts in the workbook (default 65,536; Excel stops at
   * 64,000): the cells that use the others come in without their formatting and the `loss` says so (`xlsx.package.sizeLimit`). Not used for `.csv`.
   */
  maxStyles?: number;
  /**
   * Recalculate every formula the engine can evaluate when an .xlsx opens (default `false`: the results saved in the file are shown
   * and a formula is recalculated when a cell it refers to changes or it is edited). Formulas the engine cannot evaluate keep their
   * saved result either way. Not used for `.csv`.
   */
  recalculateOnLoad?: boolean;
  /**
   * Required (`true`) when `workbook` is in a shared room: opening a file there replaces the shared workbook for everyone, so `importWorkbookFile` refuses (an error with
   * `code` `room-replace-unconfirmed`, the workbook untouched) unless the caller says the people who would lose it were asked: pass what `inspectWorkbookFile(file, { inRoom: true })`
   * and your confirmation produced. Ignored for a workbook that is not shared.
   */
  replaceSharedWorkbook?: boolean;
  /**
   * Asked once the loss scan of the file is done and before anything is read (the editor's "Import anyway / Cancel"): `true` goes on, `false` ends the import with an error whose `code` is
   * `declined`, the workbook untouched. The report is what `inspectWorkbookFile(file, { inRoom })` gives, so a host that uses this does not call it first: the scan runs once, off the
   * page's thread when `createWorker` is the worker of `@b32nio/spindle-sheets-core/import-worker`. Absent: the import goes on without asking.
   */
  confirmLoss?: (report: ImportLossReport) => ImportAnswer | Promise<ImportAnswer>;
  /** What separates the fields of a `.csv` or `.tsv` (default comma, tab for `.tsv`). The answer of `confirmLoss` may name another (`{ delimiter }`, from the `csv.delimiter` item of the report). */
  csvDelimiter?: CsvDelimiter;
}

/** What `confirmLoss` answers: `false` declines, `true` goes on, `{ delimiter }` goes on and reads a `.csv` / `.tsv` with that delimiter (the one the `csv.delimiter` item of the report named). */
export type ImportAnswer = boolean | { delimiter: CsvDelimiter };

/** What `importWorkbookFile` throws when `confirmLoss` says no (an `ImportError` by shape, as `importFromXlsx` throws for an .xlsx). */
const declined = (): Error => Object.assign(new Error('The import was declined.'), { name: 'ImportError', code: IMPORT_DECLINED });

/** The options of the worker that were given (an absent one stays absent: the reader's own defaults apply). */
export function workerOptions(options: SheetsWorkerImportOptions): SheetsWorkerImportOptions {
  const out: SheetsWorkerImportOptions = {};
  for (const key of ['createWorker', 'onProgress', 'signal', 'memoryBudget', 'chunkCells', 'credit', 'sliceMs', 'applyChange', 'startTimeoutMs', 'stallTimeoutMs'] as const) {
    if (options[key] !== undefined) (out as Record<string, unknown>)[key] = options[key];
  }
  return out;
}

/**
 * Replace `workbook`'s contents with the file's contents. Format is chosen by
 * extension: .xlsx and the legacy .xls go to the XLSX reader (which answers .xls
 * with a legacy-binary `ImportError`), .csv to the CSV importer; anything else is
 * rejected. The file is only ever read locally. An unsafe or unreadable file
 * throws an `ImportError` (with a `code`) and leaves the workbook as it was.
 */
export async function importWorkbookFile(workbook: WorkbookImpl, file: File, options: SheetsFileImportOptions = {}): Promise<SheetsFileImportResult> {
  // (a file replaces a shared workbook for everyone in the room: not without the caller saying it was confirmed, whatever the host did or did not pass to `inspectWorkbookFile`)
  if (workbook.getCollabHandle() !== null && options.replaceSharedWorkbook !== true) {
    throw Object.assign(new Error('This workbook is shared: opening a file replaces it for everyone in the room. Confirm first (inspectWorkbookFile with inRoom), then pass replaceSharedWorkbook: true.'), {
      name: 'ImportError',
      code: 'room-replace-unconfirmed',
    });
  }
  const ext = fileExtension(file.name);
  if (XLSX_READER_EXTENSIONS.includes(ext)) {
    // (the bytes are this function's own, read from the file and used by nothing else: they go to the worker by transfer, so the file is held once)
    return importFromXlsx(new Uint8Array(await file.arrayBuffer()), workbook, {
      transferBytes: true,
      ...(options.confirmLoss ? { confirmLoss: async (report: ImportLossReport) => Boolean(await options.confirmLoss?.(report)) } : {}),
      ...(options.limits ? { limits: options.limits } : {}),
      ...(options.maxArrayCells !== undefined ? { maxArrayCells: options.maxArrayCells } : {}),
      ...(options.maxStyles !== undefined ? { maxStyles: options.maxStyles } : {}),
      ...(options.recalculateOnLoad ? { recalculateOnLoad: true } : {}),
      ...workerOptions(options),
    });
  }
  if (TEXT_EXTENSIONS.includes(ext)) {
    // "Open" semantics: build a fresh single-sheet workbook from the CSV and
    // swap it in, rather than merging into whatever was open before.
    assertCsvSize(file);
    workbook._assertRoomReplaceable();
    const scratch = new WorkbookImpl(workbook.id, stripExtension(file.name) || workbook.name);
    const text = await readCsvText(file);
    const inRoom = workbook.getCollabHandle() !== null;
    const scan = (delimiter: CsvDelimiter) => (inRoom ? withRoomNote(inspectCsv(text, delimiter)) : inspectCsv(text, delimiter));
    const chosen = options.csvDelimiter ?? defaultDelimiter(ext);
    let loss = scan(chosen);
    const answer = options.confirmLoss ? await options.confirmLoss(loss) : true;
    if (!answer) throw declined();
    // (accepting the delimiter the report offered: the file is read with it, and the report that comes back is the one for that reading)
    const delimiter = typeof answer === 'object' && CSV_DELIMITERS.includes(answer.delimiter) ? answer.delimiter : chosen;
    if (delimiter !== chosen) loss = scan(delimiter);
    importFromCSV(text, scratch.getSheet(), { delimiter });
    workbook.setData(scratch.getData());
    // (a shared workbook: the file becomes the room's content for everyone, as an .xlsx does)
    workbook._mirrorLoadToRoom();
    return { warnings: [], loss };
  }
  throw new Error(`Unsupported file type: ".${ext || '?'}". ${ACCEPTED_FILES}`);
}

/**
 * Headless pre-check for "Open": what importing `file` would lose, without touching the
 * workbook. Hosts that render their own confirmation call this, show `describeImportLoss(report)`
 * when `hasImportLoss(report)`, and only then call `importWorkbookFile`. The scan runs on the
 * calling thread here, and `importWorkbookFile` scans again; the editor itself does neither: it
 * passes `confirmLoss` to `importWorkbookFile`, which scans once, in the worker, and asks. `inRoom` (the workbook is in a shared room) adds that the file replaces the shared workbook for everyone.
 */
export async function inspectWorkbookFile(file: File, options: { inRoom?: boolean; csvDelimiter?: CsvDelimiter } = {}): Promise<ImportLossReport> {
  const ext = fileExtension(file.name);
  // (`inRoom`: the workbook is shared, and the file replaces the shared workbook for everyone: the report says so before it does)
  if (XLSX_READER_EXTENSIONS.includes(ext)) return inspectXlsx(new Uint8Array(await file.arrayBuffer()), { inRoom: options.inRoom === true });
  if (TEXT_EXTENSIONS.includes(ext)) {
    assertCsvSize(file);
    const loss = inspectCsv(await readCsvText(file), options.csvDelimiter ?? defaultDelimiter(ext));
    return options.inRoom === true ? withRoomNote(loss) : loss;
  }
  throw new Error(`Unsupported file type: ".${ext || '?'}". ${ACCEPTED_FILES}`);
}
