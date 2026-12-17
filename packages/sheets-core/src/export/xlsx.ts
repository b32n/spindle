import type { DetectXlsxLossOptions, ImportLossItem, ImportLossReport, SpreadsheetExportMetadata, XlsxWorkbookInfo } from '@b32nio/spindle-shared/export/xlsx';
import type { ImportInWorkerOptions, ImportProgress, ImportScan } from '@b32nio/spindle-io/xlsx';

// The XLSX reader/writer lives in the separate @b32nio/spindle-io package; load it on first use so
// hosts that never open or save the format don't pay for its dependencies.
const loadIo = () => import('@b32nio/spindle-io/xlsx');
import type {
  SpreadsheetCell,
  SpreadsheetCommentThread,
  SpreadsheetDefaultFormat,
  SpreadsheetImportResult,
  SpreadsheetMergedRange,
  SpreadsheetSheet,
} from '@b32nio/spindle-shared/export/xlsx';
import type { Cell, LineFormat, Range, SheetData, Sheet, SortExtra, WorkbookData } from '../types';
import { sanitizeHyperlink } from '../filters';
import { filtersIn, filtersOut, type FiltersIn } from './xlsx-filters';
import { MAX_FILTER_EVALUATIONS } from '../features/filter';
import { MAX_DEFINED_NAMES, cellCountOf, isKeptBuiltinName, takeCellChunks, usableDefinedNames, type DefinedNameSupport } from '@b32nio/spindle-shared';
import type { DefinedNameData } from '../defined-names';
import { sanitizeCalcSettings, sanitizeTabColor, sanitizeVisibility, sanitizeZoom } from '../sheet-properties';
import type { WorkbookImpl } from '../workbook';
import { SLICE_CELLS, openPace, runPaced, type Steps } from '../slices';
import type { SheetImpl } from '../sheet';
import { StreamedSheet } from './xlsx-streamed';
import { MAX_SHARED_COMMENTS, MAX_SHARED_COMMENTS_PER_THREAD, MAX_SHARED_COMMENT_CHARS, MAX_SHARED_THREADS } from '../comments';
import { StylePool } from '../style-pool';
import { FormatPool } from '../format-pool';
import { generateId } from '../utils/id';
import { parseCellKeyInto } from '../utils/cell-key';
import { toExcelNumberFormatCode } from './xlsx-number-format';
import type { DateSystem } from '../number-format';
import { resolveMaxStyles, StyleImport, toDefaultFormat, toSpreadsheetStyle } from './xlsx-style';
import { toEditorThread, toFileThread } from './xlsx-comments';
import { exportSheetNames, renameSheetsInFormulaText } from './xlsx-sheet-names';
import { unfollowedKept } from '../kept-resolve';
import { anchorSheets, keptAnchorItem, keptForExport, opaqueDroppedItems, opaqueOfResult, roomObjectsItem, roomPartsItem } from './xlsx-opaque';
import { foldSheetName } from '../sheet-names';
import { cfCutItem, exportCfBlocks, importCfBlocks, mapCfBlockFormulas, roomCfItem } from './xlsx-conditional-format';
import { dvCutItem, exportDvRules, importDvRules, mapDvFormulaTexts, roomDvItem } from './xlsx-data-validation';
import { HOLD_CELLS, type InternalImportOptions } from './xlsx-internal';
import { lossOptionsFor } from './xlsx-loss-options';
import { definedNameSupport, modelFormula, multiCellDefinedNames, parseRange, spanRef, withoutImplicitIntersection } from './xlsx-formulas';

type IoXlsx = Awaited<ReturnType<typeof loadIo>>;

/**
 * Loads the XLSX reader and writer now (they are loaded on first use otherwise), so the first Open or Download does not pay for evaluating them, which on a page that serves the
 * modules one by one is a task of hundreds of milliseconds. The editor calls it when its toolbar offers file actions; a host that opens files by itself may call it at idle. Never
 * rejects: a failure shows when the file is opened.
 */
export function preloadXlsxImport(): Promise<void> {
  return loadIo().then(
    () => undefined,
    () => undefined
  );
}

/** What `exportToXlsx` takes. */
export interface ExportToXlsxOptions {
  /**
   * The most cells of one array formula's result written to the file (default 1,000,000, `DEFAULT_MAX_ARRAY_CELLS`): a spilled
   * region over it is written as its first rows only, with the formula's range cut to match, so Excel (which recalculates
   * the formula) still spills it in full. Each region cut is reported to `onWarning`.
   */
  maxArrayCells?: number;
  /**
   * The most cells of array formula results written to the file in all, over every formula and sheet of the workbook (default
   * 1,000,000, `DEFAULT_MAX_ARRAY_CELLS`): once it is used up, the next spilled regions are cut like one over `maxArrayCells` (each
   * keeps at least its first cell). Many results under `maxArrayCells` therefore cannot add up to more than this.
   */
  maxTotalArrayCells?: number;
  /**
   * Told about what the export left out (a spilled region over `maxArrayCells` or the budget of `maxTotalArrayCells`), once for each
   * of the first 20, then once with the count of the others.
   */
  onWarning?: (message: string) => void;
  /**
   * What the package says about itself (`docProps`: title, creator, application, dates). The export reads no clock: a package has the dates given
   * here and none otherwise, so the same workbook gives the same bytes. The application is `Spindle` unless named.
   */
  metadata?: SpreadsheetExportMetadata;
}

/** What the export has left of its array budget and how many cuts it has reported (shared by every sheet of one export). */
interface ExportArrayState {
  maxArrayCells: number;
  remaining: number;
  /** What is left of the work the export may do to find the stored cells inside array ranges (the file chooses the ranges): the workbook's budget again. */
  marking: number;
  cuts: number;
  /** The comment threads whose row or column was deleted (they have no cell to be written at): counted over every sheet and reported once. */
  orphanThreads: number;
  onWarning?: (message: string) => void;
  /** The names (upper-cased) that can be more than one cell: `@` goes before one in a legacy formula on import and comes off again here. */
  multiCellNames: ReadonlySet<string>;
}

/** The warnings of one export that are worded one by one; the cuts after them are counted in one last message. */
const MAX_EXPORT_WARNINGS = 20;

export async function exportToXlsx(workbook: WorkbookImpl, options: ExportToXlsxOptions = {}): Promise<Uint8Array> {
  const state: ExportArrayState = {
    maxArrayCells: options.maxArrayCells ?? DEFAULT_MAX_ARRAY_CELLS,
    remaining: options.maxTotalArrayCells ?? DEFAULT_MAX_ARRAY_CELLS,
    marking: options.maxTotalArrayCells ?? DEFAULT_MAX_ARRAY_CELLS,
    cuts: 0,
    orphanThreads: 0,
    onWarning: options.onWarning,
    multiCellNames: multiCellDefinedNames(workbook.getDefinedNames()),
  };
  const sheetIds = Array.from(workbook.sheets.keys());
  const sheets = sheetIds.map((id) => toSpreadsheetSheet(workbook, workbook.sheets.get(id)!, state));
  if (state.cuts > MAX_EXPORT_WARNINGS) state.onWarning?.(`${state.cuts - MAX_EXPORT_WARNINGS} more array formula results were cut in the same way.`);
  if (state.orphanThreads > 0) state.onWarning?.(`${state.orphanThreads} comment thread(s) are not in the file: the row or column they were on has been deleted, so they have no cell to be written at (the workbook in the editor still holds them).`);
  const sheetRenames = nameSheetsForFile(sheets, options.onWarning);
  // what the workbook keeps as written, with its ranges where the rows and columns are now (the sheets' names are the ones the file gets), and what did not follow told
  const fileNames = new Map<string, string>();
  sheetIds.forEach((id, i) => fileNames.set(id, sheets[i].name));
  const kept = await keptForExport(workbook, fileNames);
  for (const message of kept.warnings) options.onWarning?.(message);
  sheetIds.forEach((id, i) => {
    const opaque = kept.resolved.sheets.get(id);
    if (opaque !== undefined) sheets[i].opaque = opaque;
  });
  const activeSheetIndex = sheetIds.indexOf(workbook.activeSheetId);
  // the defined names (and print areas and titles): the formulas of the file use the sheet names the file has
  const definedNames = workbook.getDefinedNames().map((name) => ({
    name: name.name,
    formula: sheetRenames ? renameSheetsInFormulaText(name.refersTo, sheetRenames) : name.refersTo,
    ...(name.scope === undefined ? {} : { sheetIndex: sheetIds.indexOf(name.scope) }),
    ...(name.hidden ? { hidden: true } : {}),
    ...(name.comment === undefined ? {} : { comment: name.comment }),
  }));
  const { exportXlsx } = await loadIo();
  return exportXlsx({
    sheets,
    activeSheetIndex: activeSheetIndex >= 0 ? activeSheetIndex : undefined,
    // the date system and the calculation settings go back as the file had them (cell serials are never shifted)
    ...(workbook.date1904 ? { date1904: true } : {}),
    ...(workbook.calcSettings ? { calc: workbook.calcSettings } : {}),
    ...(definedNames.length > 0 ? { definedNames } : {}),
    ...(options.onWarning ? { onWarning: options.onWarning } : {}),
    ...(options.metadata ? { metadata: options.metadata } : {}),
    // what the workbook keeps as written: the graph and the bytes of the kept parts (each sheet's own elements are on its sheet)
    ...kept.workbook,
  });
}

/**
 * The file format allows fewer names than the model holds (31 characters, none of `[ ] : * ? / \`, no apostrophe at either end, not
 * "History", no two alike in any case): each sheet gets a name that fits, the formulas of the file use the names the file has, and each
 * change is reported to `onWarning` (the first 20 one by one, then counted). The workbook in the editor keeps its names.
 */
function nameSheetsForFile(sheets: SpreadsheetSheet[], onWarning?: (message: string) => void): Map<string, string> | undefined {
  const { names, renamed } = exportSheetNames(sheets.map((sheet) => sheet.name));
  if (renamed.length === 0) return undefined;
  const renames = new Map(renamed.map(({ from, to }) => [foldSheetName(from), to]));
  sheets.forEach((sheet, i) => {
    sheet.name = names[i];
    for (const cell of sheet.cells.values()) if (cell.formula) cell.formula = renameSheetsInFormulaText(cell.formula, renames);
    // (the formulas of the conditional format rules name the sheets as the file does too)
    if (sheet.conditionalFormats) mapCfBlockFormulas(sheet.conditionalFormats, (text) => renameSheetsInFormulaText(text, renames));
    // (and those of the data validations)
    if (sheet.dataValidations) mapDvFormulaTexts(sheet.dataValidations, (text) => renameSheetsInFormulaText(text, renames));
  });
  renamed.slice(0, MAX_EXPORT_WARNINGS).forEach(({ from, to }) => onWarning?.(`The sheet "${from.slice(0, 64)}" is named "${to}" in the file: a name has at most 31 characters, none of [ ] : * ? / \\, no apostrophe at either end, is not "History" and differs from every other name in upper and lower case.`));
  if (renamed.length > MAX_EXPORT_WARNINGS) onWarning?.(`${renamed.length - MAX_EXPORT_WARNINGS} more sheets were renamed in the file in the same way.`);
  return renames;
}

function toSpreadsheetSheet(workbook: WorkbookImpl, sheet: Sheet, state: ExportArrayState): SpreadsheetSheet {
  const stylePool = workbook.getStylePool();
  const formatPool = workbook.getFormatPool();
  const cells = new Map<string, SpreadsheetCell>();

  const formulas: Array<[number, number, Cell, SpreadsheetCell]> = [];
  for (const [row, col, cell] of sheet.entries()) {
    const out = toSpreadsheetCell(cell, stylePool, formatPool);
    cells.set(`${row}:${col}`, out);
    if (cell.formula) formulas.push([row, col, cell, out]);
  }

  // The array formulas are taken in sheet position (row by row, left to right), so which of them the workbook's budget cuts does not
  // depend on the order the cells were stored in.
  formulas.sort((a, b) => a[0] - b[0] || a[1] - b[1]);
  for (const [row, col, cell, out] of formulas) {
    // an array formula is written as one over its extent: the file's (cached-only) or the engine's live spill region
    const region = workbook.getSpillRegion(sheet.id, row, col);
    let span = region ?? cell.arraySpan;
    let written = region;
    if (region) {
      const allowed = Math.min(state.maxArrayCells, state.remaining);
      let cells = region.rows * region.cols;
      if (cells > allowed) {
        // a result over the cap (or what is left of the workbook's budget) is written as its first rows; the range says what is written, and Excel spills the rest when it recalculates
        const cols = Math.min(region.cols, Math.max(1, allowed));
        const rows = Math.min(region.rows, Math.max(1, Math.floor(allowed / cols)));
        span = { rows, cols };
        written = { ...region, rows, cols };
        cells = rows * cols;
        if (state.cuts++ < MAX_EXPORT_WARNINGS) {
          const why = region.rows * region.cols > state.maxArrayCells ? `is over ${state.maxArrayCells} cells` : `does not fit in the ${state.remaining} cells left of the workbook's budget for array formula results`;
          state.onWarning?.(`${sheet.name.slice(0, 64)}!${spanRef(row, col, 1, 1)}: the array formula's result (${region.rows} x ${region.cols} cells) ${why}, so only its first ${rows} x ${cols} are written to the file.`);
        }
      }
      state.remaining = Math.max(0, state.remaining - cells);
    }
    // without an array or dynamic-array mark the `@` before a range operand (legacy intersection) goes out as the file had it: a bare range
    if (!span && out.formula && !out.cachedOnly) out.formula = withoutImplicitIntersection(out.formula, state.multiCellNames);
    if (span) {
      out.arrayRef = spanRef(row, col, span.rows, span.cols);
      // a dynamic array (one the file marked, or a formula typed here that spills) goes back as one; an array formula the file had
      // without the dynamic mark (legacy, entered with Ctrl+Shift+Enter) stays legacy even when the engine now spills it
      if (!cell.arraySpan || cell.arraySpan.spill) out.dynamicArray = true;
    }
    if (written) {
      // the spilled cells are not stored cells: they are written as the values the file keeps next to an array formula
      for (let r = 0; r < written.rows; r++) {
        for (let c = 0; c < written.cols; c++) {
          if (r === 0 && c === 0) continue;
          cells.set(`${row + r}:${col + c}`, { value: toFileValue(written.values[r][c] as SpreadsheetCell['value']), inArray: true });
        }
      }
    } else if (span) markArrayMembers(cells, row, col, span, state);
  }

  const columnStyles = defaultFormats(sheet.config.colStyles, (id) => sheet.getColIndex(id), stylePool, formatPool);
  const rowStyles = defaultFormats(sheet.config.rowStyles, (id) => sheet.getRowIndex(id), stylePool, formatPool);

  // The widths and heights the sheet has of its own are written, and nothing else: a column or row that has the sheet's default is left out, so the
  // file says what the sheet says and a sheet read from a file that gave no size reads back without one (the writer needs no size for a column or row).
  const columnWidths = new Map<number, number>();
  const hiddenCols = new Set<number>();
  for (const id of [...(sheet.config.colWidths?.keys() ?? []), ...(sheet.config.hiddenCols ?? [])]) {
    const col = sheet.getColIndex(id);
    if (col === undefined) continue;
    if (sheet.config.colWidths?.has(id)) columnWidths.set(col, sheet.getColWidth(col));
    if (sheet.isColHidden(col)) hiddenCols.add(col);
  }

  const rowHeights = new Map<number, number>();
  const hiddenRows = new Set<number>();
  for (const id of [...(sheet.config.rowHeights?.keys() ?? []), ...(sheet.config.hiddenRows ?? [])]) {
    const row = sheet.getRowIndex(id);
    if (row === undefined) continue;
    if (sheet.config.rowHeights?.has(id)) rowHeights.set(row, sheet.getRowHeight(row));
    if (sheet.isRowHidden(row)) hiddenRows.add(row);
  }

  // the filter, the sort, and the rows the filters hide (a file stores a filtered sheet as hidden rows)
  const filterOut = filtersOut(sheet, { formats: workbook.getFormatPool(), dateSystem: workbook.date1904 ? 1904 : 1900 });
  for (const row of filterOut.filterHidden) hiddenRows.add(row);

  const mergedRanges: SpreadsheetMergedRange[] = sheet.getMergedRegions().map((r) => ({
    startRow: r.startRow,
    startCol: r.startCol,
    endRow: r.endRow,
    endCol: r.endCol,
  }));

  // the comment threads, by the cells their anchors now name (a thread whose row or column was deleted has no cell: it is not written and is counted for one warning)
  const threads: SpreadsheetCommentThread[] = [];
  for (const thread of sheet.comments.getThreads()) {
    const row = sheet.getRowIndex(thread.anchor.rowId);
    const col = sheet.getColIndex(thread.anchor.colId);
    if (row !== undefined && col !== undefined) threads.push(toFileThread(thread, row, col));
    else state.orphanThreads++;
  }

  // the conditional formats, by where their ranges are now, their formulas as text relative to the cell their first range starts at
  const conditionalFormats = exportCfBlocks(sheet, workbook._sheetResolver());
  // the data validations, by where their ranges are now, their formulas as text relative to the cell their first range starts at
  const dataValidations = exportDvRules(sheet, workbook._sheetResolver());

  return {
    name: sheet.name,
    cells,
    columnWidths,
    rowHeights,
    hiddenCols,
    hiddenRows,
    columnStyles,
    rowStyles,
    // only a default that is not the editor's is written: the file then says what the sheet has, and a sheet with the editor's reads back the same
    defaultColumnWidth: sheet.config.defaultColWidth !== undefined && sheet.config.defaultColWidth !== DEFAULT_COL_WIDTH ? sheet.config.defaultColWidth : undefined,
    defaultRowHeight: sheet.config.defaultRowHeight !== undefined && sheet.config.defaultRowHeight !== DEFAULT_ROW_HEIGHT ? sheet.config.defaultRowHeight : undefined,
    frozenRows: sheet.getFrozenRows(),
    frozenCols: sheet.getFrozenCols(),
    // the sheet properties go back only when the sheet has them, so a sheet that has none reads back without (the editor's defaults are not spelled out)
    ...(sheet.config.visibility === undefined || sheet.config.visibility === 'visible' ? {} : { visibility: sheet.config.visibility }),
    ...(sheet.config.tabColor === undefined ? {} : { tabColor: sheet.config.tabColor }),
    ...(sheet.config.zoom === undefined || sheet.config.zoom === 100 ? {} : { zoom: sheet.config.zoom }),
    ...(sheet.config.showGridLines === false ? { showGridLines: false } : {}),
    ...(sheet.config.rtl === true ? { rtl: true } : {}),
    mergedRanges,
    ...(conditionalFormats ? { conditionalFormats } : {}),
    ...(dataValidations ? { dataValidations } : {}),
    ...(dataValidations && sheet.getDvSettings() ? { dataValidationSettings: { ...sheet.getDvSettings() } } : {}),
    ...(filterOut.autoFilter ? { autoFilter: filterOut.autoFilter } : {}),
    ...(filterOut.sortState ? { sortState: filterOut.sortState } : {}),
    ...(threads.length > 0 ? { threads } : {}),
  };
}

/** The editor's default column width and row height (pixels): a sheet that has none of its own is written with them. */
const DEFAULT_COL_WIDTH = 100;
const DEFAULT_ROW_HEIGHT = 20;

/** The default formats of a sheet's columns or rows (`config.colStyles` / `rowStyles`, by stable id) by current index; `undefined` when there are none. */
function defaultFormats(
  lines: Map<string, LineFormat> | undefined,
  indexOf: (id: string) => number | undefined,
  stylePool: ReturnType<WorkbookImpl['getStylePool']>,
  formatPool: ReturnType<WorkbookImpl['getFormatPool']>
): Map<number, SpreadsheetDefaultFormat> | undefined {
  if (!lines) return undefined;
  const out = new Map<number, SpreadsheetDefaultFormat>();
  for (const [id, line] of lines) {
    const index = indexOf(id);
    const format = index === undefined ? undefined : toDefaultFormat(line, stylePool, formatPool);
    if (index !== undefined && format) out.set(index, format);
  }
  return out.size > 0 ? out : undefined;
}

/**
 * The stored cells inside the range of an array formula that is written from the file's own cells (cached-only, or not evaluated) hold
 * the results the file saved: an error among them goes back as an error value. The search is bounded for the whole export (a file can
 * give thousands of formulas ranges of millions of cells), so past it such cells keep the text of the error.
 */
function markArrayMembers(cells: Map<string, SpreadsheetCell>, row: number, col: number, span: { rows: number; cols: number }, state: ExportArrayState): void {
  const area = span.rows * span.cols;
  const cost = Math.min(area, cells.size);
  if (cost > state.marking) return;
  state.marking -= cost;
  const mark = (key: string) => {
    const member = cells.get(key);
    if (member && !member.formula) member.inArray = true;
  };
  if (area <= cells.size) {
    for (let r = 0; r < span.rows; r++) for (let c = 0; c < span.cols; c++) if (r + c > 0) mark(`${row + r}:${col + c}`);
    return;
  }
  for (const key of cells.keys()) {
    const [r, c] = key.split(':').map(Number);
    if (r >= row && r < row + span.rows && c >= col && c < col + span.cols && r + c > row + col) mark(key);
  }
}

function toSpreadsheetCell(
  cell: Cell,
  stylePool: ReturnType<WorkbookImpl['getStylePool']>,
  formatPool: ReturnType<WorkbookImpl['getFormatPool']>
): SpreadsheetCell {
  const out: SpreadsheetCell = { value: cell.value };
  // A formula's saved result must be a value Excel knows. An engine message such as
  // "#NAME? Function X not found" is reduced to its error code, and the "#ERROR! ..." of a
  // formula that does not parse is not written at all (the formula has no result).
  if (cell.formula && !cell.cachedOnly) out.value = toFileValue(cell.value);
  if (cell.formula) out.formula = cell.formula.startsWith('=') ? cell.formula.slice(1) : cell.formula;
  // a formula the engine could not evaluate goes back as it came: its text exactly, next to the result the file saved
  if (cell.formula && cell.cachedOnly) out.cachedOnly = true;
  if (cell.hyperlink) out.hyperlink = cell.hyperlink;
  if (cell.styleId) {
    const style = stylePool.get(cell.styleId);
    if (style) out.style = toSpreadsheetStyle(style);
  }
  if (cell.formatId) {
    const format = formatPool.get(cell.formatId);
    if (format) out.numberFormat = { code: toExcelNumberFormatCode(format) };
  }
  return out;
}

/** A value as the file stores it: an engine error message (`#NAME? Function X not found`) is reduced to its code, a parse failure is no value. */
function toFileValue(value: SpreadsheetCell['value']): SpreadsheetCell['value'] {
  // the engine's result of 1/0 or SQRT(-1) inside an array is not stored as an error until it is a scalar: the file has no infinities
  if (typeof value === 'number' && !Number.isFinite(value)) return Number.isNaN(value) ? '#NUM!' : '#DIV/0!';
  if (typeof value === 'string' && value.startsWith('#')) {
    if (value.startsWith('#ERROR!')) return null;
    if (value.includes(' ')) return value.split(' ')[0];
  }
  return value;
}

// ---------------------------------------------------------------------------
// Import
// ---------------------------------------------------------------------------

/**
 * What `importFromXlsx` takes: the reader's options (`limits`, `memoryBudget`), the worker's (`createWorker`, `onProgress`, `signal`, `chunkCells`, the timeouts: see
 * `ImportInWorkerOptions`; with no `createWorker` the file is read on the calling thread), and whether to recalculate every formula the engine can evaluate instead of
 * keeping the results the file saved.
 */
export type ImportFromXlsxOptions = Omit<ImportInWorkerOptions, 'scan' | 'onProgress'> & {
  /** Called as the import advances: the worker's phases (`ImportProgress`: `start`, `scan`, `cells`, `finish`) and then the build of the model (`ImportBuildProgress`). A throw from it is ignored. */
  onProgress?: (progress: ImportProgress | ImportBuildProgress) => void;
  /**
   * Asked once the loss scan has found what the file would lose, before anything is read (the editor's dialog): `true` goes on, `false` ends the import with an `ImportError` whose
   * `code` is `declined` (nothing was read or changed). The report is what `inspectXlsx` gives (with the room note when the workbook is shared). Absent: the import goes on. The scan runs
   * once, here, where it is cheapest: in the worker, beside the read, when the worker script is the one of this package (`@b32nio/spindle-sheets-core/import-worker`); else on this thread.
   */
  confirmLoss?: (report: ImportLossReport) => boolean | Promise<boolean>;
  /**
   * How long, in milliseconds, the build of the model may hold the page's thread before it returns to the event loop (default 5, `SLICE_MS`; a negative or non-finite value is the default). The build checks the
   * time every 1,024 cells, so a slice is this long plus that much work: about 1 to 3 ms on a desktop, more on a slow device. A smaller value paints more often and takes a little longer.
   */
  sliceMs?: number;
  /**
   * Runs the change of the workbook: the swap to the file's content and what announces it (the workbook's events, which a host that renders on them answers with updates of its own), in one call
   * to `run`, made at once and on this thread, once. A host that renders in slices (React's `startTransition`) passes its own, so the render that follows the swap is cut into slices too instead of
   * being one task of the page's thread (the swap is not: the model is whole when `run` returns, and this function returns after it). A throw from the change is thrown by this function as it is.
   * Absent: `run` is called as it is.
   */
  applyChange?: (run: () => void) => void;
  /**
   * Recalculate every formula the engine can evaluate on load (default `false`: the file's saved results are shown and a formula
   * is recalculated when a precedent changes or the user edits it). A formula the engine cannot evaluate keeps its saved
   * result either way.
   */
  recalculateOnLoad?: boolean;
  /**
   * The most cells the array formulas of one sheet may cover on load (default 1,000,000, `DEFAULT_MAX_ARRAY_CELLS`: the file chooses
   * the ranges). A sheet whose array formulas would cover more keeps the rest as cached-only formulas (one cell, the saved result),
   * reported as `xlsx.package.sizeLimit` (`array formula(s) kept as saved values`).
   */
  maxArrayCells?: number;
  /**
   * The most distinct cell formats (styles), and as many distinct number formats, an import puts in the workbook's pools (default
   * 65,536, `MAX_IMPORTED_STYLES`; Excel itself stops at 64,000 cell formats). A file with more keeps the first ones: the cells and the
   * column and row defaults of the others are imported without that formatting (lost), reported as `xlsx.package.sizeLimit`. A fraction is
   * cut down, a negative number is 0, and a value that is no finite number (NaN, Infinity) leaves the default (`resolveMaxStyles`).
   */
  maxStyles?: number;
};

/**
 * How far the build of the workbook's model has got once the file is read (`onProgress`): `model` converts the file's cells into the editor's, `load` puts them in a workbook of its own,
 * `done` of `total` cells. Both run in slices of a few milliseconds, between which the page paints and takes input; a cancel stops the build between slices and leaves the workbook as it was.
 */
export interface ImportBuildProgress {
  phase: 'build';
  stage: 'model' | 'load';
  done: number;
  total: number;
}

/** The `code` of the error `importFromXlsx` throws when `confirmLoss` says no. */
export const IMPORT_DECLINED = 'declined';

/**
 * Replace `workbook`'s entire contents with what's in the xlsx file at
 * `bytes` — every existing sheet is discarded, matching what "import a file"
 * should mean. Merges are applied after the bulk load via the live
 * `mergeCellsBulk` (the same result as `mergeCells` for each, in O(n log^2 n) and without history) rather than through setData's
 * config, since merged regions (unlike cells/widths/heights) only accept stable row/col IDs, not the numeric indices this adapter
 * otherwise works in. Overlapping merges (Excel writes none) are resolved as one by one would: the later wins.
 *
 * Throws an `ImportError` (from `@b32nio/spindle-io/xlsx`, with a `code`) for a file that cannot or must not be opened:
 * encrypted, legacy binary, not a package, over the limits (`options.limits`), or corrupt. The workbook is left untouched.
 *
 * `loss` is what the file holds that the editor cannot take (the detector's items) and, with id `xlsx.package.sizeLimit`, what the
 * import limits cut from it (cells past `maxTotalCells`, sheets past `maxSheets`...), each naming the option that raises the limit.
 */
export async function importFromXlsx(
  bytes: Uint8Array,
  workbook: WorkbookImpl,
  options: ImportFromXlsxOptions = {}
): Promise<{ warnings: string[]; loss: ImportLossReport }> {
  // (a room that has been replaced as often as it can be refuses before anything is read or changed)
  workbook._assertRoomReplaceable();
  const io = await loadIo();
  const { recalculateOnLoad, maxArrayCells = DEFAULT_MAX_ARRAY_CELLS, maxStyles: maxStylesOption, confirmLoss, sliceMs, applyChange, onProgress, ...readerOptions } = options;
  const holdCells = (options as InternalImportOptions)[HOLD_CELLS] === true;
  const maxStyles = resolveMaxStyles(maxStylesOption);
  const inRoom = workbook.getCollabHandle() !== null;
  const tell = (progress: ImportProgress | ImportBuildProgress): void => {
    try {
      onProgress?.(progress);
    } catch {
      // a host's callback is not the import's business
    }
  };
  // the scan runs first, once, before anything is read (the person is asked what the file would lose, and a no costs nothing): beside the read in a worker that carries the engine, else here
  let detected: ImportLossReport | undefined;
  let declined = false;
  const scan: ImportScan = {
    local: (scanned, progress) => io.detectXlsxLoss(scanned, { ...lossOptions(io), onSheet: progress }),
    confirm: async (report) => {
      detected = report;
      if (confirmLoss === undefined) return true;
      declined = !(await confirmLoss(inRoom ? withRoomNote(report) : { ...report, items: [...report.items] }));
      return !declined;
    },
  };
  // the importer is the one that refuses unsafe files (an `ImportError`): a file it refuses is refused after the question, as it was
  let result: SpreadsheetImportResult;
  const builders: Array<StreamedSheet | undefined> = [];
  try {
    // (slim: the editor reads the sheets and the workbook's facts, not the file's tables of styles, shared strings and theme, which would be copied across and held for nothing)
    // (a sheet the worker says is plain is built into the model as its chunks arrive: `builders` has the build of each, by the place of the sheet; the others are held as chunks and converted below)
    result = await io.importXlsxInWorker(bytes, { ...readerOptions, scan, onProgress: tell, slim: true, ...(holdCells ? {} : { cells: (index: number) => (builders[index] = new StreamedSheet()) }) });
  } catch (e) {
    if (declined) throw Object.assign(new Error('The import was declined.'), { name: 'ImportError', code: IMPORT_DECLINED });
    throw e;
  }
  // (the signal is the caller's: past the read it still ends the import, before anything is changed)
  const cancelled = (): void => {
    if (readerOptions.signal?.aborted) throw new io.ImportError('cancelled', 'The import was cancelled.');
  };
  cancelled();
  // what the import limits cut is only known to the reader, so its items join the detector's: the host gets one report (the scan's own report is not changed: the host was shown it)
  const found = detected as unknown as ImportLossReport;
  const withLimits: ImportLossReport = { ...found, items: result.limitLoss?.length ? [...found.items, ...result.limitLoss] : [...found.items] };
  const loss = inRoom ? withRoomNote(withLimits) : withLimits;
  // what the reader would have kept as written and could not (not valid, executable, in the way of the notes) is told too
  loss.items.push(...opaqueDroppedItems(result.opaqueDropped));
  // setData() replaces the whole workbook; a file with no worksheets (e.g. a zip that isn't
  // really a workbook) would leave it with no sheets at all, so refuse it up front.
  if (result.sheets.length === 0) throw new Error('The file contains no worksheets.');
  const warnings = [...result.warnings];
  // one warning per array formula the file gave a range that does not start at its cell, counted after a small cap (the file chooses how many)
  let misplaced = 0;
  // the model is built in slices (the page paints and takes input between them) and a cancel stops it between two: nothing of the workbook has been touched until the last step
  const meter: BuildMeter = { done: 0, total: result.sheets.reduce((n, sheet, i) => n + (builders[i]?.count ?? cellCountOf(sheet)), 0) };
  let stage: ImportBuildProgress['stage'] = 'model';
  const pace = openPace(
    () => {
      cancelled();
      tell({ phase: 'build', stage, done: meter.done, total: meter.total });
    },
    typeof sliceMs === 'number' && Number.isFinite(sliceMs) && sliceMs >= 0 ? sliceMs : undefined
  );
  const { data, sheetIds, spanBudgetCut, styleCuts, legacy, named, limited, allHidden, filtered, prebuilt } = await runPaced(
    toWorkbookData(result, workbook, io, maxArrayCells, maxStyles, (message) => {
      if (misplaced++ < MAX_ARRAY_WARNINGS) warnings.push(message);
    }, meter, !holdCells, builders),
    pace
  );
  if (misplaced > MAX_ARRAY_WARNINGS) warnings.push(`${misplaced - MAX_ARRAY_WARNINGS} more array formulas whose range does not start at their cell were read as one-cell formulas.`);
  if (spanBudgetCut > 0) loss.items.push(spanBudgetItem(spanBudgetCut, maxArrayCells));
  loss.items.push(...styleCutItems(styleCuts, maxStyles));
  if (allHidden) loss.items.push(ALL_HIDDEN_ITEM);
  // the file's saved results are the values (the engine recalculates a formula when its precedents change), unless the host asks for a recalculation
  stage = 'load';
  meter.done = 0;
  const staged = await workbook._loadStaged(data, { keepCachedValues: recalculateOnLoad !== true, consumeData: !holdCells, prebuilt }, pace, meter);
  // the swap and what follows it (the grid's listeners, the merges, the filters, the notes) are a task of their own, not the tail of the last slice of the build; a cancel here still leaves the workbook as it was
  await pace.pause();
  pace.resumed?.();
  cancelled();
  // the swap and all that follows it (no step of it waits) is one run of `applyChange`: a host that renders in slices has the updates its listeners make rendered as one low-priority render
  const change: { ran: boolean; closed: boolean; failed: boolean; error?: unknown } = { ran: false, closed: false, failed: false };
  const run = (): void => {
    // once, and only while `applyChange` is running: a second call or one kept for later would swap the workbook again (or after the import has failed), so it throws and touches nothing
    if (change.closed) throw new Error('applyChange: the change was run after applyChange returned.');
    if (change.ran) throw new Error('applyChange: the change was run more than once.');
    change.ran = true;
    try {
      workbook._adoptStaged(staged);
      const toRef = namesBecomingRef(data.names ?? [], workbook);
      if (toRef.count > 0) loss.items.push(missingSheetItem(toRef));
      // a legacy array the engine does not evaluate to what the file saved keeps what the file saved (the engine's result is the worse one)
      const unfaithful = new Set<string>();
      let unfaithfulCount = 0;
      // a legacy formula whose `@` would pass the parser's limit was kept as saved (above): counted with the others
      for (const [sheetIndex, count] of limited) {
        unfaithfulCount += count;
        unfaithful.add(result.sheets[sheetIndex].name);
      }
      for (const { sheetIndex, row, col, rows, cols, formula, anchor, saved } of legacy) {
        if (engineMatchesSaved(workbook, sheetIds[sheetIndex], row, col, rows, cols, anchor, saved)) continue;
        workbook.keepSavedArray(sheetIds[sheetIndex], row, col, formula, anchor, saved, recalculateOnLoad === true);
        unfaithfulCount++;
        unfaithful.add(result.sheets[sheetIndex].name);
      }
      // the same for a one-cell formula that uses a name that can be a range: `ROUND(Col,0)` is `#VALUE!` in the engine, so it keeps the saved value
      // (`SUM(Col)` is what the file saved, so it stays calculated). Literal ranges (`ROUND(A1:A3,0)`) are left to the engine's rule (TODO.md)
      // (past the budget of evaluations the rest are not compared: they stay calculated, with the value the file saved until the host recalculates)
      const notCompared = Math.max(0, named.length - MAX_NAMED_CHECKS);
      for (const { sheetIndex, row, col, formula, saved } of named.slice(0, MAX_NAMED_CHECKS)) {
        if (!workbook.keepSavedFormula(sheetIds[sheetIndex], row, col, formula, saved, (engine) => sameResult(saved, engine), recalculateOnLoad === true)) continue;
        unfaithfulCount++;
        unfaithful.add(result.sheets[sheetIndex].name);
      }
      if (unfaithfulCount > 0) addCachedOnly(loss, unfaithfulCount, [...unfaithful]);
      if (notCompared > 0) loss.items.push(notComparedItem(notCompared));
      // what the file keeps as written (drawings, pivot tables, page setup...): each sheet's elements, anchored to its rows and columns now that they have ids
      anchorSheets(workbook, sheetIds, result);
      const unfollowed = unfollowedKept(workbook);
      if (unfollowed.count > 0) loss.items.push(keptAnchorItem(unfollowed.count, unfollowed.where));
      // all the merges of a sheet at once: one by one each looked at all the others (10,000 took 12 s, 20,000 51 s). No history: a load
      // replaces the document, and `setData` has just emptied the undo stack; one step per merge would let undo take the merges back one by one
      result.sheets.forEach((sheet, i) => {
        if (sheet.mergedRanges) workbook.mergeCellsBulk(sheet.mergedRanges, sheetIds[i], { history: false });
      });
      // the range of each sheet's filter and of its sort (now that the sheets have row and column ids)
      filtered.forEach((f, i) => {
        const sheet = workbook.getSheet(sheetIds[i]) as unknown as { setAutoFilter(r: Range | undefined, incomplete?: true): void; setSortRegion(r: Range | undefined): void; setSortExtra(e: SortExtra | undefined): void };
        if (f.range) sheet.setAutoFilter(f.range, f.incomplete);
        if (f.sortRegion) sheet.setSortRegion(f.sortRegion);
        if (f.sortExtra) sheet.setSortExtra(f.sortExtra);
      });
      // a filter over more rows than the editor checks (rows times filtered columns, `filterRowLimit`): the rows past the limit are not filtered
      const unfiltered = filtered.reduce((n, f) => n + f.rowsPast, 0);
      if (unfiltered > 0) loss.items.push(filterLimitItem(unfiltered, filtered.filter((f) => f.rowsPast > 0).length));
      // the conditional formats (rules with their ranges and formulas in stable ids, now that the sheets' rows and columns have ids): no history, as for the merges
      const cfHost = { parse: (formula: string, row: number, col: number) => workbook._parseFormula(formula, row, col), resolver: workbook._sheetResolver(), fromFile: (text: string) => io.fromFileFormula(text) };
      let cfCut = 0;
      const cfWhere: string[] = [];
      result.sheets.forEach((sheet, i) => {
        if (sheet.conditionalFormats === undefined) return;
        const impl = workbook.getSheet(sheetIds[i]) as SheetImpl;
        const imported = importCfBlocks(sheet.conditionalFormats, impl, cfHost);
        impl.setConditionalFormats(imported.rules);
        if (imported.cut > 0) {
          cfCut += imported.cut;
          cfWhere.push(sheet.name.slice(0, 64));
        }
      });
      if (cfCut > 0) loss.items.push(cfCutItem(cfCut, cfWhere));
      // the data validations (rules with their ranges and formulas in stable ids, and the attributes of their list): no history, as for the conditional formats
      let dvCut = 0;
      const dvWhere: string[] = [];
      result.sheets.forEach((sheet, i) => {
        if (sheet.dataValidations === undefined) return;
        const impl = workbook.getSheet(sheetIds[i]) as SheetImpl;
        const imported = importDvRules(sheet.dataValidations, impl, cfHost);
        impl.setDataValidations(imported.rules, sheet.dataValidationSettings);
        if (imported.cut > 0) {
          dvCut += imported.cut;
          dvWhere.push(sheet.name.slice(0, 64));
        }
      });
      if (dvCut > 0) loss.items.push(dvCutItem(dvCut, dvWhere));
      // the notes and threaded comments, anchored to their cells now that the sheets' rows and columns have ids (one call: a shared workbook's limits are for the file)
      const shared = workbook.importThreadsOfSheets(
        result.sheets.map((sheet, i) => ({ sheetId: sheetIds[i], entries: (sheet.threads ?? []).map((t) => ({ row: t.row, col: t.col, thread: toEditorThread(t) })) })),
        { replacesRoom: true },
      );
      if (shared.threadsLeftOut > 0) loss.items.push(threadsNotSharedItem(shared.threadsLeftOut));
      if (shared.commentsCut > 0) loss.items.push(commentsCutSharedItem(shared.commentsCut));
      // a shared workbook: the file's sheets, cells and kept content become the room's (one transaction, the room's channel), for every peer
      const objectsLeft = workbook._capObjectsForRoom();
      if (objectsLeft !== undefined) loss.items.push(roomObjectsItem(objectsLeft));
      const cfLeft = workbook._capCfForRoom();
      if (cfLeft !== undefined) loss.items.push(roomCfItem(cfLeft));
      const dvLeft = workbook._capDvForRoom();
      if (dvLeft !== undefined) loss.items.push(roomDvItem(dvLeft));
      const leftOut = workbook._mirrorLoadToRoom();
      if (leftOut !== undefined) loss.items.push(roomPartsItem(leftOut));
    } catch (error) {
      // (a host's `applyChange` may keep what its callback throws to itself, as React's `startTransition` does: it is thrown here)
      change.failed = true;
      change.error = error;
    }
  };
  try {
    (applyChange ?? ((fn) => fn()))(run);
  } finally {
    change.closed = true;
  }
  if (change.failed) throw change.error;
  if (!change.ran) throw new Error('applyChange did not run the change.');
  return { warnings, loss };
}

/** The id of the item that says a file opened into a shared workbook replaces the shared workbook for everyone in the room. */
export const ROOM_REPLACED_ID = 'xlsx.package.roomReplaced';

/**
 * A file opened into a workbook that is in a room replaces the room's whole document for everyone (S15; the room is the source of truth, so a copy only this peer had was
 * discarded at the next change a collaborator made): the sheets of the file, their cells and their kept content (drawings, pivot tables, page setup...) are written to the
 * shared state in one transaction, through the room's own channel, so every peer's export keeps them. The report says it before the file is opened (`inspectXlsx` with
 * `inRoom`: the import dialog asks) and after (`importFromXlsx`). Nothing is left out for the room: the kept content is within the import caps
 * (`maxOpaquePartBytes`, `maxOpaqueTotalBytes`, `maxOpaqueParts`), and those are the room's caps.
 */
export function withRoomNote(report: ImportLossReport): ImportLossReport {
  const item: ImportLossItem = {
    id: ROOM_REPLACED_ID,
    label: 'the shared workbook (its sheets, cells and kept content), replaced for everyone in the room',
    count: 1,
    where: ['every collaborator\'s copy'],
    effect: 'lost: the workbook is shared, so opening this file replaces the shared workbook for everyone in the room, not only your copy; what is in it now is not kept and cannot be brought back with undo (the file\'s own content, kept content included, is shared with them); if another collaborator opens a file at the same moment only one of the two files stays, and the other and any edit made meanwhile are replaced',
    state: 'lost',
  };
  return { ...report, items: [...report.items, item] };
}

/** What the detector needs to know about this editor: its function catalog and its number-format mapping. */
function lossOptions(io: IoXlsx, detail?: DetectXlsxLossOptions['detail']): DetectXlsxLossOptions {
  return lossOptionsFor(io.fromFileFormula, detail);
}

/**
 * What importing this .xlsx would not bring across (conditional formats, validation, names,
 * charts, comments, formulas the engine cannot calculate…). Read-only: nothing is imported or modified.
 * `detail: 'full'` (default `'summary'`, what the import dialog shows) adds the finer ids the fidelity harness records.
 */
export function inspectXlsx(bytes: Uint8Array, options: { detail?: 'summary' | 'full'; inRoom?: boolean } = {}): Promise<ImportLossReport> {
  return loadIo()
    .then((io) => io.detectXlsxLoss(bytes, lossOptions(io, options.detail)))
    .then((report) => (options.inRoom === true ? withRoomNote(report) : report));
}

/** The model the file makes (`toWorkbookData`) and what the import reports from it. */
interface BuiltModel {
  data: WorkbookData;
  sheetIds: string[];
  spanBudgetCut: number;
  styleCuts: StyleImport['cut'];
  legacy: Array<LegacyArray & { sheetIndex: number }>;
  named: Array<NamedFormula & { sheetIndex: number }>;
  limited: Map<number, number>;
  allHidden: boolean;
  filtered: FiltersIn[];
  /** The sheets whose cells were built as they arrived, by the id of the sheet of the model (`loadSteps` takes their cells as they are). */
  prebuilt: Map<string, SheetImpl>;
}

function* toWorkbookData(
  result: SpreadsheetImportResult,
  workbook: WorkbookImpl,
  io: IoXlsx,
  maxArrayCells: number,
  maxStyles: number,
  warn: (message: string) => void,
  meter: BuildMeter,
  consume: boolean,
  builders: ReadonlyArray<StreamedSheet | undefined>
): Steps<BuiltModel> {
  const stylePool = new StylePool();
  const formatPool = new FormatPool();
  const styles = new StyleImport(stylePool, formatPool, maxStyles);
  const sheetIds = result.sheets.map(() => generateId());
  const { names, usable } = toDefinedNames(result, sheetIds, io);
  const multi = multiCellDefinedNames(names);
  let spanBudgetCut = 0;
  const limited = new Map<number, number>();
  const legacy: Array<LegacyArray & { sheetIndex: number }> = [];
  const named: Array<NamedFormula & { sheetIndex: number }> = [];
  const filtered: FiltersIn[] = [];
  const sheets: SheetData[] = [];
  const prebuilt = new Map<string, SheetImpl>();
  let cachedOnlyFormula = false;
  for (const [i, sheet] of result.sheets.entries()) {
    const converted = yield* toSheetData(sheet, sheetIds[i], styles, io, maxArrayCells, warn, usable, multi, (result.workbook as XlsxWorkbookInfo).date1904 ? 1904 : 1900, meter, consume, builders[i]);
    if (builders[i] !== undefined) prebuilt.set(sheetIds[i], builders[i]!.sheet);
    cachedOnlyFormula ||= converted.cachedOnly;
    filtered.push(converted.filtered);
    spanBudgetCut += converted.spanBudgetCut;
    if (converted.limited > 0) limited.set(i, converted.limited);
    for (const array of converted.legacy) legacy.push({ ...array, sheetIndex: i });
    for (const formula of converted.named) named.push({ ...formula, sheetIndex: i });
    sheets.push(converted.data);
  }

  // a workbook shows at least one sheet: when the file hides them all (or the only one that has a tab is a chart sheet, which is not
  // read) the first is shown, and that is reported
  const noTab = !sheets.some((s) => s.config.visibility === undefined);
  if (noTab) sheets[0].config.visibility = undefined;
  // (the reader never makes a hidden sheet the active one; when there is no sheet with a tab it says 0, which is the sheet shown again)
  const activeIndex = Math.min(Math.max(result.activeSheetIndex ?? 0, 0), sheets.length - 1);
  const data: WorkbookData = {
    id: workbook.id,
    name: workbook.name,
    activeSheetId: sheetIds[activeIndex] ?? sheetIds[0],
    defaultRowHeight: workbook.defaultRowHeight,
    defaultColWidth: workbook.defaultColWidth,
    stylePool: Object.fromEntries(stylePool.getAllStyles()),
    formatPool: Object.fromEntries(formatPool.getAllFormats()),
    sheets,
    ...((result.workbook as XlsxWorkbookInfo).date1904 ? { date1904: true } : {}),
    ...calcSettingsOf(result, sheets, cachedOnlyFormula),
    ...(names.length > 0 ? { names } : {}),
    ...opaqueOfResult(result),
  };
  return { data, sheetIds, spanBudgetCut, styleCuts: styles.cut, legacy, named, limited, allHidden: noTab, filtered, prebuilt };
}

/**
 * The defined names of the file as the model keeps them (names, print areas and titles), and the names a formula may use and still be
 * evaluated. The reader has refused the names the rules refuse and repeated ones; here a name local to a sheet that was not read (a chart
 * sheet, one past the limits) goes, the built-ins the editor does not keep go, and at most `MAX_DEFINED_NAMES` are kept: the same rules the
 * loss detector reports by, so the report and the import agree.
 */
function toDefinedNames(result: SpreadsheetImportResult, sheetIds: string[], io: IoXlsx): { names: DefinedNameData[]; usable: ReadonlySet<string> } {
  const info = result.workbook as XlsxWorkbookInfo;
  const placeOf = new Map<number, number>();
  (result.sheetPositions as number[]).forEach((position, i) => placeOf.set(position, i));
  const names: DefinedNameData[] = [];
  const defs: Array<{ name: string; support: DefinedNameSupport }> = [];
  for (const dn of info.definedNames) {
    if (names.length >= MAX_DEFINED_NAMES) break;
    if (dn.builtin && !isKeptBuiltinName(dn.name)) continue;
    let scope: string | undefined;
    if (dn.localSheetId !== undefined) {
      const index = placeOf.get(dn.localSheetId);
      if (index === undefined) continue;
      scope = sheetIds[index];
    }
    if (dn.builtin && scope === undefined) continue;
    const refersTo = io.fromFileFormula(dn.ref);
    names.push({
      name: dn.name,
      ...(scope === undefined ? {} : { scope }),
      refersTo,
      ...(dn.hidden === true ? { hidden: true } : {}),
      ...(dn.comment === undefined ? {} : { comment: dn.comment }),
    });
    if (!dn.builtin) defs.push({ name: dn.name, support: definedNameSupport(refersTo) });
  }
  return { names, usable: usableDefinedNames(defs) };
}

/** How many names the file gave a reference to a sheet it does not have (the model keeps them as `#REF!`), and the first few. */
function namesBecomingRef(names: readonly DefinedNameData[], workbook: WorkbookImpl): { count: number; where: string[] } {
  const out = { count: 0, where: [] as string[] };
  for (const { name, scope, refersTo } of names) {
    // (a name that already has `#REF!` in the file is not one the import turned: a `#REF!` inside a string constant (`"#ref!"+Data!A1`) skips the name too,
    // so a name with such a string that also refers to a missing sheet is not counted: harmless, and not worth a parse of the definition)
    if (refersTo.toUpperCase().includes('#REF!')) continue;
    if (!workbook.getDefinedName(name, scope)?.refersTo.includes('#REF!')) continue;
    out.count++;
    if (out.where.length < 5) out.where.push(name.slice(0, 64));
  }
  return out;
}

/** The loss item for names that refer to a sheet the file does not have: Excel shows `#REF!` for the reference of a name whose sheet was deleted, and so does the editor (it is written back so). */
function missingSheetItem({ count, where }: { count: number; where: string[] }): ImportLossItem {
  return {
    id: 'xlsx.definedNames',
    label: 'name(s) that refer to a sheet the file does not have',
    count,
    effect: 'approximated: the reference to the missing sheet is read as #REF! (as Excel shows it for a deleted sheet) and written back as #REF!, not as the text the file had; a formula that uses the name shows #REF!',
    where,
    state: 'approximated',
  };
}

/** The calculation settings of the file as the model keeps them (`calcId`, the version stamp of the program that last calculated, is not kept: the writer always sets its own). */
function calcSettingsOf(result: SpreadsheetImportResult, sheets: WorkbookData['sheets'], builtCachedOnly: boolean): Pick<WorkbookData, 'calcSettings'> {
  // (the own reader always sets the workbook facts)
  const { calcId: _calcId, ...rest } = (result.workbook as XlsxWorkbookInfo).calc;
  // (an explicit `fullCalcOnLoad="1"` is what the writer gives a workbook with formulas the engine could not compute, unless it is manual: there it is
  // not kept, so that the export and the re-open of such a file are the same model; in every other case true and false are kept as the file said)
  if (rest.fullCalcOnLoad === true && rest.calcMode !== 'manual' && (builtCachedOnly || sheets.some((sheet) => sheet.cells.some(({ cell }) => cell.cachedOnly === true && cell.formula)))) {
    delete rest.fullCalcOnLoad;
  }
  const calcSettings = sanitizeCalcSettings(rest);
  return calcSettings ? { calcSettings } : {};
}

/** Reported when the file hides every sheet it has (or leaves only chart sheets visible): a workbook needs one to show. */
const ALL_HIDDEN_ITEM: ImportLossItem = {
  id: 'xlsx.hiddenSheets',
  label: 'workbook with no visible worksheet',
  count: 1,
  effect: 'approximated: every worksheet of the file is hidden (or the only visible sheets are chart sheets, which are not imported), so the first worksheet is shown',
  state: 'approximated',
};

/**
 * What the array formulas of a sheet may cost on load, in cells: a dynamic-array formula clears the cells its saved result
 * occupies (at most as many as the sheet has), a legacy one keeps the extent the file gave it, in full. The file chooses the
 * extent (`ref="A1:XFD1048576"`), so a sheet whose array formulas would cost more keeps the rest as cached-only formulas. A million
 * cells is the 100,000 x 10 performance file; `ref="A1:J400000"` (4 million) cost 5 s and 1 GB to import and 44 s and 3 GB to write
 * back at the former 5 million. A host raises or lowers it with the `maxArrayCells` option of `importFromXlsx`.
 */
export const DEFAULT_MAX_ARRAY_CELLS = 1_000_000;

/** Warnings about array ranges that do not start at their cell that an import lists before it only counts the rest. */
const MAX_ARRAY_WARNINGS = 20;

/** How far the model build has got, for the notice the person reads: the cells converted so far of all the file's. Updated by the build, read by the host between slices. */
export interface BuildMeter {
  done: number;
  total: number;
}

function* toSheetData(
  sheet: SpreadsheetSheet,
  id: string,
  styles: StyleImport,
  io: IoXlsx,
  maxArrayCells: number,
  warn: (message: string) => void,
  usable: ReadonlySet<string>,
  multi: ReadonlySet<string>,
  dateSystem: DateSystem,
  meter: BuildMeter,
  letGo: boolean,
  streamed: StreamedSheet | undefined
): Steps<{ data: SheetData; spanBudgetCut: number; legacy: LegacyArray[]; named: NamedFormula[]; limited: number; filtered: FiltersIn; cachedOnly: boolean }> {
  const cells: SheetData['cells'] = [];
  let maxRow = 0;
  let maxCol = 0;
  const arrays: Array<{ row: number; col: number; rows: number; cols: number; cell: Cell; formula: string }> = [];
  const named: NamedFormula[] = [];
  let limited = 0;
  // (a cell is a turn of the loop and a formula, which is parsed to see whether the engine can calculate it, about sixteen: the slice is cut by that weight)
  let weight = 0;
  const hasFilter = sheet.autoFilter !== undefined;
  const consume = letGo && !hasFilter;
  // (the row and column of the key being converted: one object for the sheet, not one array and two numbers for each cell)
  const at = { row: 0, col: 0 };

  // (a sheet the worker handed over in chunks is read from them, one chunk at a time, and each is let go when it is done; any other sheet is its map, a key let go as its cell is made;
  // a sheet with a filter is read by key below, so its map is filled in this loop, a slice of it at a time, and not made whole by the first read of `sheet.cells`)
  const chunks = letGo && streamed === undefined ? takeCellChunks(sheet) : undefined;
  // (a sheet built as its chunks arrived has no cells to convert: `streamed.finish` makes the formulas and the formats of the cells it holds, in their order, and the sheet is the model's as it is)
  const groups: Array<Iterable<[string, SpreadsheetCell]>> = streamed !== undefined ? [] : chunks ?? [sheet.cells];
  for (let g = 0; g < groups.length; g++) {
    for (const [key, spreadsheetCell] of groups[g]) {
      weight += spreadsheetCell.formula ? 16 : 1;
      if (weight >= SLICE_CELLS) {
        weight = 0;
        yield;
      }
      meter.done++;
      parseCellKeyInto(key, at);
      maxRow = Math.max(maxRow, at.row);
      maxCol = Math.max(maxCol, at.col);

      const cell: Cell = { value: spreadsheetCell.value };
      if (spreadsheetCell.formula) {
        const array = spreadsheetCell.formulaInfo?.type === 'array';
        const made = modelFormula(spreadsheetCell.formula, array, spreadsheetCell.value, io.fromFileFormula, usable, multi);
        cell.formula = made.formula;
        if (made.cachedOnly) cell.cachedOnly = true;
        if (made.limited) limited++;
        else if (made.named) named.push({ row: at.row, col: at.col, formula: `=${spreadsheetCell.formula}`, saved: spreadsheetCell.value });
        const info = spreadsheetCell.formulaInfo;
        const range = info?.type === 'array' && info.ref !== undefined ? parseRange(info.ref) : undefined;
        if (range) {
          const row = at.row;
          const col = at.col;
          if (range.row === row && range.col === col) {
            const span = { rows: range.rows, cols: range.cols };
            cell.arraySpan = info?.dynamic ? { ...span, spill: true } : span;
            arrays.push({ row, col, ...span, cell, formula: spreadsheetCell.formula });
          } else warn(`${sheet.name.slice(0, 64)}!${spanRef(row, col, 1, 1)}: the array formula's range ${info?.ref} does not start at the cell, so it is read as a one-cell formula.`);
        }
      }
      const link = sanitizeHyperlink(spreadsheetCell.hyperlink);
      if (link !== undefined) cell.hyperlink = link;
      if (spreadsheetCell.style) {
        const styleId = styles.style(spreadsheetCell.style);
        if (styleId) cell.styleId = styleId;
      }
      if (spreadsheetCell.numberFormat) {
        const formatId = styles.format(spreadsheetCell.numberFormat);
        if (formatId) cell.formatId = formatId;
      }
      cells.push({ key, cell });
      if (hasFilter && chunks !== undefined) sheet.cells.set(key, spreadsheetCell);
      // (the file's cell is not needed again: it is let go as the editor's is made, so the two are not held whole together; a sheet with a filter keeps them, the filter reads them below)
      if (consume && chunks === undefined) sheet.cells.delete(key);
    }
    if (chunks !== undefined) chunks[g] = [];
  }

  let cachedOnly = false;
  if (streamed !== undefined) {
    // (the worker said the sheet had no merge and no filter, which would have changed which cells there are or what is read of them)
    if (hasFilter || sheet.mergedRanges !== undefined) throw new io.ImportError('worker-failed', 'The import worker built the cells of a sheet that has a merge or a filter as they came.');
    const finished = yield* streamed.finish({ styles, fromFile: io.fromFileFormula, usable, multi, meter });
    maxRow = streamed.maxRow;
    maxCol = streamed.maxCol;
    limited = finished.limited;
    for (const entry of finished.named) named.push(entry);
    cachedOnly = finished.cachedOnly;
  }

  // a comment's cell is part of the sheet's extent too (a note on an empty cell far from the data)
  for (const t of sheet.threads ?? []) {
    maxRow = Math.max(maxRow, t.row);
    maxCol = Math.max(maxCol, t.col);
  }

  // The cells an evaluable array formula covers hold the result the file saved; the engine spills its own there, so they go
  // (the anchor keeps the saved value until it is evaluated on load). Past the budget the formula stays cached-only instead.
  let spanBudgetCut = 0;
  const cleared = new Set<string>();
  const legacy: LegacyArray[] = [];
  let byKey: Map<string, Cell> | undefined;
  let budget = maxArrayCells;
  for (const { row, col, rows, cols, cell, formula: text } of arrays) {
    if (cell.cachedOnly || (rows === 1 && cols === 1)) continue;
    const area = rows * cols;
    const cost = cell.arraySpan?.spill ? Math.min(area, cells.length) : area;
    if (cost > budget) {
      cell.formula = `=${text}`;
      cell.cachedOnly = true;
      spanBudgetCut++;
      continue;
    }
    budget -= cost;
    // what the file saved over a legacy array's range: the engine's result is held to it once the workbook has evaluated it (a dynamic
    // array is not: the file's spill is what Excel evaluated, but a file with no results of its own saves zeros, so the engine's spill replaces it)
    if (!cell.arraySpan?.spill) {
      if (byKey === undefined) {
        byKey = new Map();
        for (const { key, cell: c } of cells) {
          byKey.set(key, c);
          if (++weight >= SLICE_CELLS) {
            weight = 0;
            yield;
          }
        }
      }
      const saved: Array<Array<Cell | undefined>> = [];
      for (let r = 0; r < rows; r++) {
        if ((weight += cols) >= SLICE_CELLS) {
          weight = 0;
          yield;
        }
        const line: Array<Cell | undefined> = [];
        for (let c = 0; c < cols; c++) line.push(r + c === 0 ? undefined : byKey.get(`${row + r}:${col + c}`));
        saved.push(line);
      }
      legacy.push({ row, col, rows, cols, formula: `=${text}`, anchor: cell.value, saved });
    }
    if (area <= cells.length) {
      for (let r = 0; r < rows; r++) for (let c = 0; c < cols; c++) if (r + c > 0) cleared.add(`${row + r}:${col + c}`);
    } else {
      for (const { key } of cells) {
        if (++weight >= SLICE_CELLS) {
          weight = 0;
          yield;
        }
        const [r, c] = key.split(':').map(Number);
        if (r >= row && r < row + rows && c >= col && c < col + cols && r + c > row + col) cleared.add(key);
      }
    }
  }
  let kept = cells;
  if (cleared.size > 0) {
    kept = [];
    for (const entry of cells) {
      if (!(cleared.has(entry.key) && !entry.cell.formula)) kept.push(entry);
      if (++weight >= SLICE_CELLS) {
        weight = 0;
        yield;
      }
    }
  }

  const config: SheetData['config'] = {
    frozenRows: sheet.frozenRows,
    frozenCols: sheet.frozenCols,
  };
  // the sheet properties the file gave, each checked again (the editor's model accepts nothing outside what the file format allows)
  const visibility = sanitizeVisibility(sheet.visibility);
  if (visibility !== undefined && visibility !== 'visible') config.visibility = visibility;
  const tabColor = sanitizeTabColor(sheet.tabColor);
  if (tabColor !== undefined) config.tabColor = tabColor;
  const zoom = sanitizeZoom(sheet.zoom);
  if (zoom !== undefined && zoom !== 100) config.zoom = zoom;
  if (sheet.showGridLines === false) config.showGridLines = false;
  if (sheet.rtl === true) config.rtl = true;
  // (the editor's own default is not repeated: a file that spells it out and one that does not give the same sheet)
  if (sheet.defaultColumnWidth !== undefined && sheet.defaultColumnWidth !== DEFAULT_COL_WIDTH) config.defaultColWidth = sheet.defaultColumnWidth;
  if (sheet.defaultRowHeight !== undefined && sheet.defaultRowHeight !== DEFAULT_ROW_HEIGHT) config.defaultRowHeight = sheet.defaultRowHeight;
  // the sheet's extent as the editor shows it: the cells, at least the default size of a new sheet
  const rowCount = Math.max(maxRow + 1, 1000);
  const colCount = Math.max(maxCol + 1, 100);
  const colStyles = lineFormats(sheet.columnStyles, colCount, styles);
  const rowStyles = lineFormats(sheet.rowStyles, rowCount, styles);
  if (colStyles) config.colStyles = colStyles;
  if (rowStyles) config.rowStyles = rowStyles;
  const rowHeights = withinExtent(sheet.rowHeights, rowCount, styles);
  const colWidths = withinExtent(sheet.columnWidths, colCount, styles);
  // the filter: its column filters now, the range and the sort once the sheet has row and column ids; the rows the filters hide are not hidden by hand
  const filtered = filtersIn(sheet, rowCount, colCount, dateSystem);
  if (filtered.filters) config.filters = filtered.filters;
  if (filtered.sortOrder) config.sortOrder = filtered.sortOrder;
  // (the cells of the file are not read again)
  sheet.cells.clear();
  const hiddenRows = withinExtent(filtered.hiddenRows, rowCount, styles);
  const hiddenCols = withinExtent(sheet.hiddenCols, colCount, styles);
  if (rowHeights.length) config.rowHeights = rowHeights as Array<[number, number]>;
  if (colWidths.length) config.colWidths = colWidths as Array<[number, number]>;
  if (hiddenRows.length) config.hiddenRows = hiddenRows as number[];
  if (hiddenCols.length) config.hiddenCols = hiddenCols as number[];

  return {
    data: {
      id,
      name: sheet.name,
      cells: kept,
      config,
      // Same generous default as a freshly-created sheet, at least as large as
      // the imported data.
      rowCount,
      colCount,
    },
    spanBudgetCut,
    legacy,
    named,
    limited,
    cachedOnly,
    filtered,
  };
}

/**
 * The default formats of a sheet's columns or rows within its extent (the editor draws and walks no more), as the model's `[index, format]`
 * entries. What lies beyond the extent is counted in `styles.cut.lines`, and so are the formats the pools had no room for.
 */
function lineFormats(formats: Map<number, SpreadsheetDefaultFormat> | undefined, extent: number, styles: StyleImport): Array<[number, LineFormat]> | undefined {
  if (!formats) return undefined;
  const out: Array<[number, LineFormat]> = [];
  // a whole-sheet column format (`<col min=1 max=16384 style=..>`) is one format over many columns: what is counted is each distinct format
  // that appears nowhere within the sheet, not each column past it
  const within = new Set<SpreadsheetDefaultFormat>();
  const beyond = new Set<SpreadsheetDefaultFormat>();
  for (const [index, format] of formats) {
    if (index >= extent) {
      beyond.add(format);
      continue;
    }
    within.add(format);
    const line = styles.line(format);
    if (line) out.push([index, line]);
  }
  for (const format of beyond) if (!within.has(format)) styles.cut.lines++;
  return out.length > 0 ? out : undefined;
}

/**
 * The sizes (`[index, size]`) or hidden indices of columns or rows within the sheet's extent, as the editor draws no more. What lies beyond it
 * is counted in `styles.cut.lines`: a size once for each distinct value that appears nowhere within the sheet (a whole-sheet `<col>` is one
 * width over many columns); hidden columns or rows are one value, so they count once, when none within the sheet is hidden.
 */
export function withinExtent<T extends [number, number] | number>(entries: Map<number, number> | Set<number> | undefined, extent: number, styles: StyleImport): T[] {
  const out: T[] = [];
  if (!entries) return out;
  const within = new Set<number>();
  const beyond = new Set<number>();
  for (const entry of entries) {
    const [index, value] = typeof entry === 'number' ? [entry, 0] : entry;
    (index < extent ? within : beyond).add(value);
    if (index < extent) out.push((typeof entry === 'number' ? entry : [index, value]) as T);
  }
  for (const value of beyond) if (!within.has(value)) styles.cut.lines++;
  return out;
}

/** The effect the detector words for `xlsx.formulas.cachedOnly` (the same text, for the formulas the import keeps as saved by itself: a test holds the two together). */
const CACHED_ONLY_EFFECT =
  'kept: shown from the value saved in the file; the saved value and the formula are kept and written back, and the formula\'s cell references follow row and column insert and delete (they do not follow anything else, and the value does not update when the cells it refers to change, so it may be out of date; Excel recalculates the formula when the file is reopened, possibly to a different result)';

/** The most formulas that use a name that can be a range the import evaluates to hold them to their saved result (a file chooses how many: each is one evaluation of a range). */
const MAX_NAMED_CHECKS = 2000;

/**
 * The loss item for the comment threads a file open left out of its copy in a shared workbook (the limits of `comments.ts`: threads, comments and
 * characters in all). A file open writes nothing to the shared state (as for its cells), so this is a cut of the opener's own copy.
 */
function threadsNotSharedItem(count: number): ImportLossItem {
  return {
    id: 'xlsx.package.sizeLimit',
    label: 'comment thread(s) over the limit of a shared workbook, left out of the shared workbook',
    count,
    effect: `lost: the workbook is shared, and a file open takes at most ${MAX_SHARED_THREADS.toLocaleString('en-US')} comment threads, ${MAX_SHARED_COMMENTS.toLocaleString('en-US')} comments and ${MAX_SHARED_COMMENT_CHARS.toLocaleString('en-US')} characters of comment text in all (the file replaces the shared workbook, so what the room held before is not counted), so the ${count} threads of the file that did not fit are not in the shared workbook; open the file in a workbook that is not shared to have all of them`,
    state: 'lost',
  };
}

/** The loss item for the comments cut from the end of a long thread in a copy in a shared workbook (`MAX_SHARED_COMMENTS_PER_THREAD`). */
function commentsCutSharedItem(count: number): ImportLossItem {
  return {
    id: 'xlsx.package.sizeLimit',
    label: 'comment(s) cut from long threads, over the limit of a shared workbook',
    count,
    effect: `lost: the workbook is shared, and a file open takes at most ${MAX_SHARED_COMMENTS_PER_THREAD} comments of a thread, so the last ${count} comments of the threads that are longer are not in the shared workbook; open the file in a workbook that is not shared to have all of them`,
    state: 'lost',
  };
}

/** The loss item for the formulas that use a name that can be a range which were not compared with their saved result (the budget of evaluations): calculated, as before. */
function filterLimitItem(rows: number, filters: number): ImportLossItem {
  return {
    id: 'xlsx.package.sizeLimit',
    label: 'filtered row(s) past the limit of the editor’s filter, not filtered',
    count: rows,
    effect: `approximated: the editor checks at most ${MAX_FILTER_EVALUATIONS.toLocaleString('en-US')} cells for one filter (data rows times filtered columns: 1,000,000 rows with 5 filtered columns, 5,000,000 with one), so in ${filters} filter(s) of the file the last ${rows} data row(s) are not checked and stay visible; a row the file hid among them stays hidden by hand (clearing the filter does not show it)`,
    state: 'approximated',
  };
}

function notComparedItem(count: number): ImportLossItem {
  return {
    id: 'xlsx.package.sizeLimit',
    label: 'formula(s) that use a name for a range not compared with their saved result',
    count,
    effect: `approximated: the file has more than ${MAX_NAMED_CHECKS} such formulas, so the others (${count}) keep the value the file saved and are calculated by the editor from the first change on, which can differ from it where the engine reads the name's range differently from Excel (\`=ROUND(Col,0)\`)`,
    state: 'approximated',
  };
}

/** A one-cell formula that uses a name that can be a range: the file's text and the result it saved. */
interface NamedFormula {
  row: number;
  col: number;
  formula: string;
  saved: Cell['value'];
}

/** A legacy (CSE) array formula as the file had it: its text and the results it saved over its range (the anchor's value, and the cells after it). */
interface LegacyArray {
  row: number;
  col: number;
  rows: number;
  cols: number;
  formula: string;
  anchor: Cell['value'];
  saved: Array<Array<Cell | undefined>>;
}

/**
 * Whether two results are the same value: numbers to the precision a file keeps, errors by their code (a difference is the safe answer: the file's
 * value is kept). A blank source cell is 0 in the engine's array result (as Excel shows it), so it is the same as a saved 0 and only that: an empty
 * string or `false` saved for it is a different result.
 */
function sameResult(saved: unknown, engine: unknown): boolean {
  const a = toFileValue(saved as SpreadsheetCell['value']);
  const b = toFileValue(engine as SpreadsheetCell['value']);
  if (typeof a === 'number' && typeof b === 'number') return Math.abs(a - b) <= 1e-9 * Math.max(1, Math.abs(a), Math.abs(b));
  return a === b;
}

/** Whether what the engine evaluated a legacy array formula to (its live result over the range, a scalar filled across it) is what the file saved there. */
function engineMatchesSaved(workbook: WorkbookImpl, sheetId: string, row: number, col: number, rows: number, cols: number, anchor: Cell['value'], saved: LegacyArray['saved']): boolean {
  const region = workbook.getSpillRegion(sheetId, row, col);
  // no result over the range (an error, or a cell in the way): nothing the file's cells can be held against
  if (!region || region.rows !== rows || region.cols !== cols) return false;
  // (a cell the file does not give a result for is not held against the engine)
  for (let r = 0; r < rows; r++)
    for (let c = 0; c < cols; c++) {
      const value = r + c === 0 ? anchor : saved[r][c]?.value;
      if (value !== undefined && value !== null && !sameResult(value, region.values[r][c])) return false;
    }
  return true;
}

/** Counts formulas kept as saved by the import itself in the report's `xlsx.formulas.cachedOnly` item (the detector's, or one of the same wording when it found none). */
function addCachedOnly(loss: ImportLossReport, count: number, where: string[]): void {
  const item = loss.items.find((i) => i.id === 'xlsx.formulas.cachedOnly');
  if (item) {
    item.count += count;
    item.where = [...new Set([...new Set(item.where), ...where])].slice(0, 5);
    return;
  }
  loss.items.push({
    id: 'xlsx.formulas.cachedOnly',
    label: 'formula(s) the editor cannot calculate (kept as saved)',
    count,
    effect: CACHED_ONLY_EFFECT,
    where: where.slice(0, 5),
    state: 'kept',
  });
}

/** The loss items for what the pools and the sheet's extent left out of the cell, column and row formats (`xlsx.package.sizeLimit`). */
function styleCutItems(cut: StyleImport['cut'], maxStyles: number): ImportLossItem[] {
  const items: ImportLossItem[] = [];
  const raise = `the maxStyles option of the import raises it: importFromXlsx, importWorkbookFile, the maxStyles prop of WorkbookCanvas`;
  if (cut.styles > 0)
    items.push({
      id: 'xlsx.package.sizeLimit',
      label: 'cell format(s) past the style limit',
      count: cut.styles,
      effect: `lost: the file has more than ${maxStyles} distinct cell formats (the limit of the editor's style list; ${raise}); the cells and the column and row defaults that use the others are imported without their formatting`,
    });
  if (cut.formats > 0)
    items.push({
      id: 'xlsx.package.sizeLimit',
      label: 'number format(s) past the format limit',
      count: cut.formats,
      effect: `approximated: the file has more than ${maxStyles} distinct number formats (${raise}); the cells that use the others show their value in General`,
    });
  if (cut.lines > 0)
    items.push({
      id: 'xlsx.package.sizeLimit',
      label: 'column/row setting(s) past the sheet',
      count: cut.lines,
      effect: 'lost: the default format, width, height or hidden state of columns and rows past the sheet (its first 100 columns and 1000 rows, or more where it has cells) is not kept, as the editor\'s sheet ends there (a fixed limit, no option); the cells in the sheet keep their formats',
    });
  return items;
}

/** The loss item for array formulas the load budget kept as saved values (see DEFAULT_MAX_ARRAY_CELLS). */
function spanBudgetItem(count: number, maxArrayCells: number): ImportLossItem {
  return {
    id: 'xlsx.package.sizeLimit',
    label: 'array formula(s) kept as saved values',
    count,
    effect: `approximated: the cells they cover are too many to take on load (over ${maxArrayCells} cells of array formulas on a sheet; the maxArrayCells option of the import raises it: importFromXlsx, importWorkbookFile, the maxArrayCells prop of WorkbookCanvas), so they keep their saved results and are not recalculated`,
  };
}
