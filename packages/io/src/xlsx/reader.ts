import type { SpreadsheetCell, SpreadsheetImportResult, SpreadsheetSheet, XlsxWorkbookInfo } from '@b32nio/spindle-shared/export/xlsx';
import { foldSheetName, withSuffix } from '@b32nio/spindle-shared';
import { ImportError, toImportError } from '../common/import-error';
import { resolveLimits, type ImportLimits } from '../common/safe-zip';
import { abbreviate, CappedWarnings } from './read/capped';
import { cellsWithin } from './read/limit-loss';
import { CommentReader } from './read/comments';
import { OpaqueReader } from './opaque/reader';
import { XlsxPackage } from './read/package';
import { readWorkbookParts, toImportExtras } from './read';
import { readBudget, readFormats, readSheet, readSheetStreamed, type SheetContext } from './read/sheet';
import { isPlainSheet, type CellPatch } from './read/stream-cells';
import { findWorkbookPart, isBinaryWorkbook } from './read/workbook';

export interface ImportXlsxOptions {
  /** Overrides of the import limits (`DEFAULT_IMPORT_LIMITS`). */
  limits?: Partial<ImportLimits>;
  /**
   * The most memory, in bytes, the import should spend on cells (S20). It is turned into a cell limit at `BYTES_PER_CELL` (512) bytes a cell
   * and applied as `maxTotalCells` where that is the lower of the two; what it cuts is reported like `maxTotalCells` (`xlsx.package.sizeLimit`,
   * naming this option). A design constant, not a promise about the process: the strings, styles and kept parts have limits of their own.
   * Absent, or not a number from 0 up (`NaN`, negative, infinite): no budget.
   */
  memoryBudget?: number;
}

/**
 * Where the cells of a sheet go (the worker, S20). With a `stream` the reader gives the cells in chunks while it scans the sheet, waiting where the sink asks it to, and tells the sink afterwards
 * what the sheet's own map would have done to the cells it has been given (`stream-cells.ts`: patches by ordinal), so the reader holds the chunk it is filling, not the sheet. With `cells` the
 * sink is called with a finished sheet's place among the sheets read and its cells, which the reader then lets go. In both the sheet in `sheets` keeps an empty `cells` map in the same place: the rest of a sheet is only
 * final when the package has been read (the kept content gives a sheet its `sheetId` last), so the sheets themselves are the result's, without cells.
 */
export type SheetSink = {
  /** The most worksheets that will be read (an upper bound: a repeated part is skipped), before the first. */
  begin(sheetsTotal: number): void;
} & (
  | {
      /** The reader waits for the promise this returns before it reads on (the worker waits here for the page to take the chunks it has sent: back-pressure). */
      cells(index: number, cells: Map<string, SpreadsheetCell>): void | Promise<void>;
      stream?: undefined;
    }
  | { cells?: undefined; stream: SheetStream }
);

/**
 * A sink that takes the cells of a sheet as they are read (L10-B), in chunks of `chunkCells`, the reader waiting for the promise `chunk` or `patch` returns before it reads on, and the changes the
 * sheet's own map would make to cells given before (a cell reference that comes twice, the cells a merge covers, the links) as patches by the ordinal of the cell (`read/stream-cells.ts`).
 * `end` closes a sheet with the number of cells it has. The sheets are the ones of `sheets`, in order: a sheet that is not kept (one read after the budget is spent that has anything to cut) has no chunk and no patch.
 */
export interface SheetStream {
  readonly chunkCells: number;
  /** Told before a sheet is read whether its cells can be built into a model as they come (`isPlainSheet`); absent: the reader does not look. A sheet that is not kept is planned too, and its index is the next sheet's. */
  plan?(index: number, plain: boolean): void;
  chunk(index: number, entries: Array<[string, SpreadsheetCell]>): void | Promise<void>;
  patch(index: number, patch: CellPatch): void | Promise<void>;
  end(index: number, cells: number): void;
}

/**
 * Read a workbook with the own package reader (`./read`). The only error this throws is an `ImportError` (code `encrypted`,
 * `legacy-binary`, `not-a-package`, `size-limit` or `corrupt`): the package is opened through the safe zip first, a binary
 * workbook (`.xlsb`) is refused with a message of its own, and whatever the reader itself then fails on is reported as `corrupt`.
 * A part that is damaged or missing is not an error: it is a warning and the rest of the workbook is read.
 *
 * Beyond what the editor uses (`sheets`, `activeSheetIndex`, `warnings`) the result carries the workbook, styles, shared strings
 * and theme, and each sheet its `details`.
 */
export function importXlsx(bytes: Uint8Array, options: ImportXlsxOptions = {}): Promise<SpreadsheetImportResult> {
  return importXlsxInto(bytes, options);
}

/** `importXlsx`, handing each sheet to `sink` instead of keeping it (the worker's reader: same limits, same warnings, same loss). */
export async function importXlsxInto(bytes: Uint8Array, options: ImportXlsxOptions, sink?: SheetSink): Promise<SpreadsheetImportResult> {
  try {
    const { limits: limitOptions, memoryBytes } = withMemoryBudget(options);
    const pkg = await XlsxPackage.open(bytes, { limits: limitOptions, memoryBytes });
    const workbookPart = await findWorkbookPart(pkg);
    if (isBinaryWorkbook(pkg, workbookPart)) {
      throw new ImportError('legacy-binary', 'This is a binary Excel workbook (.xlsb), which cannot be opened. In Excel, use Save As and choose Excel Workbook (.xlsx).');
    }
    return await readPackage(pkg, resolveLimits(limitOptions), sink);
  } catch (e) {
    throw toImportError(e);
  }
}

/**
 * The limits an import runs with: the caller's, with the cell limit lowered to what `memoryBudget` allows when that is the lower of the two (never raised).
 * `memoryBytes` is the budget when it is what set the limit (the loss items then name it), else `undefined`.
 */
export function withMemoryBudget(options: ImportXlsxOptions): { limits: Partial<ImportLimits> | undefined; memoryBytes: number | undefined } {
  const budget = options.memoryBudget;
  if (typeof budget !== 'number' || !Number.isFinite(budget) || budget < 0) return { limits: options.limits, memoryBytes: undefined };
  const cap = cellsWithin(budget);
  if (cap >= resolveLimits(options.limits).maxTotalCells) return { limits: options.limits, memoryBytes: undefined };
  return { limits: { ...options.limits, maxTotalCells: cap }, memoryBytes: budget };
}

async function readPackage(pkg: XlsxPackage, limits: ImportLimits, sink?: SheetSink): Promise<SpreadsheetImportResult> {
  // a workbook part that is not XML (or has too many elements) leaves nothing to read (any other damaged part is a warning)
  const parts = await readWorkbookParts(pkg, { strict: true });
  const warnings: string[] = [];
  const sheets: SpreadsheetSheet[] = [];
  // warnings about single sheets (a repeated part, a repeated name) are given for the first few, then counted
  const sheetWarnings = new CappedWarnings((m) => warnings.push(m), 'sheet warnings');
  const formatWarnings = new CappedWarnings((m) => warnings.push(m), 'sheet column and size warnings');
  const names = new Names();
  // what the whole package may still spend, shared by all its sheets, and the parts read so far (a part is read once)
  const budget = readBudget(limits, pkg.loss);
  const readParts = new Set<string>();
  const commentReader = new CommentReader(pkg, budget, parts.workbook.parts.persons, (message) => warnings.push(message));
  // what is kept as written (S15): the workbook's own elements first, so the parts they name are theirs when a sheet names them too
  const opaque = new OpaqueReader(pkg, limits, structuralParts(parts.workbook), pkg.loss, (message) => warnings.push(message));
  await opaque.workbook(parts.workbook.part, await pkg.text(parts.workbook.part));
  const formats = readFormats(parts.styles, budget, (message) => warnings.push(message));
  // where each workbook sheet that has a tab (by its place in the workbook) went in `sheets`, for the active tab: a hidden sheet is never the active one
  const placed = new Map<number, number>();
  const positions: number[] = [];
  sink?.begin(Math.min(limits.maxSheets, parts.workbook.sheets.filter((r) => r.kind === 'worksheet' && r.part !== undefined).length));
  for (const [position, ref] of parts.workbook.sheets.entries()) {
    // only worksheets are read (a chart sheet has no cells), and one whose part is missing was already reported by the package
    if (ref.kind !== 'worksheet' || ref.part === undefined) continue;
    if (sheets.length >= limits.maxSheets) {
      warnings.push(`The workbook has more than ${limits.maxSheets} worksheets (the import limit maxSheets); the others were not read. Raise the limit with the limits option.`);
      pkg.loss.add('sheets', '', parts.workbook.sheets.slice(position).filter((r) => r.kind === 'worksheet' && r.part !== undefined).length);
      break;
    }
    // each part is read once: a second sheet naming a part is how one large part is made to count many times over
    // (the part name is the package's own spelling: the workbook reader has already resolved it, case-insensitively)
    if (readParts.has(ref.part)) {
      sheetWarnings.add(`The sheet "${abbreviate(ref.name)}" names the part ${abbreviate(ref.part)}, which another sheet already uses; it was not read.`);
      continue;
    }
    readParts.add(ref.part);
    const name = names.unique(ref.name, sheetWarnings);
    // a sheet that comes after the cell or scan budget is spent is not kept if it has anything to cut (an empty one is), and a part is
    // still read for that: it is inflated once and stops at its first cell
    const spent = budget.cells <= 0 || budget.scanned <= 0;
    const cuts = budget.cuts;
    const context: SheetContext = {
        styles: parts.styles,
        formats,
        sharedStrings: parts.sharedStrings,
        colors: parts.colors,
        date1904: parts.workbook.date1904,
        maxSheetFormulaChars: limits.maxSheetFormulaChars,
        budget,
        warn: (message) => warnings.push(message),
        warnSheet: (message) => formatWarnings.add(message),
        dropped: (d) => opaque.report(d),
    };
    const index = sheets.length;
    const stream = sink?.stream;
    const text = await pkg.text(ref.part);
    stream?.plan?.(index, isPlainSheet(text));
    const sheet =
      stream === undefined
        ? readSheet(text, { ...ref, name }, context)
        : await readSheetStreamed(text, { ...ref, name }, { ...context, stream: { chunkCells: stream.chunkCells, chunk: (e) => stream.chunk(index, e), patch: (p) => stream.patch(index, p), end: (n) => stream.end(index, n) } });
    if (spent && budget.cuts > cuts) {
      names.forget(name);
      continue;
    }
    const threads = await commentReader.read(ref);
    if (threads.length > 0) sheet.threads = threads;
    await opaque.sheet(ref, sheet, ref.commentParts.comments !== undefined || ref.commentParts.threadedComments.length > 0);
    if (sheet.visibility === undefined) placed.set(position, sheets.length);
    positions.push(position);
    if (sink !== undefined) {
      if (sink.cells !== undefined) await sink.cells(index, sheet.cells);
      sheet.cells = new Map();
    }
    sheets.push(sheet);
  }
  sheetWarnings.close();
  commentReader.close();
  formatWarnings.close();
  const kept = opaque.result();
  // the package's own warnings (damaged parts, unresolvable relationships) come first, in the order they were met
  return {
    sheets,
    sheetPositions: positions,
    activeSheetIndex: activeSheet(parts.workbook.activeTab, placed),
    warnings: [...new Set([...pkg.warnings, ...warnings])],
    ...toImportExtras(parts),
    limitLoss: pkg.loss.items(),
    opaque: { workbook: kept.workbook },
    opaqueParts: kept.parts,
    opaqueDropped: kept.dropped,
  };
}

/** Lower-cased names of the parts that are the workbook's own (the workbook, its sheets, styles, strings, theme, persons and the notes of its sheets): kept content never points at one. */
function structuralParts(workbook: XlsxWorkbookInfo): ReadonlySet<string> {
  const names = [workbook.part, workbook.parts.sharedStrings, workbook.parts.styles, workbook.parts.theme, workbook.parts.persons];
  for (const sheet of workbook.sheets) names.push(sheet.part, sheet.commentParts.comments, ...sheet.commentParts.threadedComments);
  return new Set(names.flatMap((n) => (n === undefined ? [] : [n.toLowerCase()])));
}

/**
 * Sheet names are unique without regard to case (Excel never writes a clash, other producers do): later ones get ` (2)`, ` (3)`, ...
 * (the name is cut to leave room for it within 31 characters) and a warning. The next number for each name is kept, so naming many
 * sheets alike costs no more than naming them apart.
 */
class Names {
  private readonly taken = new Set<string>();
  private readonly next = new Map<string, number>();

  unique(name: string, warnings: CappedWarnings): string {
    const key = foldSheetName(name);
    let candidate = name;
    if (this.taken.has(key)) {
      let n = this.next.get(key) ?? 2;
      do candidate = withSuffix(name, ` (${n++})`);
      while (this.taken.has(foldSheetName(candidate)));
      this.next.set(key, n);
      warnings.add(`The workbook has more than one sheet named "${abbreviate(name)}"; one was renamed "${abbreviate(candidate)}".`);
    }
    this.taken.add(foldSheetName(candidate));
    return candidate;
  }

  /** The name of a sheet that was not kept is free again. */
  forget(name: string): void {
    this.taken.delete(foldSheetName(name));
  }
}

/**
 * The editor's active sheet for the workbook's `activeTab` (a place among all sheets, chart sheets and sheets without a part
 * included; none: the editor's default), among the sheets that have a tab (`placed`: hidden and very hidden sheets are not in it). When the
 * sheet at that place was not read or is hidden, the next one that is shown; past the last one, the last one shown. 0 when
 * no sheet is shown (the consumer keeps one visible). Never outside `sheets`.
 */
function activeSheet(activeTab: number | undefined, placed: ReadonlyMap<number, number>): number | undefined {
  if (activeTab === undefined) return undefined;
  if (placed.size === 0) return 0;
  const tab = Math.max(activeTab, 0);
  let best: number | undefined;
  let last = -1;
  for (const position of placed.keys()) {
    if (position >= tab && (best === undefined || position < best)) best = position;
    if (position > last) last = position;
  }
  return placed.get(best ?? last) as number;
}
