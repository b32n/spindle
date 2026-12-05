import type { SpreadsheetImportResult, SpreadsheetSheet, XlsxWorkbookInfo } from '@b32nio/spindle-shared/export/xlsx';
import { foldSheetName, withSuffix } from '@b32nio/spindle-shared';
import { ImportError, toImportError } from '../common/import-error';
import { resolveLimits, type ImportLimits } from '../common/safe-zip';
import { abbreviate, CappedWarnings } from './read/capped';
import { CommentReader } from './read/comments';
import { OpaqueReader } from './opaque/reader';
import { XlsxPackage } from './read/package';
import { readWorkbookParts, toImportExtras } from './read';
import { readBudget, readFormats, readSheet } from './read/sheet';
import { findWorkbookPart, isBinaryWorkbook } from './read/workbook';

export interface ImportXlsxOptions {
  /** Overrides of the import limits (`DEFAULT_IMPORT_LIMITS`). */
  limits?: Partial<ImportLimits>;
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
export async function importXlsx(bytes: Uint8Array, options: ImportXlsxOptions = {}): Promise<SpreadsheetImportResult> {
  try {
    const pkg = await XlsxPackage.open(bytes, { limits: options.limits });
    const workbookPart = await findWorkbookPart(pkg);
    if (isBinaryWorkbook(pkg, workbookPart)) {
      throw new ImportError('legacy-binary', 'This is a binary Excel workbook (.xlsb), which cannot be opened. In Excel, use Save As and choose Excel Workbook (.xlsx).');
    }
    return await readPackage(pkg, resolveLimits(options.limits));
  } catch (e) {
    throw toImportError(e);
  }
}

async function readPackage(pkg: XlsxPackage, limits: ImportLimits): Promise<SpreadsheetImportResult> {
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
    const sheet = readSheet(
      await pkg.text(ref.part),
      { ...ref, name },
      {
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
      }
    );
    if (spent && budget.cuts > cuts) {
      names.forget(name);
      continue;
    }
    const threads = await commentReader.read(ref);
    if (threads.length > 0) sheet.threads = threads;
    await opaque.sheet(ref, sheet, ref.commentParts.comments !== undefined || ref.commentParts.threadedComments.length > 0);
    if (sheet.visibility === undefined) placed.set(position, sheets.length);
    positions.push(position);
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
