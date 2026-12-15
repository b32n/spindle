import type {
  SpreadsheetCell,
  SpreadsheetCellValue,
  SpreadsheetDefaultFormat,
  SpreadsheetMergedRange,
  SpreadsheetSheet,
  XlsxColumnInfo,
  XlsxFormulaInfo,
  XlsxHyperlink,
  XlsxRowInfo,
  XlsxSharedString,
  XlsxSheetDetails,
  XlsxSheetFormat,
  XlsxSheetProperties,
  SpreadsheetLink,
  XlsxSheetRef,
  XlsxSheetView,
  XlsxStyles,
} from '@b32nio/spindle-shared/export/xlsx';
import { isOn, isTrue, kid, kids, namespaceCode, type XmlElement } from '../xml';
import { abbreviate, CappedWarnings, flat } from './capped';
import { FilterReader } from './autofilter';
import { readLinkTarget, type LinkRefusal } from '../links';
import { LookCache, type CellLook } from './cell-style';
import { countCover, indexCells, lastCover, sweepCover } from './cell-ranges';
import { MAX_COL, MAX_ROW, parseCellRef, parseRangeRef, type RangeBounds } from './cell-ref';
import { readColor, type ColorContext } from './colors';
import { namespaceOf, scanXml, type SaxAttrs, type SaxHandler, type ScanCursor } from './sax';
import { copyOf, StreamedCells, type CellStream } from './stream-cells';
import { CfReader } from './conditional-format';
import { DvReader } from './data-validation';
import { parseTree } from './tree';
import { decodeStringEscapes } from './shared-strings';
import { LimitLoss } from './limit-loss';
import { shiftFormula } from './shared-formula';
import { MAX_ZOOM, MIN_ZOOM, sheetViewProps, tabColorOf } from './sheet-props';
import { boolAttr, intAttr, numAttr, parseDecimal, parseIndex, put, xsdBoolAttr } from './values';
import { DEFAULT_IMPORT_LIMITS, type ImportLimits } from '../../common/safe-zip';
import { declaredIn, keptElement, standalone } from '../opaque/fragments';
import { isDefaultMargins, KEPT_SHEET_ELEMENTS } from '../opaque/policy';
import { StructuredKept } from '../opaque/structured';
import type { XlsxOpaqueDropped, XlsxOpaqueFragment, XlsxOpaqueSheet } from '@b32nio/spindle-shared/export/xlsx';

// ---------------------------------------------------------------------------
// One worksheet part. The part's text is held as one string (the package hands it over whole); a single forward pass (`scanXml`,
// events, no tree) walks it: `sheetData` is read cell by cell, so besides that string only the cells kept are held. `<col>`,
// `<mergeCell>` and `<hyperlink>` are read as events too, up to a count; the few elements around them that are cut out by offset
// as they close and read as small trees (`sheetPr`, `dimension`, `sheetViews`, `sheetFormatPr`) are read only up to
// `MAX_TREE_CHARS` characters each, and the raw `extLst` kept up to `MAX_EXT_CHARS`: nothing a file names is read without a bound.
//
// What a cell becomes:
//   - value by type (`t`): number (plain decimals only), shared string, formula string result, boolean, error text, inline
//     string, ISO date (validated, as the serial); `_xHHHH_` escapes are decoded in inline and formula strings as in shared
//     strings; an empty cell (no value and nothing of a formula) is not kept, as before
//   - formula: text of `<f>`; shared formulas are expanded (each cell gets the master's formula moved by its distance from the
//     master), array formulas keep their text on the anchor cell; the cached result is the value. A formula over 8192
//     characters (Excel's own limit) is dropped, and so are the shared-formula cells past a per-sheet and a per-package budget
//     of expanded text (`ImportLimits.maxSheetFormulaChars`, `maxFormulaChars`; a formula costs its length plus
//     `FORMULA_OVERHEAD`, its string's own weight): the value stays, one warning per sheet counts them. `<f/>` with no
//     text (and no `ref`/`si` meaning) is no formula: with a value the cell is a plain value, without one it is not kept
//   - position: a cell or row without a usable `r` follows the previous one silently; only a position that has to be clamped to
//     the sheet limits (past the last column or row) is warned about
//   - hyperlink: the `hyperlinks` entry for the cell, by relationship target (a `location` link is only in `details`); at most
//     `MAX_HYPERLINKS` per sheet, and a link whose relationship the sheet does not have is warned about (the first few, then one count)
//   - cells covered by a merge but its first are dropped, as before (the merge itself is `mergedRanges`); merges and hyperlinks
//     are applied by one sweep over the cells in row order (`cell-ranges.ts`), so a range of a million cells costs no more than
//     one cell and a sheet with thousands of ranges stays near-linear; at most `MAX_MERGES` merges per sheet, and merges and
//     hyperlinks together draw on the package's `maxRanges`, the rest being left out with one counted warning
//   - panes: `frozen` and `frozenSplit` (ECMA-376 18.3.1.66: frozen, but split before) both freeze rows and columns
//
// Cells past the package's cell budget (`ImportLimits.maxTotalCells`) end the scan of the part, with one warning. `<col>` elements
// are read as they come (no tree) up to `MAX_COLS` and applied by a sweep (`applyColumns`), so a file of thousands of
// full-width ranges costs no more than a few.
//
// Never throws: a damaged part gives what precedes the damage and `details.wellFormed = false`; a cell that cannot be read is a
// warning. Everything the file names (shared string index, style index, `si`) is looked up in `Map`s or arrays by number.
// ---------------------------------------------------------------------------

/** What the sheet reader needs from the workbook-level parts. */
export interface SheetContext {
  styles: XlsxStyles;
  sharedStrings: readonly XlsxSharedString[];
  colors: ColorContext;
  /** Cost of the formula text the sheet may gain by expanding shared formulas (`ImportLimits.maxSheetFormulaChars`). */
  maxSheetFormulaChars?: number;
  /** What the package may still spend, shared by all its sheets (`readBudget`); a sheet read alone gets the defaults. */
  budget?: ReadBudget;
  /** The cell formats' looks, shared by all the sheets of the workbook (`readFormats`); a sheet read alone makes its own. */
  formats?: LookCache;
  /** The workbook counts days from 1904-01-01 (`workbookPr date1904`): an ISO date of a `t="d"` cell is a serial of that system. */
  date1904?: boolean;
  /** Receives non-fatal problems. */
  warn: (message: string) => void;
  /** Receives the per-sheet warnings about `sheetFormatPr` (one for each sheet with a bad size, or hidden rows): the package caps them over all its sheets. Default: `warn`. */
  warnSheet?: (message: string) => void;
  /** Receives what the sheet reader leaves out of the content it keeps as written (a repeated element: S15). */
  dropped?: (what: XlsxOpaqueDropped) => void;
  /** Where the cells go as they are read (the worker's reader): the sheet then has no cells of its own, and `readSheetStreamed` is how it is read. */
  stream?: CellStream;
}

/**
 * What a package may still spend over all its worksheets: cells kept, cost of expanded shared-formula text, merged ranges and hyperlinks
 * kept, rows with settings kept, column settings, characters of raw extension lists and cell and row elements scanned. What a budget
 * cuts is counted in `loss` (the package's own, when the sheets are read through one), with the limits that name it.
 */
export interface ReadBudget {
  cells: number;
  formulaChars: number;
  ranges: number;
  rows: number;
  columns: number;
  extensionChars: number;
  scanned: number;
  /** Comments and characters of comment text still to be kept (`maxComments`, `maxCommentChars`). */
  comments: number;
  commentChars: number;
  /** Filter values, date groups, comparisons and sort conditions still to be kept (`maxFilterItems`). */
  filterItems: number;
  /** Conditional format rules, ranges and characters of rules kept as written still to be kept (`maxCfRules`, `maxCfRanges`, `maxCfRawChars`). */
  cfRules: number;
  cfRanges: number;
  cfRaw: number;
  /** Data validation rules and ranges still to be kept (`maxDvRules`, `maxDvRanges`). */
  dvRules: number;
  dvRanges: number;
  /** Sheets so far that a cell or scan limit cut (the reader of a package drops a sheet that is cut before it keeps anything). */
  cuts: number;
  readonly limits: ImportLimits;
  readonly loss: LimitLoss;
}

export const readBudget = (limits: ImportLimits, loss: LimitLoss = new LimitLoss(limits)): ReadBudget => ({
  cells: limits.maxTotalCells,
  formulaChars: limits.maxFormulaChars,
  ranges: limits.maxRanges,
  rows: limits.maxRows,
  columns: limits.maxColumns,
  extensionChars: limits.maxExtensionChars,
  scanned: limits.maxScannedElements,
  comments: limits.maxComments,
  commentChars: limits.maxCommentChars,
  filterItems: limits.maxFilterItems,
  cfRules: limits.maxCfRules,
  cfRanges: limits.maxCfRanges,
  cfRaw: limits.maxCfRawChars,
  dvRules: limits.maxDvRules,
  dvRanges: limits.maxDvRanges,
  cuts: 0,
  limits,
  loss,
});

/** The looks of a workbook's cell formats, for all its sheets: the first number format code over 255 characters is warned about, and each is counted as a loss. */
export function readFormats(styles: XlsxStyles, budget: ReadBudget, warn: (message: string) => void): LookCache {
  return new LookCache(styles, () => {
    if (budget.loss.add('numberFormats')) warn('A number format code is over 255 characters (Excel allows no more); it is kept as written and not read as a date or time.');
  });
}

/** What an expanded formula costs beyond its characters: the string's own weight (about 32 bytes), counted as characters of 2 bytes. */
export const FORMULA_OVERHEAD = 16;

/** Most `<col>` elements read from one sheet (the sheet has 16,384 columns, and a valid file has no overlapping ones); the rest are left out with a warning, and all sheets together draw on `maxColumns`. */
export const MAX_COLS = MAX_COL;

/** Most merged ranges read from one sheet (a sheet has 1,048,576 rows, so no sound file has more merges than that). */
export const MAX_MERGES = MAX_ROW;

/** Most hyperlinks read from one sheet: Excel's own limit (65,530 per worksheet). */
export const MAX_HYPERLINKS = 65_530;

/** Longest `sheetPr`, `dimension`, `sheetViews` or `sheetFormatPr` element (characters) that is read: real ones are a few hundred, and an element is read as a tree. A longer one is left out with a warning. */
export const MAX_TREE_CHARS = 64 * 1024;

/** Longest `extLst` (characters) kept raw in `details.extLst`: extensions of a large sheet (conditional formats, sparklines) run to hundreds of KB; a longer one is left out with a warning. */
export const MAX_EXT_CHARS = 8 * 1024 * 1024;

/** Longest element kept as written (characters); `extLst` has its own, larger bound (`MAX_EXT_CHARS`). */
export const MAX_FRAGMENT_CHARS = 1024 * 1024;

/** Most warnings one sheet adds for single cells; the rest are counted in one closing message. */
const MAX_CELL_WARNINGS = 20;

/** Longest formula Excel accepts (characters); a longer one in a file is not read. */
export const MAX_FORMULA_CHARS = 8192;

const ISO_DATE = /^(\d{4})-(\d{2})-(\d{2})(?:T(\d{2}):(\d{2})(?::(\d{2}(?:\.\d+)?))?)?Z?$/;
const EXCEL_EPOCH_UTC = Date.UTC(1899, 11, 30);
const DAY_MS = 86_400_000;

/** Serial of 1904-01-01 in the 1900 system. */
const DAYS_1904 = 1462;

const DAYS_IN_MONTH = [31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];

/**
 * The serial number of an ISO 8601 date or date-time (`t="d"` cells), or `undefined` when it is not one: the date must exist
 * (`2020-02-30` does not), the time be in range, and the day not lie before 1900-01-01 (Excel has no serial for an earlier one).
 * A year under 100 is that year, not 19xx. Serials count as Excel does, including its 1900 leap-year bug (it has a 1900-02-29,
 * serial 60, that never existed): 1900-01-01 is 1, 1900-02-28 is 59 and 1900-03-01 is 61, from where a serial is the days
 * after 1899-12-30. In a 1904 workbook (`date1904`) serial 0 is 1904-01-01 and an earlier day has no serial.
 */
export function isoToSerial(text: string, date1904 = false): number | undefined {
  const m = ISO_DATE.exec(text.trim());
  if (m === null) return undefined;
  const [year, month, day, hour, minute] = [m[1], m[2], m[3], m[4] ?? '0', m[5] ?? '0'].map(Number);
  const second = Number(m[6] ?? 0);
  if (month < 1 || month > 12 || day < 1 || hour > 23 || minute > 59 || second >= 60) return undefined;
  const leap = year % 4 === 0 && (year % 100 !== 0 || year % 400 === 0);
  if (day > DAYS_IN_MONTH[month - 1] + (month === 2 && leap ? 1 : 0)) return undefined;
  const date = new Date(0);
  date.setUTCFullYear(year, month - 1, day);
  const days = (date.getTime() - EXCEL_EPOCH_UTC) / DAY_MS;
  if (days < 2) return undefined;
  // the days before the fake 1900-02-29 sit one serial lower than the days since the epoch say
  const shift = days < 61 ? DAY_MS : 0;
  const serial = (date.getTime() + ((hour * 60 + minute) * 60 + second) * 1000 - EXCEL_EPOCH_UTC - shift) / DAY_MS;
  // (1904-01-01 is serial 1462 of the 1900 system, from 1900-03-01 on the two count the same days)
  return date1904 ? (serial >= DAYS_1904 ? serial - DAYS_1904 : undefined) : serial;
}

/** Width of a column in px, as the editor measures it (the inverse of the writer's Calibri-11 approximation). */
const excelColumnWidthToPx = (width: number): number => Math.round(width * 7) + 5;
const pointsToPx = (points: number): number => points / 0.75;

/** The sheet's default column width in pixels (`sheetFormatPr defaultColWidth`, read as a column's `width` is), or `undefined` when the file gives none. */
export const defaultColumnWidthPx = (format: XlsxSheetFormat): number | undefined =>
  format.defaultColWidth !== undefined ? excelColumnWidthToPx(format.defaultColWidth) : undefined;

function readViews(root: XmlElement | undefined): XlsxSheetView[] {
  return kids(root, 'sheetView').map((v) => {
    const a = v.attrs;
    const view: XlsxSheetView = { activeCells: kids(v, 'selection').flatMap((s) => (s.attrs.activeCell === undefined ? [] : [s.attrs.activeCell])) };
    put(view, 'showGridLines', boolAttr(a.showGridLines));
    put(view, 'showRowColHeaders', boolAttr(a.showRowColHeaders));
    put(view, 'showZeros', boolAttr(a.showZeros));
    put(view, 'rightToLeft', boolAttr(a.rightToLeft));
    put(view, 'tabSelected', boolAttr(a.tabSelected));
    put(view, 'zoomScale', numAttr(a.zoomScale));
    put(view, 'zoomScaleNormal', numAttr(a.zoomScaleNormal));
    put(view, 'view', a.view);
    put(view, 'topLeftCell', a.topLeftCell);
    const pane = kid(v, 'pane');
    if (pane) {
      view.pane = {};
      put(view.pane, 'xSplit', numAttr(pane.attrs.xSplit));
      put(view.pane, 'ySplit', numAttr(pane.attrs.ySplit));
      put(view.pane, 'topLeftCell', pane.attrs.topLeftCell);
      put(view.pane, 'activePane', pane.attrs.activePane);
      put(view.pane, 'state', pane.attrs.state);
    }
    return view;
  });
}

/** Excel's largest row height (points) and column width (characters): a `sheetFormatPr` value outside 0 < value <= the maximum is not a size the editor can use. */
const MAX_ROW_HEIGHT_PT = 409.5;
/** Smallest default row height (points) that is read: a default under one point (rows a fraction of a pixel tall) is not a size anyone chose. */
const MIN_ROW_HEIGHT_PT = 1;
const MAX_COL_WIDTH_CHARS = 255;

/**
 * The sheet's `sheetFormatPr`. A default size outside Excel's range (`defaultRowHeight` 1 <= h <= 409.5 points, `defaultColWidth` and
 * `baseColWidth` 0 < w <= 255 characters; `baseColWidth` may also be 0) is ignored: the editor's own default stays, and `ignored` is told which
 * attribute it was (the sheet gets one warning for all of them). `zeroHeight` (rows hidden by default) is read, but the editor has no such default.
 */
function readFormat(el: XmlElement | undefined, ignored: string[]): XlsxSheetFormat {
  const format: XlsxSheetFormat = {};
  if (!el) return format;
  const a = el.attrs;
  const inRange = (name: string, value: number | undefined, max: number, allowZero = false, min = 0): number | undefined => {
    if (value === undefined) return undefined;
    if ((value > min || (allowZero && value === 0) || (min > 0 && value === min)) && value <= max) return value;
    ignored.push(`${name}="${abbreviate(a[name] as string)}"`);
    return undefined;
  };
  put(format, 'defaultColWidth', inRange('defaultColWidth', numAttr(a.defaultColWidth), MAX_COL_WIDTH_CHARS));
  put(format, 'baseColWidth', inRange('baseColWidth', numAttr(a.baseColWidth), MAX_COL_WIDTH_CHARS, true));
  put(format, 'defaultRowHeight', inRange('defaultRowHeight', numAttr(a.defaultRowHeight), MAX_ROW_HEIGHT_PT, false, MIN_ROW_HEIGHT_PT));
  put(format, 'customHeight', boolAttr(a.customHeight));
  put(format, 'zeroHeight', boolAttr(a.zeroHeight));
  put(format, 'outlineLevelRow', intAttr(a.outlineLevelRow));
  put(format, 'outlineLevelCol', intAttr(a.outlineLevelCol));
  return format;
}

function readProperties(el: XmlElement | undefined, colors: ColorContext): XlsxSheetProperties {
  const props: XlsxSheetProperties = {};
  if (!el) return props;
  put(props, 'codeName', el.attrs.codeName);
  put(props, 'filterMode', boolAttr(el.attrs.filterMode));
  put(props, 'tabColor', readColor(kid(el, 'tabColor'), colors));
  const outline = kid(el, 'outlinePr');
  put(props, 'summaryBelow', outline && outline.attrs.summaryBelow !== undefined ? isOn(outline.attrs.summaryBelow) : undefined);
  put(props, 'summaryRight', outline && outline.attrs.summaryRight !== undefined ? isOn(outline.attrs.summaryRight) : undefined);
  put(props, 'fitToPage', boolAttr(kid(el, 'pageSetUpPr')?.attrs.fitToPage));
  return props;
}

/** One `<col>` element, or `undefined` when its range is not one. */
function readColumn(attrs: SaxAttrs): XlsxColumnInfo | undefined {
  const min = intAttr(attrs.min);
  const max = intAttr(attrs.max);
  if (min === undefined || max === undefined || min < 1 || max < min) return undefined;
  const col: XlsxColumnInfo = { min, max };
  put(col, 'width', numAttr(attrs.width));
  put(col, 'hidden', boolAttr(attrs.hidden));
  put(col, 'customWidth', boolAttr(attrs.customWidth));
  put(col, 'bestFit', boolAttr(attrs.bestFit));
  put(col, 'style', intAttr(attrs.style));
  put(col, 'outlineLevel', intAttr(attrs.outlineLevel));
  put(col, 'collapsed', boolAttr(attrs.collapsed));
  return col;
}

/** How many `<col>` ranges start inside the columns an earlier range (by first column) covers: sorted by first column, one pass. */
function overlappingColumnRanges(columns: readonly XlsxColumnInfo[]): number {
  if (columns.length < 2) return 0;
  const sorted = columns.map((c) => [c.min, c.max] as const).sort((a, b) => a[0] - b[0]);
  let overlapping = 0;
  let end = sorted[0][1];
  for (let i = 1; i < sorted.length; i++) {
    if (sorted[i][0] <= end) overlapping++;
    end = Math.max(end, sorted[i][1]);
  }
  return overlapping;
}

/**
 * The value each column up to `maxCol` ends with for one attribute: where ranges overlap the last one that names the attribute
 * wins. The ranges are taken last to first and each column takes the first value it meets, so a column is visited once however
 * many ranges cover it (a "next column not yet taken" pointer with path compression skips the taken ones): near-linear in
 * ranges plus columns, where applying every range to every column it covers is their product.
 */
function lastWriter<T>(columns: readonly XlsxColumnInfo[], pick: (c: XlsxColumnInfo) => T | undefined, maxCol: number): Array<T | undefined> {
  const out = new Array<T | undefined>(maxCol + 1);
  const next = new Int32Array(maxCol + 2).map((_, i) => i);
  const find = (from: number): number => {
    let root = from;
    while (next[root] !== root) root = next[root];
    for (let i = from; next[i] !== root; ) {
      const after = next[i];
      next[i] = root;
      i = after;
    }
    return root;
  };
  for (let k = columns.length - 1; k >= 0; k--) {
    const c = columns[k];
    const value = pick(c);
    if (value === undefined || c.min - 1 > maxCol) continue;
    const last = Math.min(c.max - 1, maxCol);
    for (let i = find(c.min - 1); i <= last; i = find(i)) {
      out[i] = value;
      next[i] = i + 1;
    }
  }
  return out;
}

/** The editor's column widths and hidden columns from the `<col>` ranges, over the columns up to `maxCol` (in column order). */
function applyColumns(columns: readonly XlsxColumnInfo[], maxCol: number): { columnWidths: Map<number, number>; hiddenCols: Set<number> } {
  const widths = lastWriter(columns, (c) => (c.width === undefined ? undefined : excelColumnWidthToPx(c.width)), maxCol);
  const hidden = lastWriter(columns, (c) => c.hidden, maxCol);
  const columnWidths = new Map<number, number>();
  const hiddenCols = new Set<number>();
  for (let i = 0; i <= maxCol; i++) {
    const w = widths[i];
    if (w !== undefined) columnWidths.set(i, w);
    if (hidden[i]) hiddenCols.add(i);
  }
  return { columnWidths, hiddenCols };
}

/**
 * The default format (looks of a `cellXfs` entry) of each column up to `span`, from the `<col style>` ranges: the last range that names a
 * style wins (style 0 is the workbook default and clears an earlier range). Only the columns that have a format are in the result.
 */
function columnFormats(columns: readonly XlsxColumnInfo[], span: number, formats: LookCache, shared: SharedFormats): Map<number, SpreadsheetDefaultFormat> {
  const out = new Map<number, SpreadsheetDefaultFormat>();
  if (span <= 0) return out;
  const styles = lastWriter(columns, (c) => c.style, span - 1);
  for (let i = 0; i < span; i++) {
    const index = styles[i];
    const look = index === undefined || index < 1 ? undefined : formats.get(index);
    if (look?.style || look?.numberFormat) out.set(i, lineFormatOf(look, shared));
  }
  return out;
}

/** The default formats made so far in one sheet, by the look they come from: columns and rows of one format share one object (a consumer counts them by identity). */
type SharedFormats = Map<object, SpreadsheetDefaultFormat>;

function lineFormatOf(look: CellLook, shared: SharedFormats): SpreadsheetDefaultFormat {
  let format = shared.get(look);
  if (!format) {
    format = { style: look.style, numberFormat: look.numberFormat };
    shared.set(look, format);
  }
  return format;
}

/** One `<hyperlink>` element, or `undefined` when it has no range. A missing relationship is reported through `missing`. */
function readLink(attrs: SaxAttrs, targets: ReadonlyMap<string, string>, missing: (message: string) => void): XlsxHyperlink | undefined {
  const ref = attrs.ref;
  if (ref === undefined) return undefined;
  const link: XlsxHyperlink = { ref };
  const id = attrs.id;
  if (id !== undefined) {
    const target = targets.get(id);
    if (target !== undefined) link.target = target;
    else missing(`The hyperlink at ${abbreviate(ref)} names the relationship ${abbreviate(id)}, which the sheet does not have.`);
  }
  put(link, 'location', attrs.location);
  put(link, 'display', attrs.display);
  put(link, 'tooltip', attrs.tooltip);
  return link;
}

interface RawFormula {
  text: string;
  /** The text went over `MAX_FORMULA_CHARS` (it is not kept past that point). */
  tooLong: boolean;
  type: string | undefined;
  ref: string | undefined;
  si: string | undefined;
}

interface Master {
  /** `undefined` when the master's formula was too long to keep (its cells lose theirs too). */
  formula: string | undefined;
  row: number;
  col: number;
}

/** The top-level elements of a worksheet that are cut out as small trees. */
const SMALL = new Set(['sheetPr', 'dimension', 'sheetViews', 'sheetFormatPr']);

/** Read one worksheet part. `text` is the part's text (`undefined` when it could not be read: an empty sheet and a warning from the package). */
export function readSheet(text: string | undefined, ref: XlsxSheetRef, ctx: SheetContext): SpreadsheetSheet {
  // (a read with no stream never waits: it is done at the first step)
  return readSheetSteps(text, ref, { ...ctx, stream: undefined }).next().value as SpreadsheetSheet;
}

/**
 * `readSheet` with the cells given to `ctx.stream` as they are read (chunks, then the patches the sheet's own map would have made, `stream-cells.ts`), the scan waiting for the stream when it asks to.
 * The sheet has the same content and the same order of warnings and losses as `readSheet`'s, with an empty `cells` map.
 */
export async function readSheetStreamed(text: string | undefined, ref: XlsxSheetRef, ctx: SheetContext & { stream: CellStream }): Promise<SpreadsheetSheet> {
  const steps = readSheetSteps(text, ref, ctx);
  for (let step = steps.next(); ; step = steps.next()) {
    if (step.done) return step.value;
    await step.value;
  }
}

function* readSheetSteps(text: string | undefined, ref: XlsxSheetRef, ctx: SheetContext): Generator<Promise<void>, SpreadsheetSheet> {
  const { styles, sharedStrings } = ctx;
  const formulaBudget = ctx.maxSheetFormulaChars ?? DEFAULT_IMPORT_LIMITS.maxSheetFormulaChars;
  const budget = ctx.budget ?? readBudget(DEFAULT_IMPORT_LIMITS);
  const name = ref.name;
  // the file's own text (the sheet's name, a cell's address or value) is quoted in warnings shortened: a warning must not grow with it
  const label = abbreviate(name);
  const cells = new Map<string, SpreadsheetCell>();
  const streamed = ctx.stream === undefined ? undefined : new StreamedCells(ctx.stream);
  const formats = ctx.formats ?? readFormats(styles, budget, ctx.warn);
  const masters = new Map<string, Master>();
  const rowInfo = new Map<number, XlsxRowInfo>();
  const trees = new Map<string, XmlElement>();
  const tooBig = new Set<string>();
  const columns: XlsxColumnInfo[] = [];
  const merges: SpreadsheetMergedRange[] = [];
  const hyperlinks: XlsxHyperlink[] = [];
  // only the first `mergeCells` and the first `hyperlinks` element are read (as for the other single elements)
  const listsSeen = new Set<string>();
  let targets: Map<string, string> | undefined;
  let mergesLeftOut = 0;
  let linksLeftOut = 0;
  let rowsLeftOut = 0;
  const linkWarnings = new CappedWarnings(ctx.warn, `${label} hyperlink warnings`);
  const filters = new FilterReader(budget, (id, part) => {
    const style = formats.dxf(id)?.style;
    return part === 'fill' ? style?.backgroundColor : style?.fontColor;
  });
  // (the conditional formatting blocks: read as events by their own reader, made when the first block comes)
  let cf: CfReader | undefined;
  // (the data validations: the first `dataValidations` list, read as events by its own reader)
  let dv: DvReader | undefined;
  let columnsLeftOut = 0;
  let truncated = false;
  let scanCut = false;
  let extLst: string | undefined;
  let maxRow = 0;
  let maxCol = 0;
  let cellWarnings = 0;
  const warnCell = (address: string, message: string): void => {
    if (cellWarnings++ < MAX_CELL_WARNINGS) ctx.warn(`${label}!${abbreviate(address)}: ${message}`);
  };
  let missingStrings = 0;
  let missingStyles = 0;
  let formulaChars = 0;
  let formulasTooLong = 0;
  let formulasOverBudget = 0;

  // sheetData state
  let depth = 0;
  let top = '';
  let row = -1;
  let col = -1;
  let cellAttrs: SaxAttrs | undefined;
  let value = '';
  let formula: RawFormula | undefined;
  let inline = '';
  let hasValue = false;
  let sink: 'v' | 'f' | 't' | undefined;
  let inInline = false;
  let phonetic = 0;
  let smallStart = -1;
  // the elements kept as written (S15): where the open one starts and what it is called, and the root's namespace declarations they are made to stand alone with
  let keptStart = -1;
  let keptName = '';
  let rootDeclared: ReadonlyMap<string, string> = new Map();
  const keptFragments: XlsxOpaqueFragment[] = [];
  const keptSeen = new Set<string>();
  const structured = new StructuredKept();

  /** Read a small element as a tree, unless it is over `MAX_TREE_CHARS` (then it is left out, with a warning); the first of its name counts. */
  const keepTree = (tag: string, from: number, to: number): void => {
    if (trees.has(tag) || tooBig.has(tag)) return;
    if (to - from > MAX_TREE_CHARS) {
      tooBig.add(tag);
      budget.loss.add('elements', name);
      ctx.warn(`${label}: the ${tag} element is over ${MAX_TREE_CHARS} characters; it was not read.`);
      return;
    }
    // (a tree built from events: its attribute values are copies of their own, so a 13-character `dimension` does not keep the sheet's text alive)
    const { root } = parseTree((text as string).slice(from, to), MAX_TREE_CHARS);
    if (root) trees.set(tag, root);
  };

  // a shifted formula is about as long as its master (a few characters more or less where a reference gains or loses digits)
  const affordable = (cost: number): boolean => formulaChars + cost <= formulaBudget && cost <= budget.formulaChars;

  const finishCell = (): void => {
    const attrs = cellAttrs as SaxAttrs;
    cellAttrs = undefined;
    const address = attrs.r ?? `#${row + 1}:${col + 1}`;
    const type = attrs.t ?? 'n';
    const out: SpreadsheetCell = { value: null };

    let result: SpreadsheetCellValue = null;
    let sharedIndex: number | undefined;
    if (type === 's') {
      const idx = parseIndex(value);
      const item = idx === undefined ? undefined : sharedStrings[idx];
      if (item !== undefined) {
        result = item.text;
        sharedIndex = idx;
      } else if (value.trim() !== '') missingStrings++;
    } else if (type === 'inlineStr') {
      result = hasValue || inline !== '' ? flat(decodeStringEscapes(inline !== '' ? inline : value)) : null;
    } else if (type === 'str') {
      result = hasValue ? flat(decodeStringEscapes(value)) : null;
    } else if (type === 'b') {
      result = hasValue ? isTrue(value.trim()) : null;
    } else if (type === 'e') {
      result = hasValue ? flat(value) : null;
    } else if (type === 'd') {
      const serial = hasValue ? isoToSerial(value, ctx.date1904) : undefined;
      if (hasValue && serial === undefined) warnCell(address, `"${abbreviate(value)}" is not a date${ctx.date1904 ? ' on or after 1904-01-01 (the first day of this workbook\'s date system)' : ''}; imported as text`);
      result = serial ?? (hasValue ? flat(value) : null);
    } else if (hasValue && value.trim() !== '') {
      const n = parseDecimal(value);
      if (n === undefined) {
        warnCell(address, `"${abbreviate(value)}" is not a number; imported as text`);
        result = flat(value);
      } else result = n;
    }

    const styleIndex = attrs.s === undefined ? 0 : parseIndex(attrs.s);
    const look: CellLook | undefined = styleIndex === undefined ? undefined : formats.get(styleIndex);
    if (look === undefined && attrs.s !== undefined) missingStyles++;

    // (a serial is kept as the file has it: in a 1904 workbook it counts from 1904-01-01, and the workbook says so with `date1904`)
    let formulaText: string | undefined;
    let info: XlsxFormulaInfo | undefined;
    if (formula !== undefined) {
      const f = formula;
      const si = f.si === undefined ? undefined : intAttr(f.si);
      if (f.type === 'shared' && si !== undefined) {
        const key = String(si);
        if (f.tooLong) {
          masters.set(key, { formula: undefined, row, col });
          formulasTooLong++;
        } else if (f.text !== '') {
          formulaText = flat(f.text);
          masters.set(key, { formula: formulaText, row, col });
          info = { type: 'shared', si };
          if (f.ref !== undefined) info.ref = f.ref;
        } else {
          const master = masters.get(key);
          if (master === undefined) warnCell(address, 'shared formula without a resolvable expression; imported as a plain value');
          else if (master.formula === undefined) formulasOverBudget++;
          else if (!affordable(master.formula.length + FORMULA_OVERHEAD)) formulasOverBudget++;
          else {
            formulaText = shiftFormula(master.formula, row - master.row, col - master.col);
            const cost = formulaText.length + FORMULA_OVERHEAD;
            formulaChars += cost;
            budget.formulaChars -= cost;
            info = { type: 'shared', si };
          }
        }
      } else {
        if (f.tooLong) formulasTooLong++;
        else if (f.text !== '') formulaText = flat(f.text);
        if (f.type === 'array') {
          info = { type: 'array' };
          if (f.ref !== undefined) info.ref = f.ref;
          // `cm` (cell metadata) on the cell makes it a dynamic-array formula: it spills instead of being a legacy (CSE) array
          if (attrs.cm !== undefined) info.dynamic = true;
        } else if (f.type === 'dataTable') {
          info = { type: 'dataTable' };
          if (f.ref !== undefined) info.ref = f.ref;
        }
      }
    }

    // an empty cell is not kept: no value and nothing of a formula (a formula with text and no result still is, as is an array or
    // data-table anchor; `<f/>` alone is not one)
    if (result === null && formulaText === undefined && info === undefined) return;
    if (budget.cells <= 0) {
      truncated = true;
      return;
    }
    budget.cells--;
    out.value = result;
    if (formulaText !== undefined) out.formula = formulaText;
    if (look?.style) out.style = look.style;
    if (look?.numberFormat) out.numberFormat = look.numberFormat;
    if (attrs.s !== undefined && look !== undefined) out.styleIndex = styleIndex as number;
    if (sharedIndex !== undefined) out.sharedString = sharedIndex;
    if (info !== undefined) out.formulaInfo = info;
    if (streamed === undefined) cells.set(`${row}:${col}`, out);
    else streamed.add(row, col, out);
    if (row > maxRow) maxRow = row;
    if (col > maxCol) maxCol = col;
  };

  /** The element that has just closed, kept as written (cut from the text, with the root's declarations made its own) unless it is a repeat, is over a bound or the budget is spent. */
  const keepFragment = (end: number): void => {
    const element = keptName;
    const at = keptStart;
    keptStart = -1;
    // (an `mc:AlternateContent` may be repeated: one wraps the controls, another the OLE objects; the packages' reader sorts them out)
    if (element !== 'AlternateContent') {
      if (keptSeen.has(element)) {
        ctx.dropped?.({ what: element, where: label, reason: 'invalid', detail: `the element ${element} is repeated (the first one is kept)` });
        return;
      }
      keptSeen.add(element);
    }
    // (`extLst` was judged above, by its own bounds and the extension budget: it is kept when `extLst` is set)
    if (element === 'extLst') {
      if (extLst !== undefined) keptFragments.push({ element, xml: standalone(extLst, rootDeclared) });
      return;
    }
    if (end - at > MAX_FRAGMENT_CHARS || end - at > budget.extensionChars) {
      if (budget.loss.add('opaque', name)) ctx.warn(`${label}: an element (${element}) kept as written is over ${MAX_FRAGMENT_CHARS} characters or the import limit maxExtensionChars (${budget.limits.maxExtensionChars} characters) for the workbook; it was not kept.`);
      return;
    }
    budget.extensionChars -= end - at;
    keptFragments.push({ element, xml: standalone(flat((text as string).slice(at, end)), rootDeclared) });
  };

  const handler: SaxHandler = {
          open(tag, attrs, selfClosing, start, end, scope, qname) {
            depth++;
            if (depth === 1) rootDeclared = declaredIn(scope);
            else if (depth === 2) {
              top = tag;
              if (tag === 'mergeCells' || tag === 'hyperlinks') {
                if (listsSeen.has(tag)) top = '';
                listsSeen.add(tag);
              }
              if (tag === 'conditionalFormatting') {
                // (any number of blocks; one of another namespace is not one)
                const ns = namespaceCode(namespaceOf(scope, qname));
                if (ns === 'main' || ns === '') {
                  cf ??= new CfReader({ colors: ctx.colors, formats, budget, label, name, warn: ctx.warnSheet ?? ctx.warn, text: text as string });
                  cf.openBlock(attrs);
                } else top = '';
              }
              if (tag === 'dataValidations') {
                // (one list; one of another namespace is not one, and a second is not read)
                const ns = namespaceCode(namespaceOf(scope, qname));
                if ((ns === 'main' || ns === '') && dv === undefined) {
                  dv = new DvReader({ budget, label, name, warn: ctx.warnSheet ?? ctx.warn });
                  dv.openList(attrs);
                } else {
                  top = '';
                  if (dv !== undefined) ctx.dropped?.({ what: tag, where: label, reason: 'invalid', detail: `the element ${tag} is repeated (the first one is kept)` });
                }
              }
              const kept = keptElement(KEPT_SHEET_ELEMENTS, tag, scope, qname);
              // (the margins every sheet has are the writer's: only margins of its own are kept)
              if (kept !== undefined && !(kept === 'pageMargins' && isDefaultMargins(attrs))) {
                keptStart = start;
                keptName = kept;
              }
              if (structured.section(tag) === 'repeated') {
                top = '';
                ctx.dropped?.({ what: tag, where: label, reason: 'invalid', detail: `the element ${tag} is repeated (the first one is kept)` });
              }
              if (SMALL.has(tag) || tag === 'extLst') smallStart = start;
              if (tag === 'autoFilter' || tag === 'sortState') filters.open(depth, top, tag, attrs, scope, qname);
              if (selfClosing && SMALL.has(tag)) {
                keepTree(tag, start, end);
                smallStart = -1;
              }
            } else if (depth > 2 && (top === 'autoFilter' || top === 'sortState')) {
              // (the filter's children: each is checked against the file format and counted against the package's budget)
              if (budget.scanned-- <= 0) scanCut = true;
              filters.open(depth, top, tag, attrs, scope, qname);
            } else if (depth > 2 && top === 'conditionalFormatting') {
              // (a rule counts as a scanned element: a million of them end the scan like a million cells)
              if (depth === 3 && budget.scanned-- <= 0) scanCut = true;
              (cf as CfReader).start(depth, tag, attrs, start, scope, qname);
            } else if (depth > 2 && top === 'dataValidations') {
              // (a rule counts as a scanned element: a million of them end the scan like a million cells)
              if (depth === 3 && budget.scanned-- <= 0) scanCut = true;
              (dv as DvReader).start(depth, tag, attrs, scope, qname);
            } else if (depth === 3 && tag === 'mergeCell' && top === 'mergeCells') {
              const bounds = attrs.ref === undefined ? undefined : parseRangeRef(attrs.ref);
              if (bounds !== undefined) {
                if (merges.length < MAX_MERGES && budget.ranges > 0) {
                  merges.push(bounds);
                  budget.ranges--;
                } else mergesLeftOut++;
              }
            } else if (depth === 3 && tag === 'hyperlink' && top === 'hyperlinks') {
              if (targets === undefined) {
                targets = new Map();
                for (const rel of ref.rels) if (!targets.has(rel.id)) targets.set(rel.id, rel.target);
              }
              if (hyperlinks.length < MAX_HYPERLINKS && budget.ranges > 0) {
                const link = readLink(attrs, targets, (m) => linkWarnings.add(m));
                if (link !== undefined) {
                  hyperlinks.push(link);
                  budget.ranges--;
                }
              } else if (attrs.ref !== undefined) linksLeftOut++;
            } else if (depth === 3 && tag === 'brk' && (top === 'rowBreaks' || top === 'colBreaks')) {
              if (structured.brk(top === 'rowBreaks' ? 'row' : 'col', attrs, budget.ranges > 0)) budget.ranges--;
            } else if (depth === 3 && tag === 'ignoredError' && top === 'ignoredErrors') {
              budget.ranges -= structured.ignoredError(attrs, budget.ranges);
            } else if (depth === 3 && tag === 'col' && top === 'cols') {
              if (budget.scanned-- <= 0) scanCut = true;
              const col = readColumn(attrs);
              if (col !== undefined) {
                if (columns.length < MAX_COLS && budget.columns > 0) {
                  columns.push(col);
                  budget.columns--;
                } else columnsLeftOut++;
              }
            } else if (depth === 3 && tag === 'row' && top === 'sheetData') {
              if (budget.scanned-- <= 0) scanCut = true;
              const r = intAttr(attrs.r);
              if (r !== undefined && r >= 1 && r <= MAX_ROW) row = r - 1;
              else {
                if (attrs.r !== undefined) warnCell(`row ${attrs.r}`, 'the row number is not a row of the sheet; the row follows the previous one');
                if (row + 1 >= MAX_ROW) {
                  warnCell(`row ${row + 2}`, 'the row is past the last row of the sheet; its cells are placed on the last row');
                  row = MAX_ROW - 1;
                } else row++;
              }
              col = -1;
              const info: XlsxRowInfo = { row };
              put(info, 'height', numAttr(attrs.ht));
              put(info, 'hidden', boolAttr(attrs.hidden));
              put(info, 'customHeight', boolAttr(attrs.customHeight));
              put(info, 'style', intAttr(attrs.s));
              put(info, 'customFormat', boolAttr(attrs.customFormat));
              put(info, 'outlineLevel', intAttr(attrs.outlineLevel));
              put(info, 'collapsed', boolAttr(attrs.collapsed));
              if (Object.keys(info).length > 1) {
                // a row given twice replaces its entry, so only a new row costs the budget
                if (rowInfo.has(row)) rowInfo.set(row, info);
                else if (budget.rows > 0) {
                  rowInfo.set(row, info);
                  budget.rows--;
                } else rowsLeftOut++;
              }
            } else if (depth === 4 && tag === 'c' && top === 'sheetData') {
              if (budget.scanned-- <= 0) scanCut = true;
              const pos = attrs.r === undefined ? undefined : parseCellRef(attrs.r);
              if (pos !== undefined) {
                col = pos.col;
                row = pos.row;
              } else if (col + 1 >= MAX_COL) {
                warnCell(`row ${row + 1}`, 'a cell is past the last column of the sheet; it is placed in the last column');
                col = MAX_COL - 1;
              } else col++;
              cellAttrs = attrs;
              value = '';
              inline = '';
              hasValue = false;
              formula = undefined;
              inInline = false;
              phonetic = 0;
            } else if (cellAttrs !== undefined) {
              if (depth === 5 && tag === 'v') {
                sink = 'v';
                hasValue = true;
              } else if (depth === 5 && tag === 'f') {
                sink = 'f';
                formula = { text: '', tooLong: false, type: attrs.t, ref: attrs.ref, si: attrs.si };
              } else if (depth === 5 && tag === 'is') inInline = true;
              else if (inInline && tag === 'rPh') phonetic++;
              else if (inInline && phonetic === 0 && tag === 't') sink = 't';
            }
          },
          close(tag, end) {
            if (top === 'conditionalFormatting' && depth >= 2 && cf !== undefined) {
              if (depth === 2) cf.closeBlock();
              else cf.end(depth, end);
            }
            if (top === 'dataValidations' && depth >= 3 && dv !== undefined) dv.end(depth);
            if (depth === 2 && smallStart >= 0) {
              if (tag !== 'extLst') keepTree(tag, smallStart, end);
              else if (end - smallStart > MAX_EXT_CHARS) {
                budget.loss.add('extLst', name);
                ctx.warn(`${label}: the extension list (extLst) is over ${MAX_EXT_CHARS} characters; it was not kept.`);
              } else if (end - smallStart > budget.extensionChars) {
                // the package's budget: the list is not kept, and the budget is not spent on it (a smaller list in a later sheet may still fit)
                if (budget.loss.add('extLst', name)) ctx.warn(`${label}: the extension lists of the workbook are over the import limit maxExtensionChars (${budget.limits.maxExtensionChars} characters); from this sheet on those that do not fit were not kept.`);
              } else {
                budget.extensionChars -= end - smallStart;
                extLst = flat((text as string).slice(smallStart, end));
              }
              smallStart = -1;
            } else if (cellAttrs !== undefined) {
              if (depth === 4 && tag === 'c') finishCell();
              else if (tag === 'v' || tag === 'f' || tag === 't') sink = undefined;
              else if (tag === 'is') inInline = false;
              else if (tag === 'rPh') phonetic--;
            }
            if (depth === 2 && keptStart >= 0) keepFragment(end);
            depth--;
          },
          text(chunk) {
            if (sink === 'v') value += chunk;
            else if (sink === 'f') {
              const f = formula as RawFormula;
              if (!f.tooLong) {
                f.text += chunk;
                if (f.text.length > MAX_FORMULA_CHARS) {
                  f.tooLong = true;
                  f.text = '';
                }
              }
            }
            else if (sink === 't') inline += chunk;
            else if (top === 'conditionalFormatting' && cf !== undefined) cf.text(chunk);
            else if (top === 'dataValidations' && dv !== undefined) dv.text(chunk);
          },
          halted: () => truncated || scanCut || streamed?.waiting !== undefined,
        };
  const cursor: ScanCursor = {};
  let wellFormed = true;
  if (text !== undefined) {
    for (;;) {
      wellFormed = scanXml(text, handler, undefined, cursor);
      const waiting = streamed?.waiting;
      if (waiting !== undefined) {
        // (the stream is not ready for more cells: the scan goes on when it is)
        yield waiting;
        (streamed as StreamedCells).waiting = undefined;
      }
      // (a scan that was not halted has read to its end: a sheet cut off right after a cell, or at the last `</c>`, ends while the chunk that cell filled is held, and a scan from the old place would read the cells again and spend the budget twice)
      if (waiting === undefined || cursor.halted !== true) break;
    }
  }
  if (truncated || scanCut) budget.cuts++;
  if (truncated) {
    if (budget.loss.add('cells', name)) ctx.warn(`${label}: the workbook has more cells than the import limit allows (maxTotalCells, ${budget.limits.maxTotalCells}; raise it with the limits option); the rest of this sheet, and of the sheets after it, was not read (${streamed?.count ?? cells.size} cells kept here).`);
  }
  if (scanCut) {
    if (budget.loss.add('scan', name)) ctx.warn(`${label}: the workbook has more cell, row and column elements than the import limit allows (maxScannedElements, ${budget.limits.maxScannedElements}; raise it with the limits option); the rest of this sheet, and of the sheets after it, was not read (${streamed?.count ?? cells.size} cells kept here).`);
  }
  cf?.finish();
  dv?.finish();
  const overlapping = overlappingColumnRanges(columns);
  if (overlapping > 0) (ctx.warnSheet ?? ctx.warn)(`${label}: ${overlapping} <col> range(s) overlap an earlier one (a valid file has none); where they overlap, the last range that sets a width, hidden state or format wins.`);
  if (columnsLeftOut > 0 && budget.loss.add('columns', name, columnsLeftOut)) ctx.warn(`${label}: ${columnsLeftOut} column range(s) were left out (the limit is ${MAX_COLS} per sheet and maxColumns, ${budget.limits.maxColumns}, for the workbook); the other sheets that lose some are counted in the import report.`);
  if (!wellFormed) {
    // a cell cut off by the damage is not kept: its value may be partial
    ctx.warn(`The sheet "${label}" is not well-formed XML; it was read as far as the damage (${streamed?.count ?? cells.size} cells).`);
  }
  if (cellWarnings > MAX_CELL_WARNINGS) ctx.warn(`${label}: ${cellWarnings - MAX_CELL_WARNINGS} more cell warnings were left out.`);
  if (formulasTooLong + formulasOverBudget > 0) {
    budget.loss.add('formulas', name, formulasTooLong + formulasOverBudget);
    const reasons = [
      formulasTooLong > 0 ? `${formulasTooLong} over ${MAX_FORMULA_CHARS} characters (and the cells of a shared formula with such a master)` : '',
      formulasOverBudget > 0 ? `${formulasOverBudget} past the limit of ${formulaBudget} characters of expanded shared formulas` : '',
    ].filter((r) => r !== '');
    ctx.warn(`${label}: formulas left out, their values kept: ${reasons.join('; ')}.`);
  }
  if (missingStrings > 0) ctx.warn(`${label}: ${missingStrings} cell(s) refer to a shared string the file does not have; imported as empty.`);
  if (missingStyles > 0) ctx.warn(`${label}: ${missingStyles} cell(s) use a format the file does not have; imported unformatted.`);

  linkWarnings.close();
  if (rowsLeftOut > 0) budget.loss.add('rows', name, rowsLeftOut);
  if (mergesLeftOut + linksLeftOut > 0) budget.loss.add('ranges', name, mergesLeftOut + linksLeftOut);
  if (rowsLeftOut > 0) ctx.warn(`${label}: the settings of ${rowsLeftOut} row(s) were left out (the import limit maxRows).`);
  if (mergesLeftOut > 0) ctx.warn(`${label}: ${mergesLeftOut} merged range(s) were left out (the limit is ${MAX_MERGES} per sheet and maxRanges for the workbook).`);
  if (linksLeftOut > 0) ctx.warn(`${label}: ${linksLeftOut} hyperlink(s) were left out (the limit is ${MAX_HYPERLINKS} per sheet and maxRanges for the workbook).`);
  const views = readViews(trees.get('sheetViews'));

  const refused = new Map<LinkRefusal, number>();
  const refuse = (reason: LinkRefusal): void => void refused.set(reason, (refused.get(reason) ?? 0) + 1);
  if (streamed === undefined) {
    if (dropMergeCovered(cells, merges) > 0) {
      // the extent is that of the cells kept
      maxRow = 0;
      maxCol = 0;
      for (const key of cells.keys()) {
        const i = key.indexOf(':');
        maxRow = Math.max(maxRow, Number(key.slice(0, i)));
        maxCol = Math.max(maxCol, Number(key.slice(i + 1)));
      }
    }
    applyHyperlinks(cells, hyperlinks, refuse);
  } else {
    // (the same two passes over the cells the stream has been given: what they change goes to it as patches, and the last chunk after them)
    const dropped = streamed.covered(merges);
    if (dropped !== undefined) {
      const extent = streamed.extent(dropped);
      maxRow = extent.row;
      maxCol = extent.col;
    }
    const wanted = linkRanges(hyperlinks, refuse);
    yield* streamed.finish(dropped, streamed.linked(dropped, wanted.ranges, wanted.values));
  }
  for (const [reason, n] of refused) linkWarnings.add(`${label}: ${n} hyperlink(s) with ${REFUSALS[reason]} were kept as plain text (only http, https, mailto, tel and links inside the workbook are kept).`);
  const { autoFilter, sortState } = filters.finish();
  if (filters.leftOut.overBudget > 0) {
    if (budget.loss.add('filterItems', name, filters.leftOut.overBudget)) ctx.warn(`${label}: filter values or sort conditions past the import limit maxFilterItems (${budget.limits.maxFilterItems}, for the workbook) were left out; a filter that lost some is not applied.`);
  }
  if (filters.leftOut.invalid > 0) ctx.warn(`${label}: ${filters.leftOut.invalid} filter or sort setting(s) are not valid in the file format and were left out.`);

  // the columns the ranges set, up to the last cell: each draws on the package's column budget, and the ones past it are left out
  let columnCount = 0;
  if (columns.length > 0) {
    columnCount = Math.max(Math.min(maxCol + 1, budget.columns), 0);
    budget.columns -= columnCount;
    if (columnCount < maxCol + 1 && budget.loss.add('columns', name, maxCol + 1 - columnCount)) ctx.warn(`${label}: the widths, hidden state and default formats of ${maxCol + 1 - columnCount} column(s) were left out (the import limit maxColumns, ${budget.limits.maxColumns}, for the workbook); the other sheets that lose some are counted in the import report.`);
  }
  // the columns that carry a width, a hidden state or a default format, past the last cell too (a column is a column of the sheet whether or
  // not a cell is in it, and a formatted one is mostly empty): they draw on the same budget
  let lineSpan = 0;
  for (const c of columns) if (c.width !== undefined || c.hidden || (c.style !== undefined && c.style >= 1)) lineSpan = Math.max(lineSpan, Math.min(c.max, MAX_COL));
  const extra = Math.min(Math.max(lineSpan - columnCount, 0), Math.max(budget.columns, 0));
  budget.columns -= extra;
  // (the columns up to the last cell that had no room are counted above)
  const lineLeftOut = lineSpan - Math.max(columnCount + extra, maxCol + 1);
  if (lineLeftOut > 0 && budget.loss.add('columns', name, lineLeftOut)) ctx.warn(`${label}: the widths, hidden state and default formats of ${lineLeftOut} column(s) past the last cell were left out (the import limit maxColumns, ${budget.limits.maxColumns}, for the workbook); the other sheets that lose some are counted in the import report.`);
  const { columnWidths, hiddenCols } = applyColumns(columns, columnCount + extra - 1);
  const sharedFormats: SharedFormats = new Map();
  const columnStyles = columnFormats(columns, columnCount + extra, formats, sharedFormats);
  const rowStyles = new Map<number, SpreadsheetDefaultFormat>();
  for (const [r, info] of rowInfo) {
    const look = info.customFormat && info.style !== undefined && info.style >= 1 ? formats.get(info.style) : undefined;
    if (look?.style || look?.numberFormat) rowStyles.set(r, lineFormatOf(look, sharedFormats));
  }
  const rowHeights = new Map<number, number>();
  const hiddenRows = new Set<number>();
  // (rows too: a row that sets a height or is hidden is kept past the last cell; the rows are budgeted as they are read)
  for (const [r, info] of rowInfo) {
    if (info.height !== undefined) rowHeights.set(r, pointsToPx(info.height));
    if (info.hidden) hiddenRows.add(r);
  }

  const frozen = views.find((v) => v.pane?.state === 'frozen' || v.pane?.state === 'frozenSplit')?.pane;
  const ignoredFormat: string[] = [];
  const format = readFormat(trees.get('sheetFormatPr'), ignoredFormat);
  if (ignoredFormat.length > 0) (ctx.warnSheet ?? ctx.warn)(`${label}: sheetFormatPr has ${ignoredFormat.length} default size(s) outside Excel's range (${ignoredFormat.join(', ')}); they were ignored and the editor's default size is used.`);
  if (format.zeroHeight) (ctx.warnSheet ?? ctx.warn)(`${label}: rows are hidden by default in the file (sheetFormatPr zeroHeight); the editor has no such default, so they are shown.`);
  const details: XlsxSheetDetails = {
    part: ref.part ?? '',
    state: ref.state,
    properties: readProperties(trees.get('sheetPr'), ctx.colors),
    views,
    format,
    columns,
    rows: [...rowInfo.values()],
    hyperlinks,
    wellFormed,
  };
  put(details, 'dimension', trees.get('dimension')?.attrs.ref);
  put(details, 'extLst', extLst);
  // `sheetPr` keeps its `pageSetUpPr` (fit to page, automatic breaks) beside the page setup; the rest of `sheetPr` is the editor's
  const setUp = kid(trees.get('sheetPr'), 'pageSetUpPr');
  const fitToPage = xsdBoolAttr(setUp?.attrs.fitToPage);
  const autoBreaks = xsdBoolAttr(setUp?.attrs.autoPageBreaks);
  if (fitToPage === true || autoBreaks === false) {
    keptFragments.unshift({ element: 'pageSetUpPr', xml: `<pageSetUpPr${fitToPage === true ? ' fitToPage="1"' : ''}${autoBreaks === false ? ' autoPageBreaks="0"' : ''}/>` });
  }
  if (structured.overLimit > 0) budget.loss.add('keptItems', name, structured.overLimit);
  if (structured.invalid > 0) ctx.dropped?.({ what: 'page breaks and ignored errors', where: label, reason: 'invalid', detail: `${structured.invalid} entry(ies) are not valid in the file format` });
  const opaque: XlsxOpaqueSheet = {
    fragments: keptFragments,
    ...(structured.rowBreaks?.length ? { rowBreaks: structured.rowBreaks } : {}),
    ...(structured.colBreaks?.length ? { colBreaks: structured.colBreaks } : {}),
    ...(structured.ignoredErrors?.length ? { ignoredErrors: structured.ignoredErrors } : {}),
  };
  const view = sheetViewProps(views);
  if (view.badZoom !== undefined) (ctx.warnSheet ?? ctx.warn)(`${label}: the zoom ${view.badZoom} is outside Excel's range (${MIN_ZOOM} to ${MAX_ZOOM} percent); the sheet is shown at 100%.`);
  const tabColor = tabColorOf(details.properties);

  return {
    name,
    cells,
    columnWidths,
    rowHeights,
    hiddenCols,
    hiddenRows,
    columnStyles: columnStyles.size > 0 ? columnStyles : undefined,
    rowStyles: rowStyles.size > 0 ? rowStyles : undefined,
    defaultColumnWidth: defaultColumnWidthPx(details.format),
    defaultRowHeight: details.format.defaultRowHeight !== undefined ? pointsToPx(details.format.defaultRowHeight) : undefined,
    frozenRows: frozen?.ySplit || undefined,
    frozenCols: frozen?.xSplit || undefined,
    ...(ref.state === 'visible' ? {} : { visibility: ref.state }),
    ...(tabColor === undefined ? {} : { tabColor }),
    ...(view.zoom === undefined ? {} : { zoom: view.zoom }),
    ...(view.showGridLines === undefined ? {} : { showGridLines: view.showGridLines }),
    ...(view.rtl === undefined ? {} : { rtl: view.rtl }),
    mergedRanges: merges.length > 0 ? merges : undefined,
    ...(autoFilter === undefined ? {} : { autoFilter }),
    ...(sortState === undefined ? {} : { sortState }),
    ...(cf === undefined || cf.formats.length === 0 ? {} : { conditionalFormats: cf.formats }),
    ...(dv === undefined || dv.validations.length === 0 ? {} : { dataValidations: dv.validations }),
    ...(dv?.settings === undefined || dv.validations.length === 0 ? {} : { dataValidationSettings: dv.settings }),
    ...(keptFragments.length > 0 || opaque.rowBreaks || opaque.colBreaks || opaque.ignoredErrors ? { opaque } : {}),
    details,
  };
}

/** What a refused link address was, for the warning. */
const REFUSALS: Record<LinkRefusal, string> = {
  empty: 'no address',
  long: 'an address over 2,083 characters',
  hidden: 'a blank, control or invisible character inside the address',
  scheme: 'a script, file, relative or unknown address',
};

/** Remove the cells a merge covers but its first; returns how many were removed. */
function dropMergeCovered(cells: Map<string, SpreadsheetCell>, merges: readonly RangeBounds[]): number {
  if (merges.length === 0 || cells.size === 0) return 0;
  // a cell is covered beyond its own merges when more merges cover it than start on it
  const starts = new Map<string, number>();
  for (const m of merges) {
    const key = `${m.startRow}:${m.startCol}`;
    starts.set(key, (starts.get(key) ?? 0) + 1);
  }
  const index = indexCells(cells.keys());
  const covered: string[] = [];
  sweepCover(index, merges, countCover(), (cell, covering) => {
    if (covering > (starts.get(index.keys[cell]) ?? 0)) covered.push(index.keys[cell]);
  });
  for (const key of covered) cells.delete(key);
  return covered.length;
}

/**
 * Give every cell inside a link's range its link (an address, or an object for a location or a tooltip); where links overlap the last one
 * written wins. A link the editor does not accept (see `readLinkTarget`) is not applied, so the cell keeps its text only, and is reported to `refuse`.
 * A range with no cell (a link on an empty cell) gives nothing.
 */
function applyHyperlinks(cells: Map<string, SpreadsheetCell>, links: readonly XlsxHyperlink[], refuse: (reason: LinkRefusal) => void): void {
  const { ranges, values } = linkRanges(links, refuse);
  if (ranges.length === 0 || cells.size === 0) return;
  const index = indexCells(cells.keys());
  sweepCover(index, ranges, lastCover(ranges.length), (cell, last) => {
    if (last < 0) return;
    // (a cell of its own copy: the cells of a range do not share one object)
    (cells.get(index.keys[cell]) as SpreadsheetCell).hyperlink = copyOf(values[last]);
  });
}

/** The ranges of the links the editor accepts, and the link of each; a refused one is told to `refuse`. */
function linkRanges(links: readonly XlsxHyperlink[], refuse: (reason: LinkRefusal) => void): { ranges: RangeBounds[]; values: Array<string | SpreadsheetLink> } {
  const ranges: RangeBounds[] = [];
  const values: Array<string | SpreadsheetLink> = [];
  for (const link of links) {
    const range = link.target === undefined && link.location === undefined ? undefined : parseRangeRef(link.ref);
    if (range === undefined) continue;
    const read = readLinkTarget(link.target, link.location, link.tooltip);
    if (read.kind === 'refused') refuse(read.reason);
    else if (read.kind === 'link') {
      ranges.push(range);
      values.push(read.link);
    }
  }
  return { ranges, values };
}
