import type { SpreadsheetCell, SpreadsheetMergedRange, SpreadsheetSheet } from '@b32nio/spindle-shared/export/xlsx';
import { toFileFormula } from '../future-functions';
import { writableLink } from '../links';
import { columnLetters, MAX_COL, MAX_ROW } from '../read/cell-ref';
import { validZoom } from '../read/sheet-props';
import { NOT_XML } from '../xml';
import { CfReport, conditionalFormattingXml } from './conditional-format';
import { DvReport, dataValidationsXml } from './data-validation';
import { disjoint, int, validRange } from './overlap';
import type { StyleTable } from './styles';
import type { SharedStrings } from './strings';
import { cutText, hasLoneSurrogate, NS_MAIN, NS_R, stringItem, XML_DECLARATION, XmlSink, xmlText } from './xml';

// ---------------------------------------------------------------------------
// A worksheet part. The children of `worksheet` are collected by name and written in the order ECMA-376 gives them (CT_Worksheet,
// `WORKSHEET_ORDER`), so no module that supplies one (the filters, the links, the notes) can put it in the wrong place. `sheetData` is
// written as it is made, row by row, into a `XmlSink`.
//
// The writer takes whatever the editor holds (a peer or a hostile document can put anything in a model), so every value is checked: a cell
// outside the sheet, a range that is not one or meets another, a size outside Excel's range, text over its limit or with a character XML
// cannot hold is written as far as it can be, or left out, and counted in `SheetReport` for the writer's warnings. It never throws.
// ---------------------------------------------------------------------------

/** The children of `worksheet` in the order of CT_Worksheet (ECMA-376 18.3.1.99). */
export const WORKSHEET_ORDER = [
  'sheetPr', 'dimension', 'sheetViews', 'sheetFormatPr', 'cols', 'sheetData', 'sheetCalcPr', 'sheetProtection', 'protectedRanges', 'scenarios',
  'autoFilter', 'sortState', 'dataConsolidate', 'customSheetViews', 'mergeCells', 'phoneticPr', 'conditionalFormatting', 'dataValidations',
  'hyperlinks', 'printOptions', 'pageMargins', 'pageSetup', 'headerFooter', 'rowBreaks', 'colBreaks', 'customProperties', 'cellWatches',
  'ignoredErrors', 'smartTags', 'drawing', 'legacyDrawing', 'legacyDrawingHF', 'drawingHF', 'picture', 'oleObjects', 'controls',
  'webPublishItems', 'tableParts', 'extLst',
] as const;

export type WorksheetChild = (typeof WORKSHEET_ORDER)[number];

/** Excel's limit on the text of a cell. */
export const MAX_CELL_TEXT = 32_767;
/** Excel's longest formula (characters of its text). */
export const MAX_FORMULA_CHARS = 8192;
/** How many formulas over the limit are named one by one in the warning (the others are counted in one more line). */
export const MAX_LONG_FORMULAS_NAMED = 10;
/** The smallest and the largest magnitude Excel stores in a cell (zero excepted): 2.2251E-308 and 9.99999999999999E+307, as Microsoft's "Excel specifications and limits" give them. */
export const MIN_NUMBER = 2.2250738585072014e-308;
export const MAX_NUMBER = 9.99999999999999e307;

/** Excel's largest column width (characters) and row height (points). */
const MAX_COL_WIDTH_CHARS = 255;
const MAX_ROW_HEIGHT_PT = 409.5;
/** The editor's default column width in pixels (Excel's 8.43 characters), for a column that has a format or is hidden and has no width. */
const DEFAULT_COLUMN_WIDTH_PX = 100;

// Excel column width is "characters of the default font that fit", not pixels. This is Microsoft's own documented approximation for
// Calibri 11 (max digit width 7px): https://learn.microsoft.com/en-us/office/troubleshoot/excel/determine-column-widths
const EXCEL_MAX_DIGIT_WIDTH = 7;

/** A column width in pixels as the file writes it (characters); the inverse of the reader's `excelColumnWidthToPx`. */
export const pxToExcelColumnWidth = (px: number): number => Math.round(((px - 5) / EXCEL_MAX_DIGIT_WIDTH) * 100 + 0.5) / 100;

/** Excel row height is in points (1/72in); the editor's grid is in CSS pixels (96dpi). */
export const pxToPoints = (px: number): number => px * 0.75;

/** Engine-internal marker for a circular reference; not a value Excel knows, so it is never written (Excel evaluates a circular reference to 0). */
const INTERNAL_CIRCULAR = '#CIRCULAR!';

/** The error values a cell can hold in a file (`t="e"`): the seven of every version, and the ones the dynamic-array and data-type features added. */
export const ERROR_LITERALS: ReadonlySet<string> = new Set([
  '#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A',
  '#GETTING_DATA', '#SPILL!', '#CALC!', '#FIELD!', '#BLOCKED!', '#UNKNOWN!', '#CONNECT!', '#PYTHON!', '#BUSY!',
]);

/** What one sheet had that could not be written as it was: counted, and told to the caller's `onWarning` once for the workbook. */
export interface SheetReport {
  /** Cells whose key is not a position inside the sheet. */
  badCells: number;
  /** Texts cut at `MAX_CELL_TEXT`. */
  cutTexts: number;
  /** Numbers that are not finite (written as `#NUM!`). */
  badNumbers: number;
  /** Numbers outside Excel's range (a magnitude under 2.2251E-308 is written as 0, one over 9.99999999999999E+307 as `#NUM!`). */
  outOfRangeNumbers: number;
  /** Texts with a lone surrogate half, which has no character to write and is left out. */
  loneSurrogates: number;
  /** Formulas written as their value only because the file format cannot hold their text: it has a character XML cannot hold, or no text at all. */
  formulasDropped: number;
  /** Formulas over `MAX_FORMULA_CHARS`, written as their value only. */
  formulasTooLong: number;
  /** The first `MAX_LONG_FORMULAS_NAMED` of them over the workbook, named for the warning (the sheet's name in the file, the cell, the length). */
  longFormulas: Array<{ sheet: string; ref: string; length: number }>;
  /** Array formula extents that are not valid, do not start at their cell, or overlap another (the formula is written as a plain one). */
  arraysDropped: number;
  /** Merged ranges that are not valid or overlap another. */
  mergesDropped: number;
  /** Sizes (widths, heights), frozen panes and other settings the sheet had that are outside what the format holds. */
  settingsDropped: number;
}

export const emptySheetReport = (): SheetReport => ({ badCells: 0, cutTexts: 0, badNumbers: 0, outOfRangeNumbers: 0, loneSurrogates: 0, formulasDropped: 0, formulasTooLong: 0, longFormulas: [], arraysDropped: 0, mergesDropped: 0, settingsDropped: 0 });

/** What the writer of a sheet is given besides the sheet. */
export interface SheetContext {
  /** The name the sheet has in the file (the warnings name the cell with it). */
  sheetName: string;
  styles: StyleTable;
  strings: SharedStrings;
  report: SheetReport;
  /** The sheet is the one the workbook opens on (`tabSelected`: one sheet only, or Excel opens them grouped). */
  selected: boolean;
  /** Children of `worksheet` other than the ones this module writes, already as XML (`autoFilter`, `sortState`, `hyperlinks`, `legacyDrawing`...). */
  children: Partial<Record<WorksheetChild, string>>;
  /** Whether the `r` namespace has to be declared (a child names a relationship). */
  usesRelationships: boolean;
  /** The kept `pageSetUpPr` (fit to page, automatic breaks), which goes inside `sheetPr` (S15). */
  pageSetUpPr?: string;
  /** What the writer leaves out of the conditional formats of the workbook (one for all its sheets, told to the caller's `onWarning` by the writer); a sheet written alone makes its own. */
  cfReport?: CfReport;
  /** What the writer leaves out of the data validations of the workbook (as `cfReport`). */
  dvReport?: DvReport;
}

/** What a written sheet needs from the rest of the package. */
export interface WrittenSheet {
  bytes: Uint8Array;
  /** A cell is a dynamic-array formula (`cm`): the package needs the metadata part. */
  dynamicArrays: boolean;
  /** A formula the engine could not compute is written (`cachedOnly`): the workbook asks the program that opens it to calculate. */
  cachedOnly: boolean;
}

const KEY = /^(0|[1-9]\d{0,6}):(0|[1-9]\d{0,4})$/;

const letters: string[] = [];
const colName = (col: number): string => (letters[col] ??= columnLetters(col));

/** A1 reference of a 0-based range (a single cell is the cell). */
export const rangeRef = (r: SpreadsheetMergedRange): string =>
  r.startRow === r.endRow && r.startCol === r.endCol ? `${colName(r.startCol)}${r.startRow + 1}` : `${colName(r.startCol)}${r.startRow + 1}:${colName(r.endCol)}${r.endRow + 1}`;

/** An A1 cell or range as bounds (the extent of an array formula), `undefined` for anything else or past the sheet's limits. */
function parseExtent(ref: unknown): SpreadsheetMergedRange | undefined {
  if (typeof ref !== 'string' || ref.length > 25) return undefined;
  const m = /^([A-Z]{1,3})(\d{1,7})(?::([A-Z]{1,3})(\d{1,7}))?$/.exec(ref);
  if (m === null) return undefined;
  const col = (l: string): number => [...l].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0) - 1;
  const range = { startRow: Number(m[2]) - 1, startCol: col(m[1]), endRow: Number(m[m[3] === undefined ? 2 : 4]) - 1, endCol: col(m[3] ?? m[1]) };
  return validRange(range) ? range : undefined;
}

/** The sorted cells of a sheet: positions (row * MAX_COL + col) and the cells, in position order. Keys that are not a position of the sheet are counted in `report`. */
function sortedCells(cells: ReadonlyMap<string, SpreadsheetCell>, report: SheetReport): { positions: Float64Array; cells: SpreadsheetCell[] } {
  const positions = new Float64Array(cells.size);
  const found: SpreadsheetCell[] = [];
  let sorted = true;
  let last = -1;
  for (const [key, cell] of cells) {
    const m = typeof key === 'string' && key.length <= 13 ? KEY.exec(key) : null;
    if (m === null || typeof cell !== 'object' || cell === null) {
      report.badCells++;
      continue;
    }
    const row = Number(m[1]);
    const col = Number(m[2]);
    if (row >= MAX_ROW || col >= MAX_COL) {
      report.badCells++;
      continue;
    }
    const position = row * MAX_COL + col;
    if (position < last) sorted = false;
    last = position;
    positions[found.length] = position;
    found.push(cell);
  }
  const used = positions.subarray(0, found.length);
  if (sorted) return { positions: used, cells: found };
  const order = Uint32Array.from({ length: found.length }, (_, i) => i).sort((a, b) => used[a] - used[b]);
  return { positions: Float64Array.from(order, (i) => used[i]), cells: Array.from(order, (i) => found[i]) };
}

/** A number as a cell holds it: a finite one in Excel's range as it is, zero as 0, anything else counted in `report` and written as Excel stores it (`#NUM!` when too big or not a number, 0 when too small). */
function numberValue(n: number, report: SheetReport): { t?: string; v: string } {
  if (!Number.isFinite(n)) {
    report.badNumbers++;
    return { t: 'e', v: '#NUM!' };
  }
  const magnitude = Math.abs(n);
  if (magnitude > MAX_NUMBER) {
    report.outOfRangeNumbers++;
    return { t: 'e', v: '#NUM!' };
  }
  if (magnitude < MIN_NUMBER && magnitude !== 0) {
    report.outOfRangeNumbers++;
    return { v: '0' };
  }
  return { v: String(n) };
}

/** A text as a cell holds it: cut at Excel's limit and with a lone surrogate half counted (`stringItem` leaves it out), both in `report`. */
function cellText(text: string, report: SheetReport): string {
  if (hasLoneSurrogate(text)) report.loneSurrogates++;
  if (text.length <= MAX_CELL_TEXT) return text;
  report.cutTexts++;
  return cutText(text, MAX_CELL_TEXT);
}

/** The result a formula's `<v>` holds, with the `t` attribute it needs. */
function result(value: SpreadsheetCell['value'], report: SheetReport): { t?: string; v?: string } {
  if (value === INTERNAL_CIRCULAR) return { v: '0' };
  if (typeof value === 'number') return numberValue(value, report);
  if (typeof value === 'boolean') return { t: 'b', v: value ? '1' : '0' };
  if (typeof value === 'string') {
    if (ERROR_LITERALS.has(value)) return { t: 'e', v: value };
    return { t: 'str', v: stringItem(cellText(value, report)) };
  }
  return {};
}

const xmlFormula = (text: string): string => xmlText(text).replace(/\r/g, '&#13;');

/** A cell's `<c>`; `undefined` when it holds nothing to write. */
function cellXml(ref: string, cell: SpreadsheetCell, ctx: SheetContext, arrays: Map<string, SpreadsheetMergedRange>, used: { dynamic: boolean; cachedOnly: boolean }): string | undefined {
  const { report } = ctx;
  const s = ctx.styles.format(cell.style, cell.numberFormat);
  const style = s === 0 ? '' : ` s="${s}"`;
  if (typeof cell.formula === 'string' && cell.formula !== '') {
    // a formula the engine could not evaluate is written as the file had it; any other gets the prefixes the file format needs
    const raw = cell.formula.startsWith('=') ? cell.formula.slice(1) : cell.formula;
    const text = cell.cachedOnly === true ? raw : toFileFormula(raw);
    if (text !== '' && text.length <= MAX_FORMULA_CHARS && !NOT_XML.test(text)) {
      const extent = arrays.get(ref);
      const array = extent === undefined ? '' : ` t="array" ref="${rangeRef(extent)}"`;
      const dynamic = extent !== undefined && cell.dynamicArray === true;
      if (dynamic) used.dynamic = true;
      if (cell.cachedOnly === true) used.cachedOnly = true;
      const { t, v } = result(cell.value, report);
      return `<c r="${ref}"${dynamic ? ' cm="1"' : ''}${style}${t === undefined ? '' : ` t="${t}"`}><f${array}>${xmlFormula(text)}</f>${v === undefined ? '' : `<v>${v}</v>`}</c>`;
    }
    if (text.length > MAX_FORMULA_CHARS) {
      report.formulasTooLong++;
      if (report.longFormulas.length < MAX_LONG_FORMULAS_NAMED) report.longFormulas.push({ sheet: ctx.sheetName, ref, length: text.length });
    } else report.formulasDropped++;
  }
  let value = cell.value;
  const droppedFormula = typeof cell.formula === 'string' && cell.formula !== '';
  if (value === null || value === undefined) {
    // a link with no text shows its address
    const link = cell.hyperlink === undefined ? undefined : writableLink(cell.hyperlink);
    value = link?.url ?? link?.location ?? null;
  }
  if (value === null || value === undefined) return style === '' ? undefined : `<c r="${ref}"${style}/>`;
  if (typeof value === 'number') {
    const { t, v } = numberValue(value, report);
    return `<c r="${ref}"${style}${t === undefined ? '' : ` t="${t}"`}><v>${v}</v></c>`;
  }
  if (typeof value === 'boolean') return `<c r="${ref}"${style} t="b"><v>${value ? 1 : 0}</v></c>`;
  if (typeof value !== 'string') return style === '' ? undefined : `<c r="${ref}"${style}/>`;
  // the value of a cell inside an array formula's range (or of a formula that is not written) keeps its error as an error value; anywhere else the text of an error is text
  if ((cell.inArray === true || droppedFormula) && ERROR_LITERALS.has(value)) return `<c r="${ref}"${style} t="e"><v>${value}</v></c>`;
  return `<c r="${ref}"${style} t="s"><v>${ctx.strings.add(cellText(value, report))}</v></c>`;
}

/** The default sizes written for `sheetFormatPr`: a default outside Excel's range (a column up to 255 characters, a row up to 409.5 points) is not written, as the file format does not hold it. */
function sheetFormat(sheet: SpreadsheetSheet, report: SheetReport): { xml: string; defaultWidthChars: number | undefined } {
  let widthChars: number | undefined;
  if (sheet.defaultColumnWidth !== undefined) {
    const width = typeof sheet.defaultColumnWidth === 'number' ? pxToExcelColumnWidth(sheet.defaultColumnWidth) : NaN;
    // (a 255-character width rounds to 255.01 on the way back from pixels: that is still the limit)
    if (width > 0 && width <= MAX_COL_WIDTH_CHARS + 0.01) widthChars = Math.min(width, MAX_COL_WIDTH_CHARS);
    else report.settingsDropped++;
  }
  let height: number | undefined;
  if (sheet.defaultRowHeight !== undefined) {
    const pt = typeof sheet.defaultRowHeight === 'number' ? pxToPoints(sheet.defaultRowHeight) : NaN;
    if (pt > 0 && pt <= MAX_ROW_HEIGHT_PT) height = pt;
    else report.settingsDropped++;
  }
  const xml = `<sheetFormatPr${widthChars === undefined ? '' : ` defaultColWidth="${widthChars}"`} defaultRowHeight="${height ?? 15}"${height === undefined ? '' : ' customHeight="1"'}/>`;
  return { xml, defaultWidthChars: widthChars };
}

interface ColumnFormat {
  width: number | undefined;
  hidden: boolean;
  style: number;
}

/** `cols`: one `col` for each run of neighbouring columns that have the same width, hidden state and format. */
function colsXml(sheet: SpreadsheetSheet, ctx: SheetContext, defaultWidthChars: number | undefined): string | undefined {
  const columns = new Map<number, ColumnFormat>();
  const at = (col: unknown): ColumnFormat | undefined => {
    if (!int(col, 0, MAX_COL - 1)) {
      ctx.report.settingsDropped++;
      return undefined;
    }
    let c = columns.get(col);
    if (c === undefined) columns.set(col, (c = { width: undefined, hidden: false, style: 0 }));
    return c;
  };
  if (sheet.columnWidths instanceof Map) {
    for (const [col, px] of sheet.columnWidths) {
      const c = at(col);
      if (c === undefined) continue;
      const width = typeof px === 'number' ? pxToExcelColumnWidth(px) : NaN;
      if (width >= 0 && width <= MAX_COL_WIDTH_CHARS + 0.01) c.width = Math.min(width, MAX_COL_WIDTH_CHARS);
      else ctx.report.settingsDropped++;
    }
  }
  if (sheet.hiddenCols instanceof Set) for (const col of sheet.hiddenCols) {
    const c = at(col);
    if (c !== undefined) c.hidden = true;
  }
  if (sheet.columnStyles instanceof Map) for (const [col, format] of sheet.columnStyles) {
    const c = at(col);
    if (c !== undefined) c.style = ctx.styles.defaultFormat(format);
  }
  if (columns.size === 0) return undefined;
  // a column with a format or hidden and no width of its own gets the sheet's default one (the format wants a width)
  const unsized = Math.min(pxToExcelColumnWidth(DEFAULT_COLUMN_WIDTH_PX), MAX_COL_WIDTH_CHARS);
  const fallback = defaultWidthChars ?? unsized;
  const cols = [...columns].sort((a, b) => a[0] - b[0]);
  const out: string[] = [];
  for (let i = 0; i < cols.length; ) {
    const [first, f] = cols[i];
    let last = first;
    let j = i + 1;
    while (j < cols.length && cols[j][0] === last + 1 && cols[j][1].width === f.width && cols[j][1].hidden === f.hidden && cols[j][1].style === f.style) {
      last++;
      j++;
    }
    out.push(`<col min="${first + 1}" max="${last + 1}" width="${f.width ?? fallback}"${f.style === 0 ? '' : ` style="${f.style}"`}${f.hidden ? ' hidden="1"' : ''}${f.width === undefined ? '' : ' customWidth="1"'}/>`);
    i = j;
  }
  return `<cols>${out.join('')}</cols>`;
}

interface RowFormat {
  height: number | undefined;
  hidden: boolean;
  style: number;
}

/** The rows that have a height, are hidden or have a format of their own (by 0-based row). */
function rowFormats(sheet: SpreadsheetSheet, ctx: SheetContext): Map<number, RowFormat> {
  const rows = new Map<number, RowFormat>();
  const at = (row: unknown): RowFormat | undefined => {
    if (!int(row, 0, MAX_ROW - 1)) {
      ctx.report.settingsDropped++;
      return undefined;
    }
    let r = rows.get(row);
    if (r === undefined) rows.set(row, (r = { height: undefined, hidden: false, style: 0 }));
    return r;
  };
  if (sheet.rowHeights instanceof Map) {
    for (const [row, px] of sheet.rowHeights) {
      const r = at(row);
      if (r === undefined) continue;
      const pt = typeof px === 'number' ? pxToPoints(px) : NaN;
      if (pt >= 0 && Number.isFinite(pt)) r.height = Math.min(pt, MAX_ROW_HEIGHT_PT);
      else ctx.report.settingsDropped++;
    }
  }
  if (sheet.hiddenRows instanceof Set) for (const row of sheet.hiddenRows) {
    const r = at(row);
    if (r !== undefined) r.hidden = true;
  }
  if (sheet.rowStyles instanceof Map) for (const [row, format] of sheet.rowStyles) {
    const r = at(row);
    if (r !== undefined) r.style = ctx.styles.defaultFormat(format);
  }
  return rows;
}

const rowAttrs = (f: RowFormat | undefined): string =>
  f === undefined ? '' : `${f.style === 0 ? '' : ` s="${f.style}" customFormat="1"`}${f.height === undefined ? '' : ` ht="${f.height}" customHeight="1"`}${f.hidden ? ' hidden="1"' : ''}`;

/** The sheet view: frozen panes, zoom (10 to 400 percent), hidden grid lines, right-to-left and which sheet is selected. */
function sheetViewsXml(sheet: SpreadsheetSheet, ctx: SheetContext): string {
  const zoom = validZoom(sheet.zoom);
  const frozen = (n: unknown, max: number): number => {
    if (n === undefined || n === 0) return 0;
    if (int(n, 1, max)) return n;
    ctx.report.settingsDropped++;
    return 0;
  };
  const rows = frozen(sheet.frozenRows, MAX_ROW - 1);
  const cols = frozen(sheet.frozenCols, MAX_COL - 1);
  let attrs = '';
  if (sheet.showGridLines === false) attrs += ' showGridLines="0"';
  if (sheet.rtl === true) attrs += ' rightToLeft="1"';
  if (ctx.selected) attrs += ' tabSelected="1"';
  if (zoom !== undefined && zoom !== 100) attrs += ` zoomScale="${zoom}" zoomScaleNormal="${zoom}"`;
  let inner = '';
  if (rows > 0 || cols > 0) {
    const pane = rows > 0 ? (cols > 0 ? 'bottomRight' : 'bottomLeft') : 'topRight';
    const topLeft = `${colName(cols)}${rows + 1}`;
    inner =
      `<pane${cols > 0 ? ` xSplit="${cols}"` : ''}${rows > 0 ? ` ySplit="${rows}"` : ''} topLeftCell="${topLeft}" activePane="${pane}" state="frozen"/>` +
      (pane === 'bottomRight' ? '<selection pane="topRight"/><selection pane="bottomLeft"/>' : '') +
      `<selection pane="${pane}" activeCell="${topLeft}" sqref="${topLeft}"/>`;
  }
  return `<sheetViews><sheetView${attrs} workbookViewId="0"${inner === '' ? '/>' : `>${inner}</sheetView>`}</sheetViews>`;
}

const TAB_RGB = /^#[0-9a-fA-F]{6}$/;

/** `A1:C3` of the cells written (the sheet's used range), `A1` for none. */
function dimensionXml(positions: Float64Array): string {
  if (positions.length === 0) return '<dimension ref="A1"/>';
  let minRow = Infinity;
  let maxRow = -1;
  let minCol = Infinity;
  let maxCol = -1;
  for (const position of positions) {
    const row = Math.floor(position / MAX_COL);
    const col = position - row * MAX_COL;
    if (row < minRow) minRow = row;
    if (row > maxRow) maxRow = row;
    if (col < minCol) minCol = col;
    if (col > maxCol) maxCol = col;
  }
  return `<dimension ref="${rangeRef({ startRow: minRow, startCol: minCol, endRow: maxRow, endCol: maxCol })}"/>`;
}

/** `mergeCells` for the ranges that are valid (a range of one cell is no merge) and meet no other. */
function mergeCellsXml(ranges: unknown, report: SheetReport): string | undefined {
  if (!Array.isArray(ranges) || ranges.length === 0) return undefined;
  const valid = ranges.filter((r): r is SpreadsheetMergedRange => validRange(r) && (r.startRow !== r.endRow || r.startCol !== r.endCol));
  report.mergesDropped += ranges.length - valid.length;
  const kept = disjoint(valid);
  const out = valid.filter((_, i) => kept[i]);
  report.mergesDropped += valid.length - out.length;
  return out.length === 0 ? undefined : `<mergeCells count="${out.length}">${out.map((r) => `<mergeCell ref="${rangeRef(r)}"/>`).join('')}</mergeCells>`;
}

/** The extents of the array formulas of a sheet by the address of their cell: only an extent that starts at its cell, is in the sheet and meets no other. */
function arrayExtents(positions: Float64Array, cells: SpreadsheetCell[], report: SheetReport): Map<string, SpreadsheetMergedRange> {
  const candidates: Array<{ ref: string; range: SpreadsheetMergedRange }> = [];
  for (let i = 0; i < cells.length; i++) {
    const cell = cells[i];
    if (cell.arrayRef === undefined || typeof cell.formula !== 'string' || cell.formula === '') continue;
    const row = Math.floor(positions[i] / MAX_COL);
    const col = positions[i] - row * MAX_COL;
    const range = parseExtent(cell.arrayRef);
    if (range === undefined || range.startRow !== row || range.startCol !== col) {
      report.arraysDropped++;
      continue;
    }
    candidates.push({ ref: `${colName(col)}${row + 1}`, range });
  }
  const kept = disjoint(candidates.map((c) => c.range));
  const out = new Map<string, SpreadsheetMergedRange>();
  candidates.forEach((c, i) => {
    if (kept[i]) out.set(c.ref, c.range);
    else report.arraysDropped++;
  });
  return out;
}

/** Write a sheet. */
export function writeSheet(sheet: SpreadsheetSheet, ctx: SheetContext): WrittenSheet {
  const { report } = ctx;
  const { positions, cells } = sortedCells(sheet.cells instanceof Map ? sheet.cells : new Map(), report);
  const arrays = arrayExtents(positions, cells, report);
  const rows = rowFormats(sheet, ctx);
  const format = sheetFormat(sheet, report);
  const children: Partial<Record<WorksheetChild, string>> = { ...ctx.children };
  let tab = '';
  if (typeof sheet.tabColor === 'string' && TAB_RGB.test(sheet.tabColor)) tab = `<tabColor rgb="FF${sheet.tabColor.slice(1).toUpperCase()}"/>`;
  else if (sheet.tabColor !== undefined) report.settingsDropped++;
  if (tab !== '' || ctx.pageSetUpPr !== undefined) children.sheetPr = `<sheetPr>${tab}${ctx.pageSetUpPr ?? ''}</sheetPr>`;
  children.dimension = dimensionXml(positions);
  children.sheetViews = sheetViewsXml(sheet, ctx);
  children.sheetFormatPr = format.xml;
  const cols = colsXml(sheet, ctx, format.defaultWidthChars);
  if (cols !== undefined) children.cols = cols;
  const merges = mergeCellsXml(sheet.mergedRanges, report);
  if (merges !== undefined) children.mergeCells = merges;
  // (the conditional formats: the link of a data bar or icon set to its Excel 2010 twin is written only when the sheet's kept extension list, in `children`, names the twin)
  const cf = conditionalFormattingXml(sheet.conditionalFormats, { sheetName: ctx.sheetName, styles: ctx.styles, extLst: children.extLst, report: ctx.cfReport ?? new CfReport() });
  if (cf !== undefined) children.conditionalFormatting = cf;
  // (the data validations: the sheet's kept extension list may hold their Excel 2010 form, which is counted and told)
  const dv = dataValidationsXml(sheet.dataValidations, sheet.dataValidationSettings, { sheetName: ctx.sheetName, extLst: children.extLst, report: ctx.dvReport ?? new DvReport() });
  if (dv !== undefined) children.dataValidations = dv;
  // (the sheet's own margins when it keeps them)
  children.pageMargins ??= '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>';

  const sink = new XmlSink();
  const used = { dynamic: false, cachedOnly: false };
  const namespaces = `xmlns="${NS_MAIN}"${ctx.usesRelationships ? ` xmlns:r="${NS_R}"` : ''}`;
  sink.write(`${XML_DECLARATION}<worksheet ${namespaces}>`);
  for (const name of WORKSHEET_ORDER) {
    if (name === 'sheetData') {
      writeSheetData(sink, positions, cells, rows, ctx, arrays, used);
      continue;
    }
    const xml = children[name];
    if (xml !== undefined) sink.write(xml);
  }
  sink.write('</worksheet>');
  return { bytes: sink.bytes(), dynamicArrays: used.dynamic, cachedOnly: used.cachedOnly };
}

function writeSheetData(sink: XmlSink, positions: Float64Array, cells: SpreadsheetCell[], rows: Map<number, RowFormat>, ctx: SheetContext, arrays: Map<string, SpreadsheetMergedRange>, used: { dynamic: boolean; cachedOnly: boolean }): void {
  sink.write('<sheetData>');
  // the rows that have a format and may have no cell: written in their place among the rows that have cells
  const bare = [...rows.keys()].sort((a, b) => a - b);
  let nextBare = 0;
  const flushBare = (before: number): void => {
    while (nextBare < bare.length && bare[nextBare] < before) {
      const row = bare[nextBare++];
      if (!hasCells.has(row)) sink.write(`<row r="${row + 1}"${rowAttrs(rows.get(row))}/>`);
    }
  };
  const hasCells = new Set<number>();
  for (const position of positions) hasCells.add(Math.floor(position / MAX_COL));
  let currentRow = -1;
  let out = '';
  const closeRow = (): void => {
    if (currentRow >= 0) sink.write(`${out}</row>`);
    out = '';
  };
  for (let i = 0; i < cells.length; i++) {
    const row = Math.floor(positions[i] / MAX_COL);
    const col = positions[i] - row * MAX_COL;
    if (row !== currentRow) {
      closeRow();
      flushBare(row);
      currentRow = row;
      out = `<row r="${row + 1}"${rowAttrs(rows.get(row))}>`;
    }
    const xml = cellXml(`${colName(col)}${row + 1}`, cells[i], ctx, arrays, used);
    if (xml === undefined) continue;
    out += xml;
    if (out.length > 4096) {
      sink.write(out);
      out = '';
    }
  }
  closeRow();
  flushBare(Infinity);
  sink.write('</sheetData>');
}
