import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import {
  DEFINED_NAME_MAX_REFERS_TO,
  MAX_DEFINED_NAMES,
  definedNameProblem,
  foldDefinedName,
  hasBuiltinPrefix,
  isKeptBuiltinName,
} from '@b32nio/spindle-shared';
import { toFileFormula } from './future-functions';
import { NOT_XML } from './xml';
import { addNotes, noteWarnings } from './write-comments';
import { addFiltersAndLinks, filterLinkWarnings } from './write-filter-links';
import { writableLink } from './links';
import { validZoom } from './read/sheet-props';
import { calcPrAttributes } from './calc-properties';
import { clampIndent, clampRotation, FILL_PATTERNS, isFontSize, LINE_STYLES, toArgb, UNDERLINE_KINDS } from './style-values';
import type {
  SpreadsheetBorder,
  SpreadsheetCell,
  SpreadsheetCellStyle,
  SpreadsheetDefaultFormat,
  SpreadsheetDefinedName,
  SpreadsheetExportInput,
  SpreadsheetSheet,
} from '@b32nio/spindle-shared/export/xlsx';

export async function exportXlsx(input: SpreadsheetExportInput): Promise<Uint8Array> {
  const workbook = new ExcelJS.Workbook();
  // the cells of each sheet (by part name) that are dynamic-array formulas: exceljs cannot write their cell metadata, so it is added to the package
  const dynamic = new Map<string, Set<string>>();
  // the rows (by part name) that carry a format and nothing else: exceljs leaves a row out unless it has a height, so such a row is written with one, which is taken out again
  const heightless = new Map<string, Set<number>>();
  // the sheets' part names, for the notes (written by exceljs under the worksheet's id)
  const parts: Array<{ part: string; sheet: SpreadsheetSheet }> = [];
  // the sheets that have a filter, a sort state or links (added to the package: exceljs writes none of them)
  const linked: Array<{ part: string; sheet: SpreadsheetSheet }> = [];
  // the 1904 date system: the serials of the cells are written as they are (they already count from 1904-01-01)
  if (input.date1904 === true) (workbook.properties as { date1904?: boolean }).date1904 = true;
  input.sheets.forEach((sheet) => {
    const worksheet = workbook.addWorksheet(sheet.name);
    const { addresses, formatOnlyRows } = writeSheet(worksheet, sheet);
    if (sheet.autoFilter !== undefined || sheet.sortState !== undefined || hasLinks(sheet)) linked.push({ part: `xl/worksheets/sheet${worksheet.id}.xml`, sheet });
    if (Array.isArray(sheet.threads) && sheet.threads.length > 0) parts.push({ part: `xl/worksheets/sheet${worksheet.id}.xml`, sheet });
    if (addresses.size > 0) dynamic.set(`xl/worksheets/sheet${worksheet.id}.xml`, addresses);
    if (formatOnlyRows.size > 0) heightless.set(`xl/worksheets/sheet${worksheet.id}.xml`, formatOnlyRows);
  });

  // The sheet that was active in the editor is the one Excel opens on.
  const last = input.sheets.length - 1;
  let active = Math.min(Math.max(input.activeSheetIndex ?? 0, 0), Math.max(last, 0));
  // the workbook opens on a sheet that has a tab: a hidden one is not it (the first visible sheet is)
  if (isHiddenSheet(input.sheets[active])) active = Math.max(input.sheets.findIndex((sheet) => !isHiddenSheet(sheet)), 0);
  if (last >= 0) {
    workbook.views = [{ x: 0, y: 0, width: 28800, height: 17000, firstSheet: 0, activeTab: active, visibility: 'visible' }];
  }
  const buffer = await workbook.xlsx.writeBuffer();
  const bytes = new Uint8Array(buffer);
  // a formula the engine could not compute keeps the value the file had: the program that opens the export is asked to calculate (see `calcPrAttributes`)
  const calc = calcPrAttributes(input.calc, input.sheets.some((sheet) => hasCachedOnly(sheet)));
  const names = definedNamesXml(input.definedNames, input.sheets.length, input.onWarning);
  return dynamic.size > 0 || heightless.size > 0 || calc !== undefined || names !== undefined || parts.length > 0 || linked.length > 0 ? patchPackage(bytes, dynamic, heightless, calc, names, parts, linked, input.onWarning) : bytes;
}

const xmlText = (text: string): string => text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const xmlAttr = (text: string): string => xmlText(text).replace(/"/g, '&quot;').replace(/\t/g, '&#9;').replace(/\n/g, '&#10;').replace(/\r/g, '&#13;');

/** How many names left out are worded one by one (the others are counted in one last message). */
const MAX_NAME_WARNINGS = 20;

/**
 * The `<definedNames>` element for the names given, or undefined when none can be written. Each name is checked again: a name the rules of
 * the file format and Excel refuse (`definedNameProblem`), a built-in other than the print area and titles, a name local to a sheet that
 * is not there (or a built-in with none), a definition empty, over the length limit or with a character XML cannot hold, and a name repeated
 * in its scope (the first stays) are left out, and so is everything past `MAX_DEFINED_NAMES`: the file is never one Excel would repair.
 * Each name (and each comment) left out is reported to `warn` (the first `MAX_NAME_WARNINGS` by name, then a count).
 */
function definedNamesXml(names: readonly SpreadsheetDefinedName[] | undefined, sheetCount: number, warn?: (message: string) => void): string | undefined {
  if (!Array.isArray(names) || names.length === 0) return undefined;
  const seen = new Set<string>();
  const out: string[] = [];
  let skipped = 0;
  const skip = (name: unknown, why: string, what = 'is not in the file'): void => {
    if (skipped++ < MAX_NAME_WARNINGS) warn?.(`The defined name "${String(name).slice(0, 64)}" ${what}: ${why}.`);
  };
  for (const entry of names) {
    if (out.length >= MAX_DEFINED_NAMES) {
      skip((entry as Partial<SpreadsheetDefinedName> | null)?.name, `a file holds at most ${MAX_DEFINED_NAMES} names`);
      continue;
    }
    if (typeof entry !== 'object' || entry === null) continue;
    const { name, formula, sheetIndex } = entry as Partial<SpreadsheetDefinedName>;
    if (typeof name !== 'string' || typeof formula !== 'string') continue;
    const local = sheetIndex !== undefined;
    if (local && !(Number.isInteger(sheetIndex) && (sheetIndex as number) >= 0 && (sheetIndex as number) < sheetCount)) {
      skip(name, 'the sheet it is local to is not in the file');
      continue;
    }
    const kept = isKeptBuiltinName(name);
    if (hasBuiltinPrefix(name) ? !kept || !local : definedNameProblem(name) !== undefined) {
      skip(name, 'a name the file format does not allow');
      continue;
    }
    const text = toFileFormula(formula.trim().replace(/^=/, ''));
    if (text.length === 0 || text.length > DEFINED_NAME_MAX_REFERS_TO || NOT_XML.test(text)) {
      skip(name, text.length === 0 ? 'it refers to nothing' : text.length > DEFINED_NAME_MAX_REFERS_TO ? `what it refers to is over ${DEFINED_NAME_MAX_REFERS_TO} characters in the file` : 'what it refers to has a character the file format cannot hold');
      continue;
    }
    const key = `${sheetIndex ?? 'w'}:${foldDefinedName(name)}`;
    if (seen.has(key)) {
      skip(name, 'another name of the same scope has it (names do not differ by case)');
      continue;
    }
    seen.add(key);
    // (cut to 255 characters without splitting a surrogate pair)
    const cut = typeof entry.comment === 'string' ? entry.comment.slice(0, 255).replace(/[\uD800-\uDBFF]$/, '') : '';
    const comment = cut.length > 0 && !NOT_XML.test(cut) ? cut : undefined;
    if (cut.length > 0 && comment === undefined) skip(name, 'its comment has a character the file format cannot hold', 'is written without its comment');
    out.push(
      `<definedName name="${xmlAttr(name)}"${comment === undefined ? '' : ` comment="${xmlAttr(comment)}"`}${entry.hidden === true ? ' hidden="1"' : ''}${local ? ` localSheetId="${sheetIndex}"` : ''}>${xmlText(text)}</definedName>`
    );
  }
  if (skipped > MAX_NAME_WARNINGS) warn?.(`${skipped - MAX_NAME_WARNINGS} more defined names or comments were left out of the file in the same way.`);
  return out.length === 0 ? undefined : `<definedNames>${out.join('')}</definedNames>`;
}

/** Whether a sheet has a cell with a link (written by `addFiltersAndLinks`). */
function hasLinks(sheet: SpreadsheetSheet): boolean {
  for (const cell of sheet.cells.values()) if (cell.hyperlink !== undefined) return true;
  return false;
}

/** Whether a sheet has a formula the engine could not compute (`cachedOnly`: an unsupported function, or a formula kept as the file had it). */
function hasCachedOnly(sheet: SpreadsheetSheet): boolean {
  for (const cell of sheet.cells.values()) if (cell.cachedOnly === true && cell.formula) return true;
  return false;
}

/** A sheet whose tab is not shown (`hidden`, `veryHidden`). */
const isHiddenSheet = (sheet: SpreadsheetSheet | undefined): boolean => sheet?.visibility === 'hidden' || sheet?.visibility === 'veryHidden';

const SHEET_STATES: ReadonlySet<string> = new Set(['hidden', 'veryHidden']);
const TAB_RGB = /^#[0-9a-fA-F]{6}$/;

/** The metadata part Excel writes for dynamic-array formulas (`XLDAPR`): every cell marked `cm="1"` refers to its one entry. */
const DYNAMIC_ARRAY_METADATA =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
  '<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">' +
  '<metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes>' +
  '<futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata>' +
  '<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>';

/** A row element with the height exceljs gave it (`r` is its first attribute, then `ht` and `customHeight`). */
const ROW_HEIGHT = /<row r="(\d+)" ht="[^"]*" customHeight="1"/g;

/**
 * What exceljs cannot write, added to the package: the dynamic-array metadata part with the given cells (addresses per sheet part)
 * marked with it, and the rows (numbers per sheet part) that were written with a height only to exist, without it.
 */
async function patchPackage(
  bytes: Uint8Array,
  dynamic: Map<string, Set<string>>,
  heightless: Map<string, Set<number>>,
  calc: string | undefined,
  names: string | undefined,
  notes: ReadonlyArray<{ part: string; sheet: SpreadsheetSheet }>,
  linked: ReadonlyArray<{ part: string; sheet: SpreadsheetSheet }>,
  warn: ((message: string) => void) | undefined
): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(bytes);
  if (notes.length > 0) for (const message of noteWarnings(await addNotes(zip, notes))) warn?.(message);
  if (linked.length > 0) for (const message of filterLinkWarnings(await addFiltersAndLinks(zip, linked))) warn?.(message);
  if (names !== undefined) {
    // the defined names go after the sheets (and before `calcPr`: the order of the schema); exceljs writes none of its own
    const workbookXml = await zip.file('xl/workbook.xml')!.async('string');
    zip.file('xl/workbook.xml', workbookXml.replace(/<definedNames>[\s\S]*?<\/definedNames>/, '').replace('</sheets>', `</sheets>${names}`));
  }
  if (calc !== undefined) {
    // the calculation settings: exceljs writes only `calcId` (and `fullCalcOnLoad` when asked to)
    const workbookXml = await zip.file('xl/workbook.xml')!.async('string');
    zip.file('xl/workbook.xml', workbookXml.replace(/<calcPr[^>]*\/>/, `<calcPr ${calc}/>`));
  }
  for (const [part, rows] of heightless) {
    const xml = await zip.file(part)!.async('string');
    zip.file(part, xml.replace(ROW_HEIGHT, (whole, row: string) => (rows.has(Number(row)) ? `<row r="${row}"` : whole)));
  }
  if (dynamic.size === 0) return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  for (const [part, addresses] of dynamic) {
    // (exceljs wrote the part: the name comes from the worksheet it was made for)
    const xml = await zip.file(part)!.async('string');
    zip.file(
      part,
      xml.replace(/<c r="([A-Z]{1,3}[0-9]+)"/g, (whole, address: string) => (addresses.has(address) ? `<c r="${address}" cm="1"` : whole))
    );
  }
  zip.file('xl/metadata.xml', DYNAMIC_ARRAY_METADATA);
  const types = await zip.file('[Content_Types].xml')!.async('string');
  zip.file(
    '[Content_Types].xml',
    types.replace('</Types>', '<Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/></Types>')
  );
  const rels = await zip.file('xl/_rels/workbook.xml.rels')!.async('string');
  zip.file(
    'xl/_rels/workbook.xml.rels',
    rels.replace('</Relationships>', '<Relationship Id="rIdMetadata1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata" Target="metadata.xml"/></Relationships>')
  );
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

/** Write a sheet; returns the addresses of its dynamic-array formula cells and the numbers of its rows that have a format and no height. */
function writeSheet(worksheet: ExcelJS.Worksheet, sheet: SpreadsheetSheet): { addresses: Set<string>; formatOnlyRows: Set<number> } {
  const dynamicCells = new Set<string>();
  const formatOnlyRows = new Set<number>();
  for (const [key, cell] of sheet.cells) {
    const [row, col] = key.split(':').map(Number);
    // exceljs is 1-based; our grid is 0-based.
    const excelCell = worksheet.getCell(row + 1, col + 1);
    writeCell(excelCell, cell);
    if (cell.formula && cell.dynamicArray && cell.arrayRef !== undefined && ARRAY_REF.test(cell.arrayRef)) dynamicCells.add(excelCell.address);
  }

  // a default size outside Excel's range (a column up to 255 characters, a row up to 409.5 points) is not written: Excel would repair the file
  const defaultWidth = sheet.defaultColumnWidth !== undefined ? pxToExcelColumnWidth(sheet.defaultColumnWidth) : undefined;
  // (a 255-character width rounds to 255.01 on the way back from pixels: that is still the limit)
  if (defaultWidth !== undefined && defaultWidth > 0 && defaultWidth <= MAX_COL_WIDTH_CHARS + 0.01) worksheet.properties.defaultColWidth = Math.min(defaultWidth, MAX_COL_WIDTH_CHARS);
  const defaultHeight = sheet.defaultRowHeight !== undefined ? pxToPoints(sheet.defaultRowHeight) : undefined;
  if (defaultHeight !== undefined && defaultHeight > 0 && defaultHeight <= MAX_ROW_HEIGHT_PT) worksheet.properties.defaultRowHeight = defaultHeight;
  sheet.columnWidths?.forEach((px, col) => {
    worksheet.getColumn(col + 1).width = pxToExcelColumnWidth(px);
  });
  sheet.rowHeights?.forEach((px, row) => {
    worksheet.getRow(row + 1).height = pxToPoints(px);
  });
  // exceljs writes a column with no width as 9 characters and customWidth: a column that has a format and no width gets the sheet's default width instead
  const unsizedWidth = pxToExcelColumnWidth(sheet.defaultColumnWidth ?? DEFAULT_COLUMN_WIDTH_PX);
  sheet.columnStyles?.forEach((format, col) => {
    const column = worksheet.getColumn(col + 1);
    Object.assign(column, { style: toExcelDefaultStyle(format) });
    if (column.width === undefined) column.width = Math.min(unsizedWidth, MAX_COL_WIDTH_CHARS);
  });
  sheet.rowStyles?.forEach((format, row) => {
    const excelRow = worksheet.getRow(row + 1);
    Object.assign(excelRow, { style: toExcelDefaultStyle(format) });
    // exceljs leaves out a row with no cell and no height, which would drop its format: such a row gets one for now (the sheet's default), and loses it in the package, so a row that had no height has none when it is read again
    if (excelRow.height === undefined) {
      excelRow.height = pxToPoints(sheet.defaultRowHeight ?? DEFAULT_ROW_HEIGHT_PX);
      formatOnlyRows.add(row + 1);
    }
  });
  sheet.hiddenCols?.forEach((col) => {
    worksheet.getColumn(col + 1).hidden = true;
  });
  sheet.hiddenRows?.forEach((row) => {
    worksheet.getRow(row + 1).hidden = true;
  });

  // the sheet view: frozen panes, zoom (10 to 400 percent), hidden grid lines and right-to-left; each only when the sheet has it
  const view: Record<string, unknown> = {};
  if (sheet.frozenRows || sheet.frozenCols) Object.assign(view, { state: 'frozen', xSplit: sheet.frozenCols || 0, ySplit: sheet.frozenRows || 0 });
  const zoom = validZoom(sheet.zoom);
  if (zoom !== undefined && zoom !== 100) view.zoomScale = zoom;
  if (sheet.showGridLines === false) view.showGridLines = false;
  if (sheet.rtl === true) view.rightToLeft = true;
  if (Object.keys(view).length > 0) worksheet.views = [view as unknown as ExcelJS.WorksheetView];
  if (sheet.visibility !== undefined && SHEET_STATES.has(sheet.visibility)) worksheet.state = sheet.visibility;
  if (sheet.tabColor !== undefined && TAB_RGB.test(sheet.tabColor)) worksheet.properties.tabColor = { argb: `FF${sheet.tabColor.slice(1).toUpperCase()}` };

  sheet.mergedRanges?.forEach((range) => {
    worksheet.mergeCells(range.startRow + 1, range.startCol + 1, range.endRow + 1, range.endCol + 1);
  });
  return { addresses: dynamicCells, formatOnlyRows };
}

/** Engine-internal marker for a circular reference; not a value Excel knows, so it is never written. */
const INTERNAL_CIRCULAR = '#CIRCULAR!';

/** The error values a cell can hold in a file (`t="e"`): the seven of every version, and the ones the dynamic-array and data-type features added. */
const ERROR_LITERALS: ReadonlySet<string> = new Set([
  '#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A',
  '#GETTING_DATA', '#SPILL!', '#CALC!', '#FIELD!', '#BLOCKED!', '#UNKNOWN!', '#CONNECT!', '#PYTHON!', '#BUSY!',
]);

/** A formula's result as the file stores it: an error literal is an error value (`t="e"`), not the text of it. */
function toResult(value: SpreadsheetCell['value']): number | string | boolean | ExcelJS.CellErrorValue | undefined {
  if (typeof value === 'string' && ERROR_LITERALS.has(value)) return { error: value } as ExcelJS.CellErrorValue;
  return value ?? undefined;
}

/** An A1 cell or range: all the writer accepts as the extent of an array formula. */
const ARRAY_REF = /^[A-Z]{1,3}[0-9]{1,7}(?::[A-Z]{1,3}[0-9]{1,7})?$/;

function writeCell(excelCell: ExcelJS.Cell, cell: SpreadsheetCell): void {
  // Excel evaluates a circular reference to 0.
  if (cell.value === INTERNAL_CIRCULAR) cell = { ...cell, value: 0 };
  if (cell.formula) {
    // exceljs caches a formula's last-known result alongside its expression;
    // `undefined` result is fine (recalculated on open) but we have it, so
    // pass it through.
    // a formula the engine could not evaluate is written as the file had it; any other gets the prefixes the file format needs
    const formula = cell.cachedOnly ? cell.formula : toFileFormula(cell.formula);
    excelCell.value =
      cell.arrayRef === undefined || !ARRAY_REF.test(cell.arrayRef)
        ? { formula, result: toResult(cell.value) }
        : ({ formula, result: toResult(cell.value), shareType: 'array', ref: cell.arrayRef } as unknown as ExcelJS.CellValue);
  } else if (cell.value != null) {
    excelCell.value = cell.inArray ? toResult(cell.value) : cell.value;
  } else if (cell.hyperlink) {
    // a link with no text shows its address (the link itself is added to the package, with every other link)
    const link = writableLink(cell.hyperlink);
    const shown = link?.url ?? link?.location;
    if (shown !== undefined) excelCell.value = shown;
  }
  if (cell.numberFormat) excelCell.numFmt = cell.numberFormat.code;
  if (cell.style) applyStyle(excelCell, cell.style);
}

function applyStyle(excelCell: ExcelJS.Cell, style: SpreadsheetCellStyle): void {
  const { font, fill, alignment, border } = toExcelStyle(style);
  if (font) excelCell.font = font;
  if (fill) excelCell.fill = fill;
  if (alignment) excelCell.alignment = alignment;
  if (border) excelCell.border = border;
}

/** The font, fill, alignment and border exceljs takes for a cell style (a part the style does not set is left out). Every value is one the file format allows: anything else is left out (a style can come from a peer or a hostile file). */
function toExcelStyle(style: SpreadsheetCellStyle): Partial<ExcelJS.Style> {
  const out: Partial<ExcelJS.Style> = {};
  const font: Partial<ExcelJS.Font> = {};
  if (style.bold != null) font.bold = style.bold;
  if (style.italic != null) font.italic = style.italic;
  if (style.underline != null) font.underline = style.underline && style.underlineStyle && UNDERLINE_KINDS.has(style.underlineStyle) ? style.underlineStyle : style.underline;
  if (style.strikethrough != null) font.strike = style.strikethrough;
  if (style.fontFamily != null) font.name = style.fontFamily;
  if (style.fontSize != null && isFontSize(style.fontSize)) font.size = style.fontSize;
  const fontColor = style.fontColor != null ? toArgb(style.fontColor) : undefined;
  if (fontColor) font.color = { argb: fontColor };
  if (Object.keys(font).length > 0) out.font = font;
  const fill = toExcelFill(style);
  if (fill) out.fill = fill;
  const alignment = toExcelAlignment(style);
  if (alignment) out.alignment = alignment;
  const border = toExcelBorders(style);
  if (border) out.border = border;
  return out;
}

function toExcelFill(style: SpreadsheetCellStyle): ExcelJS.Fill | undefined {
  const pattern = style.fillPattern !== undefined && FILL_PATTERNS.has(style.fillPattern) ? style.fillPattern : undefined;
  const patternColor = style.patternColor ? toArgb(style.patternColor) : undefined;
  const background = style.backgroundColor ? toArgb(style.backgroundColor) : undefined;
  if (pattern && patternColor) {
    const fill: ExcelJS.FillPattern = { type: 'pattern', pattern: pattern as ExcelJS.FillPatterns, fgColor: { argb: patternColor } };
    if (background) fill.bgColor = { argb: background };
    return fill;
  }
  return background ? { type: 'pattern', pattern: 'solid', fgColor: { argb: background } } : undefined;
}

const HORIZONTAL_ALIGNS: ReadonlySet<string> = new Set(['left', 'center', 'right']);
const VERTICAL_ALIGNS: ReadonlySet<string> = new Set(['top', 'middle', 'bottom']);

function toExcelAlignment(style: SpreadsheetCellStyle): Partial<ExcelJS.Alignment> | undefined {
  const alignment: Partial<ExcelJS.Alignment> = {};
  if (style.horizontalAlign && HORIZONTAL_ALIGNS.has(style.horizontalAlign)) alignment.horizontal = style.horizontalAlign;
  if (style.verticalAlign && VERTICAL_ALIGNS.has(style.verticalAlign)) alignment.vertical = style.verticalAlign;
  if (style.wrapText != null) alignment.wrapText = style.wrapText;
  if (style.indent != null) alignment.indent = clampIndent(style.indent);
  if (style.shrinkToFit) alignment.shrinkToFit = true;
  const rotation = style.textRotation != null ? clampRotation(style.textRotation) : undefined;
  if (rotation !== undefined) alignment.textRotation = rotation;
  return Object.keys(alignment).length > 0 ? alignment : undefined;
}

function toExcelBorders(style: SpreadsheetCellStyle): Partial<ExcelJS.Borders> | undefined {
  if (!style.border) return undefined;
  return {
    top: toExcelBorder(style.border.top),
    right: toExcelBorder(style.border.right),
    bottom: toExcelBorder(style.border.bottom),
    left: toExcelBorder(style.border.left),
  };
}

/** The style parts of a column's or a row's default format, as exceljs takes them (`column.style`, `row.style`). */
function toExcelDefaultStyle(format: SpreadsheetDefaultFormat): Partial<ExcelJS.Style> {
  const out = format.style ? toExcelStyle(format.style) : {};
  if (format.numberFormat) out.numFmt = format.numberFormat.code;
  return out;
}

function toExcelBorder(border: SpreadsheetBorder | undefined): Partial<ExcelJS.Border> | undefined {
  if (!border) return undefined;
  const argb = border.color ? toArgb(border.color) : undefined;
  return { style: LINE_STYLES.has(border.style) ? border.style : 'thin', color: argb ? { argb } : undefined };
}

// Excel column width is "characters of the default font that fit", not
// pixels. This is Microsoft's own documented approximation for Calibri 11
// (max digit width 7px): https://learn.microsoft.com/en-us/office/troubleshoot/excel/determine-column-widths
const EXCEL_MAX_DIGIT_WIDTH = 7;

function pxToExcelColumnWidth(px: number): number {
  return Math.round((((px - 5) / EXCEL_MAX_DIGIT_WIDTH) * 100 + 0.5)) / 100;
}

/** Excel's largest column width (characters) and row height (points). */
const MAX_COL_WIDTH_CHARS = 255;
const MAX_ROW_HEIGHT_PT = 409.5;

/** The editor's default column width in pixels (Excel's 8.43 characters), for a column that has a format and no width. */
const DEFAULT_COLUMN_WIDTH_PX = 64;

/** The editor's default row height in pixels, for a row that has a format and nothing else. */
const DEFAULT_ROW_HEIGHT_PX = 20;

// Excel row height is in points (1/72in); our grid stores CSS pixels (96dpi).
function pxToPoints(px: number): number {
  return px * 0.75;
}
