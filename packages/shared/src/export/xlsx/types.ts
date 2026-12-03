// Generic xlsx interchange shapes. Deliberately independent of any editor's
// own data model (e.g. sheets-core's Cell/CellStyle/CellFormat) — shared
// sits below the editor packages in the dependency graph and can't import
// their types. Callers resolve their own pooled styles/formats down to
// concrete values before calling exportXlsx.

import type { ImportLossItem } from '../loss';
import type { DefinedNameSupport } from '../../defined-name';
import type { XlsxCalcProperties, XlsxFormulaInfo, XlsxSharedString, XlsxSheetDetails, XlsxSheetState, XlsxStyles, XlsxTheme, XlsxWorkbookInfo } from './package-types';

export type SpreadsheetCellValue = string | number | boolean | null;

/** The thirteen border line styles of the file format. */
export type SpreadsheetBorderStyle =
  | 'thin' | 'hair' | 'dotted' | 'dashed' | 'dashDot' | 'dashDotDot' | 'double'
  | 'medium' | 'mediumDashed' | 'mediumDashDot' | 'mediumDashDotDot' | 'slantDashDot' | 'thick';

export interface SpreadsheetBorder {
  style: SpreadsheetBorderStyle;
  /** #rrggbb */
  color?: string;
}

export interface SpreadsheetCellStyle {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  /** With `underline`: a variant other than a single line (`double`, `singleAccounting`, `doubleAccounting`). */
  underlineStyle?: 'double' | 'singleAccounting' | 'doubleAccounting';
  strikethrough?: boolean;
  fontFamily?: string;
  fontSize?: number;
  /** #rrggbb */
  fontColor?: string;
  /** #rrggbb. A solid fill's colour; with `fillPattern` the colour behind the pattern. */
  backgroundColor?: string;
  /** A pattern fill other than solid (`darkGray`, `lightGrid`, ... as the file names it); drawn as a flat colour by the editor. */
  fillPattern?: string;
  /** #rrggbb, the colour of the pattern's lines (the file's foreground colour), with `fillPattern`. */
  patternColor?: string;
  horizontalAlign?: 'left' | 'center' | 'right';
  verticalAlign?: 'top' | 'middle' | 'bottom';
  wrapText?: boolean;
  /** Indent levels (a level is about three spaces), 1 or more. */
  indent?: number;
  /** Shrink the text to fit the cell's width. */
  shrinkToFit?: boolean;
  /** Degrees, -90..90. */
  textRotation?: number;
  border?: {
    top?: SpreadsheetBorder;
    right?: SpreadsheetBorder;
    bottom?: SpreadsheetBorder;
    left?: SpreadsheetBorder;
  };
}

export interface SpreadsheetNumberFormat {
  /** Excel-syntax format code, e.g. "#,##0.00", "0.00%", "$#,##0.00", "m/d/yyyy". */
  code: string;
}

export interface SpreadsheetCell {
  value: SpreadsheetCellValue;
  /**
   * A1-style formula text, no leading '='. `value` still carries the last
   * computed result — exportXlsx writes both (xlsx caches a formula's result
   * alongside its expression so spreadsheet apps have something to display
   * before they recalculate).
   */
  formula?: string;
  style?: SpreadsheetCellStyle;
  numberFormat?: SpreadsheetNumberFormat;
  hyperlink?: string;
  /** Index into `SpreadsheetImportResult.styles.cellXfs` of the cell's format (own reader, S2). */
  styleIndex?: number;
  /** Index into `SpreadsheetImportResult.sharedStrings` when the value is a shared string (own reader, S2). */
  sharedString?: number;
  /** Set on a cell whose formula was shared or an array formula (own reader, S2). */
  formulaInfo?: XlsxFormulaInfo;
  /**
   * The formula is written exactly as given: the engine could not evaluate it, so it keeps the text the file had (future-function
   * prefixes included) next to the result the file saved for it (S4). Without it the writer adds the prefixes the file format needs.
   */
  cachedOnly?: true;
  /** A1 range the formula is an array formula over (`t="array"`, written from the anchor cell; a single cell for a one-cell array formula). */
  arrayRef?: string;
  /** With `arrayRef`: a dynamic-array formula (spills), written with the cell metadata (`cm`) Excel marks it with; without it a legacy (CSE) array formula. */
  dynamicArray?: true;
  /** A cell inside the range of an array formula, not its anchor: an error literal as its value is written as an error value (`t="e"`), as the file kept it, not as text. */
  inArray?: true;
}

/** The default format of a column or a row: what a cell typed there starts with. */
export interface SpreadsheetDefaultFormat {
  style?: SpreadsheetCellStyle;
  numberFormat?: SpreadsheetNumberFormat;
}

export interface SpreadsheetMergedRange {
  /** 0-based, inclusive. */
  startRow: number;
  startCol: number;
  endRow: number;
  endCol: number;
}

/** One comment of a thread: a note's text, or a threaded comment or a reply. */
export interface SpreadsheetComment {
  /** The author's display name; empty when the file has none (the editor shows it as unknown). */
  author: string;
  /** Stable identity of the author in the file (the person id of a threaded comment); absent for a note, whose author is its name. */
  authorId?: string;
  /** Plain text (rich runs of a note joined); no XML-illegal characters, at most 32,767 characters. */
  text: string;
  /** ISO-8601 (UTC) date of a threaded comment; a note has none. */
  date?: string;
}

/**
 * The comments of one cell: a legacy note (one comment) or a threaded comment with its replies (the first is the root). `row` and `col`
 * are 0-based. Read from `comments*.xml` and `threadedComments/*.xml` (S9), written as one legacy note whose text holds the whole thread.
 */
export interface SpreadsheetCommentThread {
  row: number;
  col: number;
  /** `note`: a legacy note; `threaded`: a threaded comment (Excel 365). */
  kind: 'note' | 'threaded';
  /** The thread is marked done (`done` of the root threaded comment). */
  resolved?: true;
  comments: SpreadsheetComment[];
}

export interface SpreadsheetSheet {
  name: string;
  /** Sparse. Key `${row}:${col}`, 0-based. */
  cells: Map<string, SpreadsheetCell>;
  columnWidths?: Map<number, number>;
  rowHeights?: Map<number, number>;
  hiddenRows?: Set<number>;
  hiddenCols?: Set<number>;
  /** Default format per column (0-based; only columns that have one). */
  columnStyles?: Map<number, SpreadsheetDefaultFormat>;
  /** Default format per row (0-based; only rows that have one). */
  rowStyles?: Map<number, SpreadsheetDefaultFormat>;
  /** Pixels; the sheet's default column width and row height (`sheetFormatPr`). Absent: the editor's. */
  defaultColumnWidth?: number;
  defaultRowHeight?: number;
  frozenRows?: number;
  frozenCols?: number;
  /** `hidden` and `veryHidden` sheets have no tab in the editor; absent: visible. Read as the file's `state` allow-list (`visible | hidden | veryHidden`), written back only for those three. */
  visibility?: XlsxSheetState;
  /** `#rrggbb`: the colour of the sheet's tab (theme and indexed colours resolved by the reader). */
  tabColor?: string;
  /** Percent, a whole number from 10 to 400 (Excel's range); absent: 100. */
  zoom?: number;
  /** The grid lines are hidden when `false`; absent: shown. */
  showGridLines?: boolean;
  /** Right-to-left sheet view (`rightToLeft` of the sheet view). */
  rtl?: boolean;
  mergedRanges?: SpreadsheetMergedRange[];
  /** Notes and threaded comments, in file order (the notes first, then the threads). Absent: none. */
  threads?: SpreadsheetCommentThread[];
  /** What the own reader read besides the cells: properties, views, defaults, column and row formats, links, raw extensions (S2). */
  details?: XlsxSheetDetails;
}

/** A defined name (named range, constant or formula) as the writer takes it. */
export interface SpreadsheetDefinedName {
  /** The name as the file has it: a name that passes `definedNameProblem`, or a built-in (`_xlnm.Print_Area`, `_xlnm.Print_Titles`). The writer checks it again. */
  name: string;
  /** The formula text the name refers to, in the file's form (sheet names as the file has them), no leading `=`. */
  formula: string;
  /** Index into `sheets` of the sheet the name is local to (`localSheetId`); absent: workbook scope. Required for a built-in. */
  sheetIndex?: number;
  hidden?: boolean;
  comment?: string;
}

export interface SpreadsheetExportInput {
  sheets: SpreadsheetSheet[];
  /** The workbook's defined names (names and print areas / titles), written as `definedNames` in the order given; ones the writer cannot write validly are left out. */
  definedNames?: SpreadsheetDefinedName[];
  /**
   * Told when the writer leaves something out that it cannot write validly (a defined name, or the comment of one): the first 20 one by one,
   * then one message with the count of the others. Without it the omission is silent.
   */
  onWarning?: (message: string) => void;
  activeSheetIndex?: number;
  /** The workbook uses the 1904 date system (`workbookPr date1904`): serials in `cells` are written as they are, never shifted. */
  date1904?: boolean;
  /** The calculation settings (`calcPr`) written back: only the fields the file format allows, in their ranges (the writer checks them). */
  calc?: XlsxCalcProperties;
}

export interface SpreadsheetImportResult {
  sheets: SpreadsheetSheet[];
  activeSheetIndex?: number;
  /**
   * For each entry of `sheets`, its place among the sheet entries of the workbook part (chart sheets and sheets that were not read count):
   * what a defined name's `localSheetId` counts. Always set by the own reader.
   */
  sheetPositions?: number[];
  /** Non-fatal issues (unrecognized cell shape, unresolvable shared formula, etc.) — surfaced rather than silently dropped. */
  warnings: string[];
  /** Workbook-level facts from the own reader (S2): sheet states, defined names, calculation properties, `date1904`. Always set by `importXlsx` (the own reader). */
  workbook?: XlsxWorkbookInfo;
  /** The style tables with theme, indexed and tint colours resolved (S2). Always set by `importXlsx` (the own reader). */
  styles?: XlsxStyles;
  /** The shared-strings table in file order, rich runs kept (S2). Always set by `importXlsx` (the own reader). */
  sharedStrings?: XlsxSharedString[];
  /** The theme: its 12 colours in a cell colour's `theme` order, and the major/minor fonts (S2). Always set by `importXlsx` (the own reader). */
  theme?: XlsxTheme;
  /**
   * What the import limits (`ImportLimits`) cut from this file, as loss items (id `xlsx.package.sizeLimit`) a host can show with the
   * rest of the import report: cells past `maxTotalCells`, sheets past `maxSheets`, ranges, rows, columns, extension lists, formulas,
   * parts past `maxPartElements`... Each says what was cut and the option that raises the limit. Empty (and always set by the own
   * reader) when nothing was cut. `importFromXlsx` appends them to the loss report it returns.
   */
  limitLoss?: ImportLossItem[];
}

/** Options for the loss detector (`detectXlsxLoss`, and `inspectXlsx` in sheets-core). All optional. */
export interface DetectXlsxLossOptions {
  /** `'summary'` (default) drives the import-confirmation dialog; `'full'` adds the finer ids the fidelity harness records. */
  detail?: 'summary' | 'full';
  /** Upper-case names of the functions the formula engine implements; without it `xlsx.formulas.unsupported` is not reported. */
  knownFunctions?: ReadonlySet<string>;
  /** True when the editor reproduces a number format code exactly; without it `xlsx.numberFormats.approximated` is not reported. */
  isNumberFormatExact?: (code: string) => boolean;
  /**
   * True when the formula engine can evaluate a formula (the text as the file has it, no leading `=`); the rest are kept as their
   * saved value and reported as `xlsx.formulas.cachedOnly`. Without it only the functions `knownFunctions` lacks make a formula cached-only.
   * `usableNames` is the set of defined names (upper-cased) a formula may use: the ones `isDefinedNameSupported` accepted (empty without it).
   */
  isFormulaEvaluable?: (formula: string, usableNames: ReadonlySet<string>) => boolean;
  /**
   * Given for a host that keeps defined names: what it does with a name of the file (a valid, unrepeated one; `scope` is the name of the
   * sheet it is local to): `true` it can calculate it, `false` it keeps it as text only, or the names the definition uses (see
   * `DefinedNameSupport`: the formulas that use the name are calculated only when those are). The names it leaves out (invalid, repeated,
   * a built-in of no sheet, past `MAX_DEFINED_NAMES`) and the ones kept as text are reported as `xlsx.definedNames`, the rest are not.
   * Without this option every name is reported as not imported, and print areas and titles are reported as lost.
   */
  isDefinedNameSupported?: (name: { name: string; ref: string; scope?: string }) => DefinedNameSupport;
}
