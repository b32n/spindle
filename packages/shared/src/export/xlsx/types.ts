// Generic xlsx interchange shapes. Deliberately independent of any editor's
// own data model (e.g. sheets-core's Cell/CellStyle/CellFormat) — shared
// sits below the editor packages in the dependency graph and can't import
// their types. Callers resolve their own pooled styles/formats down to
// concrete values before calling exportXlsx.

import type { ImportLossItem } from '../loss';
import type { DefinedNameSupport } from '../../defined-name';
import type { OpaquePart } from '../../opaque/types';
import type { XlsxCalcProperties, XlsxFormulaInfo, XlsxOpaqueContent, XlsxOpaqueDropped, XlsxOpaqueSheet, XlsxSharedString, XlsxSheetDetails, XlsxSheetState, XlsxStyles, XlsxTheme, XlsxWorkbookInfo } from './package-types';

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
  /** A link: the address as a string (an external one, `http`, `https`, `mailto` or `tel`), or an object for an internal one (`location`) or one with a tooltip (S10). */
  hyperlink?: string | SpreadsheetLink;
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

/**
 * A hyperlink that is more than an address (S10): an external `url` (`http`, `https`, `mailto` or `tel`; anything else is never kept) or an
 * internal `location` (`Sheet2!A1`, `'My Sheet'!A1:B2` or a defined name; one of the two is set), with the text of its tooltip. The text
 * shown is the cell's own value.
 */
export interface SpreadsheetLink {
  url?: string;
  location?: string;
  tooltip?: string;
}

/** The operators of a `customFilter` (ST_FilterOperator; `equal` is the default). */
export type SpreadsheetFilterOperator = 'equal' | 'lessThan' | 'lessThanOrEqual' | 'notEqual' | 'greaterThanOrEqual' | 'greaterThan';

/** One `dateGroupItem` of a filter: the dates in a year, month, day, hour, minute or second (the fields down to `grouping` are set). */
export interface SpreadsheetDateGroup {
  year: number;
  month?: number;
  day?: number;
  hour?: number;
  minute?: number;
  second?: number;
  grouping: 'year' | 'month' | 'day' | 'hour' | 'minute' | 'second';
}

/** What one filtered column keeps (the children of a `filterColumn`, validated: values are bounded text and numbers, names are from the enumerations of the format). */
export type SpreadsheetFilterCriteria =
  /** `filters`: the cells whose text is one of `values` (compared as the cell shows them, case-insensitively), blank cells when `blank`, dates in a group. */
  | { kind: 'values'; values: string[]; blank?: true; dateGroups?: SpreadsheetDateGroup[] }
  /** `customFilters`: one or two comparisons, both to hold with `and`, else either. A value may use `*` and `?` as wildcards (text operators). */
  | { kind: 'custom'; and?: true; items: Array<{ operator: SpreadsheetFilterOperator; value: string }> }
  /** `top10`: the highest or lowest `value` items (or percent). */
  | { kind: 'top10'; top: boolean; percent: boolean; value: number }
  /** `dynamicFilter`: a rule over the data or the date (`aboveAverage`, `thisMonth`, `Q1`...). */
  | { kind: 'dynamic'; type: string; value?: number; maxValue?: number }
  /**
   * `colorFilter`: the cells with a colour, the cell's fill (`cellColor`) or its font's. `color` is the colour of the `dxf` the file names (`#rrggbb`: its fill, or its font colour);
   * absent when the file names no `dxf`, one the file lacks or one with no such colour.
   */
  | { kind: 'color'; cellColor: boolean; color?: string }
  /** `iconFilter`. */
  | { kind: 'icon'; iconSet: string; iconId: number };

export interface SpreadsheetFilterColumn {
  /** 0-based column of the sheet (the filter's own `colId` counts from its first column). */
  column: number;
  criteria: SpreadsheetFilterCriteria;
  /** The column's drop-down button is hidden (`hiddenButton`). */
  hiddenButton?: true;
}

/** The sheet's `autoFilter` (S10): its range (header row first) and the columns that filter. A filter with no criteria is only the buttons. */
export interface SpreadsheetAutoFilter {
  range: SpreadsheetMergedRange;
  columns: SpreadsheetFilterColumn[];
  /** A column's criteria were cut by an import limit or are not valid, so the filter does not say which rows it hides: the rows the file hid stay hidden. */
  incomplete?: true;
}

/** One `sortCondition`: sorted by `column` (0-based on the sheet), by value unless `sortBy` says otherwise. */
export interface SpreadsheetSortCondition {
  column: number;
  descending?: true;
  /** Other than by value (the editor does not apply these: it keeps the sort as the file had it and writes it back). */
  sortBy?: 'cellColor' | 'fontColor' | 'icon';
  /** Of `sortBy` `cellColor` or `fontColor`: the colour of the `dxf` the file names (`#rrggbb`), absent when the file names none or it has no such colour. */
  color?: string;
  /** Of `sortBy` `icon`: the icon set and the id in it (`iconSet`, `iconId`). */
  iconSet?: string;
  iconId?: number;
  /** Sorted by a custom list: the list as the file writes it, comma separated (`customList`). */
  customList?: string;
}

/** The sheet's `sortState` (or the one inside its `autoFilter`): the sort last applied to `range` (S10). */
export interface SpreadsheetSortState {
  range: SpreadsheetMergedRange;
  /** Sorted across columns (`columnSort`), which the editor does not keep. */
  columnSort?: true;
  caseSensitive?: true;
  conditions: SpreadsheetSortCondition[];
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

// ---- conditional formatting (S17) ---------------------------------------------------------------------------------------------------------
// What `conditionalFormatting` / `cfRule` of a sheet hold, validated against the enumerations of ECMA-376 (CT_CfRule, ST_CfType, ST_ConditionalFormattingOperator, ST_TimePeriod,
// ST_CfvoType, ST_IconSetType; the clause numbers of the specification text are not available to quote, the schema definitions are). Formula and value texts are the file's own
// A1 text without a leading `=`, relative to the top left cell of the block's first range.

/** `ST_ConditionalFormattingOperator` of a `cellIs` rule. */
export type SpreadsheetCfOperator = 'lessThan' | 'lessThanOrEqual' | 'equal' | 'notEqual' | 'greaterThanOrEqual' | 'greaterThan' | 'between' | 'notBetween';

/** `ST_CfvoType`. */
export type SpreadsheetCfValueType = 'num' | 'percent' | 'max' | 'min' | 'formula' | 'percentile';

/** One `cfvo`: a threshold of a colour scale, data bar or icon set. */
export interface SpreadsheetCfValue {
  type: SpreadsheetCfValueType;
  /** `val`: a number's text for `num`, `percent` and `percentile`, a formula's text for `formula`; absent for `min` and `max`. */
  value?: string;
  /** Icon sets: `gte="0"` (the threshold is exclusive: the value must be greater than it). Absent: inclusive (the schema's default). */
  gte?: false;
}

/** `ST_IconSetType`. */
export type SpreadsheetCfIconSet =
  | '3Arrows' | '3ArrowsGray' | '3Flags' | '3TrafficLights1' | '3TrafficLights2' | '3Signs' | '3Symbols' | '3Symbols2'
  | '4Arrows' | '4ArrowsGray' | '4RedToBlack' | '4Rating' | '4TrafficLights'
  | '5Arrows' | '5ArrowsGray' | '5Rating' | '5Quarters';

/** `ST_TimePeriod`. */
export type SpreadsheetCfTimePeriod = 'today' | 'yesterday' | 'tomorrow' | 'last7Days' | 'thisMonth' | 'lastMonth' | 'nextMonth' | 'thisWeek' | 'lastWeek' | 'nextWeek';

/** What a rule does, by `kind` (the file's `type` with the variants of one idea folded together). */
export type SpreadsheetCfKind =
  /** `cellIs`: the cell's value against one formula (two for `between` and `notBetween`). */
  | { kind: 'cellIs'; operator: SpreadsheetCfOperator; formulas: string[] }
  /** `expression`: the formula is true. `fileType` is the other file types that are only a formula (`containsBlanks`...), written back as they came. */
  | { kind: 'expression'; formula: string; fileType?: 'containsBlanks' | 'notContainsBlanks' | 'containsErrors' | 'notContainsErrors' }
  /** `top10`: the highest (or `bottom`: lowest) `rank` values, or percent of the cells with `percent`. */
  | { kind: 'top10'; rank: number; percent?: true; bottom?: true }
  /** `aboveAverage`: above the average (`below`: below it), `equalAverage` includes the average, `stdDev` counts standard deviations from it. */
  | { kind: 'aboveAverage'; below?: true; equalAverage?: true; stdDev?: number }
  /** `duplicateValues` (`unique`: `uniqueValues`). */
  | { kind: 'duplicateValues'; unique?: true }
  /** `containsText`, `notContainsText`, `beginsWith`, `endsWith`: evaluated from `text`, the written formula is made again. */
  | { kind: 'containsText'; match: 'contains' | 'notContains' | 'beginsWith' | 'endsWith'; text: string }
  | { kind: 'timePeriod'; period: SpreadsheetCfTimePeriod }
  /** `colorScale`: two or three stops, each a threshold and a `#rrggbb` colour. */
  | { kind: 'colorScale'; stops: Array<{ value: SpreadsheetCfValue; color: string }> }
  /** `dataBar`: a solid bar between `min` and `max`; `extId` is the `x14:id` of the Excel 2010 extension kept in the sheet's extension list. */
  | { kind: 'dataBar'; min: SpreadsheetCfValue; max: SpreadsheetCfValue; color: string; minLength?: number; maxLength?: number; showValue?: false; extId?: string }
  /** `iconSet`: `thresholds` has one threshold for each icon of the set. */
  | { kind: 'iconSet'; iconSet: SpreadsheetCfIconSet; thresholds: SpreadsheetCfValue[]; showValue?: false; percent?: false; reverse?: true; extId?: string }
  /** A rule the editor does not apply (an unknown `type`, or what it cannot read): only `raw` is kept. */
  | { kind: 'opaque' };

/** One `cfRule` read from or written to a file. */
export type SpreadsheetCfRule = SpreadsheetCfKind & {
  /** `priority`: lower numbers first. */
  priority: number;
  stopIfTrue?: true;
  /** The rule's differential format (`dxf`): what it changes of the cell's own format. */
  format?: SpreadsheetDefaultFormat;
  /**
   * The original `<cfRule>` element (standalone: the namespaces it uses are declared on it), kept when the rule has more than the editor models. It has not the three attributes
   * the rule has fields for (`priority`, `dxfId`, `stopIfTrue`: the reader takes them out, so the text is the same however many times it is read and written); it is written back
   * with the priority, stop flag and format of the rule as they are now, the rest as it came; the structured fields above are what the editor applies.
   */
  raw?: string;
};

/** One `conditionalFormatting` element: the ranges (`sqref`) and the rules that apply to them. */
export interface SpreadsheetConditionalFormat {
  /** `pivot="1"` on the block (the ranges are pivot table areas): the reader keeps its rules as `opaque` and writes the attribute back. */
  pivot?: true;
  ranges: SpreadsheetMergedRange[];
  rules: SpreadsheetCfRule[];
}

// ---- data validation (S18) ----------------------------------------------------------------------------------------------------------------
// What `dataValidations` / `dataValidation` of a sheet hold, validated against the enumerations of ECMA-376 (CT_DataValidation, ST_DataValidationType, ST_DataValidationOperator, ST_DataValidationErrorStyle,
// ST_DataValidationImeMode; the clause numbers of the specification text are not available to quote, the schema definitions are). Formula texts are the file's own A1 text without a leading `=`,
// relative to the top left cell of the first range of the rule.

/** `ST_DataValidationType`. */
export type SpreadsheetDvType = 'none' | 'whole' | 'decimal' | 'list' | 'date' | 'time' | 'textLength' | 'custom';

/** `ST_DataValidationOperator`. */
export type SpreadsheetDvOperator = 'between' | 'notBetween' | 'equal' | 'notEqual' | 'lessThan' | 'lessThanOrEqual' | 'greaterThan' | 'greaterThanOrEqual';

/** `ST_DataValidationErrorStyle` (the default, `stop`, is the absence of the field). */
export type SpreadsheetDvErrorStyle = 'warning' | 'information';

/** `ST_DataValidationImeMode`. */
export type SpreadsheetDvImeMode = 'noControl' | 'off' | 'on' | 'disabled' | 'hiragana' | 'fullKatakana' | 'halfKatakana' | 'fullAlpha' | 'halfAlpha' | 'fullHangul' | 'halfHangul';

/** One `dataValidation` read from or written to a file: the cells it covers (`sqref`), its rule and its messages. */
export interface SpreadsheetDataValidation {
  ranges: SpreadsheetMergedRange[];
  type: SpreadsheetDvType;
  /** Only for the types that compare (whole, decimal, date, time, textLength); the schema's default, `between`, is written as the absence of the attribute and read as `between`. */
  operator?: SpreadsheetDvOperator;
  /** `formula1`: the bound, the list source (`"a,b,c"` for a list typed in, else a reference or a name) or the custom formula; absent for `none`. */
  formula1?: string;
  /** `formula2`: the upper bound of `between` and `notBetween`. */
  formula2?: string;
  /** `allowBlank`. */
  allowBlank?: true;
  /** `showDropDown="1"`: the file's flag HIDES the in-cell arrow of a list (the attribute is inverted in the file format). */
  hideDropDown?: true;
  showInputMessage?: true;
  showErrorMessage?: true;
  errorStyle?: SpreadsheetDvErrorStyle;
  errorTitle?: string;
  error?: string;
  promptTitle?: string;
  prompt?: string;
  imeMode?: SpreadsheetDvImeMode;
}

/** The attributes of the `dataValidations` element beside its list (`disablePrompts`, `xWindow`, `yWindow`). */
export interface SpreadsheetDataValidationSettings {
  disablePrompts?: true;
  xWindow?: number;
  yWindow?: number;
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
  /** The sheet's conditional formats, one for each `conditionalFormatting` element in file order (S17). Absent: none. */
  conditionalFormats?: SpreadsheetConditionalFormat[];
  /** The sheet's data validations, in file order (S18). Absent: none. */
  dataValidations?: SpreadsheetDataValidation[];
  /** The attributes of the sheet's `dataValidations` element beside its list (S18). Absent: none set. */
  dataValidationSettings?: SpreadsheetDataValidationSettings;
  /** The sheet's filter range and its column criteria (S10). Absent: no filter. */
  autoFilter?: SpreadsheetAutoFilter;
  /** The sort last applied, as the file records it (S10). Absent: none. */
  sortState?: SpreadsheetSortState;
  /** Notes and threaded comments, in file order (the notes first, then the threads). Absent: none. */
  threads?: SpreadsheetCommentThread[];
  /** What the own reader read besides the cells: properties, views, defaults, column and row formats, links, raw extensions (S2). */
  details?: XlsxSheetDetails;
  /** The elements of the sheet that are kept as written (page setup, drawing, extensions, breaks...) and their relationships (S15). Absent: none. */
  opaque?: XlsxOpaqueSheet;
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

/**
 * What the package says about itself (`docProps`). The writer reads no clock: the dates are the ones given here, and a package with none
 * has none, so the same workbook always gives the same bytes. The application is `Spindle` unless the caller names another (the package
 * never says it was written by an Excel that did not write it).
 */
export interface SpreadsheetExportMetadata {
  title?: string;
  creator?: string;
  description?: string;
  /** The `Application` of `docProps/app.xml`; absent: `Spindle`. */
  application?: string;
  /** The `AppVersion` of `docProps/app.xml`; absent: none is written (Excel's own is `16.0300`, a number the package has no claim to). */
  appVersion?: string;
  /** Written as the creation and modification time; absent: left out. */
  created?: Date;
  modified?: Date;
}

export interface SpreadsheetExportInput {
  sheets: SpreadsheetSheet[];
  /** What the package says about itself (title, creator, dates, application); see `SpreadsheetExportMetadata`. */
  metadata?: SpreadsheetExportMetadata;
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
  /** The kept parts and workbook elements (S15), written back as they were: see `XlsxOpaqueContent`. The bytes are `opaqueParts`. */
  opaque?: XlsxOpaqueContent;
  /** The bytes of the parts `opaque` names, by their hashes (content-addressed: a part used twice is given once). A part whose hash is not here is left out and reported to `onWarning`. */
  opaqueParts?: OpaquePart[];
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
  /** The parts and elements kept as written (S15), and their bytes. Always set by the own reader; empty when the workbook has none. */
  opaque?: XlsxOpaqueContent;
  opaqueParts?: OpaquePart[];
  /** What the reader did not keep of the content it would have kept (over a limit, executable, invalid...): `importFromXlsx` turns each into a loss item. */
  opaqueDropped?: XlsxOpaqueDropped[];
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
   * True when the host can keep a formula of a conditional format rule (the text as the file has it, no leading `=`) and calculate it (S17). A rule with a formula it cannot keep is counted in
   * `xlsx.conditionalFormatting` with the rules kept as written and not applied. Without it only the rules the reader keeps as written (`opaque`, pivot, over the size of a rule) are counted.
   */
  isCfFormulaUsable?: (formula: string) => boolean;
  /**
   * The longest formula (characters) the host keeps in a conditional format rule (S17). A rule with a longer one is not kept by the import and is counted in `xlsx.package.sizeLimit`, as the import counts it.
   * Without it only the reader's own bound (Excel's 8,192) is applied.
   */
  maxCfFormulaChars?: number;
  /**
   * The longest formula (characters) the host keeps in a data validation rule (S18). A rule with a longer one is not kept by the import and is counted in `xlsx.package.sizeLimit`. Without it only the reader's
   * own bound (8,192) is applied.
   */
  maxDvFormulaChars?: number;
  /**
   * Given for a host that keeps defined names: what it does with a name of the file (a valid, unrepeated one; `scope` is the name of the
   * sheet it is local to): `true` it can calculate it, `false` it keeps it as text only, or the names the definition uses (see
   * `DefinedNameSupport`: the formulas that use the name are calculated only when those are). The names it leaves out (invalid, repeated,
   * a built-in of no sheet, past `MAX_DEFINED_NAMES`) and the ones kept as text are reported as `xlsx.definedNames`, the rest are not.
   * Without this option every name is reported as not imported, and print areas and titles are reported as lost.
   */
  isDefinedNameSupported?: (name: { name: string; ref: string; scope?: string }) => DefinedNameSupport;
  /** Told after each sheet (a worksheet or a chart sheet) of the scan: how many are done of how many there are. The import worker forwards it as the scan's progress. */
  onSheet?: (sheetsDone: number, sheetsTotal: number) => void;
}
