// Core types for Spindle Sheets

import type { CommentStore, SheetCommentThread } from './comments';

export type CellValue = string | number | boolean | null;

/**
 * The thirteen border line styles of the file format. A side's `border*` field holds the CSS shorthand the canvas can draw
 * (`1px dashed #000`); `border*Kind` is the exact kind it was made from, kept so a file's `dashDot` or `hair` is written back as it was.
 * A kind whose CSS no longer matches the shorthand (the shorthand was edited after) is ignored.
 */
export type BorderKind =
  | 'thin' | 'hair' | 'dotted' | 'dashed' | 'dashDot' | 'dashDotDot' | 'double'
  | 'medium' | 'mediumDashed' | 'mediumDashDot' | 'mediumDashDotDot' | 'slantDashDot' | 'thick';

export type UnderlineKind = 'double' | 'singleAccounting' | 'doubleAccounting';

export interface CellStyle {
  bold?: boolean;
  italic?: boolean;
  fontFamily?: string;
  fontSize?: number;
  fontColor?: string;
  backgroundColor?: string;
  textAlign?: 'left' | 'center' | 'right';
  verticalAlign?: 'top' | 'middle' | 'bottom';
  borderTop?: string;
  borderRight?: string;
  borderBottom?: string;
  borderLeft?: string;
  textWrap?: boolean;
  textDecoration?: 'none' | 'underline' | 'line-through';
  /** With `textDecoration: 'underline'`: a variant other than a single line. */
  underlineKind?: UnderlineKind;
  /** Strike-through next to an underline (`textDecoration` holds only one of the two). */
  strikethrough?: boolean;
  textRotation?: number; // degrees, -90..90; 0/undefined = horizontal
  /** Indent levels (about three spaces each) from the text's edge, 1 or more. */
  indent?: number;
  /** Shrink the text to fit the cell's width (drawn by scaling the font down; never enlarged). */
  shrinkToFit?: boolean;
  /** Pattern fill other than solid, as the file names it (`darkGray`, `lightGrid`...); with `patternColor`. Drawn as one flat colour. */
  fillPattern?: string;
  /** Colour of the pattern's lines; `backgroundColor` is the colour behind them. */
  patternColor?: string;
  borderTopKind?: BorderKind;
  borderRightKind?: BorderKind;
  borderBottomKind?: BorderKind;
  borderLeftKind?: BorderKind;
}

/** The default format of a column or a row: the style and number format a cell typed there starts with. */
export interface LineFormat {
  styleId?: string;
  formatId?: string;
}

export type FormatType =
  | 'text'
  | 'number'
  | 'currency'
  | 'accounting'
  | 'percentage'
  | 'scientific'
  | 'fraction'
  | 'date'
  | 'time'
  | 'datetime'
  | 'duration'
  | 'custom'
  | undefined;

export interface CellFormat {
  type?: FormatType;

  // Number format options
  decimalPlaces?: number; // 0-30
  useThousandsSeparator?: boolean;

  // Currency format options
  currencyCode?: string; // USD, EUR, GBP, JPY, etc.
  currencySymbolPosition?: 'prefix' | 'suffix';

  // Negative number display options
  negativeFormat?: 'minus' | 'parentheses' | 'red';

  // Date/Time format options
  dateFormat?: string; // e.g., 'MM/DD/YYYY', 'DD-MM-YYYY'
  timeFormat?: string; // e.g., 'HH:mm:ss', 'h:mm AM/PM'

  // Fraction format options
  fractionType?: 'upToOne' | 'upToTwo' | 'upToThree' | 'asHalves' | 'asQuarters' | 'asEighths' | 'asSixteenths' | 'asTenths' | 'asHundredths';

  // Duration format options
  durationFormat?: 'hours' | 'minutes' | 'seconds' | 'milliseconds';

  // Custom format pattern
  pattern?: string; // Custom number format pattern (e.g., "#,##0.00", "0.0%")
}

export interface Cell {
  value: CellValue;
  /**
   * Display string for the formula (A1 notation). When `formulaAst` is also
   * present, the AST is the source of truth and `formula` is a cache that
   * gets regenerated on every evaluation. A cell with only `formula` and no
   * `formulaAst` (e.g. set via legacy paths) is upgraded to a stable AST on
   * first evaluation.
   */
  formula?: string;
  /**
   * Stable-ID formula AST. Source of truth for the formula's structure; refs
   * point at rowId/colId so they survive insert/delete/sort. Imported lazily
   * to avoid pulling formula-parser types into every consumer of Cell.
   */
  formulaAst?: import('./formula-parser/stable-ast').StableFormulaNode;
  /**
   * An imported formula the engine cannot evaluate (a function it lacks, syntax it cannot parse): `formula` keeps the file's
   * text exactly, `value` the result the file saved for it. It is never recalculated, so it does not follow its precedents
   * (the formula bar says so); the saved value and the formula are written back, and the formula's cell references follow row/column insert and delete (S4b). Editing the cell clears it.
   */
  cachedOnly?: true;
  /**
   * The cell holds an array formula that covers this many rows and columns from the cell, as the file said. A legacy
   * (CSE) array formula keeps exactly that extent: its result is cut or padded (`#N/A`) to it. With `spill` (a
   * dynamic-array formula, `cm` in the file) the extent is only what the file saw: the engine spills the whole result and
   * keeps `rows`/`cols` at what it spilled. It is also what a cached-only array formula (whose result cells are plain values) is
   * written back with, and what marks a one-cell array formula as one.
   */
  arraySpan?: { rows: number; cols: number; spill?: true };
  styleId?: string; // Reference to shared style in StylePool
  formatId?: string; // Reference to shared format in FormatPool
  /**
   * The cell's link. A string is an external address (`http`, `https`, `mailto` or `tel`). An object is a link with a tooltip, or an internal
   * one (`location`: a cell, a range or a name of the workbook; schema 6, so an older collaboration client is refused). The text shown is
   * the cell's value. Values come from files and peers: read them with `sanitizeHyperlink`.
   */
  hyperlink?: CellHyperlink;
}

/** A link that is more than an address: an external `url` or an internal `location`, with its tooltip. */
export type CellHyperlink = string | { url: string; tooltip?: string } | { location: string; tooltip?: string };

export interface Range {
  startRow: number;
  startCol: number;
  endRow: number;
  endCol: number;
}

export interface Selection {
  ranges: Range[];
  activeCell: { row: number; col: number };
}

/**
 * A merged cell region, anchored by the stable IDs of its two corner cells so
 * it survives insert/delete/sort (mirrors how comments anchor).
 */
export interface MergedRegion {
  startRowId: string;
  startColId: string;
  endRowId: string;
  endColId: string;
}

/** The range of a filter. `incomplete`: a column's criteria could not be read from the file, so the rows it hid stay hidden. */
export interface AutoFilterRegion extends MergedRegion {
  incomplete?: true;
}

export interface SortOrder {
  column: number;
  direction: 'asc' | 'desc';
}

/**
 * The sort a file recorded that the editor cannot apply (by cell or font colour, by icon, by a custom list), kept as the file had it so an export writes it back. It is
 * inert, never a `sortOrder` (the editor does not run it), its range is the sheet's `sortRegion`, and a sort the editor runs (or clears) replaces it.
 */
export interface SortExtra {
  caseSensitive?: true;
  conditions: import('@b32nio/spindle-shared/export/xlsx').SpreadsheetSortCondition[];
}

export interface ColumnFilter {
  column: number;
  type: 'text' | 'number' | 'date';
  criteria: FilterCriteria;
}

export type FilterCriteria =
  | { type: 'equals'; value: string | number }
  | { type: 'notEquals'; value: string | number }
  | { type: 'contains'; value: string }
  | { type: 'notContains'; value: string }
  | { type: 'startsWith'; value: string }
  | { type: 'endsWith'; value: string }
  | { type: 'greaterThan'; value: number }
  | { type: 'lessThan'; value: number }
  | { type: 'greaterThanOrEqual'; value: number }
  | { type: 'lessThanOrEqual'; value: number }
  | { type: 'between'; min: number; max: number }
  | { type: 'custom'; values: Set<string | number> } // For multi-select
  /** A criteria the file has and the editor cannot evaluate (top 10, colour, a rule over dates...): kept as read and written back; its rows stay as the file hid them. The one exception is `NoIcons` (`isInertFilter`): preserved, inert data, no criterion. */
  | { type: 'extra'; spec: import('@b32nio/spindle-shared/export/xlsx').SpreadsheetFilterCriteria };

/** Whether a sheet shows as a tab: `hidden` can be unhidden by the user, `veryHidden` only by a macro (it is never listed). */
export type SheetVisibility = 'visible' | 'hidden' | 'veryHidden';

/** The workbook's calculation settings (`calcPr`), stored and written back; the editor does not apply them (see `sanitizeCalcSettings`). */
export interface CalcSettings {
  calcMode?: 'auto' | 'manual' | 'autoNoTable';
  fullCalcOnLoad?: boolean;
  refMode?: 'A1' | 'R1C1';
  iterate?: boolean;
  /** 1 to 32767. */
  iterateCount?: number;
  /** 0 or more. */
  iterateDelta?: number;
  fullPrecision?: boolean;
  calcOnSave?: boolean;
  concurrentCalc?: boolean;
  forceFullCalc?: boolean;
}

export interface SheetConfig {
  defaultRowHeight?: number;
  defaultColWidth?: number;
  // Row/column config keyed by stable rowId/colId (not numeric index).
  // Translate at the public API surface via SheetImpl.getRowId / getColId.
  rowHeights?: Map<string, number>; // rowId -> height
  colWidths?: Map<string, number>;  // colId -> width
  hiddenRows?: Set<string>;          // set of rowIds
  hiddenCols?: Set<string>;          // set of colIds
  frozenRows?: number;               // count; index-based by definition
  frozenCols?: number;               // count; index-based by definition
  showGridLines?: boolean;
  /** Absent: visible. */
  visibility?: SheetVisibility;
  /** `#rrggbb`. */
  tabColor?: string;
  /** Percent, 10 to 400; absent: 100. */
  zoom?: number;
  /** Right-to-left sheet view. Stored; the canvas does not mirror the grid. */
  rtl?: boolean;
  sortOrder?: SortOrder[];           // criteria still reference numeric columns (revisit in v2)
  /** The range of the sheet's filter (header row first), anchored by stable IDs like a merged region; absent: the filters apply to the data rows (S10). */
  autoFilter?: AutoFilterRegion;
  /** The range the `sortOrder` was applied to, when the file recorded one (S10). */
  sortRegion?: MergedRegion;
  /** The sort the file recorded that the editor cannot apply, over `sortRegion` (inert, written back; see `SortExtra`). */
  sortExtra?: SortExtra;
  filters?: Map<string, ColumnFilter>; // colId -> filter
  mergedRegions?: MergedRegion[];    // merged cell regions, keyed by stable IDs
  colStyles?: Map<string, LineFormat>; // colId -> default format of the column
  rowStyles?: Map<string, LineFormat>; // rowId -> default format of the row
  /** The elements of the sheet kept as the file had them (drawings, page setup, extensions...), and page breaks and ignored errors anchored by ids (S15). Shared, never edited in place. */
  opaque?: import('./opaque').SheetOpaqueData;
  /** The objects of the sheet's kept drawing (pictures, charts, shapes...) anchored by stable ids, and how many anchors of the drawing are not among them (S16). Shared as one flat key each, never edited in place. */
  objects?: import('./objects').SheetObject[];
  /** 0: the drawing was read and nothing is left over; missing: it was never read (a document saved before objects were), so all of it stays where the file had it. */
  objectsRest?: number;
  /** The lines next to each row and column that a delete took away from a corner of a kept range (S15): where such a corner goes. By `r:<id>` / `c:<id>`. Shared as one key each. */
  keptHeirs?: import('./kept-heirs').KeptHeirs;
  /** The sheet's conditional format rules, their ranges anchored by stable ids (S17). Shared as one flat key each (`cf:<id>`), replaced whole, never edited in place. */
  cfRules?: import('./conditional-format').CfRule[];
  /** The sheet's data validation rules, their ranges anchored by stable ids (S18). Shared as one flat key each (`dv:<id>`), replaced whole, never edited in place. */
  dvRules?: import('./data-validation').DvRule[];
  /** The attributes of the file's `dataValidations` element beside its list (S18): shared as the flat key `dvSettings`. */
  dvSettings?: import('./data-validation').DvSettings;
}

export interface Sheet {
  id: string;
  name: string;
  cells: Map<string, Cell>; // key: "rowId:colId" (stable IDs — translate via SheetImpl helpers)
  config: SheetConfig;
  rowCount: number;
  colCount: number;
  /** Comment threads anchored to cells in this sheet. */
  comments: CommentStore;

  // Stable-ID helpers (translate between numeric indices and stable rowId/colId)
  getRowId(row: number): string | undefined;
  getColId(col: number): string | undefined;
  ensureRowId(row: number): string;
  ensureColId(col: number): string;
  getRowIndex(rowId: string): number | undefined;
  getColIndex(colId: string): number | undefined;
  stableKeyToIndices(key: string): { row: number; col: number } | undefined;

  getCell(row: number, col: number): Cell | undefined;
  setCell(row: number, col: number, cell: Partial<Cell>): void;
  deleteCell(row: number, col: number): void;
  getCellValue(row: number, col: number): unknown;
  setCellValue(row: number, col: number, value: unknown): void;
  getRange(range: Range): Map<string, Cell>;
  setRange(range: Range, cells: Map<string, Cell> | Cell[][]): void;
  clearRange(range: Range): void;
  entries(): IterableIterator<[number, number, Cell]>;
  getRowHeight(row: number): number;
  setRowHeight(row: number, height: number): void;
  getColWidth(col: number): number;
  setColWidth(col: number, width: number): void;
  /** The default format of a column / row (what a cell typed there starts with); the row's wins over the column's. */
  getColFormat(col: number): LineFormat | undefined;
  setColFormat(col: number, format: LineFormat | undefined): void;
  getRowFormat(row: number): LineFormat | undefined;
  setRowFormat(row: number, format: LineFormat | undefined): void;
  insertRows(startRow: number, count: number): void;
  deleteRows(startRow: number, count: number): void;
  insertCols(startCol: number, count: number): void;
  deleteCols(startCol: number, count: number): void;
  isRowHidden(row: number): boolean;
  hideRow(row: number): void;
  showRow(row: number): void;
  isColHidden(col: number): boolean;
  hideCol(col: number): void;
  showCol(col: number): void;
  getHiddenColsAdjacent(col: number): { before: number[]; after: number[] };
  /** A number that changes with every change to the sheet's cells, row and column order or settings (see `cachedHiddenRows`); a sheet without one is not cached. */
  getContentVersion?(): number;
  /** A number that changes with every change of a stored cell (`getCellChangesSince`'s clock); a sheet without one has no such log. */
  getCellsVersion?(): number;
  /**
   * The cells (row, column) whose stored content changed since `getCellsVersion()` was `version`, in the order they changed (a cell more than once is listed more than once; a cell whose lines are gone is left out), or `undefined`
   * when they cannot all be told (more changes than the log holds, or the store was cleared): what is computed from the cells of a range is out of date only when one of these is inside it.
   */
  getCellChangesSince?(version: number): Array<[number, number]> | undefined;
  getHiddenRowsAdjacent(row: number): { above: number[]; below: number[] };
  showColsInRange(startCol: number, endCol: number): void;
  showRowsInRange(startRow: number, endRow: number): void;
  getFrozenRows(): number;
  setFrozenRows(count: number): void;
  getFrozenCols(): number;
  setFrozenCols(count: number): void;
  setFreeze(rows: number, cols: number): void;
  clearFreeze(): void;
  hasFrozenPanes(): boolean;
  setSortOrder(sortOrder: SortOrder[]): void;
  getSortOrder(): SortOrder[];
  getSortExtra(): SortExtra | undefined;
  setSortExtra(extra: SortExtra | undefined): void;
  clearSort(): void;
  hasSort(): boolean;
  /** The range of the filter (header row first) and whether its criteria are complete, or `undefined` (S10). */
  getAutoFilter(): { range: Range; incomplete?: true } | undefined;
  setAutoFilter(range: Range | undefined, incomplete?: true): void;
  /** The range the sort order was applied to, when it is known. */
  getSortRegion(): Range | undefined;
  /** The objects of the sheet's kept drawing (pictures, charts, shapes...) as the file anchored them (S16; read only). */
  getObjects(): readonly import('./objects').SheetObject[];
  /**
   * The same where their cells are now (read from the order maps, so every peer of a room has the same), kept while the sheet's structure is the same. `filtered` is the rows the sheet's filters
   * hide (`filterHiddenRows`), which count for nothing in a distance, as the grid draws them and the file writes them hidden.
   */
  getResolvedObjects(filtered?: ReadonlySet<number>): readonly import('./objects').ResolvedObject[];
  /** The conditional format rules of the sheet as the editor keeps them (ranges in stable ids; S17). */
  getCfRules(): readonly import('./conditional-format').CfRule[];
  /**
   * The conditional format rules that have a range left, with where their ranges are now (read from the order maps and the heirs of deleted corners, so every peer of a room has the same), in the order of
   * `getCfRules`. The same array while nothing it is made of has changed (`getCfVersion`).
   */
  getConditionalFormats(): readonly import('./conditional-format').ResolvedCfRule[];
  /** A string that is different after any change of what `getConditionalFormats` is made of (the rules, the order of rows and columns, the heirs of deleted corners): a cache key for what is computed from it. */
  getCfVersion(): string;
  /** The data validation rules of the sheet as the editor keeps them (ranges in stable ids; S18). */
  getDvRules(): readonly import('./data-validation').DvRule[];
  /** The attributes of the file's `dataValidations` element beside its list (S18). */
  getDvSettings(): import('./data-validation').DvSettings | undefined;
  /**
   * The data validation rules that have a range left, with where their ranges are now (read from the order maps and the heirs of deleted corners, so every peer of a room has the same), in the order of their ids.
   * The same array while nothing it is made of has changed (`getDvVersion`).
   */
  getDataValidations(): readonly import('./data-validation').ResolvedDvRule[];
  /** A string that is different after any change of what `getDataValidations` is made of (the rules, the order of rows and columns, the heirs of deleted corners): a cache key for what is computed from it. */
  getDvVersion(): string;
  setSortRegion(range: Range | undefined): void;
  setFilter(column: number, filter: ColumnFilter): void;
  clearFilter(column: number): void;
  getFilters(): Map<number, ColumnFilter>;
  /** The preserved, inert records of a file (the x14 `NoIcons` icon filter): not filters, kept to be written back. */
  getInertFilters(): Map<number, ColumnFilter>;
  hasFilter(column: number): boolean;
  clearAllFilters(): void;

  // Merged cells. Ranges are returned/accepted as numeric indices; storage is
  // by stable ID so regions survive insert/delete/sort.
  getMergedRegions(): Range[];
  mergeCells(range: Range): void;
  unmergeCells(range: Range): void;
  getMergeAt(row: number, col: number): Range | undefined;

  // Order-map plumbing (used by sort, history snapshot/restore, and the
  // future CRDT binding). Cells are not touched by these calls.
  replaceOrderMaps(rowOrder: Map<number, string>, colOrder: Map<number, string>): void;
  snapshotOrderMaps(): { rowOrder: Map<number, string>; colOrder: Map<number, string> };
}

export interface Workbook {
  id: string;
  name: string;
  sheets: Map<string, Sheet>;
  activeSheetId: string;
  defaultRowHeight: number;
  defaultColWidth: number;
  /** The 1904 date system (see `WorkbookData.date1904`). */
  date1904: boolean;
  calcSettings?: CalcSettings;

  // Defined names (named ranges, constants and formulas; print areas and titles)
  getDefinedNames(): import('./defined-names').DefinedName[];
  getDefinedName(name: string, scopeSheetId?: string): import('./defined-names').DefinedName | undefined;
  addDefinedName(input: import('./workbook').NewDefinedName): import('./defined-names').DefinedName;
  updateDefinedName(name: string, scopeSheetId: string | undefined, patch: import('./workbook').DefinedNamePatch): import('./defined-names').DefinedName;
  deleteDefinedName(name: string, scopeSheetId?: string): void;

  // Undo/Redo
  recordHistory(): void;
  undo(): boolean;
  redo(): boolean;
  canUndo(): boolean;
  canRedo(): boolean;

  // Sorting
  setSortOrder(sortOrder: SortOrder[], sheetId?: string): void;
  getSortOrder(sheetId?: string): SortOrder[];
  clearSort(sheetId?: string): void;
  sortSheet(sheetId?: string): void;

  // Filtering
  setFilter(column: number, filter: ColumnFilter, sheetId?: string): void;
  clearFilter(column: number, sheetId?: string): void;
  getFilters(sheetId?: string): Map<number, ColumnFilter>;
  clearAllFilters(sheetId?: string): void;

  // Merged cells
  mergeCells(range: Range, sheetId?: string): void;
  unmergeCells(range: Range, sheetId?: string): void;

  // Data serialization/deserialization
  getData(): WorkbookData;
  setData(data: WorkbookData): void;
}

export interface StylePool {
  styles: Map<string, CellStyle>;
  getOrCreate(style: CellStyle): string;
  get(styleId: string): CellStyle | undefined;
  getAllStyles(): Map<string, CellStyle>;
}

export interface FormatPool {
  getOrCreate(format: CellFormat): string;
  get(formatId: string): CellFormat | undefined;
  getAllFormats(): Map<string, CellFormat>;
}

// Workbook data serialization interfaces
export interface WorkbookData {
  id: string;
  name: string;
  activeSheetId: string;
  defaultRowHeight: number;
  defaultColWidth: number;
  stylePool: Record<string, CellStyle>; // styleId -> style object
  formatPool?: Record<string, CellFormat>; // formatId -> format object (optional for backward compatibility)
  sheets: SheetData[];
  selection?: Selection; // Optional UI state
  /** The 1904 date system: serial 0 is 1904-01-01 and there is no 29 February 1900. Absent: the 1900 system. */
  date1904?: boolean;
  calcSettings?: CalcSettings;
  /**
   * The defined names (see `DefinedNameData`). Absent: none. Every entry is checked on load (an invalid name, a scope that is not a sheet
   * of the workbook and a second name alike in a scope are left out), and at most `MAX_DEFINED_NAMES` are kept.
   */
  names?: import('./defined-names').DefinedNameData[];
  /** The graph of the kept parts and the workbook's own kept elements (S15); the bytes are `opaqueParts`. Absent: none. */
  opaque?: import('./opaque').WorkbookOpaqueData;
  /**
   * The bytes of the kept parts, by their hashes (content-addressed). Absent in a document read back from a shared room (the parts are verified and
   * added as they arrive: the workbook keeps the ones it has); present and empty in a document that keeps none.
   */
  opaqueParts?: import('@b32nio/spindle-shared/opaque').OpaquePart[];
}

export interface SheetData {
  id: string;
  name: string;
  /**
   * Cell entries. The key format depends on whether `rowOrder`/`colOrder`
   * are present:
   *   - With rowOrder/colOrder: key is `"{rowId}:{colId}"` (stable). This is
   *     what `getData()` emits.
   *   - Without: key is `"row:col"` (numeric). This legacy form is accepted
   *     by `setData()` and is convenient for hand- or AI-authored JSON.
   */
  cells: Array<{ key: string; cell: Cell }>;
  /**
   * Stable row IDs at each numeric index, sparse. Optional on input — when
   * absent, cell keys / config keys are interpreted as numeric and IDs are
   * materialized during load. Always emitted by `getData()`.
   */
  rowOrder?: Array<[number, string]>;
  colOrder?: Array<[number, string]>;
  config: {
    defaultRowHeight?: number;
    defaultColWidth?: number;
    /** When rowOrder/colOrder is present, keys are rowId/colId strings; otherwise numeric indices. */
    rowHeights?: Array<[number | string, number]>;
    colWidths?: Array<[number | string, number]>;
    hiddenRows?: Array<number | string>;
    hiddenCols?: Array<number | string>;
    frozenRows?: number;
    frozenCols?: number;
    showGridLines?: boolean;
    visibility?: SheetVisibility;
    tabColor?: string;
    zoom?: number;
    rtl?: boolean;
    sortOrder?: SortOrder[];
    filters?: Array<[number | string, ColumnFilter]>;
    /** The filter's range and the sort's, always keyed by stable IDs (S10). */
    autoFilter?: AutoFilterRegion;
    sortRegion?: MergedRegion;
    sortExtra?: SortExtra;
    colStyles?: Array<[number | string, LineFormat]>;
    rowStyles?: Array<[number | string, LineFormat]>;
    /** Merged regions, always keyed by stable IDs (no numeric legacy form). */
    mergedRegions?: MergedRegion[];
    /** The sheet's kept elements, anchored by stable ids (S15). */
    opaque?: import('./opaque').SheetOpaqueData;
    /** The objects of the sheet's kept drawing, anchored by stable ids, and the count of anchors that are not among them (S16). */
    objects?: import('./objects').SheetObject[];
    objectsRest?: number;
    /** The heirs of the deleted corners of kept ranges, as entries (S15). */
    keptHeirs?: Array<[string, import('./kept-heirs').LineHeirs]>;
    /** The sheet's conditional format rules, ranges anchored by stable ids (S17). */
    cfRules?: import('./conditional-format').CfRule[];
    /** The sheet's data validation rules, ranges anchored by stable ids (S18). */
    dvRules?: import('./data-validation').DvRule[];
    /** The attributes of the file's `dataValidations` element beside its list (S18). */
    dvSettings?: import('./data-validation').DvSettings;
  };
  rowCount: number;
  colCount: number;
  /** Comment threads anchored to cells in this sheet. */
  threads?: SheetCommentThread[];
}

/** A range dependency, stored as its two corner cell keys (stable ids). */
export interface RangeDependency {
  startKey: string; // "rowId:colId"
  endKey: string; // "rowId:colId"
  /**
   * Set for a whole-column (`A:C`) or whole-row (`1:3`) range, which is bounded
   * on one axis only: `'column'` keys are "*:colId" (rows unbounded) and `'row'`
   * keys "rowId:*". The rectangle is never expanded into cells.
   */
  axis?: 'column' | 'row';
}

/** The dependencies a formula reads: single cells, plus ranges as rectangles. */
export interface FormulaDependencies {
  cells: Set<string>;
  ranges: RangeDependency[];
}

/**
 * What a formula on a dependency cycle evaluates to: `'zero'` (Excel: 0, plus a
 * 'circularReference' event), `'ref'` (#REF!) or `'error'` (the engine's
 * diagnostic #CIRCULAR! token, which is never written to XLSX).
 */
export type CircularReferenceMode = 'zero' | 'ref' | 'error';

export interface FormulaNode {
  cellKey: string;
  formula: string;
  dependencies: Set<string>; // single-cell deps "rowId:colId"
  rangeRects: RangeDependency[]; // range deps as stable corner-key rectangles
  cachedValue?: CellValue;
  isDirty: boolean;
  volatile?: boolean; // recomputed on every recalc pass (RAND, NOW, OFFSET, …)
  /** Cells a blocked (#SPILL!) array formula would fill: re-evaluate it when any of them changes. */
  spillRects?: RangeDependency[];
}

/**
 * Resolves a stable cell key to its current position, including which sheet
 * owns it. Cell keys are globally unique, so this identifies exactly one cell
 * across the whole workbook — the sheetId lets range containment reject a
 * same-index cell on a different sheet.
 */
export type CellResolver = (cellKey: string) => { sheetId: string; row: number; col: number } | undefined;

export interface FormulaGraph {
  nodes: Map<string, FormulaNode>;
  addFormula(
    cellKey: string,
    formula: string,
    dependencies: FormulaDependencies,
    volatile?: boolean
  ): void;
  removeFormula(cellKey: string): void;
  markClean(cellKey: string, value: CellValue): void;
  /** Make a formula depend on the cells its array result would spill into (empty list clears it). */
  setSpillFootprint(cellKey: string, rects: RangeDependency[]): void;
  /** Invalidate every formula's cached value (used before a full re-evaluation). */
  markAllDirty(): void;
  /**
   * Collect every cell to recompute after the `seeds` changed — their transitive
   * dependents (single-cell and range-based) plus all volatile cells — along
   * with the dependency edges among them.
   */
  collectDirty(
    seeds: string[],
    resolveCell: CellResolver
  ): { dirty: Set<string>; edges: Map<string, Set<string>> };
  /** Order a dirty set so dependencies precede dependents; cyclic nodes can't be ordered. */
  topologicalOrder(
    dirty: Set<string>,
    edges: Map<string, Set<string>>
  ): { ordered: string[]; cyclic: string[] };
}

export type EventType =
  | 'cellChange'
  | 'cellSelection'
  | 'sheetChange'
  | 'sheetAdd'
  | 'sheetDelete'
  | 'sheetRename'
  | 'commentChange'
  | 'commentEvent'
  | 'workbookChange'
  | 'circularReference';

export interface EventData {
  type: EventType;
  payload: unknown;
}

export type EventHandler = (data: EventData) => void;

