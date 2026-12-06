// Plain-data shapes of the parts of an XLSX package that the own reader (`@b32nio/spindle-io`, S2) understands: workbook,
// styles, shared strings, theme. Everything here is JSON-like (no classes, Maps or functions), so a result can be handed
// across a worker boundary (S20). They are reported through the optional fields of `SpreadsheetImportResult`; editors that
// do not know them keep working on the fields they already read.

/**
 * A colour as written in the file, plus what it resolves to. `rgb`, `theme`, `indexed` and `auto` are the file's own
 * attributes (one of them is normally set); `tint` applies to any of them. `resolved` is `#rrggbb` once the theme, the
 * indexed palette and the tint are applied, and absent for `auto` (the application decides) or a colour that cannot be read.
 */
export interface XlsxColor {
  rgb?: string;
  theme?: number;
  indexed?: number;
  auto?: boolean;
  tint?: number;
  resolved?: string;
}

export interface XlsxFont {
  bold?: boolean;
  italic?: boolean;
  strike?: boolean;
  /** `single` when `<u/>` has no value. */
  underline?: 'single' | 'double' | 'singleAccounting' | 'doubleAccounting';
  verticalAlign?: 'baseline' | 'superscript' | 'subscript';
  size?: number;
  name?: string;
  family?: number;
  charset?: number;
  /** `major`, `minor` or `none`: the theme font scheme the font belongs to. */
  scheme?: string;
  color?: XlsxColor;
}

export interface XlsxPatternFill {
  type: 'pattern';
  /** `none`, `solid`, `gray125`, `darkGray`, `lightGrid`, ... as written. */
  pattern: string;
  fg?: XlsxColor;
  bg?: XlsxColor;
}

export interface XlsxGradientFill {
  type: 'gradient';
  gradientType: 'linear' | 'path';
  /** Degrees, linear gradients. */
  degree?: number;
  left?: number;
  right?: number;
  top?: number;
  bottom?: number;
  stops: Array<{ position: number; color: XlsxColor }>;
}

export type XlsxFill = XlsxPatternFill | XlsxGradientFill;

export interface XlsxBorderSide {
  /** `thin`, `medium`, `dashed`, `hair`, `mediumDashDotDot`, ... as written. */
  style: string;
  color?: XlsxColor;
}

export interface XlsxBorder {
  left?: XlsxBorderSide;
  right?: XlsxBorderSide;
  top?: XlsxBorderSide;
  bottom?: XlsxBorderSide;
  diagonal?: XlsxBorderSide;
  diagonalUp?: boolean;
  diagonalDown?: boolean;
  outline?: boolean;
}

export interface XlsxAlignment {
  horizontal?: string;
  vertical?: string;
  /** Degrees as written: 0 to 180, or 255 for stacked text. */
  textRotation?: number;
  wrapText?: boolean;
  indent?: number;
  relativeIndent?: number;
  justifyLastLine?: boolean;
  shrinkToFit?: boolean;
  readingOrder?: number;
}

export interface XlsxProtection {
  locked?: boolean;
  hidden?: boolean;
}

/** One entry of `cellXfs` or `cellStyleXfs`. The `apply*` flags are kept as written (absent when the file has none). */
export interface XlsxCellFormat {
  numFmtId: number;
  fontId: number;
  fillId: number;
  borderId: number;
  /** The `cellStyleXfs` entry this format derives from (`cellXfs` only). */
  xfId?: number;
  applyNumberFormat?: boolean;
  applyFont?: boolean;
  applyFill?: boolean;
  applyBorder?: boolean;
  applyAlignment?: boolean;
  applyProtection?: boolean;
  quotePrefix?: boolean;
  pivotButton?: boolean;
  alignment?: XlsxAlignment;
  protection?: XlsxProtection;
}

/** A named cell style (`cellStyles`), e.g. `Normal`, `Hyperlink`, `Good`. */
export interface XlsxNamedStyle {
  name: string;
  /** Index into `cellStyleXfs`. */
  xfId: number;
  builtinId?: number;
  hidden?: boolean;
}

/** A differential format (`dxfs`): only what it overrides. */
export interface XlsxDifferentialFormat {
  font?: XlsxFont;
  numFmt?: { id: number; code: string };
  fill?: XlsxFill;
  alignment?: XlsxAlignment;
  border?: XlsxBorder;
  protection?: XlsxProtection;
}

export interface XlsxStyles {
  /** Custom number formats (`numFmts`); built-in ids are not listed (ids 0 to 49 that have no entry here are the built-ins). */
  numFmts: Array<{ id: number; code: string }>;
  fonts: XlsxFont[];
  fills: XlsxFill[];
  borders: XlsxBorder[];
  cellStyleXfs: XlsxCellFormat[];
  cellXfs: XlsxCellFormat[];
  cellStyles: XlsxNamedStyle[];
  dxfs: XlsxDifferentialFormat[];
  /** The workbook's own indexed palette (`colors/indexedColors`), `#rrggbb` per index; absent when it uses the default. */
  indexedColors?: string[];
}

/** One run of a rich-text shared string. */
export interface XlsxTextRun {
  text: string;
  font?: XlsxFont;
}

/** A shared-string item: the plain text, and the formatting runs when the item had any. Phonetic text is not part of `text`. */
export interface XlsxSharedString {
  text: string;
  runs?: XlsxTextRun[];
}

export interface XlsxTheme {
  /** `#rrggbb` in the order a cell colour's `theme` index uses: lt1, dk1, lt2, dk2, accent1 to accent6, hlink, folHlink. */
  colors: string[];
  majorFont?: string;
  minorFont?: string;
}

export type XlsxSheetState = 'visible' | 'hidden' | 'veryHidden';

/** A part of the package a relationship points at. */
export interface XlsxRelationship {
  id: string;
  /** The type URI as written. */
  type: string;
  /** Last segment of the type: `worksheet`, `comments`, `hyperlink`, `threadedComment`, ... as written. */
  kind: string;
  /** Resolved part name (no leading slash) for an internal target; the target text as written for an external one. */
  target: string;
  external: boolean;
}

/** The comment parts of a sheet: located, not read. */
export interface XlsxCommentParts {
  /** Legacy notes (`comments`). */
  comments?: string;
  /** The VML drawing that anchors them. */
  vmlDrawing?: string;
  /** Threaded comments (Excel 365). */
  threadedComments: string[];
}

export interface XlsxSheetRef {
  name: string;
  sheetId: number;
  state: XlsxSheetState;
  /** The relationship id as written (`r:id`). */
  relId: string;
  /** `worksheet`, `chartsheet`, `dialogsheet`, `macrosheet`, or the relationship kind of anything else. */
  kind: string;
  /** The part name, absent when the relationship is missing or points at a part the package does not hold. */
  part?: string;
  /** Every relationship of the sheet part (empty when it has none). */
  rels: readonly XlsxRelationship[];
  commentParts: XlsxCommentParts;
}

export interface XlsxDefinedName {
  name: string;
  /** The formula text as written, no leading `=`. */
  ref: string;
  /** Index into `sheets` when the name is local to a sheet. */
  localSheetId?: number;
  hidden?: boolean;
  comment?: string;
  /** Built-in names such as `_xlnm.Print_Area`. */
  builtin: boolean;
}

export interface XlsxCalcProperties {
  calcId?: number;
  calcMode?: 'auto' | 'manual' | 'autoNoTable';
  fullCalcOnLoad?: boolean;
  refMode?: 'A1' | 'R1C1';
  iterate?: boolean;
  iterateCount?: number;
  iterateDelta?: number;
  fullPrecision?: boolean;
  calcOnSave?: boolean;
  concurrentCalc?: boolean;
  forceFullCalc?: boolean;
}

export interface XlsxWorkbookInfo {
  /** The workbook part name. */
  part: string;
  date1904: boolean;
  codeName?: string;
  /** `appName` of `fileVersion` (`xl`, `Calc`, ...), when written. */
  appName?: string;
  activeTab?: number;
  firstSheet?: number;
  calc: XlsxCalcProperties;
  sheets: XlsxSheetRef[];
  definedNames: XlsxDefinedName[];
  /** The shared-strings, styles, theme and persons (threaded-comment authors) parts, when present. */
  parts: { sharedStrings?: string; styles?: string; theme?: string; persons?: string };
}

// ---------------------------------------------------------------------------
// A worksheet part (S2b): what the own sheet reader reads besides the cells, and a few per-cell facts. Reported through the
// optional `SpreadsheetSheet.details` and the optional fields of `SpreadsheetCell`.
// ---------------------------------------------------------------------------

/** A `<col>` element: columns `min` to `max` (1-based, inclusive, as in the file). */
export interface XlsxColumnInfo {
  min: number;
  max: number;
  /** Width in characters of the default font, as written. */
  width?: number;
  hidden?: boolean;
  customWidth?: boolean;
  bestFit?: boolean;
  /** Default cell format (`cellXfs` index) of the columns. */
  style?: number;
  outlineLevel?: number;
  collapsed?: boolean;
}

/** The attributes of a `<row>` that differ from the defaults (a row with none of them is not listed). */
export interface XlsxRowInfo {
  /** 0-based. */
  row: number;
  /** Points, as written. */
  height?: number;
  hidden?: boolean;
  customHeight?: boolean;
  /** Default cell format (`cellXfs` index) of the row, in force when `customFormat` is true. */
  style?: number;
  customFormat?: boolean;
  outlineLevel?: number;
  collapsed?: boolean;
}

export interface XlsxSheetPane {
  xSplit?: number;
  ySplit?: number;
  topLeftCell?: string;
  activePane?: string;
  /** `frozen`, `frozenSplit` or `split`. */
  state?: string;
}

export interface XlsxSheetView {
  showGridLines?: boolean;
  showRowColHeaders?: boolean;
  showZeros?: boolean;
  rightToLeft?: boolean;
  tabSelected?: boolean;
  zoomScale?: number;
  zoomScaleNormal?: number;
  /** `normal`, `pageBreakPreview` or `pageLayout`. */
  view?: string;
  topLeftCell?: string;
  pane?: XlsxSheetPane;
  /** The cell references of the selections (`activeCell` of each). */
  activeCells: string[];
}

export interface XlsxSheetFormat {
  /** Characters of the default font. */
  defaultColWidth?: number;
  baseColWidth?: number;
  /** Points. */
  defaultRowHeight?: number;
  customHeight?: boolean;
  zeroHeight?: boolean;
  outlineLevelRow?: number;
  outlineLevelCol?: number;
}

export interface XlsxSheetProperties {
  codeName?: string;
  tabColor?: XlsxColor;
  filterMode?: boolean;
  /** `outlinePr`: summary rows below and columns right of their detail. */
  summaryBelow?: boolean;
  summaryRight?: boolean;
  fitToPage?: boolean;
}

/** A `<hyperlink>` of the sheet. An external target is the relationship's target as written; an internal one is a `location` in the workbook. */
export interface XlsxHyperlink {
  /** The cell or range as written. */
  ref: string;
  /** Target of the relationship the link names (`r:id`), when it has one and the package has it. */
  target?: string;
  /** Location inside the workbook (`Sheet2!A1`, a defined name). */
  location?: string;
  display?: string;
  tooltip?: string;
}

export interface XlsxSheetDetails {
  /** The part the sheet was read from. */
  part: string;
  state: XlsxSheetState;
  properties: XlsxSheetProperties;
  /** `dimension` as written (`A1:D20`), when present. */
  dimension?: string;
  views: XlsxSheetView[];
  format: XlsxSheetFormat;
  columns: XlsxColumnInfo[];
  rows: XlsxRowInfo[];
  hyperlinks: XlsxHyperlink[];
  /** The raw XML of the sheet's `extLst` (every extension, as written), or absent. */
  extLst?: string;
  /** False when the part was not well-formed XML: what precedes the damage was read. */
  wellFormed: boolean;
}

/** How a cell's formula was written: `shared` and `array` formulas are expanded (each cell of a shared group has its own formula text). */
export interface XlsxFormulaInfo {
  type: 'shared' | 'array' | 'dataTable';
  /** The range the formula covers (`ref`), on the cell that holds it (master). */
  ref?: string;
  /** Shared group id. */
  si?: number;
  /** The cell carries dynamic-array metadata (`cm`): an array formula that spills rather than a legacy (CSE) one. */
  dynamic?: true;
}

// ---------------------------------------------------------------------------
// Opaque content (S15): the parts and elements of a workbook the editor neither edits nor draws (drawings with charts, shapes and text
// boxes, pivot caches, tables, slicers, sparklines, external links, custom XML, printer settings, form controls, page setup...). A part is
// kept byte for byte in the opaque part store (`@b32nio/spindle-shared/opaque`, content-addressed); what the model holds is the
// graph of part names, content types and relationships, and the sheet and workbook elements as written, so the export puts all of it back.
// Relationship ids are kept as the file had them (nothing inside a kept part or element is rewritten); only part names can change, when
// they would meet a part the writer makes.
// ---------------------------------------------------------------------------

/** A relationship of a kept part or element, with the id the file used (the export keeps it). */
export interface XlsxOpaqueRel {
  id: string;
  /** The type URI as written. */
  type: string;
  /** Internal: the name of a part in `XlsxOpaqueWorkbook.parts`. External: the target as written (kept, never fetched). */
  target: string;
  external?: true;
}

/** A kept part: its name in the source package (no leading slash), the hash of its bytes in the store, its content type, and its own relationships. */
export interface XlsxOpaquePart {
  name: string;
  hash: string;
  contentType: string;
  rels?: XlsxOpaqueRel[];
}

/** An element of `worksheet` or `workbook` kept as written (a standalone XML text: the namespaces it needs are declared on it), with the relationships it names. */
export interface XlsxOpaqueFragment {
  /** The local name of the element (`pageSetup`, `drawing`, `extLst`...); for `mc:AlternateContent`, the name of the element it wraps (`controls`, `oleObjects`). */
  element: string;
  xml: string;
  rels?: XlsxOpaqueRel[];
}

/** One manual page break (`brk`): `id` is the 0-based row (or column) the break is above (left of), as the file has it. */
export interface XlsxOpaqueBreak {
  id: number;
  min?: number;
  max?: number;
  man?: true;
  pt?: true;
}

/** One `ignoredError`: the ranges (0-based, inclusive) and the checks switched off for them (the names of the file's attributes). */
export interface XlsxOpaqueIgnoredError {
  ranges: XlsxOpaqueRange[];
  flags: string[];
}

/** A 0-based inclusive range (the shape of `SpreadsheetMergedRange`). */
export interface XlsxOpaqueRange {
  startRow: number;
  startCol: number;
  endRow: number;
  endCol: number;
}

/** One corner of a drawing anchor (`xdr:from`, `xdr:to`): the 0-based cell, and the offsets into it in EMU (914,400 to the inch, 9,525 to a pixel). */
export interface XlsxObjectCorner {
  col: number;
  row: number;
  colOff: number;
  rowOff: number;
}

/** Where the text of a drawing part holds an anchor corner (`from` or `to`): the characters from `start` to `end` are the whole element, `tag` is its name as written (`xdr:from`). */
export interface XlsxObjectSpan {
  start: number;
  end: number;
  tag: string;
}

/** What the editor tells an object by (S16): the kind of the drawing element in the anchor. */
export type XlsxObjectKind = 'image' | 'chart' | 'shape' | 'textbox' | 'control' | 'other';

/**
 * One object of a kept drawing (S16): a picture, chart, shape, text box or control, with its anchor in cells and offsets as the file has it. The drawing part stays as it
 * came (byte for byte, kept by hash); what is here is read from it, so the editor can draw the object and move it with its cells, and the export puts the anchor
 * back where its cells are (`spans`: the places in the drawing text it is written at).
 */
export interface XlsxOpaqueObject {
  kind: XlsxObjectKind;
  anchor: 'oneCell' | 'twoCell' | 'absolute';
  from?: XlsxObjectCorner;
  to?: XlsxObjectCorner;
  /** `xdr:twoCellAnchor@editAs`, as the file has it when it is one of the three values. */
  editAs?: 'twoCell' | 'oneCell' | 'absolute';
  /** An absolute anchor's position (EMU from the top left of the sheet). */
  pos?: { x: number; y: number };
  /** The extent in EMU: an absolute or one-cell anchor's `xdr:ext`, or what the content's own transform says for a two-cell one (absent when the file has none or it is not positive). */
  size?: { cx: number; cy: number };
  /** `cNvPr@name` and the alternative text (`descr`, else `title`), cut at 2,000 characters. */
  name?: string;
  alt?: string;
  /** `cNvPr@hidden`: the file hides the object (Excel's selection pane), so it is not drawn. */
  hidden?: true;
  /** The drawing part the object is in. */
  drawing: string;
  /** The parts the object shows or names (the picture's image, the chart), by name, as the relationships of the drawing resolve them. */
  parts: string[];
  /** A picture: its format by signature, the pixels the header gives, and whether it is drawn (not when the format is one a browser cannot draw, or a limit cut it: `why` says which). */
  image?: { format: string; width?: number; height?: number; shown: boolean; why?: 'format' | 'size' | 'count' | 'bytes' | 'missing' | 'unsafe' };
  /** A picture's crop (`a:srcRect`), each edge as a fraction of the image (0 to 1). */
  crop?: { l: number; t: number; r: number; b: number };
  /** The places in the drawing text of the anchor's corners, and of the anchor element itself (`anchor`: its start tag to its end tag, which holds the corners and nothing of another object). */
  spans: { from?: XlsxObjectSpan; to?: XlsxObjectSpan; anchor?: XlsxObjectSpan };
}

/** What one sheet keeps: its elements as written, and the two kinds whose anchors the editor moves when rows and columns are inserted or deleted. */
export interface XlsxOpaqueSheet {
  /**
   * The `sheetId` the file gave the sheet, when it is not the sheet's place (1 to n) and the workbook keeps content that names sheets by it (a slicer cache's
   * `tabId`, a custom workbook view's `activeSheetId`); the writer gives the sheet the same one. Absent: the place.
   */
  sheetId?: number;
  fragments: XlsxOpaqueFragment[];
  /** Relationships of the sheet part that no element names but that are kept (a pivot table is only a relationship). */
  rels?: XlsxOpaqueRel[];
  rowBreaks?: XlsxOpaqueBreak[];
  colBreaks?: XlsxOpaqueBreak[];
  ignoredErrors?: XlsxOpaqueIgnoredError[];
  /** The objects of the sheet's drawing that the editor draws and moves (S16); the drawing itself is a fragment and its parts are kept as for any element. */
  objects?: XlsxOpaqueObject[];
  /** How many anchors of the drawing are not in `objects` (over a limit, not valid, wrapped in markup compatibility, or in text the editor cannot place): they stay where the file put them. */
  objectsRest?: number;
}

/** What the workbook keeps: the graph of kept parts, elements of `workbook.xml` as written, and relationships of the workbook part that no element names (custom XML). */
export interface XlsxOpaqueWorkbook {
  parts: XlsxOpaquePart[];
  fragments: XlsxOpaqueFragment[];
  rels: XlsxOpaqueRel[];
}

/**
 * Why a part or element was not kept, other than a size or count limit (those are counted as `xlsx.package.sizeLimit` import losses):
 * `never-kept`: executable content (macros, ActiveX controls) or something that depends on a part that is never kept (data connections);
 * `invalid`: a target outside the package or missing, an address with an unsafe scheme, a part that is not well-formed XML, a part two elements claim;
 * `conflict`: it cannot be kept next to something the editor writes itself (the form controls and the notes of one sheet share a drawing);
 * `orphan`: a part of the kinds that are kept that no relationship of the workbook, a kept sheet or a kept part names.
 */
export type XlsxOpaqueDropReason = 'never-kept' | 'invalid' | 'conflict' | 'orphan';

/** Kept content the import left out (reported as `xlsx.package.invalidParts`): what it was, where, why. */
export interface XlsxOpaqueDropped {
  /** `drawing`, `pivot cache`, `table`, `form controls`... */
  what: string;
  /** The sheet (quoted shortened) or part it was found in. */
  where: string;
  reason: XlsxOpaqueDropReason;
  /** One sentence for the warning: what exactly was wrong. */
  detail: string;
  /** How many this stands for (absent: one); more than one only in the entry that counts what past 200 reports was left out. */
  count?: number;
}

/** The opaque content of a workbook as the reader finds it (`SpreadsheetImportResult.opaque`) and the writer takes it (`SpreadsheetExportInput.opaque`). */
export interface XlsxOpaqueContent {
  workbook: XlsxOpaqueWorkbook;
}
