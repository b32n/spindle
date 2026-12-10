// ---------------------------------------------------------------------------
// What is kept as written (S15), and what is never kept. The tables are the whole policy: the reader follows them and the tests walk them.
// ---------------------------------------------------------------------------

/**
 * The children of `worksheet` that are kept as written. The ones the editor models are not in it (`dimension`, `sheetViews`, `sheetFormatPr`, `cols`, `sheetData`, `mergeCells`,
 * `autoFilter`, `sortState`, `hyperlinks`, `conditionalFormatting` (S17: the rules it does not apply are kept inside its own model, as `raw`, and reported as `xlsx.conditionalFormatting`); `dataValidations` (S18: modelled, applied and written back; the Excel 2010 form in the sheet's `extLst` stays in the kept extension list)) and neither are
 * the ones kept in a structured form that moves with the rows and columns (`rowBreaks`, `colBreaks`, `ignoredErrors`). `sheetPr` keeps only its `pageSetUpPr`.
 * `legacyDrawing` is kept only when the sheet has no notes (the notes are the writer's own drawing: see `LEGACY_DRAWING_GROUP`).
 */
export const KEPT_SHEET_ELEMENTS: ReadonlySet<string> = new Set([
  'sheetCalcPr', 'sheetProtection', 'protectedRanges', 'scenarios', 'dataConsolidate', 'customSheetViews', 'phoneticPr', 'printOptions', 'pageMargins',
  'pageSetup', 'headerFooter', 'customProperties', 'cellWatches', 'smartTags', 'drawing', 'legacyDrawing', 'legacyDrawingHF', 'drawingHF', 'picture',
  'oleObjects', 'controls', 'webPublishItems', 'tableParts', 'extLst',
]);

/** The elements an `mc:AlternateContent` of the sheet may wrap and be kept for (Excel writes the newer form of form controls and OLE objects this way). */
export const WRAPPED_SHEET_ELEMENTS: ReadonlySet<string> = new Set(['controls', 'oleObjects']);

/**
 * The elements that hold the shapes of form controls and OLE objects in a legacy VML drawing, which is the drawing the notes of a sheet are written
 * in too. The editor writes the notes' drawing itself, so when a sheet has notes these are not kept (reported), and when it has none they are.
 */
export const LEGACY_DRAWING_GROUP: ReadonlySet<string> = new Set(['legacyDrawing', 'controls', 'oleObjects']);

/** The children of `workbook` that are kept as written. */
export const KEPT_WORKBOOK_ELEMENTS: ReadonlySet<string> = new Set(['workbookProtection', 'externalReferences', 'pivotCaches', 'oleSize', 'customWorkbookViews', 'extLst']);

/** Relationships of the workbook part that are kept although no element names them (custom XML), by lower-cased kind. */
export const BARE_WORKBOOK_KINDS: ReadonlySet<string> = new Set(['customxml']);

/** Relationships of a sheet part that are kept although no element names them (a pivot table is only a relationship), by lower-cased kind. */
export const BARE_SHEET_KINDS: ReadonlySet<string> = new Set(['pivottable']);

/** Why a part is never kept, and the loss id the file's own content of that kind is reported under (by the detector). */
export interface NeverKept {
  what: string;
}

const MACRO_KINDS = new Set(['vbaproject', 'vbaprojectsignature', 'vbaprojectsignatureagile', 'vbadata']);
const ACTIVEX_KINDS = new Set(['control', 'activexcontrolbinary']);
const DATA_KINDS = new Set(['connections', 'querytable', 'datamodel', 'powerpivotdata']);

/**
 * Whether what a relationship of kind `kind` points at (the part `target`, of content type `contentType`) is executable or depends on what is
 * never kept: macros and their signatures (SD11), ActiveX controls (components that run code, like macros), and data connections, query tables and
 * the data model (a refresh would run a query; a pivot table, table or chart that depends on one is not kept without it).
 */
export function neverKept(kind: string, target: string, contentType: string): NeverKept | undefined {
  const k = kind.toLowerCase();
  const name = target.toLowerCase();
  const type = contentType.toLowerCase();
  if (MACRO_KINDS.has(k) || /(?:^|\/)vba[^/]*\.(?:bin|xml)$/.test(name) || /vbaproject|macroenabled|vbadata/.test(type)) return { what: 'macro project' };
  if (ACTIVEX_KINDS.has(k) || name.startsWith('xl/activex/') || /activex/.test(type)) return { what: 'ActiveX control' };
  if (DATA_KINDS.has(k) || name === 'xl/connections.xml' || name.startsWith('xl/querytables/') || name.startsWith('xl/model/') || /connections\+xml|querytable\+xml/.test(type)) return { what: 'data connection' };
  return undefined;
}

/**
 * URI schemes an external relationship target may have and still be written back: the ones a link may use (the S10/SD12 rule: `http`, `https`, `mailto`, `tel`).
 * `file` and `ftp` are not among them: a kept part is handed on as it came, and a `file:` or `ftp:` address is what a reader downstream may open on its own
 * (a local path, a server of the file's choosing). The text of ECMA-376 on the targets of external relationships (an external link's path, a linked object) was not
 * available to quote, so there is no reason found to treat a workbook link differently: the same rule applies, and an element that names such an address is left out.
 * A target with no scheme is a path (a relative path, a drive, a UNC path) and is kept as written, never fetched.
 */
const SAFE_SCHEMES: ReadonlySet<string> = new Set(['http', 'https', 'mailto', 'tel']);

/** The longest external target kept (characters): a path or an address, never data. */
export const MAX_EXTERNAL_TARGET = 4096;

/** A URI scheme of two or more characters (a single letter is a drive). */
const SCHEME = /^([a-zA-Z][a-zA-Z0-9+.-]+):/;

// eslint-disable-next-line no-control-regex -- the point of the expression: control characters in an address
const CONTROL = /[\u0000-\u001f\u007f-\u009f\u2028\u2029]/;

/**
 * Whether an external relationship target (the text as written) is kept: no control or line-break character (a scheme can be hidden behind one),
 * at most `MAX_EXTERNAL_TARGET` characters, and either no scheme (a path) or one of `SAFE_SCHEMES`. Anything else (`javascript:`, `data:`, `vbscript:`,
 * `ms-excel:`, `file:`, `ftp:`, any other scheme; `\\` UNC paths are paths and are kept) is not written back, and the element that names it is left out (never fetched either way).
 */
export function safeExternalTarget(target: string): boolean {
  if (target.length > MAX_EXTERNAL_TARGET || CONTROL.test(target)) return false;
  const scheme = SCHEME.exec(target.trim());
  return scheme === null || SAFE_SCHEMES.has(scheme[1].toLowerCase());
}

/** The content types that are well-formed XML and are checked as such before a part is kept (VML is not: it holds HTML-like markup of its own). */
export function isXmlContent(contentType: string, name: string): boolean {
  if (/vmldrawing/i.test(contentType) || /\.vml$/i.test(name)) return false;
  return /(?:\+xml|\/xml)$/i.test(contentType) || /\.(?:xml|rels)$/i.test(name);
}

const OBJECT_TYPE = /ObjectType\s*=\s*["']([^"']*)["']/g;

/** Whether the text of a legacy VML drawing holds a shape that is not a note (a form control, an OLE object, a picture): `x:ClientData ObjectType="..."` names its kind, `Note` for a note. */
export function vmlHoldsControls(vml: string): boolean {
  for (const m of vml.matchAll(OBJECT_TYPE)) if (m[1] !== 'Note') return true;
  return false;
}

/** Excel's default page margins (inches), which the writer writes for every sheet: a sheet that has just these keeps nothing of its own. */
const DEFAULT_MARGINS: Readonly<Record<string, number>> = { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 };

/** Whether `pageMargins` attributes are exactly Excel's defaults (all six, as the file format requires them). */
export function isDefaultMargins(attrs: Readonly<Record<string, string>>): boolean {
  return Object.entries(DEFAULT_MARGINS).every(([name, value]) => attrs[name] !== undefined && Math.abs(Number(attrs[name]) - value) < 1e-9);
}

/** The folders whose parts are kept when a relationship names them: a part of one that nothing names is an orphan (it is told, not kept). VML is left out (the notes' own drawing is not kept as a part). */
const KEPT_AREAS = /^(?:xl\/(?:drawings|charts|media|tables|pivotTables|pivotCache|slicers|slicerCaches|timelines|timelineCaches|externalLinks|ctrlProps|embeddings|printerSettings)\/|customXml\/)/i;

/** Whether a package part is of a kind that is kept when named, and so is an orphan when nothing names it. */
export const isKeptArea = (name: string): boolean => KEPT_AREAS.test(name) && !/\.(?:vml|rels)$/i.test(name);
