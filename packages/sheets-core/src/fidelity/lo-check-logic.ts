import path from 'node:path';

// ---------------------------------------------------------------------------
// The logic of `lo-check.mts` (the local LibreOffice second opinion on what the XLSX package writer writes): which files are checked, what the comparison of two
// LibreOffice CSV sets says, which differences are known, and the generated workbook of the D8 ledger. All of it is plain functions of their arguments, run and
// measured by jest (`lo-check-logic.test.ts`, beside this file); `lo-check.mts` is the glue that starts `soffice`, reads and writes files and
// prints, and has none of it.
// ---------------------------------------------------------------------------

/** The nine files of the D8 ledger that are fixtures re-exported (the tenth is generated: `bigWorkbook`): the fixture each one is made from. */
export const D8 = ['styles-theme', 'number-formats', 'formulas-modern', 'comments', 'filters-sort', 'links', 'layout', 'sheet-properties', 'names-scopes'];

/**
 * Fixtures re-exported for the ledger that came after its ten files (numbered from 11): a filter by the Excel 2010 icon sets in the x14 form of [MS-XLSX]
 * (hand-authored, not saved by Excel), and the kept content of S15 (12 to 21: charts, pictures, a pivot table and slicer, sparklines, a table, page setup,
 * protection, an external link, Excel 2010 conditional formats, and the extras: form controls, an embedded object, custom XML...), all hand-authored.
 */
export const D8_AFTER = ['filters-icons-x14', 'charts', 'images', 'pivots-slicers', 'sparklines', 'tables', 'print-setup', 'protection', 'references', 'cf-x14', 'opaque-extras'];

/** The workbook surface an edit of the D8 files needs (a `WorkbookImpl` of sheets-core has it). */
export interface EditableWorkbook {
  getSheetIdByName(name: string): string | undefined;
  setSortOrder(sortOrder: Array<{ column: number; direction: 'asc' | 'desc' }>, sheetId?: string): void;
  sortSheet(sheetId?: string): void;
  getSheet(sheetId?: string): {
    insertRows(at: number, count: number): void;
    insertCols(at: number, count: number): void;
    deleteRows(at: number, count: number): void;
    deleteCols(at: number, count: number): void;
    setRowHeight(row: number, height: number): void;
    setColWidth(col: number, width: number): void;
    setCellValue(row: number, col: number, value: unknown): void;
    setAutoFilter(range: { startRow: number; startCol: number; endRow: number; endCol: number } | undefined): void;
    setFilter(column: number, filter: { column: number; type: 'text'; criteria: { type: 'equals'; value: string } }): void;
  };
}

/**
 * Files of the D8 ledger after the ones above that are a fixture opened, edited and written again (numbered from 22): rows and columns inserted or deleted before
 * the export, so the owner can check in Excel that what the editor keeps and moves (sparklines, a table, a pivot table and its source, chart series) opens without
 * a repair prompt and where it should be, and what stays where the file had it (a deleted corner) and what is left out (a sparkline whose cell was deleted) shows as told.
 * Nothing here is what Excel does: they are what the editor writes.
 */
export const D8_EDITED: ReadonlyArray<{ name: string; fixture: string; what: string; edit(wb: EditableWorkbook): void }> = [
  { name: 'sparklines-shifted', fixture: 'sparklines', what: 'two rows inserted above the sparklines and one column before them', edit: (wb) => { const s = wb.getSheet(); s.insertRows(0, 2); s.insertCols(0, 1); } },
  { name: 'tables-shifted', fixture: 'tables', what: 'three rows inserted above the table and two columns before it', edit: (wb) => { const s = wb.getSheet(); s.insertRows(0, 3); s.insertCols(0, 2); } },
  { name: 'pivots-shifted', fixture: 'pivots-slicers', what: 'two rows inserted above the pivot table, three rows and a column above and before its source data', edit: (wb) => { wb.getSheet(wb.getSheetIdByName('Pivot')).insertRows(0, 2); const d = wb.getSheet(wb.getSheetIdByName('Data')); d.insertRows(0, 3); d.insertCols(0, 1); } },
  { name: 'charts-shifted', fixture: 'charts', what: 'two rows inserted above the data of the charts and a column before it (the charts themselves move with their cells: S16)', edit: (wb) => { const s = wb.getSheet(); s.insertRows(0, 2); s.insertCols(0, 1); } },
  { name: 'sparklines-deleted', fixture: 'sparklines', what: 'row 3 deleted (its sparklines go with their cells) and column B deleted (the first column of the data of the others: their data shrinks to the columns that stay, as a range does, not Excel-verified; the sparklines that went with row 3 are told)', edit: (wb) => { const s = wb.getSheet(); s.deleteRows(2, 1); s.deleteCols(1, 1); } },
  // (S16: pictures, a chart, a shape and a text box over the grid, as the editor writes them: with no edit, with two rows and a column inserted above and before them, and with the rows of two-cell objects deleted)
  { name: 'grid-objects', fixture: 'grid-objects', what: 'the objects of the grid written again with no edit: four pictures (PNG, cropped JPEG, a PNG whose svgBlip extension is an SVG that holds a script, a GIF), an EMF, a chart, a shape and a text box', edit: () => undefined },
  { name: 'objects-shifted', fixture: 'grid-objects', what: 'two rows inserted above the objects and a column before them: every object that has cells is two rows down and one column right (the absolute GIF does not move), the chart series follow the data', edit: (wb) => { const s = wb.getSheet(); s.insertRows(0, 2); s.insertCols(0, 1); } },
  { name: 'objects-deleted', fixture: 'grid-objects', what: 'rows 9 to 12 deleted, the rows the two-cell objects cover: the cropped picture (oneCell) and the one-cell pictures on them are at the row that took the place of the deleted ones, at their size, and the metafile placeholder (twoCell) stays where the file had it; the export tells each (xlsx.package.keptAnchor); what Excel does with an object whose rows are deleted is not verified; the others move up four rows', edit: (wb) => { wb.getSheet().deleteRows(8, 4); } },
  { name: 'objects-partly-deleted', fixture: 'grid-objects', what: 'rows 11 and 12 deleted, the last two rows the two-cell metafile placeholder (I9:K12, no editAs: it moves and sizes with cells) covers: its bottom corner moves to the start of the row above them (offset 0), so it ends one row higher, the shape the editor gives it and Excel may give another (not Excel-verified); nothing is told, the object stays attached; the cropped picture (oneCell) keeps its size', edit: (wb) => { wb.getSheet().deleteRows(10, 2); } },
  // (S16 review 2: what a two-cell anchor does when cells are inserted inside it depends on its editAs, ECMA-376 ST_EditAs)
  { name: 'objects-keep-size', fixture: 'grid-objects', what: 'two rows inserted before row 10, inside the rows of the cropped picture (D9:F12, editAs oneCell: moves with cells, does not resize) and of the metafile placeholder (I9:K12, no editAs: moves and sizes with cells): the picture keeps its three rows, the placeholder grows to five; the editor\'s reading of editAs, not Excel-verified', edit: (wb) => { wb.getSheet().insertRows(9, 2); } },
  { name: 'objects-absolute', fixture: 'grid-objects', what: 'two rows inserted before row 15, inside the rows of the callout shape (H14:J17, editAs absolute: does not move or resize), of the chart (B14:G26, grows) and above the text box (H19:K22, moves down): the callout stays at the cells the file gave it (the rows are all 20 px, so the same distance from the top is the same cells); the editor\'s reading of editAs absolute, not Excel-verified', edit: (wb) => { wb.getSheet().insertRows(14, 2); } },
  // (S16, ST_EditAs and the sizes of rows and columns: a covered row or column resized does not resize a oneCell object, and an absolute one does not move with the sizes of what is above or before it)
  { name: 'objects-row-taller', fixture: 'grid-objects', what: 'row 10 made 60 px tall (it was 20), inside the rows of the cropped picture (D9:F12, editAs oneCell: keeps its 60 px, so it ends 40 px into row 10 and the file says D9:F10) and the metafile placeholder (I9:K12, twoCell: stays at I9:K12, taller), and above the callout shape (H14:J17, editAs absolute: it does not move, so its cells are two rows up, H12:J15); the editor\'s reading of editAs, not Excel-verified', edit: (wb) => { wb.getSheet().setRowHeight(9, 60); } },
  { name: 'objects-col-wider', fixture: 'grid-objects', what: 'column E made 200 px wide (it was 100), inside the columns of the cropped picture (D9:F12, editAs oneCell: keeps its width, so it ends in column E) and the chart (B14:G26, twoCell: stays at B14:G26, wider), and before the callout shape (H14:J17, editAs absolute: it does not move, so its cells are one column left, G14:I17); the editor\'s reading of editAs, not Excel-verified', edit: (wb) => { wb.getSheet().setColWidth(4, 200); } },
  // (S16, the rows an autofilter hides count for nothing in a distance, as on the grid and in the file: one file for each editAs, with the filter on column A showing only "show")
  { name: 'objects-filter-twocell', fixture: 'grid-objects', what: 'a filter hides rows 2 to 12 (the file writes them hidden), the rows above and inside the twoCell objects: the metafile placeholder (I9:K12) and the chart (B14:G26) are at the same cells as in the fixture, the placeholder with its rows hidden (so, as high as the rows that show of them); the editor\'s reading of twoCell, not Excel-verified', edit: (wb) => filterRows(wb, [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11], 0) },
  { name: 'objects-filter-onecell', fixture: 'grid-objects', what: 'a filter on rows 8 to 24 hides rows 10 and 11, inside the rows of the cropped picture (D9:F12, editAs oneCell: it keeps its height over the rows that show, so it ends two rows lower, at the top of row 14, and the file says so); the editor\'s reading of oneCell, not Excel-verified', edit: (wb) => filterRows(wb, [9, 10], 7) },
  { name: 'objects-filter-absolute', fixture: 'grid-objects', what: 'a filter hides rows 2 to 10, above the callout shape (H14:J17, editAs absolute: it does not move on the screen, so it is nine rows lower in the cells, H23:J26, and the file says so: not nine rows higher on the screen after a save and an open); the editor\'s reading of absolute, not Excel-verified', edit: (wb) => filterRows(wb, [1, 2, 3, 4, 5, 6, 7, 8, 9], 0) },
  // (S16, ruling 20:05: an object that keeps its size, all of whose rows were deleted, is at the first row after them and follows what is inserted there)
  { name: 'objects-onecell-deleted', fixture: 'grid-objects', what: 'rows 9 to 12 deleted, the rows the cropped picture (D9:F12, editAs oneCell) and the metafile placeholder (I9:K12, twoCell) cover, then two rows inserted above: the picture is at the row that took the place of the deleted ones, three rows tall as before (D9:F11), then two rows lower (D11:F13), told as moved (xlsx.package.keptAnchor); the placeholder stays where the file had it, told; the editor\'s reading, not Excel-verified', edit: (wb) => { const s = wb.getSheet(); s.deleteRows(8, 4); s.insertRows(0, 2); } },
  // (S16 review 8: an SVG over the paint budget and the objects a file hides, written again with no edit; the editor shows the heavy one as a placeholder and tells it, xlsx.images.svgOverBudget and xlsx.objects.hidden)
  { name: 'svg-budget', fixture: 'grid-svg-budget', what: 'written again with no edit: a plain SVG logo, a part of 1,500 shapes at 1200 x 800 px (the editor shows a placeholder and tells it, xlsx.images.svgOverBudget) and at 100 x 100 px (over too: a paint is charged as a quarter of a megapixel at least), and a picture, a chart and a shape that the file hides (hidden="1" on their properties, kept as written, told on export as xlsx.objects.hidden); the drawing is saved unchanged: the editor\'s reading, not Excel-verified', edit: () => undefined },
  // (X11c: charts with cached values, drawn read only by the editor from the cache; the chart parts are written back byte for byte)
  { name: 'charts-cached', fixture: 'grid-charts', what: 'written again with no edit: a column, a bar, a line and a pie chart with cached values (the editor draws them read only from the cache), a column chart whose cells were changed after it was saved (the cells say 120, the cache 12: the editor shows the cache), a column chart whose title and labels are not ASCII, a scatter chart, a stacked column chart and a chart with no cache (placeholders in the editor), and a column chart of 400 points (over the paint budget, xlsx.charts.overBudget); the nine chart parts and the drawing are saved byte for byte; the editor\'s reading of the cache, not Excel-verified', edit: () => undefined },
  // (S17: conditional formats, as the editor writes them: with no edit, shifted by inserted rows and columns, shrunk and wholly deleted by deleted rows, and moved by a sort; and the file of what it keeps as written and the awkward one)
  { name: 'cf-rules', fixture: 'cf-rules', what: 'cf-rules.xlsx written again with no edit: nine sheets of rules, one for each theme (cell values, formulas, ranking, text, dates, colour scales, data bars with one Excel 2010 pair, 17 icon sets and their options, formats and priorities); the editor\'s writing of dxfs, priorities and the x14 link, UNVERIFIED in Excel: whether it opens without a repair prompt, shows each format, draws each icon set and keeps the data bar with its Excel 2010 form', edit: () => undefined },
  { name: 'cf-shifted', fixture: 'cf-rules', what: 'two rows inserted above and a column before the cells of every sheet of cf-rules: every range of every rule is two rows down and a column right (A2:A13 is B4:B15), a relative formula follows its cell (B2 > A2 is C4 > B4), an absolute one does not move with the rule, a reference to another sheet and a name keep their targets; the editor\'s reading, UNVERIFIED in Excel', edit: (wb) => eachSheet(wb, CF_RULES_SHEETS, (s) => { s.insertRows(0, 2); s.insertCols(0, 1); }) },
  { name: 'cf-rows-shrunk', fixture: 'cf-rules', what: 'rows 4 and 5 deleted on every sheet of cf-rules but Lookup: each range loses the two rows it covered (A2:A13 is A2:A11); an absolute reference to a range that shrinks (AVERAGE($C$2:$C$13)) shrinks with it; the editor\'s reading, UNVERIFIED in Excel', edit: (wb) => eachSheet(wb, CF_RULES_SHEETS.filter((n) => n !== 'Lookup'), (s) => s.deleteRows(3, 2)) },
  { name: 'cf-rows-gone', fixture: 'cf-rules', what: 'rows 2 to 13 deleted on Cell values (every rule there has no cell left: the rules are not written) and rows 5 to 9 on Formats (F5:F9 and G8:G9 are wholly deleted, so the overlapping rule of F5:F9 is not written; F2:F13 and G2:G5 shrink); what Excel does with a rule whose range is deleted is UNVERIFIED, the editor writes none', edit: (wb) => { eachSheet(wb, ['Cell values'], (s) => s.deleteRows(1, 12)); eachSheet(wb, ['Formats'], (s) => s.deleteRows(4, 5)); } },
  { name: 'cf-sorted', fixture: 'cf-rules', what: 'the Formulas sheet and the Cell values sheet sorted by column A, descending (the data rows below the header): the cells move and the ranges of the rules, which are stable rectangles, stay on the same rows of the sheet (A2:A13 is A2:A13) and a relative formula stays with its place (each cell reads its own row; the references in it are the places they were written for); the editor\'s reading, UNVERIFIED in Excel', edit: (wb) => { for (const name of ['Cell values', 'Formulas']) { const id = wb.getSheetIdByName(name); wb.setSortOrder([{ column: 0, direction: 'desc' }], id); wb.sortSheet(id); } } },
  { name: 'cf-kept', fixture: 'cf-kept', what: 'cf-kept.xlsx written again with no edit: rules the editor keeps as written and does not apply (a colour scale of four stops, a formula it cannot calculate, a pivot block) beside a rule it applies and one with an extension it keeps; a rule of a type the file format does not define and an icon set whose thresholds are not the icons of its set are not written (xlsx.cf.unsupported on import); UNVERIFIED in Excel: whether the rules kept as written open without a repair prompt', edit: () => undefined },
  { name: 'cf-hostile', fixture: 'cf-hostile', what: 'cf-hostile.xlsx written again with no edit: two blocks of 1,000 overlapping ranges, 207 rules with a differential format each, a block of 500 cells, a formula nested 28 deep, the names __proto__ and constructor used in rules, and the range A1:XFD1048576; UNVERIFIED in Excel: whether it opens without a repair prompt and how long it takes', edit: () => undefined },
  // (S18: data validations, as the editor writes them: with no edit, shifted by inserted rows and a column, shrunk and wholly deleted by deleted rows, and the file of what it keeps as written and the awkward one)
  { name: 'dv-rules', fixture: 'dv-rules', what: 'dv-rules.xlsx written again with no edit: fifteen rules on the Rules sheet (a list typed in with a prompt and a stop alert, lists from a range, a name and another sheet, whole, decimal (warning), date (information), time, text length, two custom formulas, a list whose arrow the file hides (showDropDown="1"), a rule that is only a prompt, a rule over two ranges), a sheet of colours and a sheet whose prompts are disabled; xWindow and yWindow set; UNVERIFIED in Excel: whether it opens without a repair prompt, shows each dropdown (the hidden arrow, the typed list, the list from another sheet in the main form), the prompts and the three alert styles, and what it does with a value outside a rule', edit: () => undefined },
  { name: 'dv-shifted', fixture: 'dv-rules', what: 'two rows inserted above and a column before the cells of the Rules sheet of dv-rules: every range of every rule is two rows down and a column right (A2:A5 is B4:B7), a relative formula follows its cell (ISNUMBER(J2) is ISNUMBER(K4)), an absolute reference and a name do not move with the rule; the editor\'s reading, UNVERIFIED in Excel', edit: (wb) => eachSheet(wb, ['Rules'], (s) => { s.insertRows(0, 2); s.insertCols(0, 1); }) },
  { name: 'dv-rows-shrunk', fixture: 'dv-rules', what: 'rows 3 and 4 deleted on the Rules sheet of dv-rules: each range loses the two rows it covered (A2:A5 is A2:A3); the editor\'s reading, UNVERIFIED in Excel', edit: (wb) => eachSheet(wb, ['Rules'], (s) => s.deleteRows(2, 2)) },
  { name: 'dv-rows-gone', fixture: 'dv-rules', what: 'rows 2 to 5 deleted on the Rules sheet of dv-rules: every rule whose range is wholly in them has no cell left and is not written (A2:A5, B2:B5...), and the rule over O2:O3 O6:O7 keeps O6:O7 as O2:O3; what Excel does with a rule whose range is deleted is UNVERIFIED, the editor writes none and does not tell it (the cells are gone)', edit: (wb) => eachSheet(wb, ['Rules'], (s) => s.deleteRows(1, 4)) },
  { name: 'dv-kept', fixture: 'dv-kept', what: 'dv-kept.xlsx written again with no edit: a list typed in the editor enforces, a list and a custom rule whose formula calls a function the engine does not have (kept as written, told xlsx.dataValidation, not enforced) and a validation in the Excel 2010 form (x14, a list from another sheet) kept with the sheet\'s extension list (told xlsx.dv.crossSheet on import and on export); UNVERIFIED in Excel: whether it opens without a repair prompt and keeps the x14 validation', edit: () => undefined },
  { name: 'dv-hostile', fixture: 'dv-hostile', what: 'dv-hostile.xlsx written again with no edit: the rules the schema does not allow are not written, a title and a message over Excel\'s limits are written cut (32 and 255 characters), a formula over the editor\'s bound is not written, lists from the names __proto__ and constructor, one rule over 500 single cells, one over the whole sheet and 300 rules of one cell each; UNVERIFIED in Excel: whether it opens without a repair prompt and how long it takes', edit: () => undefined },
];

/** The sheets of cf-rules, in the order of the file (the edits of the D8 files for conditional formats run on each). */
const CF_RULES_SHEETS = ['Cell values', 'Formulas', 'Lookup', 'Ranking', 'Text', 'Dates', 'Scales', 'Bars', 'Icons', 'Formats'];

/** Run `edit` on each of the named sheets of a workbook (a name it has not got is skipped). */
function eachSheet(wb: EditableWorkbook, names: readonly string[], edit: (sheet: ReturnType<EditableWorkbook['getSheet']>) => void): void {
  for (const name of names) {
    const id = wb.getSheetIdByName(name);
    if (id !== undefined) edit(wb.getSheet(id));
  }
}

/**
 * A filter on column A that shows only "show", for the objects over the grid: the rows in `hidden` (0-based) have another value, the range of the filter begins at row `header` and ends at row 24, and
 * the rows of `hidden` are the ones it hides.
 */
function filterRows(wb: EditableWorkbook, hidden: readonly number[], header: number): void {
  const s = wb.getSheet();
  for (let r = Math.max(header, 6); r < 24; r++) s.setCellValue(r, 0, hidden.includes(r) ? 'hide' : 'show');
  // (the rows from the header to the first row that is data of the sample are the sample's own, North to Centre: they are hidden too when the range begins at the top)
  s.setAutoFilter({ startRow: header, startCol: 0, endRow: 23, endCol: 2 });
  s.setFilter(0, { column: 0, type: 'text', criteria: { type: 'equals', value: 'show' } });
}

/** The name of the file a `D8_EDITED` entry is written as (`22-sparklines-shifted.xlsx`). */
export const editedArtifactName = (index: number): string => `${index + 22}-${D8_EDITED[index].name}.xlsx`;

/**
 * Differences that are known and not the writer's: the fixture, and why LibreOffice shows something else for the re-export. A difference of a
 * file that is not here fails the run, and an entry that no longer differs is reported (the table must stay true).
 */
export const EXPECTED: Readonly<Record<string, string>> = {
  'cell-types': 'an error value in a plain cell is held by the editor as text and written as text (a t="e" #REF! is shown by LibreOffice as #NAME?, the text as #REF!)',
  'formula-too-long': 'LibreOffice does not compile a formula over 8,192 characters either (the 8,193-character one shows as Err:513 in the file); the writer holds it as its value, which LibreOffice shows',
  'xlsxwriter-rich': 'the file spells SORT `_xlfn.SORT`, which LibreOffice does not know (#NAME?); the writer spells it `_xlfn._xlws.SORT`, so the re-export shows the sorted results',
};

export interface Options {
  /** Where the files are written; `undefined` for a directory made for the run. */
  out: string | undefined;
  /** The ids to check, or all. */
  only: string[] | undefined;
  /** Where to write the ten files of the D8 ledger, or not. */
  artifacts: string | undefined;
  /** Also write and open the edge re-exports (`EDGE_REEXPORTS`) and the generated file, in the artifacts directory. */
  edge: boolean;
}

/** The options of the command line: `--out <dir>`, `--only id,id`, `--artifacts <dir>` (an option with no value after it is not given), `--edge` (a flag). */
export function parseOptions(argv: readonly string[]): Options {
  const args = [...argv];
  const option = (name: string): string | undefined => {
    const i = args.indexOf(name);
    return i === -1 ? undefined : args.splice(i, 2)[1];
  };
  return { out: option('--out'), only: option('--only')?.split(','), artifacts: option('--artifacts'), edge: args.includes('--edge') };
}

/** The edge workbooks the importer reads (the others of the corpus are refused or generated at run time): read and written again by `lo-check.mts --edge`, to be opened by LibreOffice too. */
export const EDGE_REEXPORTS = ['edge-opaque-hostile', 'edge-bad-rels', 'edge-xml-entities', 'edge-invalid-xml', 'edge-duplicate-sheet-names', 'edge-index-out-of-range', 'edge-empty-workbook'];

/** The name of the written-again edge workbook `id` in the artifacts directory. */
export const edgeArtifactName = (id: string): string => `${id}.reexport.xlsx`;

export interface CheckedFile {
  id: string;
  file: string;
}

interface ManifestEntry {
  id: string;
  filename: string;
  generatedAtRuntime?: boolean;
  expectImportError?: boolean;
}

/** The files the run covers: the fixtures of the manifest that are files a person can open (not the run-time ones, the ones that must fail to import, the edge files), then the `.xlsx` of the e2e fixtures; `only` narrows them by id. */
export function chooseFiles(manifest: readonly ManifestEntry[], e2eNames: readonly string[], root: string, only: readonly string[] | undefined): CheckedFile[] {
  const files: CheckedFile[] = [];
  for (const f of manifest) {
    if (f.generatedAtRuntime || f.expectImportError || f.id.startsWith('edge-')) continue;
    files.push({ id: f.id, file: path.join(root, 'fixtures/xlsx', f.filename) });
  }
  for (const name of e2eNames.filter((n) => /\.xlsx$/i.test(n))) files.push({ id: `e2e:${name.replace(/\.xlsx$/i, '')}`, file: path.join(root, 'e2e/fixtures', name) });
  return files.filter((f) => only === undefined || only.includes(f.id));
}

/** The CSV of each sheet by sheet name, from the names LibreOffice gave the files of a conversion (`<base>-<sheet>.csv`); `read` gives a file's text. */
export function sheetsOf(base: string, names: readonly string[], read: (name: string) => string): Map<string, string> {
  const sheets = new Map<string, string>();
  for (const name of names) {
    if (name.startsWith(`${base}-`) && name.endsWith('.csv')) sheets.set(name.slice(base.length + 1, -4), read(name));
  }
  return sheets;
}

export interface Verdict {
  /** `ok  `, `ok* ` (a known difference) or `FAIL`. */
  verdict: 'ok  ' | 'ok* ' | 'FAIL';
  notes: string[];
}

/** The first line at which two CSVs differ, as the note says it. */
const differs = (name: string, before: string, after: string): string => {
  const a = before.split('\n');
  const b = after.split('\n');
  const at = a.findIndex((line, i) => line !== b[i]);
  return `sheet "${name}": line ${at + 1} differs: ${JSON.stringify(a[at])} -> ${JSON.stringify(b[at])}`;
};

/**
 * What LibreOffice showed for the original (`before`) and for the re-export (`after`): `undefined` when it refused the file. The run passes when it opens
 * the re-export and shows what it shows for the original (the same sheets, in the same order, with the same text in every cell), except for a fixture in
 * `EXPECTED`, which must differ (an entry that does not is a failure: the table must stay true).
 */
export function judge(id: string, before: ReadonlyMap<string, string> | undefined, after: ReadonlyMap<string, string> | undefined, expected: Readonly<Record<string, string>> = EXPECTED): Verdict {
  let verdict: Verdict['verdict'] = 'ok  ';
  const notes: string[] = [];
  if (after === undefined) {
    verdict = 'FAIL';
    notes.push('LibreOffice refused the re-export');
  } else if (before === undefined) {
    notes.push('LibreOffice refused the original: nothing to compare with');
  } else {
    const names = [...before.keys()];
    if (names.join('\u0000') !== [...after.keys()].join('\u0000')) {
      verdict = 'FAIL';
      notes.push(`sheets differ: ${names.join(', ')} -> ${[...after.keys()].join(', ')}`);
    }
    for (const [name, text] of before) {
      if (after.get(name) !== text) {
        verdict = 'FAIL';
        notes.push(differs(name, text, after.get(name) ?? ''));
      }
    }
  }
  const why = Object.prototype.hasOwnProperty.call(expected, id) ? expected[id] : undefined;
  if (verdict === 'FAIL' && why !== undefined) {
    verdict = 'ok* ';
    notes.push(`expected: ${why}`);
  } else if (verdict === 'ok  ' && why !== undefined) {
    verdict = 'FAIL';
    notes.push('listed as expected to differ, and it does not: remove it from EXPECTED');
  }
  return { verdict, notes };
}

/** The line the run prints for a file. */
export const fileLine = (v: Verdict, id: string, sheets: number, warnings: number): string => `${v.verdict} ${id}: ${sheets} sheet(s), ${warnings} export warning(s)${v.notes.length ? `; ${v.notes.join('; ')}` : ''}`;

/** The name the ledger gives a D8 file made from fixture `id` (`1-styles-theme.xlsx`), (`11-filters-icons-x14.xlsx` for those after the ten), or `undefined` for one that is not on it. */
export const artifactName = (id: string): string | undefined => (D8.includes(id) ? `${D8.indexOf(id) + 1}-${id}.xlsx` : D8_AFTER.includes(id) ? `${D8_AFTER.indexOf(id) + 11}-${id}.xlsx` : undefined);

/** The directory name of a file's output: the id with everything but word characters and `-` replaced. */
export const outputDirName = (id: string): string => id.replace(/[^\w-]/g, '_');

/** The last line of the run. */
export const summaryLine = (checked: number, failed: number, out: string): string => `${checked - failed} of ${checked} files shown as before; output in ${out}`;

/** The editor's workbook surface the generated file needs (a `WorkbookImpl` of sheets-core has it). */
export interface BigWorkbook {
  setCellValue(sheetId: undefined, row: number, col: number, value: number | string | boolean): void;
  setFormula(sheetId: undefined, row: number, col: number, formula: string): void;
  getSheet(sheetId: undefined): { setColFormat(col: number, format: { styleId?: string; formatId?: string }): void; setRowFormat(row: number, format: { styleId?: string; formatId?: string }): void };
  getStylePool(): { getOrCreate(style: { bold?: boolean; italic?: boolean; fontColor?: string }): string };
  getFormatPool(): { getOrCreate(format: { type: 'percentage'; decimalPlaces: number }): string };
}

/**
 * The tenth file of the D8 ledger: `rows` x 10 cells (20,000 rows in the ledger) with numbers, texts, formulas with their results and booleans, in four kinds of
 * column, and the formats of whole columns and of one row (a bold percentage format on column E and an italic one on column J, an italic red one on row 2): the
 * sheet file's `style` on `<col>` and `s` with `customFormat` on `<row>`, which the file format gives a column and a row differently.
 */
export function fillBigWorkbook(wb: BigWorkbook, rows: number): void {
  for (let r = 0; r < rows; r++) {
    for (let c = 0; c < 10; c++) {
      if (c % 4 === 0) wb.setCellValue(undefined, r, c, r * c);
      else if (c % 4 === 1) wb.setCellValue(undefined, r, c, `text ${r % 5000}`);
      else if (c % 4 === 2) wb.setFormula(undefined, r, c, `=A${r + 1}*2`);
      else wb.setCellValue(undefined, r, c, r % 2 === 0);
    }
  }
  const sheet = wb.getSheet(undefined);
  sheet.setColFormat(4, { styleId: wb.getStylePool().getOrCreate({ bold: true }), formatId: wb.getFormatPool().getOrCreate({ type: 'percentage', decimalPlaces: 1 }) });
  sheet.setColFormat(9, { styleId: wb.getStylePool().getOrCreate({ italic: true }) });
  sheet.setRowFormat(1, { styleId: wb.getStylePool().getOrCreate({ italic: true, fontColor: '#c00000' }) });
}
