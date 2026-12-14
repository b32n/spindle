import type { SpreadsheetExportInput, SpreadsheetMergedRange, SpreadsheetSheet } from '@b32nio/spindle-shared/export/xlsx';
import { calcPrAttributes } from './calc-properties';
import { columnLetters } from './read/cell-ref';
import { addComments, commentsOf, noteWarnings, PersonTable, personsXml, ShapeBlocks, type NoteReport } from './write-comments';
import { filterLinkWarnings, filtersAndLinks, type FilterLinkReport } from './write-filter-links';
import { appPropertiesXml, corePropertiesXml } from './write/doc-props';
import { PackageBuilder, REL_TYPE, TYPE } from './write/package';
import { fileSheetNames } from '@b32nio/spindle-shared';
import { emptySheetReport, writeSheet, type SheetReport, type WorksheetChild } from './write/sheet';
import { OpaqueWriter } from './write/opaque';
import { CfReport } from './write/conditional-format';
import { DvReport } from './write/data-validation';
import { SharedStrings } from './write/strings';
import { MAX_CELL_FORMATS, MAX_NUMBER_FORMATS, StyleTable } from './write/styles';
import { definedNamesXml, DYNAMIC_ARRAY_METADATA, filterDatabaseName, workbookXml, type WorkbookSheet } from './write/workbook';

// ---------------------------------------------------------------------------
// The XLSX package writer (S14): the whole package is made here, on `jszip`, and what goes into it is the model's own. It writes
// `[Content_Types].xml`, the relationships, `workbook.xml`, `styles.xml`, `sharedStrings.xml`, a part for each sheet (its children in the
// order of ECMA-376: `write/sheet.ts`), the notes and threaded comments with their persons, the dynamic-array metadata, and `docProps`.
//
// The same model gives the same bytes: the zip entries have one date and a fixed order, the ids are counted (sheets, relationships) or made from
// what they name (the GUIDs of threads and persons), and no part reads a clock (`metadata.created` and `modified` are the caller's).
// Everything the model holds is checked again (a peer or a hostile document can put anything there): what the file format cannot hold is left
// out or cut, counted, and told to `onWarning`, so the file keeps to the limits of the file format and the writer never throws for a model.
// ---------------------------------------------------------------------------

/** How many sheets a package holds (Excel has no fixed limit; a sheet part and its relationships each, so a bound keeps the package's own tables small). */
export const MAX_SHEETS = 65_000;

const isHidden = (sheet: SpreadsheetSheet | undefined): boolean => sheet?.visibility === 'hidden' || sheet?.visibility === 'veryHidden';

/** How many names changed are worded one by one (the others are counted in one last message). */
const MAX_NAME_WARNINGS = 20;

/** `$A$1:$C$9` for a range. */
const absoluteRef = (r: SpreadsheetMergedRange): string => `$${columnLetters(r.startCol)}$${r.startRow + 1}:$${columnLetters(r.endCol)}$${r.endRow + 1}`;

const thousands = (n: number): string => String(n).replace(/\B(?=(\d{3})+(?!\d))/g, ',');

/** The id the import reports a limit of the file under (a formula over `MAX_FORMULA_CHARS` is `xlsx.package.sizeLimit` when a file is opened), and the export's warning for the same formula starts with. */
export const SIZE_LIMIT_ID = 'xlsx.package.sizeLimit';

const sheetWarnings = (r: SheetReport): string[] => {
  const out: string[] = [];
  if (r.badCells > 0) out.push(`${r.badCells} cell(s) were left out of the file: not a position of the sheet (rows 1 to 1,048,576, columns A to XFD).`);
  if (r.cutTexts > 0) out.push(`${r.cutTexts} text(s) were cut at Excel's limit of 32,767 characters.`);
  if (r.badNumbers > 0) out.push(`${r.badNumbers} number(s) that are not finite were written as #NUM!.`);
  if (r.outOfRangeNumbers > 0) out.push(`${r.outOfRangeNumbers} number(s) outside Excel's range were changed: a magnitude under 2.2251E-308 is written as 0, one over 9.99999999999999E+307 as #NUM!.`);
  if (r.loneSurrogates > 0) out.push(`${r.loneSurrogates} text(s) had a lone surrogate half (half of a character, not valid text): it was left out.`);
  // a formula over the file's limit: each of the first few is named (id, sheet, cell) and the rest are counted, every line with the id the import reports the same limit under
  for (const f of r.longFormulas) out.push(`${SIZE_LIMIT_ID}: the formula of cell ${f.ref} on the sheet "${f.sheet.slice(0, 64)}" has ${thousands(f.length)} characters, over the 8,192 a file holds, and was written as its value only.`);
  if (r.formulasTooLong > r.longFormulas.length) out.push(`${SIZE_LIMIT_ID}: ${r.formulasTooLong - r.longFormulas.length} more formula(s) over 8,192 characters were written as their value only (the first ${r.longFormulas.length} are named above).`);
  if (r.formulasDropped > 0) out.push(`${r.formulasDropped} formula(s) were written as their value only: they have no text or a character the file format cannot hold.`);
  if (r.arraysDropped > 0) out.push(`${r.arraysDropped} array formula(s) were written as plain formulas: their range is not valid, does not start at the cell, or meets another.`);
  if (r.mergesDropped > 0) out.push(`${r.mergesDropped} merged range(s) were left out of the file: not a range of the sheet, one cell, or overlapping another.`);
  if (r.settingsDropped > 0) out.push(`${r.settingsDropped} size, frozen pane or colour setting(s) were left out of the file: outside what the file format holds.`);
  return out;
};

export async function exportXlsx(raw: SpreadsheetExportInput): Promise<Uint8Array> {
  // (an input that is not an object is an empty one: a workbook with one empty sheet)
  const input: Partial<SpreadsheetExportInput> = typeof raw === 'object' && raw !== null ? raw : {};
  const warn = typeof input.onWarning === 'function' ? input.onWarning : undefined;
  const given = Array.isArray(input.sheets) ? input.sheets.filter((s): s is SpreadsheetSheet => typeof s === 'object' && s !== null) : [];
  // a workbook has at least one sheet
  const sheets: SpreadsheetSheet[] = given.length > 0 ? given.slice(0, MAX_SHEETS) : [{ name: 'Sheet1', cells: new Map() }];
  if (given.length > MAX_SHEETS) warn?.(`${given.length - MAX_SHEETS} sheet(s) were left out of the file (at most ${MAX_SHEETS} are written).`);

  const named = fileSheetNames(sheets.map((s) => s.name));
  named.renamed.slice(0, MAX_NAME_WARNINGS).forEach(({ from, to }) => warn?.(`The sheet "${from.slice(0, 64)}" is named "${to}" in the file: a name has at most 31 characters, none of [ ] : * ? / \\, no apostrophe at either end, is not "History" and differs from every other name in upper and lower case.`));
  if (named.renamed.length > MAX_NAME_WARNINGS) warn?.(`${named.renamed.length - MAX_NAME_WARNINGS} more sheets were renamed in the file in the same way.`);

  // The sheet that was active in the editor is the one Excel opens on, and it is one that has a tab: a hidden one is not (the first visible one is).
  // A workbook with no visible sheet is one Excel refuses to show: the one it opens on is shown.
  let active = Math.min(Math.max(Number.isInteger(input.activeSheetIndex) ? (input.activeSheetIndex as number) : 0, 0), sheets.length - 1);
  const visible = sheets.map((s) => !isHidden(s));
  if (!visible[active]) {
    const first = visible.indexOf(true);
    if (first >= 0) active = first;
    else {
      visible[active] = true;
      warn?.(`The sheet "${named.names[active].slice(0, 64)}" is shown in the file: a workbook has at least one sheet that is not hidden.`);
    }
  }

  const pkg = new PackageBuilder();
  const styles = new StyleTable();
  const strings = new SharedStrings();
  const persons = new PersonTable();
  const blocks = new ShapeBlocks();
  const sheetReport = emptySheetReport();
  const cfReport = new CfReport();
  const dvReport = new DvReport();
  const filterReport: FilterLinkReport = { links: 0, filters: 0 };
  const noteReport: NoteReport = { written: 0, flattened: 0, invalid: 0, overLimit: 0 };
  const workbookRels = pkg.rels('xl/workbook.xml');
  // what is kept as written goes in first: its relationships have the ids the file gave them, so the writer's own ids go round them
  const opaque = new OpaqueWriter(pkg, input.opaque, input.opaqueParts, warn, { sheets: sheets.length, notes: sheets.flatMap((s, i) => (Array.isArray(s.threads) && s.threads.length > 0 ? [i + 1] : [])) });
  const kept = opaque.workbook(workbookRels, 'xl/workbook.xml');
  const listed: WorkbookSheet[] = [];
  const filters: string[] = [];
  let dynamicArrays = false;
  let cachedOnly = false;

  sheets.forEach((sheet, index) => {
    const number = index + 1;
    const part = `xl/worksheets/sheet${number}.xml`;
    const rels = pkg.rels(part);
    const children: Partial<Record<WorksheetChild, string>> = {};
    const found = commentsOf(sheet.threads, number, (author, authorId) => persons.idOf(author, authorId));
    const keptSheet = opaque.sheet(sheet, rels, part, found.notes.length > 0);
    Object.assign(children, keptSheet.children);
    const linked = filtersAndLinks(sheet, rels, filterReport, styles);
    Object.assign(children, linked);
    if (linked.autoFilter !== undefined) {
      const range = (sheet.autoFilter as { range: SpreadsheetMergedRange }).range;
      filters.push(filterDatabaseName(index, named.names[index], absoluteRef(range)));
    }
    const comments = addComments(pkg, rels, number, found, blocks, noteReport.written, noteReport);
    if (comments !== undefined) children.legacyDrawing = `<legacyDrawing r:id="${comments.legacyDrawing}"/>`;
    const written = writeSheet(sheet, { sheetName: named.names[index], styles, strings, report: sheetReport, selected: index === active, children, usesRelationships: rels.list.length > 0, pageSetUpPr: keptSheet.pageSetUpPr, cfReport, dvReport });
    dynamicArrays ||= written.dynamicArrays;
    cachedOnly ||= written.cachedOnly;
    pkg.add(part, written.bytes, TYPE.worksheet);
    const relId = workbookRels.add(`${REL_TYPE}/worksheet`, `worksheets/sheet${number}.xml`);
    listed.push({ name: named.names[index], relId, sheetId: index + 1, state: visible[index] ? undefined : (sheet.visibility as 'hidden' | 'veryHidden') });
  });

  opaque.finish();
  workbookRels.add(`${REL_TYPE}/styles`, 'styles.xml');
  workbookRels.add(`${REL_TYPE}/sharedStrings`, 'sharedStrings.xml');
  if (dynamicArrays) {
    pkg.add('xl/metadata.xml', DYNAMIC_ARRAY_METADATA, TYPE.metadata);
    workbookRels.add(`${REL_TYPE}/sheetMetadata`, 'metadata.xml');
  }
  if (persons.size > 0) {
    pkg.add('xl/persons/person.xml', personsXml(persons.list()), TYPE.person);
    workbookRels.add('http://schemas.microsoft.com/office/2017/10/relationships/person', 'persons/person.xml');
  }
  pkg.add('xl/styles.xml', styles.xml(), TYPE.styles);
  pkg.add('xl/sharedStrings.xml', strings.bytes(), TYPE.sharedStrings);

  // a formula the engine could not compute keeps the value the file had: the program that opens the export is asked to calculate (see `calcPrAttributes`)
  const calc = calcPrAttributes(input.calc, cachedOnly) ?? 'calcId="171027"';
  const names = definedNamesXml(input.definedNames, sheets.length, warn, filters);
  // the sheets keep the `sheetId` the file gave them where that is what kept content names them by (all of them or none: ids that repeat, or are not a number of the file format, are the places)
  const asked = sheets.map((s) => s.opaque?.sheetId);
  const wanted = asked.map((id, i) => (Number.isInteger(id) && (id as number) >= 1 && (id as number) <= MAX_SHEETS ? (id as number) : i + 1));
  if (new Set(wanted).size === wanted.length) listed.forEach((entry, i) => (entry.sheetId = wanted[i]));
  pkg.add('xl/workbook.xml', workbookXml({ sheets: listed, active, date1904: input.date1904 === true, names, calc, kept }), TYPE.workbook);

  pkg.add('docProps/core.xml', corePropertiesXml(input.metadata), TYPE.core);
  pkg.add('docProps/app.xml', appPropertiesXml(input.metadata, named.names), TYPE.app);
  const root = pkg.rels('');
  root.add(`${REL_TYPE}/officeDocument`, 'xl/workbook.xml');
  root.add('http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties', 'docProps/core.xml');
  root.add(`${REL_TYPE}/extended-properties`, 'docProps/app.xml');

  for (const message of sheetWarnings(sheetReport)) warn?.(message);
  for (const message of cfReport.messages()) warn?.(message);
  for (const message of dvReport.messages()) warn?.(message);
  for (const message of noteWarnings(noteReport)) warn?.(message);
  for (const message of filterLinkWarnings(filterReport)) warn?.(message);
  if (styles.lost.numberFormats > 0) warn?.(`${styles.lost.numberFormats} cell format(s) were written without their number format: a workbook holds at most ${MAX_NUMBER_FORMATS} custom number formats (or the code has a character the file format cannot hold, or is over 255 characters).`);
  if (styles.lost.cellFormats > 0) warn?.(`${styles.lost.cellFormats} cell format(s) were not written: a workbook holds at most ${MAX_CELL_FORMATS}; those cells have the default format.`);
  return pkg.toBytes();
}
