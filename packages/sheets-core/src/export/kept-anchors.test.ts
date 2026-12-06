import fs from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { validateXlsxPackage } from '../../../io/src/xlsx/validate-package';
import { KEPT_ANCHOR_ID } from '../kept-resolve';
import type { SheetImpl } from '../sheet';
import { WorkbookImpl } from '../workbook';
import { exportToXlsx, importFromXlsx } from './xlsx';

// Kept content whose text names cells follows the rows and columns that are inserted and deleted (S15, plan: "opaque fragments carry their sqref / anchor and are shifted
// on row/column insert and delete where the anchor is a plain range"). Excel's rules for a range, which are the model: a row or column inserted before a range moves it,
// inside it makes it bigger, after it leaves it; deleted before it moves it back, inside it makes it smaller, and a corner row or column that is deleted moves the corner onto the line that stays (the range shrinks, as in Excel; not Excel-verified).
// A range of which nothing stays is where the editor differs: it stays where the file had it, and the export tells it.

const FIXTURES = path.resolve(__dirname, '../../../../fixtures/xlsx');
const load = (name: string): Uint8Array => new Uint8Array(fs.readFileSync(path.join(FIXTURES, name)));

async function opened(name: string): Promise<WorkbookImpl> {
  const wb = new WorkbookImpl('wb', 'WB');
  await importFromXlsx(load(name), wb);
  return wb;
}

interface Saved {
  zip: JSZip;
  warnings: string[];
  text: (part: string) => Promise<string>;
}
async function save(wb: WorkbookImpl): Promise<Saved> {
  const warnings: string[] = [];
  const bytes = await exportToXlsx(wb, { onWarning: (m) => warnings.push(m) });
  expect(await validateXlsxPackage(bytes)).toEqual([]);
  const zip = await JSZip.loadAsync(bytes);
  return { zip, warnings, text: async (part) => (zip.file(part) as JSZip.JSZipObject).async('string') };
}
const kept = (warnings: string[]): string[] => warnings.filter((m) => m.startsWith(KEPT_ANCHOR_ID));
const sheetNamed = (wb: WorkbookImpl, name: string): SheetImpl => wb.getSheet(wb.getSheetIdByName(name) as string) as SheetImpl;
/** The `xm:sqref` and `xm:f` texts of a part, in order. */
const ranges = (xml: string): string[] => [...xml.matchAll(/<xm:(?:sqref|f)>([^<]*)<\/xm:(?:sqref|f)>/g)].map((m) => m[1]);

describe('sparklines (x14 extension of a sheet)', () => {
  it('move with the rows and columns: the cell of each sparkline, and its data on the same sheet', async () => {
    const wb = await opened('sparklines.xlsx');
    const sheet = sheetNamed(wb, 'Sparks');
    const before = ranges(await (await save(wb)).text('xl/worksheets/sheet1.xml'));
    expect(before).toEqual(['Sparks!B2:E2', 'F2', 'Sparks!B3:E3', 'F3', 'Sparks!B4:E4', 'F4', 'Sparks!B2:E2', 'G2', 'Sparks!B3:E3', 'G3', 'Sparks!B4:E4', 'G4']);
    sheet.insertRows(0, 2);
    sheet.insertCols(0, 1);
    const after = await save(wb);
    expect(ranges(await after.text('xl/worksheets/sheet1.xml'))).toEqual(['Sparks!C4:F4', 'G4', 'Sparks!C5:F5', 'G5', 'Sparks!C6:F6', 'G6', 'Sparks!C4:F4', 'H4', 'Sparks!C5:F5', 'H5', 'Sparks!C6:F6', 'H6']);
    // (nothing was lost: nothing is told)
    expect(kept(after.warnings)).toEqual([]);
    // a row inserted inside the data of a sparkline makes it bigger; one deleted takes it back
    sheet.insertCols(3, 1);
    expect(ranges(await (await save(wb)).text('xl/worksheets/sheet1.xml'))[0]).toBe('Sparks!C4:G4');
    sheet.deleteCols(3, 1);
    sheet.deleteRows(0, 1);
    expect(ranges(await (await save(wb)).text('xl/worksheets/sheet1.xml')).slice(0, 2)).toEqual(['Sparks!C3:F3', 'G3']);
  });

  it('go with their cell when its row is deleted (a sparkline lives in its cell), the group and the extension with the last of them, and the rest move; the export tells what went', async () => {
    const wb = await opened('sparklines.xlsx');
    const sheet = sheetNamed(wb, 'Sparks');
    sheet.deleteRows(2, 1); // row 3: its sparklines lose their data and their cell
    sheet.insertRows(0, 1);
    const out = await save(wb);
    const xml = await out.text('xl/worksheets/sheet1.xml');
    expect(ranges(xml)).toEqual(['Sparks!B3:E3', 'F3', 'Sparks!B4:E4', 'F4', 'Sparks!B3:E3', 'G3', 'Sparks!B4:E4', 'G4']);
    expect(kept(out.warnings)).toEqual([
      'xlsx.package.keptAnchor: sheet "Sparks", extensions (sparklines, slicers, conditional formats) F3: its row or column was deleted, so it is not written.',
      'xlsx.package.keptAnchor: sheet "Sparks", extensions (sparklines, slicers, conditional formats) G3: its row or column was deleted, so it is not written.',
    ]);
    // every row of the cells deleted: no sparkline is left, so no group, no extension (an empty one is not valid)
    sheet.deleteRows(0, 20);
    const none = await save(wb);
    const text = await none.text('xl/worksheets/sheet1.xml');
    expect(text).not.toMatch(/sparkline|extLst/);
    expect(kept(none.warnings)).toHaveLength(6);
  });

  it('shrink when a corner of their data is deleted but their cell is not (the corner is the line that takes its place), after earlier inserts too', async () => {
    const wb = await opened('sparklines.xlsx');
    const sheet = sheetNamed(wb, 'Sparks');
    sheet.deleteCols(1, 1); // column B: the first column of every sparkline's data
    const out = await save(wb);
    expect(ranges(await out.text('xl/worksheets/sheet1.xml'))).toEqual(['Sparks!B2:D2', 'E2', 'Sparks!B3:D3', 'E3', 'Sparks!B4:D4', 'E4', 'Sparks!B2:D2', 'F2', 'Sparks!B3:D3', 'F3', 'Sparks!B4:D4', 'F4']);
    expect(kept(out.warnings)).toEqual([]);
    // the last column of the data (the bottom/right corner): the range ends on the column before it
    sheet.deleteCols(3, 1);
    expect(ranges(await (await save(wb)).text('xl/worksheets/sheet1.xml')).slice(0, 2)).toEqual(['Sparks!B2:C2', 'D2']);
    // earlier inserts first: the range is where the data is, not where the file had it (the column goes through the corner, the rows moved it down)
    const again = await opened('sparklines.xlsx');
    const two = sheetNamed(again, 'Sparks');
    two.insertRows(0, 2);
    two.deleteCols(4, 1); // column E: the last column of the data
    expect(ranges(await (await save(again)).text('xl/worksheets/sheet1.xml')).slice(0, 2)).toEqual(['Sparks!B4:D4', 'E4']);
  });

  it('stay where the file had them, and are told, when all of their data is deleted but their cell is not', async () => {
    const wb = await opened('sparklines.xlsx');
    const sheet = sheetNamed(wb, 'Sparks');
    sheet.deleteCols(1, 4); // B:E, all the data columns of every sparkline
    const out = await save(wb);
    expect(ranges(await out.text('xl/worksheets/sheet1.xml'))).toEqual(['Sparks!B2:E2', 'B2', 'Sparks!B3:E3', 'B3', 'Sparks!B4:E4', 'B4', 'Sparks!B2:E2', 'C2', 'Sparks!B3:E3', 'C3', 'Sparks!B4:E4', 'C4']);
    expect(kept(out.warnings)).toHaveLength(6);
    expect(kept(out.warnings)[0]).toBe('xlsx.package.keptAnchor: sheet "Sparks", extensions (sparklines, slicers, conditional formats) Sparks!B2:E2: the rows or columns the range covered were all deleted, so it stays where the file had it.');
    // the indicator says the same lines
    expect(wb.getPreservedContent().sheets[0].told).toEqual(kept(out.warnings));
    expect(wb.getPreservedContent().sheets[0].keptInPlace).toBe(true);
  });
});

describe('x14 conditional formats and validations, protected ranges, custom views, scenarios, watched cells and consolidation', () => {
  it('x14 conditional formats move with the rows (the range of the extension, not the base rule, which the editor reads)', async () => {
    const wb = await opened('cf-x14.xlsx');
    const sheet = sheetNamed(wb, 'CFx14');
    expect(ranges(await (await save(wb)).text('xl/worksheets/sheet1.xml')).filter((r) => /^[A-Z]+\d+:/.test(r))).toEqual(['A2:A6', 'B2:B6']);
    sheet.insertRows(0, 3);
    sheet.deleteCols(0, 0);
    const out = await save(wb);
    expect(ranges(await out.text('xl/worksheets/sheet1.xml')).filter((r) => /^[A-Z]+\d+:/.test(r))).toEqual(['A5:A9', 'B5:B9']);
    expect(kept(out.warnings)).toEqual([]);
  });

  /** A workbook whose first sheet holds `tail` after its data, read back. */
  async function withKept(tail: string, rows = 12): Promise<WorkbookImpl> {
    const base = new WorkbookImpl('wb', 'WB');
    for (let r = 0; r < rows; r++) for (let c = 0; c < 6; c++) base.setCellValue(undefined, r, c, r * 10 + c);
    const zip = await JSZip.loadAsync(await exportToXlsx(base));
    zip.file('xl/worksheets/sheet1.xml', (await zip.file('xl/worksheets/sheet1.xml')!.async('string')).replace('</sheetData>', `</sheetData>${tail}`));
    const wb = new WorkbookImpl('wb', 'WB');
    await importFromXlsx(await zip.generateAsync({ type: 'uint8array' }), wb);
    return wb;
  }
  const tail = async (wb: WorkbookImpl): Promise<string> => (await (await save(wb)).text('xl/worksheets/sheet1.xml')).replace(/^[\s\S]*<\/sheetData>/, '').replace(/<\/worksheet>$/, '');

  it('protected ranges: a list of ranges moves range by range, a multi-range sqref keeps the ranges apart', async () => {
    const wb = await withKept('<protectedRanges><protectedRange sqref="A1:B2 D4 F:F 3:4" name="p"/><protectedRange sqref="C9" name="q"/></protectedRanges>');
    const sheet = wb.getSheet() as SheetImpl;
    sheet.insertRows(1, 2); // after the first row
    sheet.insertCols(2, 1);
    expect(await tail(wb)).toContain('<protectedRanges><protectedRange sqref="A1:B4 E6 G:G 5:6" name="p"/><protectedRange sqref="D11" name="q"/></protectedRanges>');
    sheet.deleteRows(0, 0);
    const out = await save(wb);
    expect(kept(out.warnings)).toEqual([]);
  });

  it('a corner row or column of a range that is deleted moves onto the line that stays (top and left: the line that takes its place; bottom and right: the one before), per range of a list; a range deleted whole stays where the file had it and is told', async () => {
    const wb = await withKept('<protectedRanges><protectedRange sqref="B3:D6 F2:F8" name="p"/></protectedRanges>');
    const sheet = wb.getSheet() as SheetImpl;
    const sqref = async (): Promise<string> => ((await tail(wb)).match(/sqref="([^"]*)"/) as RegExpMatchArray)[1];
    expect(await sqref()).toBe('B3:D6 F2:F8');
    sheet.insertRows(0, 2); // earlier inserts: the ranges are where their rows are now
    expect(await sqref()).toBe('B5:D8 F4:F10');
    sheet.deleteRows(4, 1); // the top row of the first range
    expect(await sqref()).toBe('B5:D7 F4:F9');
    sheet.deleteRows(6, 1); // its bottom row
    expect(await sqref()).toBe('B5:D6 F4:F8');
    sheet.deleteCols(1, 1); // its left column
    expect(await sqref()).toBe('B5:C6 E4:E8');
    sheet.deleteCols(2, 1); // its right column
    expect(await sqref()).toBe('B5:B6 D4:D8');
    sheet.deleteRows(5, 1); // the bottom row of the first range again: it is one row now
    expect(await sqref()).toBe('B5:B5 D4:D7');
    expect(kept((await save(wb)).warnings)).toEqual([]);
    sheet.deleteRows(4, 1); // the one row that is left of the first range (and a row inside the second)
    const out = await save(wb);
    expect(await sqref()).toBe('B3:D6 D4:D6');
    expect(kept(out.warnings)).toHaveLength(1);
    expect(kept(out.warnings)[0]).toContain('B3:D6');
  });

  it('a range whose top row is deleted with every row to the end of the sheet has no line to move onto, and stays where the file had it, told', async () => {
    const top = await withKept('<protectedRanges><protectedRange sqref="B3:D12" name="p"/></protectedRanges>', 12);
    const s = top.getSheet() as SheetImpl;
    s.deleteRows(2, s.rowCount - 2); // the top row and every row after it: nothing is left to take its place
    const out = await save(top);
    expect(((await tail(top)).match(/sqref="([^"]*)"/) as RegExpMatchArray)[1]).toBe('B3:D12');
    expect(kept(out.warnings)).toHaveLength(1);
  });

  it('custom views: the selection, the pane and the filter range of a view move', async () => {
    const wb = await opened('opaque-extras.xlsx');
    const sheet = wb.getSheet(wb.getSheetIdByName('Settings') ?? [...wb.sheets.keys()][2]) as SheetImpl;
    const before = await (await save(wb)).text('xl/worksheets/sheet3.xml');
    expect(before).toContain('<selection activeCell="B2" sqref="B2"/>');
    sheet.insertRows(0, 1);
    sheet.insertCols(0, 2);
    const after = await (await save(wb)).text('xl/worksheets/sheet3.xml');
    expect(after).toContain('<selection activeCell="D3" sqref="D3"/>');
    expect(after).toContain('<protectedRange sqref="C3:D4" name="Inputs"/>');
  });
});

describe('kept parts: tables, pivot tables and caches, charts', () => {
  it('a table moves with its rows and columns (its range and its filter), and the header check of the writer still finds its header', async () => {
    const wb = await opened('tables.xlsx');
    const sheet = wb.getSheet() as SheetImpl;
    sheet.insertRows(0, 3);
    sheet.insertCols(0, 2);
    const out = await save(wb);
    const table = await out.text('xl/tables/table1.xml');
    expect(table).toContain('ref="C4:G9"');
    expect(table).toContain('<autoFilter ref="C4:G8"/>');
    expect(kept(out.warnings)).toEqual([]);
    expect(out.warnings.filter((m) => m.startsWith('xlsx.tables'))).toEqual([]);
  });

  it('a table that would change size is kept as the file had it and told (Excel repairs a table whose columns do not fit its range); its header no longer matches, so the writer leaves it out and says so too', async () => {
    const wb = await opened('tables.xlsx');
    const sheet = wb.getSheet() as SheetImpl;
    sheet.insertCols(2, 1); // inside the table
    const out = await save(wb);
    expect(out.zip.file('xl/tables/table1.xml')).toBeNull();
    expect(out.warnings.filter((m) => m.startsWith('xlsx.tables'))).toHaveLength(1);
    expect(kept(out.warnings).length).toBeGreaterThan(0);
    expect(kept(out.warnings)[0]).toMatch(/^xlsx\.package\.keptAnchor: sheet "Tables", part xl\/tables\/table1\.xml, table A1:E6: it would change size/);
  });

  it('a pivot table follows its location, and the cache follows its source (the sheet and the range)', async () => {
    const wb = await opened('pivots-slicers.xlsx');
    sheetNamed(wb, 'Pivot').insertRows(0, 2);
    sheetNamed(wb, 'Data').insertRows(0, 3);
    sheetNamed(wb, 'Data').insertCols(0, 1);
    const out = await save(wb);
    expect(await out.text('xl/pivotTables/pivotTable1.xml')).toContain('<location ref="A5:B9"');
    expect(await out.text('xl/pivotCache/pivotCacheDefinition1.xml')).toContain('<worksheetSource ref="B4:E9" sheet="Data"/>');
    wb.renameSheet(wb.getSheetIdByName('Data') as string, 'Sales data');
    expect(await (await save(wb)).text('xl/pivotCache/pivotCacheDefinition1.xml')).toContain('<worksheetSource ref="B4:E9" sheet="Sales data"/>');
  });

  it('the series of a chart follow the rows and columns of their sheet, and its name', async () => {
    const wb = await opened('charts.xlsx');
    const sheet = wb.getSheet() as SheetImpl;
    const before = await (await save(wb)).text('xl/charts/chart1.xml');
    expect(before).toContain('<c:f>Charts!$A$2:$A$6</c:f>');
    sheet.insertRows(0, 2);
    sheet.insertCols(0, 1);
    const out = await save(wb);
    const after = await out.text('xl/charts/chart1.xml');
    expect(after).toContain('<c:f>Charts!$B$4:$B$8</c:f>');
    expect(after).toContain('<c:f>Charts!$C$4:$C$8</c:f>');
    wb.renameSheet(wb.getSheetIdByName('Charts') as string, "Q1 'sales'");
    expect(await (await save(wb)).text('xl/charts/chart1.xml')).toContain("<c:f>'Q1 ''sales'!$B$4:$B$8</c:f>");
    // the anchors of the drawing are S16's: they stay, and the export tells it
    expect(kept(out.warnings)).toEqual([expect.stringMatching(/drawing \(charts, shapes, images\): its anchors are inside the drawing and stay where the file had them/)]);
  });

  it('a kept part that nothing changed is written byte for byte (its hash is the file’s)', async () => {
    const wb = await opened('tables.xlsx');
    const before = await JSZip.loadAsync(load('tables.xlsx'));
    (wb.getSheet() as SheetImpl).setRowHeight(0, 30);
    const out = await save(wb);
    expect(await out.text('xl/tables/table1.xml')).toBe(await (before.file('xl/tables/table1.xml') as JSZip.JSZipObject).async('string'));
  });
});

describe('what is left out or stays when rows and columns go, told by the export and the indicator', () => {
  async function withKept(tail: string, rows = 12): Promise<WorkbookImpl> {
    const base = new WorkbookImpl('wb', 'WB');
    for (let r = 0; r < rows; r++) for (let c = 0; c < 6; c++) base.setCellValue(undefined, r, c, r * 10 + c);
    const zip = await JSZip.loadAsync(await exportToXlsx(base));
    zip.file('xl/worksheets/sheet1.xml', (await zip.file('xl/worksheets/sheet1.xml')!.async('string')).replace('</sheetData>', `</sheetData>${tail}`));
    const wb = new WorkbookImpl('wb', 'WB');
    await importFromXlsx(await zip.generateAsync({ type: 'uint8array' }), wb);
    return wb;
  }

  it('a page break whose row or column is deleted, and an ignored range of which nothing stays, are left out and told, with where they were; an ignored range with a corner deleted shrinks like every other range', async () => {
    const wb = await withKept('<rowBreaks count="1" manualBreakCount="1"><brk id="9" max="16383" man="1"/></rowBreaks><colBreaks count="1"><brk id="3" man="1"/></colBreaks><ignoredErrors><ignoredError sqref="A3:B6 D2" numberStoredAsText="1"/></ignoredErrors>');
    const sheet = wb.getSheet() as SheetImpl;
    sheet.deleteRows(9, 1);
    sheet.deleteCols(3, 1);
    sheet.deleteRows(2, 1); // the first row of the first range
    const out = await save(wb);
    // (A3:B6 lost its first row: it is A3:B5 now, and D2 lost its column: nothing of it stays)
    expect(await out.text('xl/worksheets/sheet1.xml')).toContain('<ignoredError sqref="A3:B5" numberStoredAsText="1"/>');
    expect(kept(out.warnings)).toEqual([
      'xlsx.package.keptAnchor: sheet "Sheet1", ignored errors D2: its row or column was deleted, so it is not written.',
      'xlsx.package.keptAnchor: sheet "Sheet1", page breaks row 10: its row or column was deleted, so it is not written.',
      'xlsx.package.keptAnchor: sheet "Sheet1", page breaks column D: its row or column was deleted, so it is not written.',
    ]);
    expect(wb.getPreservedContent().sheets[0].told).toEqual(kept(out.warnings));
  });

  it('scenarios, watched cells, consolidation references and x14 validations move; a list of ranges moves range by range', async () => {
    const wb = await withKept(
      '<scenarios current="0"><scenario name="s" count="1"><inputCells r="B2" val="1"/></scenario></scenarios><cellWatches><cellWatch r="C3"/></cellWatches>' +
        '<dataConsolidate function="sum"><dataRefs count="1"><dataRef ref="A1:B2" sheet="Sheet1"/></dataRefs></dataConsolidate>' +
        '<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:dataValidations count="1"><x14:dataValidation type="list"><x14:formula1><xm:f>Sheet1!$A$1:$A$3</xm:f></x14:formula1><xm:sqref>D4:D6 F1</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>'
    );
    (wb.getSheet() as SheetImpl).insertRows(0, 2);
    (wb.getSheet() as SheetImpl).insertCols(0, 1);
    const xml = await (await save(wb)).text('xl/worksheets/sheet1.xml');
    expect(xml).toContain('<inputCells r="C4" val="1"/>');
    expect(xml).toContain('<cellWatch r="D5"/>');
    expect(xml).toContain('<dataRef ref="B3:C4" sheet="Sheet1"/>');
    expect(xml).toContain('<xm:f>Sheet1!$B$3:$B$5</xm:f>');
    expect(xml).toContain('<xm:sqref>E6:E8 G3</xm:sqref>');
  });

  it('a name or a formula in a place of a range is kept as written and told once rows or columns are inserted, never before', async () => {
    const wb = await withKept('<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:dataValidations count="1"><x14:dataValidation type="list"><x14:formula1><xm:f>Rates</xm:f></x14:formula1><xm:sqref>D4</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>');
    expect(kept((await save(wb)).warnings)).toEqual([]);
    (wb.getSheet() as SheetImpl).insertRows(0, 1);
    const out = await save(wb);
    expect(kept(out.warnings)).toEqual(['xlsx.package.keptAnchor: sheet "Sheet1", extensions (sparklines, slicers, conditional formats) Rates: it is a name, a formula or a 3-D or structured reference, not one plain range, so it stays as the file had it and does not follow inserted or deleted rows or columns.']);
    expect(await out.text('xl/worksheets/sheet1.xml')).toContain('<xm:f>Rates</xm:f>');
    expect(await out.text('xl/worksheets/sheet1.xml')).toContain('<xm:sqref>D5</xm:sqref>');
  });

  it('tells at most 20 lines one by one and counts the rest', async () => {
    const ranges = Array.from({ length: 25 }, (_, i) => `<protectedRange sqref="A${i + 1}:B${i + 2}" name="r${i}"/>`).join('');
    const wb = await withKept(`<protectedRanges>${ranges}</protectedRanges>`, 40);
    (wb.getSheet() as SheetImpl).deleteRows(0, 27); // every range is deleted whole
    const out = await save(wb);
    expect(kept(out.warnings)).toHaveLength(21);
    expect(kept(out.warnings)[20]).toBe('xlsx.package.keptAnchor: 5 more ranges and anchors of kept content did not follow the rows and columns, in the same way.');
  });

  it('a sheet that is deleted takes its kept content with it; what names it from another sheet stays as written and is told', async () => {
    const wb = await opened('pivots-slicers.xlsx');
    wb.deleteSheet(wb.getSheetIdByName('Data') as string);
    // (the cache is the workbook's own: its lines are the workbook's, not a sheet's)
    const notes = wb.getPreservedContent().told;
    expect(notes).toHaveLength(2);
    expect(notes[0]).toMatch(/^xlsx\.package\.keptAnchor: part xl\/pivotCache\/pivotCacheDefinition1\.xml, pivot cache A1:D6: the sheet it names was deleted, so it stays as the file had it\.$/);
    expect(notes[1]).toMatch(/pivot cache Data: the sheet it names was deleted/);
    expect((await save(wb)).warnings.filter((m) => m.startsWith(KEPT_ANCHOR_ID))).toEqual(notes);
  });
});

describe('a sort, an undo and a redo', () => {
  it('a sort exchanges the ids of rows, and the ranges of kept content stay at their places: a table, a sparkline range, an x14 conditional format', async () => {
    const wb = await opened('tables.xlsx');
    const sheet = wb.getSheet() as SheetImpl;
    // the table's data rows 2 to 5 (above its totals row 6) are sorted by the first column, descending
    const id = sheet.id;
    wb.setSortOrder([{ column: 0, direction: 'desc' }], id);
    sheet.setSortRegion({ startRow: 1, startCol: 0, endRow: 4, endCol: 4 });
    const before = (await (await save(wb)).text('xl/tables/table1.xml')).match(/ref="[^"]*"/g);
    wb.sortSheet(id);
    expect((await (await save(wb)).text('xl/tables/table1.xml')).match(/ref="[^"]*"/g)).toEqual(before);
    expect(kept((await save(wb)).warnings)).toEqual([]);
  });

  it('a range inside the sorted rows stays where it was, with its corners on the rows that are there now', async () => {
    const wb = await opened('cf-x14.xlsx');
    const sheet = wb.getSheet() as SheetImpl;
    const sqrefs = async (): Promise<string[]> => ranges(await (await save(wb)).text('xl/worksheets/sheet1.xml')).filter((r) => /^[A-Z]+\d+:/.test(r));
    expect(await sqrefs()).toEqual(['A2:A6', 'B2:B6']);
    wb.setSortOrder([{ column: 0, direction: 'desc' }], sheet.id);
    wb.sortSheet(sheet.id);
    expect(await sqrefs()).toEqual(['A2:A6', 'B2:B6']);
    wb.setSortOrder([{ column: 0, direction: 'asc' }], sheet.id);
    wb.sortSheet(sheet.id);
    expect(await sqrefs()).toEqual(['A2:A6', 'B2:B6']);
    // and a range of another sheet that names this one (the pivot cache's source is on Data)
    const pv = await opened('pivots-slicers.xlsx');
    const data = pv.getSheet(pv.getSheetIdByName('Data') as string);
    pv.setSortOrder([{ column: 0, direction: 'desc' }], data.id);
    pv.sortSheet(data.id);
    expect(await (await save(pv)).text('xl/pivotCache/pivotCacheDefinition1.xml')).toContain('<worksheetSource ref="A1:D6" sheet="Data"/>');
  });

  it('an undo of an insert (a snapshot of the document) puts the ranges back and clears what was told; a redo does it again', async () => {
    const wb = await opened('sparklines.xlsx');
    const first = ranges(await (await save(wb)).text('xl/worksheets/sheet1.xml'));
    wb.recordHistory();
    (wb.getSheet() as SheetImpl).deleteCols(1, 4);
    const edited = await save(wb);
    expect(kept(edited.warnings)).toHaveLength(6);
    expect(wb.undo()).toBe(true);
    const back = await save(wb);
    expect(ranges(await back.text('xl/worksheets/sheet1.xml'))).toEqual(first);
    expect(kept(back.warnings)).toEqual([]);
    expect(wb.getPreservedContent().sheets[0].told).toEqual([]);
    expect(wb.redo()).toBe(true);
    expect(kept((await save(wb)).warnings)).toHaveLength(6);
  });

  it('an undo of a delete that shrank the ranges puts the corners back, a redo shrinks them again', async () => {
    const wb = await opened('sparklines.xlsx');
    const first = ranges(await (await save(wb)).text('xl/worksheets/sheet1.xml'));
    wb.recordHistory();
    (wb.getSheet() as SheetImpl).deleteCols(1, 1);
    const shrunk = ranges(await (await save(wb)).text('xl/worksheets/sheet1.xml'));
    expect(shrunk[0]).toBe('Sparks!B2:D2');
    expect(wb.undo()).toBe(true);
    expect(ranges(await (await save(wb)).text('xl/worksheets/sheet1.xml'))).toEqual(first);
    expect(wb.redo()).toBe(true);
    expect(ranges(await (await save(wb)).text('xl/worksheets/sheet1.xml'))).toEqual(shrunk);
  });

  it('the indicator is worked out again after a change of the rows and columns (an insert, a delete, an undo of one), and not after an edit of a cell: the kept ranges do not depend on the cells', async () => {
    const wb = await opened('sparklines.xlsx');
    const sheet = sheetNamed(wb, 'Sparks');
    const first = wb.getPreservedContent();
    expect(wb.getPreservedContent()).toBe(first);
    // (a cell of the data, a cell outside it, a formula: no new answer)
    sheet.setCellValue(1, 1, 99);
    sheet.setCellValue(40, 7, 'x');
    wb.setCellValue(sheet.id, 2, 2, 5);
    expect(wb.getPreservedContent()).toBe(first);
    // (a change of the lines does)
    wb.recordHistory();
    sheet.insertRows(0, 1);
    const inserted = wb.getPreservedContent();
    expect(inserted).not.toBe(first);
    expect(wb.getPreservedContent()).toBe(inserted);
    sheet.deleteCols(1, 4);
    const deleted = wb.getPreservedContent();
    expect(deleted).not.toBe(inserted);
    expect(deleted.sheets[0].told).toHaveLength(6);
    expect(wb.undo()).toBe(true);
    const undone = wb.getPreservedContent();
    expect(undone).not.toBe(deleted);
    expect(undone.sheets[0].told).toEqual([]);
    // (the heirs a delete wrote are part of what it is made of: a delete that has none new and one that has)
    const other = await opened('sparklines.xlsx');
    const o = sheetNamed(other, 'Sparks');
    const before = other.getPreservedContent();
    o.deleteCols(1, 1);
    expect(other.getPreservedContent()).not.toBe(before);
  });

  it('a corner line that is not in the sheet and was not deleted is told as that (two edits at one index can leave it so), a deleted one as deleted; both in the indicator and the export', async () => {
    const wb = await opened('sparklines.xlsx');
    const sheet = sheetNamed(wb, 'Sparks');
    // (the order maps lose the lines of the data's columns B:E without a delete: no heirs for them)
    const { rowOrder, colOrder } = sheet.snapshotOrderMaps();
    for (let c = 1; c <= 4; c++) colOrder.delete(c);
    sheet.replaceOrderMaps(rowOrder, colOrder);
    const out = await save(wb);
    const told = kept(out.warnings);
    expect(told).toHaveLength(6);
    expect(told[0]).toBe('xlsx.package.keptAnchor: sheet "Sparks", extensions (sparklines, slicers, conditional formats) Sparks!B2:E2: the rows or columns the range covered are no longer in the sheet (none of them was deleted: two peers changed the same place at once, and the order of the lines kept one change), so it stays where the file had it.');
    expect(told.join('\n')).not.toMatch(/were all deleted|row or column was deleted/);
    expect(wb.getPreservedContent().sheets[0].told).toEqual(told);
    // the cells of the sparklines are gone the same way: they are not written, and that is told as not in the sheet
    const cells = await opened('sparklines.xlsx');
    const s2 = sheetNamed(cells, 'Sparks');
    const maps = s2.snapshotOrderMaps();
    maps.colOrder.delete(1);
    maps.colOrder.delete(2);
    s2.replaceOrderMaps(maps.rowOrder, maps.colOrder);
    const sparks = kept((await save(cells)).warnings);
    expect(sparks.length).toBeGreaterThan(0);
    expect(sparks.join('\n')).not.toMatch(/row or column was deleted/);
    // a delete that is made is told as deleted
    const deleted = await opened('sparklines.xlsx');
    sheetNamed(deleted, 'Sparks').deleteCols(1, 4);
    expect(kept((await save(deleted)).warnings)[0]).toContain('were all deleted');
  });
});
