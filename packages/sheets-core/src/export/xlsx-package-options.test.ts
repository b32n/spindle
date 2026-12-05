import JSZip from 'jszip';
import { exportToXlsx } from './xlsx';
import { WorkbookImpl } from '../workbook';

// What `exportToXlsx` passes to the package writer besides the cells: the metadata a host gives (the package reads no clock), and the sizes of
// columns and rows (only those the sheet has of its own are written: a column or row with the sheet's default is left out).

const part = async (bytes: Uint8Array, name: string): Promise<string> => (await (await JSZip.loadAsync(bytes)).file(name)?.async('string')) ?? '';

describe('exportToXlsx: the metadata of the package', () => {
  it('says the package was written by Spindle and carries no date unless the host gives one (the same workbook gives the same bytes)', async () => {
    const wb = new WorkbookImpl('w', 'W');
    wb.setCellValue(undefined, 0, 0, 'x');
    const bytes = await exportToXlsx(wb);
    expect(await part(bytes, 'docProps/app.xml')).toContain('<Application>Spindle</Application>');
    expect(await part(bytes, 'docProps/core.xml')).not.toMatch(/created|modified/);
    expect(await exportToXlsx(wb)).toEqual(bytes);
  });

  it('writes the title, creator, application and dates the host gives', async () => {
    const wb = new WorkbookImpl('w', 'W');
    wb.setCellValue(undefined, 0, 0, 'x');
    const bytes = await exportToXlsx(wb, {
      metadata: { title: 'Budget', creator: 'Ann', application: 'My host', appVersion: '2.1', created: new Date('2026-01-02T03:04:05Z'), modified: new Date('2026-02-03T04:05:06Z') },
    });
    const core = await part(bytes, 'docProps/core.xml');
    expect(core).toContain('<dc:title>Budget</dc:title>');
    expect(core).toContain('<dc:creator>Ann</dc:creator>');
    expect(core).toContain('>2026-01-02T03:04:05Z</dcterms:created>');
    expect(core).toContain('>2026-02-03T04:05:06Z</dcterms:modified>');
    const app = await part(bytes, 'docProps/app.xml');
    expect(app).toContain('<Application>My host</Application>');
    expect(app).toContain('<AppVersion>2.1</AppVersion>');
  });
});

describe('exportToXlsx: the sizes of columns and rows', () => {
  it('writes the widths and heights the sheet has of its own and the hidden ones, and nothing for the sheet\'s defaults', async () => {
    const wb = new WorkbookImpl('w', 'W');
    const sheet = wb.getSheet();
    for (let r = 0; r < 6; r++) for (let c = 0; c < 4; c++) wb.setCellValue(undefined, r, c, r * c);
    sheet.setColWidth(1, 150);
    sheet.setRowHeight(2, 40);
    sheet.hideCol(3);
    sheet.hideRow(4);
    const xml = await part(await exportToXlsx(wb), 'xl/worksheets/sheet1.xml');
    // column B has a width of its own, column D is hidden (and has the default one); A and C are not mentioned
    expect(xml.match(/<col [^>]*\/>/g)).toEqual(['<col min="2" max="2" width="20.72" customWidth="1"/>', '<col min="4" max="4" width="13.58" hidden="1"/>']);
    // row 3 has a height of its own, row 5 is hidden; the other rows have no attribute
    expect(xml.match(/<row r="\d+"[^>]*>/g)).toEqual(['<row r="1">', '<row r="2">', '<row r="3" ht="30" customHeight="1">', '<row r="4">', '<row r="5" hidden="1">', '<row r="6">']);
  });

  it('leaves out the width, height and hidden mark of a column or row the sheet no longer has (an id of the sheet\'s tables that names no index)', async () => {
    const wb = new WorkbookImpl('w', 'W');
    wb.setCellValue(undefined, 0, 0, 'x');
    const { config } = wb.getSheet();
    config.colWidths = new Map([['no-such-column', 150]]);
    config.hiddenCols = new Set(['no-such-column']);
    config.rowHeights = new Map([['no-such-row', 40]]);
    config.hiddenRows = new Set(['no-such-row']);
    const xml = await part(await exportToXlsx(wb), 'xl/worksheets/sheet1.xml');
    expect(xml).not.toContain('<cols>');
    expect(xml).toContain('<row r="1">');
    expect(xml).not.toMatch(/hidden|customHeight/);
  });
});
