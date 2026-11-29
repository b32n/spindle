import JSZip from 'jszip';
import type { SpreadsheetCellStyle } from '@b32nio/spindle-shared/export/xlsx';
import { exportToXlsx, importFromXlsx, withinExtent } from './xlsx';
import { MAX_IMPORTED_STYLES, StyleImport, resolveMaxStyles, fromSpreadsheetStyle, toDefaultFormat, toSpreadsheetStyle } from './xlsx-style';
import { StylePool } from '../style-pool';
import { FormatPool } from '../format-pool';
import { WorkbookImpl } from '../workbook';
import type { BorderKind, CellStyle } from '../types';
import { APPROXIMATED_BORDER_KINDS, CSS_OF_KIND, inferBorderKind, isBorderKind, keptBorderKind, resolveBorderKind } from '../border-kinds';

const KINDS = Object.keys(CSS_OF_KIND) as BorderKind[];

describe('border kinds', () => {
  it('has thirteen kinds, each recognised', () => {
    expect(KINDS).toHaveLength(13);
    for (const k of KINDS) expect(isBorderKind(k)).toBe(true);
    for (const bad of ['bogus', 'toString', '__proto__', 3, undefined, null]) expect(isBorderKind(bad)).toBe(false);
  });

  it('infers what the editor tools make and keeps a kind only while the shorthand still matches it', () => {
    expect(inferBorderKind(1, 'solid')).toBe('thin');
    expect(inferBorderKind(2, 'solid')).toBe('medium');
    expect(inferBorderKind(3, 'solid')).toBe('thick');
    expect(inferBorderKind(1, 'dashed')).toBe('dashed');
    expect(inferBorderKind(1, 'dotted')).toBe('dotted');
    expect(inferBorderKind(3, 'double')).toBe('double');
    expect(resolveBorderKind(1, 'dashed', 'dashDot')).toBe('dashDot');
    expect(resolveBorderKind(2, 'solid', 'dashDot')).toBe('medium'); // the shorthand was edited since
    expect(resolveBorderKind(1, 'dashed', undefined)).toBe('dashed');
    expect(resolveBorderKind(1, 'dashed', 'constructor' as BorderKind)).toBe('dashed');
  });

  it('keeps a kind next to the shorthand only where the shorthand alone cannot give it back', () => {
    const kept = KINDS.filter((k) => keptBorderKind(k) !== undefined);
    expect(kept.sort()).toEqual(['dashDot', 'dashDotDot', 'hair', 'mediumDashDot', 'mediumDashDotDot', 'mediumDashed', 'slantDashDot']);
    expect([...APPROXIMATED_BORDER_KINDS].sort()).toEqual(['hair', 'slantDashDot']);
  });
});

describe('styles between the file and the pool', () => {
  const full: SpreadsheetCellStyle = {
    bold: true, italic: true, underline: true, underlineStyle: 'doubleAccounting', strikethrough: true,
    fontFamily: 'Arial', fontSize: 12, fontColor: '#112233', backgroundColor: '#445566', fillPattern: 'darkGrid', patternColor: '#778899',
    horizontalAlign: 'right', verticalAlign: 'top', wrapText: true, indent: 2, shrinkToFit: true, textRotation: 30,
  };

  it('round-trips every kind on every side with its colour', () => {
    for (const kind of KINDS) {
      const style: SpreadsheetCellStyle = {
        border: { top: { style: kind, color: '#ff0000' }, right: { style: kind, color: '#00ff00' }, bottom: { style: kind }, left: { style: kind, color: '#0000ff' } },
      };
      const pooled = fromSpreadsheetStyle(style);
      expect(pooled.borderTop).toBe(`${CSS_OF_KIND[kind].width}px ${CSS_OF_KIND[kind].style} #ff0000`);
      expect(pooled.borderBottom).toContain('#000000');
      expect(toSpreadsheetStyle(pooled)).toEqual({
        border: { top: { style: kind, color: '#ff0000' }, right: { style: kind, color: '#00ff00' }, bottom: { style: kind, color: '#000000' }, left: { style: kind, color: '#0000ff' } },
      });
    }
  });

  it('round-trips fonts, pattern fills, indent, shrink-to-fit, underline variants next to strike', () => {
    const pooled = fromSpreadsheetStyle(full);
    expect(pooled).toMatchObject({ textDecoration: 'underline', underlineKind: 'doubleAccounting', strikethrough: true, fillPattern: 'darkGrid', patternColor: '#778899', backgroundColor: '#445566', indent: 2, shrinkToFit: true });
    expect(toSpreadsheetStyle(pooled)).toEqual(full);
  });

  it('keeps strike alone as line-through, and ignores a pattern without a colour', () => {
    expect(fromSpreadsheetStyle({ strikethrough: true })).toEqual({ textDecoration: 'line-through' });
    expect(toSpreadsheetStyle({ textDecoration: 'line-through' })).toEqual({ strikethrough: true });
    expect(toSpreadsheetStyle({ strikethrough: true })).toEqual({ strikethrough: true });
    expect(fromSpreadsheetStyle({ fillPattern: 'darkGrid' })).toEqual({});
    expect(toSpreadsheetStyle({ fillPattern: 'darkGrid' })).toEqual({});
  });

  it('writes a border with a shorthand it cannot read as thin, and a named colour as none', () => {
    expect(toSpreadsheetStyle({ borderTop: 'odd' }).border?.top).toEqual({ style: 'thin' });
    expect(toSpreadsheetStyle({ borderTop: '1px solid red' }).border?.top).toEqual({ style: 'thin', color: undefined });
  });
});

describe('StyleImport', () => {
  it('converts a style once per object and shares the id', () => {
    const imp = new StyleImport(new StylePool(), new FormatPool());
    const a = { bold: true };
    expect(imp.style(a)).toBe(imp.style(a));
    expect(imp.style({ bold: true })).toBe(imp.style(a));
    const f = { code: '0.00' };
    expect(imp.format(f)).toBe(imp.format(f));
    expect(imp.format({ code: 'General' })).toBeUndefined();
  });

  it('stops at the limit, keeps the styles already pooled, and counts the others', () => {
    const imp = new StyleImport(new StylePool(), new FormatPool(), 2);
    expect(imp.style({ fontSize: 1 })).toBeDefined();
    expect(imp.style({ fontSize: 2 })).toBeDefined();
    expect(imp.style({ fontSize: 3 })).toBeUndefined();
    expect(imp.style({ fontSize: 2 })).toBeDefined(); // already there
    expect(imp.format({ code: '0.0' })).toBeDefined();
    expect(imp.format({ code: '0.00' })).toBeDefined();
    expect(imp.format({ code: '0.000' })).toBeUndefined();
    expect(imp.format({ code: '0.00' })).toBeDefined();
    expect(imp.cut).toEqual({ styles: 1, formats: 1, lines: 0 });
    expect(MAX_IMPORTED_STYLES).toBe(65_536);
  });

  it('makes a column format from its style and format, and nothing from nothing', () => {
    const imp = new StyleImport(new StylePool(), new FormatPool());
    expect(imp.line({})).toBeUndefined();
    expect(imp.line({ style: { bold: true } })).toEqual({ styleId: expect.any(String) });
    expect(imp.line({ numberFormat: { code: '0.00' } })).toEqual({ formatId: expect.any(String) });
    expect(imp.line({ style: { bold: true }, numberFormat: { code: '0.00' } })).toEqual({ styleId: expect.any(String), formatId: expect.any(String) });
  });

  it('exports a line format only when what it names exists', () => {
    const styles = new StylePool();
    const formats = new FormatPool();
    const s = styles.getOrCreate({ bold: true });
    const f = formats.getOrCreate({ type: 'number', decimalPlaces: 2 });
    expect(toDefaultFormat({ styleId: s, formatId: f }, styles, formats)).toEqual({ style: { bold: true }, numberFormat: { code: expect.any(String) } });
    expect(toDefaultFormat({ styleId: s }, styles, formats)).toEqual({ style: { bold: true } });
    expect(toDefaultFormat({ formatId: f }, styles, formats)).toEqual({ numberFormat: { code: expect.any(String) } });
    expect(toDefaultFormat({ styleId: 'gone', formatId: 'gone' }, styles, formats)).toBeUndefined();
  });
});

async function roundTrip(wb: WorkbookImpl): Promise<WorkbookImpl> {
  const out = new WorkbookImpl('rt', 'RT');
  await importFromXlsx(await exportToXlsx(wb), out);
  return out;
}

describe('column and row default formats through the file', () => {
  const bold: CellStyle = { bold: true, backgroundColor: '#ffeecc', borderBottom: '1px dashed #123456', borderBottomKind: 'dashDot', fillPattern: 'lightGrid', patternColor: '#000000' };

  it('writes and reads them, with the number format, and a new cell in the column starts with them', async () => {
    const wb = new WorkbookImpl('wb', 'WB');
    wb.setCellValue(undefined, 0, 0, 'x');
    const sheet = wb.getSheet(undefined)!;
    const style = wb.getStylePool().getOrCreate(bold);
    const format = wb.getFormatPool().getOrCreate({ type: 'percentage', decimalPlaces: 1 });
    sheet.setColFormat(2, { styleId: style, formatId: format });
    sheet.setRowFormat(4, { styleId: style });
    const back = await roundTrip(wb);
    const s2 = back.getSheet(undefined)!;
    const col = s2.getColFormat(2)!;
    expect(back.getStylePool().get(col.styleId!)).toMatchObject(bold);
    expect(back.getFormatPool().get(col.formatId!)).toMatchObject({ type: 'percentage' });
    expect(back.getStylePool().get(s2.getRowFormat(4)!.styleId!)).toMatchObject(bold);
    expect(s2.getColFormat(1)).toBeUndefined();
    back.setCellValue(undefined, 8, 2, 5);
    expect(back.getCell(undefined, 8, 2)?.styleId).toBe(col.styleId);
  });

  it('does not write a column or row format whose id is no longer a column or row, or that names nothing in the pools', async () => {
    const wb = new WorkbookImpl('wb', 'WB');
    wb.setCellValue(undefined, 0, 0, 'x');
    const sheet = wb.getSheet(undefined)!;
    sheet.config.colStyles = new Map([['no-such-column', { styleId: wb.getStylePool().getOrCreate({ bold: true }) }], [sheet.ensureColId(0), { styleId: 'style_gone' }]]);
    sheet.config.rowStyles = new Map([['no-such-row', { formatId: 'format_gone' }]]);
    const back = await roundTrip(wb);
    expect(back.getSheet(undefined)!.getColFormat(0)).toBeUndefined();
    expect(back.getSheet(undefined)!.config.colStyles?.size ?? 0).toBe(0);
    expect(back.getSheet(undefined)!.config.rowStyles?.size ?? 0).toBe(0);
  });

  it('writes a default width and height that are not the editor\'s, and none that are', async () => {
    const wb = new WorkbookImpl('wb', 'WB');
    wb.setCellValue(undefined, 0, 0, 'x');
    const sheet = wb.getSheet(undefined)!;
    expect((await roundTrip(wb)).getSheet(undefined)!.config.defaultColWidth).toBeUndefined();
    sheet.config.defaultColWidth = 64;
    sheet.config.defaultRowHeight = 30;
    const back = (await roundTrip(wb)).getSheet(undefined)!;
    expect(back.config.defaultColWidth).toBe(64);
    expect(back.config.defaultRowHeight).toBe(30);
    expect(back.getColWidth(50)).toBe(64);
  });

  it('keeps default widths stable through the file for every width', async () => {
    for (let px = 20; px <= 400; px += 7) {
      const wb = new WorkbookImpl('wb', 'WB');
      wb.setCellValue(undefined, 0, 0, 'x');
      wb.getSheet(undefined)!.config.defaultColWidth = px;
      const once = (await roundTrip(wb)).getSheet(undefined)!.config.defaultColWidth;
      const twice = (await roundTrip(await roundTrip(wb))).getSheet(undefined)!.config.defaultColWidth;
      expect(Math.abs((once ?? 100) - px)).toBeLessThanOrEqual(1);
      expect(twice).toBe(once);
    }
  });

  it('a whole-sheet column format and rows past the sheet that share one format report nothing: the format is kept within the sheet', async () => {
    const wb = new WorkbookImpl('wb', 'WB');
    wb.setCellValue(undefined, 0, 0, 'x');
    const zip = await JSZip.loadAsync(await exportToXlsx(wb));
    zip.file('xl/styles.xml', stylesXml({ fills: 1 }));
    const rows = Array.from({ length: 1500 }, (_, i) => `<row r="${i + 1}" s="1" customFormat="1"/>`).join('');
    zip.file('xl/worksheets/sheet1.xml', sheetXml('<cols><col min="1" max="16384" width="9" style="1" customWidth="1"/></cols>', rows));
    const out = new WorkbookImpl('o', 'O');
    const { loss } = await importFromXlsx(await zip.generateAsync({ type: 'uint8array' }), out);
    const s = out.getSheet(undefined)!;
    // the 100 default columns and the 1000 default rows (the sheet's extent) keep the format
    expect(s.getColFormat(0)).toBeDefined();
    expect(s.getColFormat(99)).toBeDefined();
    expect(s.getColFormat(100)).toBeUndefined();
    expect(s.getRowFormat(999)).toBeDefined();
    expect(s.getRowFormat(1000)).toBeUndefined();
    expect(loss.items.filter((i) => i.id === 'xlsx.package.sizeLimit')).toEqual([]);
  });

  it('withinExtent: nothing for no entries, the entries within the extent, and the distinct values past it counted once', () => {
    const styles = new StyleImport(new StylePool(), new FormatPool());
    expect(withinExtent(undefined, 10, styles)).toEqual([]);
    expect(styles.cut.lines).toBe(0);
    // a size within the extent, and sizes past it: 30 twice (counted once) and 40
    expect(withinExtent(new Map([[5, 20], [12, 30], [13, 30], [14, 40]]), 10, styles)).toEqual([[5, 20]]);
    expect(styles.cut.lines).toBe(2);
    // a value that is also within the extent is not counted: a whole-sheet <col> costs nothing, and a lone column past the sheet whose width
    // equals one inside it is dropped without an item (documented in import-loss.md)
    expect(withinExtent(new Map([[5, 20], [12, 20]]), 10, styles)).toEqual([[5, 20]]);
    expect(styles.cut.lines).toBe(2);
    // hidden indices: one count when some lie past the extent and none within it
    expect(withinExtent(new Set([3, 4]), 10, styles)).toEqual([3, 4]);
    expect(withinExtent(new Set([11, 12]), 10, styles)).toEqual([]);
    expect(styles.cut.lines).toBe(3);
  });

  it('writes and reads back the width, hidden state and height of the columns and rows past the last cell', async () => {
    const wb = new WorkbookImpl('wb', 'WB');
    wb.setCellValue(undefined, 0, 0, 'x');
    const sheet = wb.getSheet(undefined)!;
    sheet.setColWidth(5, 150);
    sheet.setColWidth(9, 60);
    sheet.hideCol(9);
    sheet.hideCol(11);
    sheet.setRowHeight(7, 50);
    sheet.hideRow(20);
    const out = new WorkbookImpl('o', 'O');
    await importFromXlsx(await exportToXlsx(wb), out);
    const s = out.getSheet(undefined)!;
    expect([5, 9].map((c) => s.getColWidth(c))).toEqual([150, 60]);
    expect([5, 9, 11].map((c) => s.isColHidden(c))).toEqual([false, true, true]);
    expect([s.getRowHeight(7), s.getRowHeight(8)]).toEqual([50, 20]);
    expect([7, 20].map((r) => s.isRowHidden(r))).toEqual([false, true]);
  });

  it('reports the distinct column and row formats that lie wholly past the sheet, once for each, and says the limit is fixed', async () => {
    const wb = new WorkbookImpl('wb', 'WB');
    wb.setCellValue(undefined, 0, 0, 'x');
    const zip = await JSZip.loadAsync(await exportToXlsx(wb));
    zip.file('xl/styles.xml', stylesXml({ fills: 30 }));
    // columns 101-130 (past the 100 the sheet has) each with their own format, and rows 1001-1010 likewise
    const cols = Array.from({ length: 30 }, (_, i) => `<col min="${101 + i}" max="${101 + i}" width="9" style="${i + 1}"/>`).join('');
    const rows = Array.from({ length: 10 }, (_, i) => `<row r="${1001 + i}" s="${i + 1}" customFormat="1"/>`).join('');
    zip.file('xl/worksheets/sheet1.xml', sheetXml(`<cols>${cols}</cols>`, rows));
    const out = new WorkbookImpl('o', 'O');
    const { loss } = await importFromXlsx(await zip.generateAsync({ type: 'uint8array' }), out);
    const item = loss.items.find((i) => i.id === 'xlsx.package.sizeLimit');
    // 40 distinct formats, and the one width (9) their columns share
    expect(item).toMatchObject({ label: 'column/row setting(s) past the sheet', count: 41 });
    expect(item?.effect).toMatch(/^lost: .*fixed limit/);
  });

  it('keeps the widths, heights and hidden state within the sheet and counts what lies past it: a width or height once for each distinct value that is not within', async () => {
    const wb = new WorkbookImpl('wb', 'WB');
    wb.setCellValue(undefined, 0, 0, 'x');
    const zip = await JSZip.loadAsync(await exportToXlsx(wb));
    zip.file('xl/styles.xml', stylesXml({ fills: 1 }));
    // columns C and E carry a width (within the 100 the sheet has, no cell there), 101-103 widths and a hidden one past it; rows 2 and 1001-1003 likewise
    const cols =
      '<col min="3" max="3" width="20" customWidth="1"/><col min="5" max="5" width="20" customWidth="1" hidden="1"/>' +
      '<col min="101" max="101" width="30" customWidth="1"/><col min="102" max="102" width="30" customWidth="1" hidden="1"/><col min="103" max="103" width="40" customWidth="1" hidden="1"/>';
    const rows = '<row r="2" ht="30" customHeight="1" hidden="1"/><row r="1001" ht="45" customHeight="1" hidden="1"/><row r="1002" ht="45" customHeight="1"/><row r="1003" ht="60" customHeight="1"/>';
    zip.file('xl/worksheets/sheet1.xml', sheetXml(`<cols>${cols}</cols>`, rows));
    const out = new WorkbookImpl('o', 'O');
    const { loss } = await importFromXlsx(await zip.generateAsync({ type: 'uint8array' }), out);
    const s = out.getSheet(undefined)!;
    expect(s.getColWidth(2)).toBe(145);
    expect(s.getColWidth(4)).toBe(145);
    expect(s.isColHidden(4)).toBe(true);
    expect(s.isColHidden(2)).toBe(false);
    expect(s.getRowHeight(1)).toBe(40);
    expect(s.isRowHidden(1)).toBe(true);
    // widths 30 and 40 and heights 45 and 60 are not within; the hidden columns and rows past the sheet are no new kind (some within are hidden), as for the formats
    expect(loss.items.filter((i) => i.id === 'xlsx.package.sizeLimit')).toMatchObject([{ label: 'column/row setting(s) past the sheet', count: 2 + 2 }]);
  });

  it.each([
    [3, 3], [3.9, 3], [0, 0], [-1, 0], [NaN, MAX_IMPORTED_STYLES], [Infinity, MAX_IMPORTED_STYLES], [-Infinity, MAX_IMPORTED_STYLES],
    ['5', MAX_IMPORTED_STYLES], [undefined, MAX_IMPORTED_STYLES], [null, MAX_IMPORTED_STYLES],
  ])('the maxStyles option %p means %p', (option, meant) => {
    expect(resolveMaxStyles(option)).toBe(meant);
  });

  it('a negative or non-finite maxStyles never removes the cap, and a zero or negative one keeps no style', () => {
    const none = new StyleImport(new StylePool(), new FormatPool(), -5);
    expect(none.style({ fontSize: 1 })).toBeUndefined();
    expect(none.format({ code: '0.0' })).toBeUndefined();
    expect(none.cut).toMatchObject({ styles: 1, formats: 1 });
    const unbounded = new StyleImport(new StylePool(), new FormatPool(), NaN);
    expect(unbounded.style({ fontSize: 1 })).toBeDefined();
  });

  it('keeps the first cell formats and number formats up to maxStyles and reports the rest, naming the option', async () => {
    const wb = new WorkbookImpl('wb', 'WB');
    wb.setCellValue(undefined, 0, 0, 'x');
    const zip = await JSZip.loadAsync(await exportToXlsx(wb));
    zip.file('xl/styles.xml', stylesXml({ fills: 6, formats: 5 }));
    // cells A1:A6 use the six fills, B1:B5 the five number formats
    const cell = (ref: string, s: number): string => `<c r="${ref}" s="${s}"><v>1</v></c>`;
    const rows = Array.from({ length: 6 }, (_, i) => `<row r="${i + 1}">${cell(`A${i + 1}`, i + 1)}${i < 5 ? cell(`B${i + 1}`, 7 + i) : ''}</row>`).join('');
    zip.file('xl/worksheets/sheet1.xml', sheetXml('', rows));
    const bytes = await zip.generateAsync({ type: 'uint8array' });
    const out = new WorkbookImpl('o', 'O');
    const { loss } = await importFromXlsx(bytes, out, { maxStyles: 3 });
    const items = loss.items.filter((i) => i.id === 'xlsx.package.sizeLimit');
    const styles = items.find((i) => i.label.includes('cell format'));
    const formats = items.find((i) => i.label.includes('number format'));
    // six fills, and the one look of the number-format cells (the file's default font): seven distinct, three kept
    expect(styles).toMatchObject({ count: 4 });
    expect(styles?.effect).toMatch(/^lost: .*3 distinct cell formats.*maxStyles option.*importFromXlsx, importWorkbookFile, the maxStyles prop of WorkbookCanvas.*without their formatting/);
    expect(formats).toMatchObject({ count: 2 });
    expect(formats?.effect).toMatch(/^approximated: .*maxStyles option.*General/);
    expect(out.getStylePool().size()).toBeLessThanOrEqual(3);
    expect(out.getCell(undefined, 5, 0)?.styleId).toBeUndefined();
    expect(out.getCell(undefined, 0, 0)?.styleId).toBeDefined();
    // the default limit holds the same file whole
    const whole = new WorkbookImpl('w', 'W');
    expect((await importFromXlsx(bytes, whole)).loss.items.filter((i) => i.id === 'xlsx.package.sizeLimit')).toEqual([]);
  });
});

/** A minimal styles part: `fills` solid fills (cellXfs 1..fills use them) then `formats` custom number formats (cellXfs fills+1.. use them). */
function stylesXml({ fills, formats = 0 }: { fills: number; formats?: number }): string {
  const fillXml = Array.from({ length: fills }, (_, i) => `<fill><patternFill patternType="solid"><fgColor rgb="FF${(i + 1).toString(16).padStart(6, '0')}"/></patternFill></fill>`).join('');
  const numFmts = Array.from({ length: formats }, (_, i) => `<numFmt numFmtId="${200 + i}" formatCode="0.${'0'.repeat(i + 1)}&quot; u${i}&quot;"/>`).join('');
  const xfs = [
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>',
    ...Array.from({ length: fills }, (_, i) => `<xf numFmtId="0" fontId="0" fillId="${i + 2}" borderId="0" xfId="0" applyFill="1"/>`),
    ...Array.from({ length: formats }, (_, i) => `<xf numFmtId="${200 + i}" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>`),
  ];
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    (formats ? `<numFmts count="${formats}">${numFmts}</numFmts>` : '') +
    '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
    `<fills count="${fills + 2}"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>${fillXml}</fills>` +
    '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    `<cellXfs count="${xfs.length}">${xfs.join('')}</cellXfs></styleSheet>`
  );
}

function sheetXml(head: string, rows: string): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">${head}<sheetData>${rows}</sheetData></worksheet>`;
}

describe('hostile border and pattern names from an interchange style', () => {
  it.each(['__proto__', 'constructor', 'toString'])('reads the border style %s as a thin line with no kept kind', (name) => {
    const out = fromSpreadsheetStyle({ border: { top: { style: name as never, color: '#112233' } } });
    expect(out.borderTop).toBe('1px solid #112233');
    expect(out.borderTopKind).toBeUndefined();
  });
});
