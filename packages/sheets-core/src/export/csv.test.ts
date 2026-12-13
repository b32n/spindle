import { DEFAULT_CSV_MAX_CHARS, exportToCSV, importFromCSV, inspectCsv } from './csv';
import { isImportError, csvTooLargeError } from './import-error';
import { WorkbookImpl } from '../workbook';

function freshSheet() {
  const wb = new WorkbookImpl('wb', 'WB');
  return { wb, sheet: wb.getSheet() };
}

describe('CSV import', () => {
  it('grows the sheet so rows and columns beyond the 1000x100 default stay reachable', () => {
    const { sheet } = freshSheet();
    const rows = Array.from({ length: 1500 }, (_, i) => `${i},x`);
    importFromCSV(rows.join('\n') + '\n' + ','.repeat(119) + 'z', sheet);
    expect(sheet.rowCount).toBe(1501);
    expect(sheet.colCount).toBe(120);
  });

  it('handles CRLF line endings without a trailing \\r on the last column', () => {
    const { wb, sheet } = freshSheet();
    importFromCSV('a,b\r\nc,d\r\n', sheet);
    expect(wb.getCellValue(undefined, 0, 1)).toBe('b'); // not "b\r"
    expect(wb.getCellValue(undefined, 1, 1)).toBe('d');
  });

  it('keeps a quoted field that contains a newline as one cell', () => {
    const { wb, sheet } = freshSheet();
    importFromCSV('"line1\nline2",z\n', sheet);
    expect(wb.getCellValue(undefined, 0, 0)).toBe('line1\nline2');
    expect(wb.getCellValue(undefined, 0, 1)).toBe('z');
    // No phantom extra row from the embedded newline.
    expect(wb.getCellValue(undefined, 1, 0)).toBeNull();
  });

  it('handles quoted commas and escaped quotes', () => {
    const { wb, sheet } = freshSheet();
    importFromCSV('"a,b","c""d"\n', sheet);
    expect(wb.getCellValue(undefined, 0, 0)).toBe('a,b');
    expect(wb.getCellValue(undefined, 0, 1)).toBe('c"d');
  });

  it('preserves a whitespace-only field between commas', () => {
    const { wb, sheet } = freshSheet();
    importFromCSV('a, ,c\n', sheet);
    expect(wb.getCellValue(undefined, 0, 1)).toBe(' ');
    expect(wb.getCellValue(undefined, 0, 2)).toBe('c');
  });
});

describe('CSV export → import round-trips', () => {
  it('round-trips a cell containing commas and newlines', () => {
    const { wb } = freshSheet();
    wb.setCellValue(undefined, 0, 0, 'x\ny');
    wb.setCellValue(undefined, 0, 1, 'a,b');
    wb.setCellValue(undefined, 1, 0, 'plain');
    const csv = exportToCSV(wb);

    const { wb: wb2, sheet: sheet2 } = freshSheet();
    importFromCSV(csv, sheet2);
    expect(wb2.getCellValue(undefined, 0, 0)).toBe('x\ny');
    expect(wb2.getCellValue(undefined, 0, 1)).toBe('a,b');
    expect(wb2.getCellValue(undefined, 1, 0)).toBe('plain');
  });
});

describe('CSV export of formulas (#77)', () => {
  it('writes computed values, not formula text', () => {
    const { wb } = freshSheet();
    wb.setCellValue(undefined, 0, 0, 10);
    wb.setCellValue(undefined, 0, 1, 2.5);
    wb.setFormula(undefined, 0, 2, '=A1*B1');
    wb.setFormula(undefined, 0, 3, '=A1&"x"');
    wb.setFormula(undefined, 0, 4, '=A1>5');
    wb.setFormula(undefined, 0, 5, '=1/0');
    expect(exportToCSV(wb).trim()).toBe('10,2.5,25,10x,true,#DIV/0!');
  });

  it('includes spilled cells and round-trips as numbers', () => {
    const { wb } = freshSheet();
    wb.setFormula(undefined, 0, 0, '=SEQUENCE(3)');
    const csv = exportToCSV(wb);
    expect(csv.trim().split(/\r?\n/)).toEqual(['1', '2', '3']);
    const { wb: wb2, sheet } = freshSheet();
    importFromCSV(csv, sheet);
    expect(wb2.getCellValue(undefined, 2, 0)).toBe(3);
  });
});

describe('CSV import: byte order mark and size cap', () => {
  it('drops a leading byte order mark instead of keeping it in the first cell', () => {
    const { sheet } = freshSheet();
    importFromCSV('\uFEFFName,Qty\nPens,12\n', sheet);
    expect(sheet.getCell(0, 0)?.value).toBe('Name');
    expect(sheet.getCell(1, 1)?.value).toBe(12);
  });

  it('keeps a byte order mark that is not at the start, and text without one', () => {
    const { sheet } = freshSheet();
    importFromCSV('a,b\uFEFFc\n', sheet);
    expect(sheet.getCell(0, 1)?.value).toBe('b\uFEFFc');
  });

  it('inspects text without its byte order mark: a BOM does not hide a delimiter', () => {
    expect(inspectCsv('\uFEFFa;b\n1;2').items).toHaveLength(1);
    expect(inspectCsv('\uFEFFa,b\n1,2').items).toEqual([]);
  });

  it('refuses text over the cap with an ImportError-shaped error, and leaves the sheet alone', () => {
    const { sheet } = freshSheet();
    sheet.setCellValue(0, 0, 'keep');
    let thrown: unknown;
    try {
      importFromCSV('a,b\n1,2\n', sheet, { maxChars: 5 });
    } catch (e) {
      thrown = e;
    }
    expect(thrown).toMatchObject({ name: 'ImportError', code: 'size-limit' });
    expect((thrown as Error).message).toMatch(/too large to open safely/);
    expect(sheet.getCell(0, 0)?.value).toBe('keep');
  });

  it('accepts text of exactly the cap, and has the 100 MB default', () => {
    const { sheet } = freshSheet();
    importFromCSV('a,b', sheet, { maxChars: 3 });
    expect(sheet.getCell(0, 1)?.value).toBe('b');
    expect(DEFAULT_CSV_MAX_CHARS).toBe(100 * 1024 * 1024);
  });
});

describe('isImportError and csvTooLargeError', () => {
  it('recognises the CSV refusal, and an ImportError-shaped error from elsewhere, but not other errors', () => {
    expect(isImportError(csvTooLargeError(5))).toBe(true);
    expect(isImportError(Object.assign(new Error('x'), { name: 'ImportError', code: 'corrupt' }))).toBe(true);
    expect(isImportError(new Error('x'))).toBe(false);
    expect(isImportError(Object.assign(new Error('x'), { name: 'ImportError' }))).toBe(false);
    expect(isImportError({ name: 'ImportError', code: 'corrupt' })).toBe(false);
    expect(isImportError('ImportError')).toBe(false);
  });

  it('names the limit it was given, in MB or in bytes', () => {
    expect(csvTooLargeError(DEFAULT_CSV_MAX_CHARS).message).toMatch(/over the limit of 100 MB\)/);
    expect(csvTooLargeError(2 * 1024 * 1024).message).toMatch(/limit of 2 MB/);
    expect(csvTooLargeError(5)).toMatchObject({ name: 'ImportError', code: 'size-limit', message: expect.stringMatching(/limit of 5 bytes/) });
  });
});

describe('CSV import and export with a delimiter', () => {
  it('imports semicolon- and tab-separated text into columns when told the delimiter', () => {
    const { wb, sheet } = freshSheet();
    importFromCSV('name;qty;price\nWidget;10;2.5\n', sheet, { delimiter: ';' });
    expect([0, 1, 2].map((c) => wb.getCellValue(undefined, 1, c))).toEqual(['Widget', 10, 2.5]);
    const tab = freshSheet();
    importFromCSV('a\tb\n"c\td"\te\n', tab.sheet, { delimiter: '\t' });
    expect(tab.wb.getCellValue(undefined, 1, 0)).toBe('c\td');
    expect(tab.wb.getCellValue(undefined, 1, 1)).toBe('e');
  });

  it('without a delimiter a semicolon file stays one column, as before', () => {
    const { wb, sheet } = freshSheet();
    importFromCSV('a;b\n', sheet);
    expect(wb.getCellValue(undefined, 0, 0)).toBe('a;b');
  });

  it('inspects for the delimiter it will read with', () => {
    expect(inspectCsv('a;b\n1;2\n').items[0]).toMatchObject({ id: 'csv.delimiter', delimiter: ';' });
    expect(inspectCsv('a;b\n1;2\n', ';').items).toEqual([]);
    expect(inspectCsv('﻿a,b\n', '\t').items[0]).toMatchObject({ delimiter: ',' });
  });

  it.each([',', ';', '\t'] as const)('exports the active sheet with %j, and reads it back as the same cells (quote-all or not)', (delimiter) => {
    const { wb } = freshSheet();
    wb.setCellValue(undefined, 0, 0, 'a;b');
    wb.setCellValue(undefined, 0, 1, 'x\ty');
    wb.setCellValue(undefined, 1, 0, 12.5);
    wb.setCellValue(undefined, 1, 1, '=1+1');
    for (const quoteAll of [false, true]) {
      const text = exportToCSV(wb, undefined, { delimiter, quoteAll });
      const back = freshSheet();
      importFromCSV(text, back.sheet, { delimiter });
      expect([back.wb.getCellValue(undefined, 0, 0), back.wb.getCellValue(undefined, 0, 1), back.wb.getCellValue(undefined, 1, 0)]).toEqual(['a;b', 'x\ty', 12.5]);
      // the formula text is a plain string cell (guarded on the way out), never evaluated
      expect(back.wb.getCellValue(undefined, 1, 1)).toBe(wb.getCellValue(undefined, 1, 1) === 2 ? 2 : "'=1+1");
    }
  });
});
