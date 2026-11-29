import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { exportXlsx } from './writer';
import { importXlsx } from './reader';
import type { SpreadsheetExportInput } from '@b32nio/spindle-shared/export/xlsx';

async function readBack(input: SpreadsheetExportInput): Promise<ExcelJS.Workbook> {
  const bytes = await exportXlsx(input);
  const workbook = new ExcelJS.Workbook();
  // @types/node's newer generic Buffer<T> clashes with exceljs's older
  // non-generic Buffer typing here; it's a real Buffer at runtime either way.
  // @ts-expect-error -- Buffer<ArrayBuffer> vs exceljs's plain Buffer type
  await workbook.xlsx.load(Buffer.from(bytes));
  return workbook;
}

describe('exportXlsx', () => {
  it('opens on the active sheet', async () => {
    const sheets = ['A', 'B', 'C'].map((name) => ({ name, cells: new Map([['0:0', { value: name }]]) }));
    const out = await readBack({ sheets, activeSheetIndex: 2 });
    expect(out.views[0].activeTab).toBe(2);
  });

  it('defaults to the first sheet and clamps an out-of-range index', async () => {
    const sheets = ['A', 'B'].map((name) => ({ name, cells: new Map([['0:0', { value: name }]]) }));
    expect((await readBack({ sheets })).views[0].activeTab).toBe(0);
    expect((await readBack({ sheets, activeSheetIndex: 9 })).views[0].activeTab).toBe(1);
  });

  it('writes plain values of every supported type', async () => {
    const workbook = await readBack({
      sheets: [
        {
          name: 'Sheet1',
          cells: new Map([
            ['0:0', { value: 'hello' }],
            ['0:1', { value: 42 }],
            ['0:2', { value: true }],
            ['1:0', { value: null }],
          ]),
        },
      ],
    });
    const ws = workbook.worksheets[0];
    expect(ws.name).toBe('Sheet1');
    expect(ws.getCell(1, 1).value).toBe('hello');
    expect(ws.getCell(1, 2).value).toBe(42);
    expect(ws.getCell(1, 3).value).toBe(true);
  });

  it('writes a formula with its cached result', async () => {
    const workbook = await readBack({
      sheets: [{ name: 'S', cells: new Map([['0:0', { value: 3, formula: 'SUM(A2:A3)' }]]) }],
    });
    const cell = workbook.worksheets[0].getCell(1, 1);
    expect(cell.formula).toBe('SUM(A2:A3)');
    expect(cell.result).toBe(3);
  });

  it('writes the prefixes the file format needs on a formula, unless it is cached-only (written as it came)', async () => {
    const workbook = await readBack({
      sheets: [
        {
          name: 'S',
          cells: new Map([
            ['0:0', { value: 'x', formula: 'IFS(A2>1,"x",TRUE,"y")' }],
            ['0:1', { value: 'x', formula: '@A1:A2' }],
            ['0:2', { value: 1, formula: 'LET(x,1,x)' }],
            ['0:3', { value: 1, formula: '_xlfn.LET(_xlpm.x,1,_xlpm.x)', cachedOnly: true as const }],
            ['0:4', { value: 1, formula: 'IFS(1,2)', cachedOnly: true as const }],
          ]),
        },
      ],
    });
    const ws = workbook.worksheets[0];
    expect(ws.getCell(1, 1).formula).toBe('_xlfn.IFS(A2>1,"x",TRUE,"y")');
    expect(ws.getCell(1, 2).formula).toBe('_xlfn.SINGLE(A1:A2)');
    expect(ws.getCell(1, 3).formula).toBe('_xlfn.LET(_xlpm.x,1,_xlpm.x)');
    expect(ws.getCell(1, 4).formula).toBe('_xlfn.LET(_xlpm.x,1,_xlpm.x)');
    expect(ws.getCell(1, 5).formula).toBe('IFS(1,2)');
  });

  it('writes an array formula over its range (and ignores an extent that is not an A1 range)', async () => {
    const bytes = await exportXlsx({
      sheets: [
        {
          name: 'S',
          cells: new Map([
            ['0:0', { value: 1, formula: 'SORT(B1:B3)', arrayRef: 'A1:A3' }],
            ['1:0', { value: 2 }],
            ['0:2', { value: 3, formula: 'SUM(B1:B2*B1:B2)', arrayRef: 'C1' }],
            ['0:3', { value: 4, formula: 'A1+1', arrayRef: 'A1:A2"><x' }],
            ['0:4', { value: null, formula: 'A1+1', arrayRef: 'A1:A2"><x' }],
            ['0:5', { value: null, formula: 'SUM(B1:B2*B1:B2)', arrayRef: 'F1' }],
          ]),
        },
      ],
    });
    const zip = await (await import('jszip')).default.loadAsync(bytes);
    const xml = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
    expect(xml).toContain('<f t="array" ref="A1:A3">_xlfn._xlws.SORT(B1:B3)</f>');
    expect(xml).toContain('<f t="array" ref="C1">SUM(B1:B2*B1:B2)</f>');
    expect(xml).toContain('<f>A1+1</f>');
    expect(xml).toContain('<f t="array" ref="F1">SUM(B1:B2*B1:B2)</f>');
    expect(xml).not.toContain(' cm=');
    expect(zip.file('xl/metadata.xml')).toBeNull();
  });

  it('writes a dynamic-array formula with the cell metadata Excel marks it with, and reads it back as one', async () => {
    const JSZip = (await import('jszip')).default;
    const bytes = await exportXlsx({
      sheets: [
        { name: 'A', cells: new Map([['0:0', { value: 1, formula: 'SORT(B1:B3)', arrayRef: 'A1:A3', dynamicArray: true as const }], ['0:1', { value: 2, formula: 'SUM(1,1)', arrayRef: 'B1' }]]) },
        { name: 'B', cells: new Map([['0:0', { value: 5, formula: 'SEQUENCE(2)', arrayRef: 'A1:A2', dynamicArray: true as const }]]) },
      ],
    });
    const zip = await JSZip.loadAsync(bytes);
    const sheet1 = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
    const sheet2 = await zip.file('xl/worksheets/sheet2.xml')!.async('string');
    expect(sheet1).toMatch(/<c r="A1" cm="1"[^>]*><f t="array" ref="A1:A3">_xlfn\._xlws\.SORT\(B1:B3\)<\/f>/);
    expect(sheet1).not.toMatch(/<c r="B1" cm=/);
    expect(sheet2).toMatch(/<c r="A1" cm="1"/);
    expect(await zip.file('xl/metadata.xml')!.async('string')).toContain('XLDAPR');
    expect(await zip.file('[Content_Types].xml')!.async('string')).toContain('/xl/metadata.xml');
    expect(await zip.file('xl/_rels/workbook.xml.rels')!.async('string')).toContain('sheetMetadata');
    const { importXlsx } = await import('./reader');
    const back = await importXlsx(bytes);
    expect(back.sheets[0].cells.get('0:0')?.formulaInfo).toEqual({ type: 'array', ref: 'A1:A3', dynamic: true });
    expect(back.sheets[0].cells.get('0:1')?.formulaInfo).toEqual({ type: 'array', ref: 'B1' });
    expect(back.sheets[1].cells.get('0:0')?.formulaInfo).toEqual({ type: 'array', ref: 'A1:A2', dynamic: true });
  });

  it.each(['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A', '#GETTING_DATA', '#SPILL!', '#CALC!', '#FIELD!', '#BLOCKED!', '#UNKNOWN!', '#CONNECT!', '#PYTHON!', '#BUSY!'])(
    'writes the result %s of a formula (plain, array and cached-only) as an error value, not as text',
    async (error) => {
      const JSZip = (await import('jszip')).default;
      const bytes = await exportXlsx({
        sheets: [
          {
            name: 'A',
            cells: new Map([
              ['0:0', { value: error, formula: '1/0' }],
              ['0:1', { value: error, formula: 'SUM(A1:A2)', arrayRef: 'B1' }],
              ['0:2', { value: error, formula: '_xlfn.LET(_xlpm.x,1,_xlpm.x)', cachedOnly: true }],
              ['0:3', { value: error }],
            ]),
          },
        ],
      });
      const xml = await (await JSZip.loadAsync(bytes)).file('xl/worksheets/sheet1.xml')!.async('string');
      expect(xml).toContain(`<c r="A1" t="e"><f>1/0</f><v>${error.replace('&', '&amp;')}</v></c>`);
      expect(xml).toMatch(new RegExp(`<c r="B1" t="e"><f t="array" ref="B1">SUM\\(A1:A2\\)</f><v>`));
      expect(xml).toMatch(new RegExp(`<c r="C1" t="e"><f>_xlfn\\.LET\\(_xlpm\\.x,1,_xlpm\\.x\\)</f><v>`));
      // a plain text cell that reads like an error stays text
      expect(xml).toMatch(/<c r="D1" t="(s|inlineStr)"/);
      const { importXlsx } = await import('./reader');
      const back = await importXlsx(bytes);
      for (const key of ['0:0', '0:1', '0:2']) expect(back.sheets[0].cells.get(key)?.value).toBe(error);
    }
  );

  it('writes an error value inside an array range as an error cell (inArray), and the text of one outside as text', async () => {
    const JSZip = (await import('jszip')).default;
    const bytes = await exportXlsx({
      sheets: [{ name: 'A', cells: new Map([['0:0', { value: '#N/A', formula: '1+1', arrayRef: 'A1:A3' }], ['1:0', { value: '#N/A', inArray: true as const }], ['2:0', { value: 'x', inArray: true as const }], ['0:2', { value: '#N/A' }]]) }],
    });
    const xml = await (await JSZip.loadAsync(bytes)).file('xl/worksheets/sheet1.xml')!.async('string');
    expect(xml).toContain('<c r="A2" t="e"><v>#N/A</v></c>');
    expect(xml).toMatch(/<c r="A3" t="(s|inlineStr)"/);
    expect(xml).toMatch(/<c r="C1" t="(s|inlineStr)"/);
  });

  it('keeps a formula result that merely starts like an error as text', async () => {
    const JSZip = (await import('jszip')).default;
    const bytes = await exportXlsx({ sheets: [{ name: 'A', cells: new Map([['0:0', { value: '#N/A is text', formula: '"#N/A is text"' }], ['0:1', { value: 'x', formula: '"x"' }], ['0:2', { value: 3, formula: '1+2' }], ['0:3', { value: true, formula: 'TRUE' }]]) }] });
    const xml = await (await JSZip.loadAsync(bytes)).file('xl/worksheets/sheet1.xml')!.async('string');
    expect(xml).toMatch(/<c r="A1" t="str"><f>[^<]*<\/f><v>#N\/A is text<\/v><\/c>/);
    expect(xml).toContain('<c r="B1" t="str">');
    expect(xml).toContain('<c r="C1"><f>1+2</f><v>3</v></c>');
    expect(xml).toContain('<c r="D1" t="b">');
  });

  it('writes a number format code', async () => {
    const workbook = await readBack({
      sheets: [{ name: 'S', cells: new Map([['0:0', { value: 1234.5, numberFormat: { code: '#,##0.00' } }]]) }],
    });
    expect(workbook.worksheets[0].getCell(1, 1).numFmt).toBe('#,##0.00');
  });

  it('writes font/fill/alignment style', async () => {
    const workbook = await readBack({
      sheets: [
        {
          name: 'S',
          cells: new Map([
            [
              '0:0',
              {
                value: 'styled',
                style: {
                  bold: true,
                  italic: true,
                  fontColor: '#ff0000',
                  backgroundColor: '#00ff00',
                  horizontalAlign: 'center',
                  wrapText: true,
                },
              },
            ],
          ]),
        },
      ],
    });
    const cell = workbook.worksheets[0].getCell(1, 1);
    expect(cell.font?.bold).toBe(true);
    expect(cell.font?.italic).toBe(true);
    expect(cell.font?.color?.argb).toBe('FFFF0000');
    expect((cell.fill as ExcelJS.FillPattern).fgColor?.argb).toBe('FF00FF00');
    expect(cell.alignment?.horizontal).toBe('center');
    expect(cell.alignment?.wrapText).toBe(true);
  });

  it('writes borders', async () => {
    const workbook = await readBack({
      sheets: [
        {
          name: 'S',
          cells: new Map([
            ['0:0', { value: 1, style: { border: { top: { style: 'thick', color: '#000000' } } } }],
          ]),
        },
      ],
    });
    const border = workbook.worksheets[0].getCell(1, 1).border?.top;
    expect(border?.style).toBe('thick');
    expect(border?.color?.argb).toBe('FF000000');
  });

  it('writes merged ranges', async () => {
    const workbook = await readBack({
      sheets: [
        {
          name: 'S',
          cells: new Map([['0:0', { value: 'merged' }]]),
          mergedRanges: [{ startRow: 0, startCol: 0, endRow: 1, endCol: 1 }],
        },
      ],
    });
    expect(workbook.worksheets[0].getCell(2, 2).isMerged).toBe(true);
  });

  it('writes frozen panes', async () => {
    const workbook = await readBack({
      sheets: [{ name: 'S', cells: new Map(), frozenRows: 1, frozenCols: 2 }],
    });
    const view = workbook.worksheets[0].views[0];
    expect(view).toMatchObject({ state: 'frozen', xSplit: 2, ySplit: 1 });
  });

  it('writes hidden rows/columns', async () => {
    const workbook = await readBack({
      sheets: [
        {
          name: 'S',
          cells: new Map([['0:0', { value: 1 }]]),
          hiddenRows: new Set([0]),
          hiddenCols: new Set([0]),
        },
      ],
    });
    const ws = workbook.worksheets[0];
    expect(ws.getRow(1).hidden).toBe(true);
    expect(ws.getColumn(1).hidden).toBe(true);
  });

  it('writes multiple sheets in order', async () => {
    const workbook = await readBack({
      sheets: [
        { name: 'First', cells: new Map() },
        { name: 'Second', cells: new Map() },
      ],
    });
    expect(workbook.worksheets.map((ws) => ws.name)).toEqual(['First', 'Second']);
  });

  it('writes a hyperlink', async () => {
    const workbook = await readBack({
      sheets: [{ name: 'S', cells: new Map([['0:0', { value: 'Spindle', hyperlink: 'https://example.com' }]]) }],
    });
    const cell = workbook.worksheets[0].getCell(1, 1);
    expect(cell.text).toBe('Spindle');
    expect((cell.value as ExcelJS.CellHyperlinkValue).hyperlink).toBe('https://example.com');
  });
});

/** exceljs keeps a row's format in `style` (its typings leave it out). */
const rowStyle = (row: ExcelJS.Row): Partial<ExcelJS.Style> => (row as unknown as { style: Partial<ExcelJS.Style> }).style;

const sheetOf = (cells: Array<[string, import('@b32nio/spindle-shared/export/xlsx').SpreadsheetCell]>, extra: Partial<import('@b32nio/spindle-shared/export/xlsx').SpreadsheetSheet> = {}) =>
  ({ name: 'S', cells: new Map(cells), ...extra });

describe('exportXlsx: styles (S6)', () => {
  it('writes every border style per side with its colour', async () => {
    const styles = ['thin', 'hair', 'dotted', 'dashed', 'dashDot', 'dashDotDot', 'double', 'medium', 'mediumDashed', 'mediumDashDot', 'mediumDashDotDot', 'slantDashDot', 'thick'] as const;
    const wb = await readBack({
      sheets: [sheetOf(styles.map((style, i) => [`${i}:0`, { value: 1, style: { border: { top: { style, color: '#ff0000' }, left: { style, color: '#00ff00' }, bottom: { style } } } }]))],
    });
    styles.forEach((style, i) => {
      const border = wb.worksheets[0].getCell(i + 1, 1).border;
      expect(border?.top).toMatchObject({ style, color: { argb: 'FFFF0000' } });
      expect(border?.left).toMatchObject({ style, color: { argb: 'FF00FF00' } });
      expect(border?.bottom?.style).toBe(style);
      expect(border?.right).toBeUndefined();
    });
  });

  it('writes pattern fills with both colours, solid fills, underline variants, strike, indent and shrink-to-fit', async () => {
    const wb = await readBack({
      sheets: [
        sheetOf([
          ['0:0', { value: 1, style: { fillPattern: 'darkGrid', patternColor: '#112233', backgroundColor: '#445566' } }],
          ['1:0', { value: 1, style: { fillPattern: 'lightGray', patternColor: '#112233' } }],
          ['2:0', { value: 1, style: { backgroundColor: '#abcdef' } }],
          ['3:0', { value: 1, style: { underline: true, underlineStyle: 'double', strikethrough: true } }],
          ['4:0', { value: 1, style: { underline: true } }],
          ['5:0', { value: 1, style: { indent: 3, shrinkToFit: true, horizontalAlign: 'left' } }],
        ]),
      ],
    });
    const ws = wb.worksheets[0];
    expect(ws.getCell('A1').fill).toMatchObject({ pattern: 'darkGrid', fgColor: { argb: 'FF112233' }, bgColor: { argb: 'FF445566' } });
    expect(ws.getCell('A2').fill).toMatchObject({ pattern: 'lightGray', fgColor: { argb: 'FF112233' } });
    expect(ws.getCell('A3').fill).toMatchObject({ pattern: 'solid', fgColor: { argb: 'FFABCDEF' } });
    expect(ws.getCell('A4').font).toMatchObject({ underline: 'double', strike: true });
    expect(ws.getCell('A5').font?.underline).toBe(true);
    expect(ws.getCell('A6').alignment).toMatchObject({ indent: 3, shrinkToFit: true, horizontal: 'left' });
  });

  it('writes column and row default formats (a row with nothing else is written without a height) and the default sizes', async () => {
    const wb = await readBack({
      sheets: [
        sheetOf([['0:0', { value: 'x' }]], {
          columnStyles: new Map([[2, { style: { bold: true, backgroundColor: '#ffeecc' }, numberFormat: { code: '0.00' } }]]),
          rowStyles: new Map([[6, { style: { italic: true, border: { bottom: { style: 'dashDot' } } } }]]),
          defaultColumnWidth: 64,
          defaultRowHeight: 30,
        }),
      ],
    });
    const ws = wb.worksheets[0];
    expect(ws.getColumn(3).style).toMatchObject({ font: { bold: true }, numFmt: '0.00', fill: { fgColor: { argb: 'FFFFEECC' } } });
    expect(rowStyle(ws.getRow(7))).toMatchObject({ font: { italic: true }, border: { bottom: { style: 'dashDot' } } });
    expect(ws.getRow(7).height).toBeUndefined();
    expect(ws.properties.defaultColWidth).toBeCloseTo(8.43, 1);
    expect(ws.properties.defaultRowHeight).toBe(22.5);
    // the row's format without a height of its own, and a default format with no style
    const plain = await readBack({ sheets: [sheetOf([], { rowStyles: new Map([[2, { numberFormat: { code: '0%' } }]]) })] });
    expect(rowStyle(plain.worksheets[0].getRow(3))).toMatchObject({ numFmt: '0%' });
    expect(plain.worksheets[0].getRow(3).height).toBeUndefined();
  });

  it.each([[100], [120], [undefined]])('writes the sheet default width (%s px) for a column that has a format and no width', async (defaultWidth) => {
    const bytes = await exportXlsx({
      sheets: [sheetOf([['0:2', { value: 'x' }]], { columnStyles: new Map([[2, { style: { bold: true } }]]), defaultColumnWidth: defaultWidth })],
    });
    const again = (await importXlsx(bytes)).sheets[0];
    expect(again.columnWidths?.get(2)).toBe(defaultWidth ?? 64);
    expect(again.columnStyles?.get(2)?.style?.bold).toBe(true);
  });

  it('writes every part of a default format\'s style: font, fill, alignment and border', async () => {
    const wb = await readBack({
      sheets: [
        sheetOf([], {
          columnStyles: new Map([[0, { style: { bold: true, underline: true, underlineStyle: 'double', strikethrough: true, fontFamily: 'Arial', fontSize: 14, fontColor: '#112233', horizontalAlign: 'center', verticalAlign: 'top', wrapText: true, indent: 2, border: { top: { style: 'thin', color: '#445566' } } } }]]),
        }),
      ],
    });
    const col = wb.worksheets[0].getColumn(1).style;
    expect(col.font).toMatchObject({ bold: true, underline: 'double', strike: true, name: 'Arial', size: 14, color: { argb: 'FF112233' } });
    expect(col.alignment).toMatchObject({ horizontal: 'center', vertical: 'top', wrapText: true, indent: 2 });
    expect(col.border).toMatchObject({ top: { style: 'thin', color: { argb: 'FF445566' } } });
  });

  it.each([
    ['a zero', 0, 0],
    ['a negative', -6, -10],
    ['a huge', 1e9, 1e9],
    ['a NaN', NaN, NaN],
    ['an Infinity', Infinity, Infinity],
    ['one just over the limit', 7 * 255 + 5 + 7, 409.5 / 0.75 + 1],
  ])('does not write %s default size (Excel would repair the file): the sheet is written without one', async (_name, width, height) => {
    const wb = await readBack({ sheets: [sheetOf([['0:0', { value: 'x' }]], { defaultColumnWidth: width, defaultRowHeight: height })] });
    const ws = wb.worksheets[0];
    expect(ws.properties.defaultColWidth).toBeUndefined();
    expect(ws.properties.defaultRowHeight).not.toBe(height * 0.75);
    expect(ws.properties.defaultRowHeight === undefined || (ws.properties.defaultRowHeight > 0 && ws.properties.defaultRowHeight <= 409.5)).toBe(true);
  });

  it('writes the sizes at Excel\'s limits', async () => {
    const wb = await readBack({ sheets: [sheetOf([], { defaultColumnWidth: 7 * 255 + 5, defaultRowHeight: 409.5 / 0.75 })] });
    expect(wb.worksheets[0].properties.defaultColWidth).toBeCloseTo(255, 1);
    expect(wb.worksheets[0].properties.defaultRowHeight).toBe(409.5);
  });

  it('keeps the height of a row that has one and strips only the placeholder of a row that has none', async () => {
    const wb = await readBack({
      sheets: [
        sheetOf([['3:0', { value: 'x' }]], {
          rowHeights: new Map([[1, 40]]),
          rowStyles: new Map([[1, { numberFormat: { code: '0%' } }], [2, { numberFormat: { code: '0%' } }], [3, { numberFormat: { code: '0%' } }]]),
        }),
      ],
    });
    const ws = wb.worksheets[0];
    expect(ws.getRow(2).height).toBe(30);
    expect(ws.getRow(3).height).toBeUndefined();
    expect(ws.getRow(4).height).toBeUndefined();
    expect(ws.getCell('A4').value).toBe('x');
  });

  it('writes a format-only row and a dynamic array in one workbook', async () => {
    const wb = await readBack({
      sheets: [
        sheetOf([['0:0', { value: 1, formula: 'SEQUENCE(2)', dynamicArray: true, arrayRef: 'A1:A2' }]], { rowStyles: new Map([[5, { numberFormat: { code: '0%' } }]]) }),
      ],
    });
    expect(wb.worksheets[0].getRow(6).height).toBeUndefined();
  });
});

describe('exportXlsx: a style is written only with values the file format allows', () => {
  const HOSTILE = ['bogus"<x', '', 'SOLID', '__proto__', 'darkGrid" x="1', 'constructor'];

  async function stylesXml(input: SpreadsheetExportInput): Promise<string> {
    const zip = await JSZip.loadAsync(await exportXlsx(input));
    return zip.file('xl/styles.xml')!.async('string');
  }

  it.each(HOSTILE)('never writes the pattern name %j, the fill is the solid background or none', async (pattern) => {
    const xml = await stylesXml({ sheets: [sheetOf([['0:0', { value: 1, style: { fillPattern: pattern, patternColor: '#112233', backgroundColor: '#445566' } }]])] });
    expect(xml).not.toContain('bogus');
    expect(xml).not.toContain('SOLID');
    expect([...xml.matchAll(/patternType="([^"]*)"/g)].every((m) => ['none', 'gray125', 'solid'].includes(m[1]))).toBe(true);
    expect(xml).toContain('FF445566');
  });

  it.each([
    'mediumGray', 'darkGray', 'lightGray', 'darkHorizontal', 'darkVertical', 'darkDown', 'darkUp', 'darkGrid', 'darkTrellis',
    'lightHorizontal', 'lightVertical', 'lightDown', 'lightUp', 'lightGrid', 'lightTrellis', 'gray125', 'gray0625',
  ])('writes the pattern %s', async (pattern) => {
    const xml = await stylesXml({ sheets: [sheetOf([['0:0', { value: 1, style: { fillPattern: pattern, patternColor: '#112233' } }]])] });
    expect(xml).toContain(`patternType="${pattern}"`);
  });

  it.each([
    [1e9, 250], [251, 250], [250, 250], [3, 3], [2.9, 2], [-4, 0], [NaN, 0], [Infinity, 0],
  ])('writes the indent %p as %p', async (indent, written) => {
    const xml = await stylesXml({ sheets: [sheetOf([['0:0', { value: 1, style: { indent, horizontalAlign: 'left' } }]])] });
    const found = /indent="(\d+)"/.exec(xml);
    if (written === 0) expect(found === null || found[1] === '0').toBe(true);
    else expect(found![1]).toBe(String(written));
  });

  it.each([[0], [-1], [409.5], [1e9], [NaN], [Infinity]])('leaves out the font size %p', async (size) => {
    const xml = await stylesXml({ sheets: [sheetOf([['0:0', { value: 1, style: { fontSize: size, bold: true } }]])] });
    expect(xml).not.toMatch(/<sz val="(0|-1|409\.5|1000000000|NaN|Infinity)"/);
  });

  it('writes a font size at the limits', async () => {
    const xml = await stylesXml({ sheets: [sheetOf([['0:0', { value: 1, style: { fontSize: 1 } }], ['0:1', { value: 1, style: { fontSize: 409 } }]])] });
    expect(xml).toContain('<sz val="1"/>');
    expect(xml).toContain('<sz val="409"/>');
  });

  it.each([['bogus"<x'], ['#12'], ['#12345'], ['red'], [''], ['#gggggg'], ['#1234567']])('leaves out the colour %j (font, fill, pattern and border)', async (color) => {
    const xml = await stylesXml({
      sheets: [
        sheetOf([['0:0', { value: 1, style: { fontColor: color, backgroundColor: color, fillPattern: 'darkGrid', patternColor: color, border: { top: { style: 'thin', color } } } }]]),
      ],
    });
    expect(xml).not.toContain('bogus');
    expect(xml).not.toMatch(/rgb="[^"]*[^0-9A-F"][^"]*"/);
    expect(xml).toMatch(/<top style="thin"\/>/);
  });

  it('writes #rgb and #aarrggbb colours', async () => {
    const xml = await stylesXml({ sheets: [sheetOf([['0:0', { value: 1, style: { fontColor: '#abc', backgroundColor: '80112233' } }]])] });
    expect(xml).toContain('rgb="FFAABBCC"');
    expect(xml).toContain('rgb="80112233"');
  });

  it('writes a border of an unknown kind as thin, and an unknown underline kind as a single one', async () => {
    const xml = await stylesXml({
      sheets: [sheetOf([['0:0', { value: 1, style: { underline: true, underlineStyle: 'wavy' as never, border: { left: { style: 'zigzag' as never } } } }]])],
    });
    expect(xml).toContain('<left style="thin"');
    expect(xml).toContain('<u/>');
    expect(xml).not.toContain('zigzag');
  });

  it('leaves out an alignment that is not one of the file format\'s, and a rotation that is no number or out of range', async () => {
    const xml = await stylesXml({
      sheets: [
        sheetOf([
          ['0:0', { value: 1, style: { horizontalAlign: 'justify' as never, verticalAlign: 'baseline' as never, textRotation: NaN } }],
          ['0:1', { value: 1, style: { textRotation: 1e9 } }],
          ['0:2', { value: 1, style: { textRotation: -1e9 } }],
          ['0:3', { value: 1, style: { textRotation: 30.4 } }],
        ]),
      ],
    });
    expect(xml).not.toContain('justify');
    expect(xml).not.toContain('baseline');
    expect(xml).not.toContain('NaN');
    expect([...xml.matchAll(/textRotation="(-?\d+)"/g)].map((m) => m[1]).sort()).toEqual(['180', '30', '90']);
  });
});
