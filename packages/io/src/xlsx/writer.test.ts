import JSZip from 'jszip';
import { exportXlsx as exportRaw } from './writer';
import { importXlsx } from './reader';
import { validateXlsxPackage } from './validate-package';
import type { SpreadsheetExportInput, SpreadsheetImportResult } from '@b32nio/spindle-shared/export/xlsx';

/** Every package these tests write is checked structurally (validate-package.ts) as well as read back. */
const exportXlsx = async (input: SpreadsheetExportInput): Promise<Uint8Array> => {
  const bytes = await exportRaw(input);
  expect(await validateXlsxPackage(bytes)).toEqual([]);
  return bytes;
};

/** Writes the workbook and reads it back with the package's own reader. */
async function readBack(input: SpreadsheetExportInput): Promise<SpreadsheetImportResult> {
  return importXlsx(await exportXlsx(input));
}

const partOf = async (bytes: Uint8Array, name: string): Promise<string> => (await JSZip.loadAsync(bytes)).file(name)!.async('string');
const unescape = (text: string): string => text.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&amp;/g, '&');
/** The formula text of each cell that has one, by address, as the file has it. */
const formulasOf = (xml: string): Record<string, string> => Object.fromEntries([...xml.matchAll(/<c r="([A-Z]+\d+)"[^>]*><f[^>]*>([^<]*)<\/f>/g)].map((m) => [m[1], unescape(m[2])]));
/** The attributes of a row's element (`<row r="7" ...>`), `undefined` when the sheet has no such row. */
const rowTag = (xml: string, row: number): string | undefined => new RegExp(`<row r="${row}"[^>]*>`).exec(xml)?.[0];

describe('exportXlsx', () => {
  it('opens on the active sheet', async () => {
    const sheets = ['A', 'B', 'C'].map((name) => ({ name, cells: new Map([['0:0', { value: name }]]) }));
    const bytes = await exportXlsx({ sheets, activeSheetIndex: 2 });
    expect(await partOf(bytes, 'xl/workbook.xml')).toContain('activeTab="2"');
    expect((await importXlsx(bytes)).activeSheetIndex).toBe(2);
  });

  it('defaults to the first sheet and clamps an out-of-range index', async () => {
    const sheets = ['A', 'B'].map((name) => ({ name, cells: new Map([['0:0', { value: name }]]) }));
    expect((await readBack({ sheets })).activeSheetIndex ?? 0).toBe(0);
    expect(await partOf(await exportXlsx({ sheets }), 'xl/workbook.xml')).toContain('activeTab="0"');
    expect(await partOf(await exportXlsx({ sheets, activeSheetIndex: 9 }), 'xl/workbook.xml')).toContain('activeTab="1"');
    expect(await partOf(await exportXlsx({ sheets, activeSheetIndex: -3 }), 'xl/workbook.xml')).toContain('activeTab="0"');
    expect(await partOf(await exportXlsx({ sheets, activeSheetIndex: 0.5 }), 'xl/workbook.xml')).toContain('activeTab="0"');
  });

  it('writes plain values of every supported type', async () => {
    const back = await readBack({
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
    const sheet = back.sheets[0];
    expect(sheet.name).toBe('Sheet1');
    expect(sheet.cells.get('0:0')?.value).toBe('hello');
    expect(sheet.cells.get('0:1')?.value).toBe(42);
    expect(sheet.cells.get('0:2')?.value).toBe(true);
    // a cell with nothing in it (and no format) is not written
    expect(sheet.cells.has('1:0')).toBe(false);
  });

  it('writes a formula with its cached result', async () => {
    const bytes = await exportXlsx({ sheets: [{ name: 'S', cells: new Map([['0:0', { value: 3, formula: 'SUM(A2:A3)' }]]) }] });
    expect(formulasOf(await partOf(bytes, 'xl/worksheets/sheet1.xml'))).toEqual({ A1: 'SUM(A2:A3)' });
    const cell = (await importXlsx(bytes)).sheets[0].cells.get('0:0');
    expect(cell?.formula).toBe('SUM(A2:A3)');
    expect(cell?.value).toBe(3);
  });

  it('writes the prefixes the file format needs on a formula, unless it is cached-only (written as it came)', async () => {
    const bytes = await exportXlsx({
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
    expect(formulasOf(await partOf(bytes, 'xl/worksheets/sheet1.xml'))).toEqual({
      A1: '_xlfn.IFS(A2>1,"x",TRUE,"y")',
      B1: '_xlfn.SINGLE(A1:A2)',
      C1: '_xlfn.LET(_xlpm.x,1,_xlpm.x)',
      D1: '_xlfn.LET(_xlpm.x,1,_xlpm.x)',
      E1: 'IFS(1,2)',
    });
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
    const back = await readBack({
      sheets: [{ name: 'S', cells: new Map([['0:0', { value: 1234.5, numberFormat: { code: '#,##0.00' } }]]) }],
    });
    expect(back.sheets[0].cells.get('0:0')?.numberFormat?.code).toBe('#,##0.00');
  });

  it('writes font/fill/alignment style', async () => {
    const back = await readBack({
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
    expect(back.sheets[0].cells.get('0:0')?.style).toMatchObject({ bold: true, italic: true, fontColor: '#ff0000', backgroundColor: '#00ff00', horizontalAlign: 'center', wrapText: true });
  });

  it('writes borders', async () => {
    const back = await readBack({
      sheets: [
        {
          name: 'S',
          cells: new Map([
            ['0:0', { value: 1, style: { border: { top: { style: 'thick', color: '#000000' } } } }],
          ]),
        },
      ],
    });
    expect(back.sheets[0].cells.get('0:0')?.style?.border?.top).toEqual({ style: 'thick', color: '#000000' });
  });

  it('writes merged ranges', async () => {
    const bytes = await exportXlsx({
      sheets: [
        {
          name: 'S',
          cells: new Map([['0:0', { value: 'merged' }]]),
          mergedRanges: [{ startRow: 0, startCol: 0, endRow: 1, endCol: 1 }],
        },
      ],
    });
    expect(await partOf(bytes, 'xl/worksheets/sheet1.xml')).toContain('<mergeCells count="1"><mergeCell ref="A1:B2"/></mergeCells>');
    expect((await importXlsx(bytes)).sheets[0].mergedRanges).toEqual([{ startRow: 0, startCol: 0, endRow: 1, endCol: 1 }]);
  });

  it('writes frozen panes', async () => {
    const bytes = await exportXlsx({ sheets: [{ name: 'S', cells: new Map(), frozenRows: 1, frozenCols: 2 }] });
    expect(await partOf(bytes, 'xl/worksheets/sheet1.xml')).toContain('<pane xSplit="2" ySplit="1" topLeftCell="C2" activePane="bottomRight" state="frozen"/>');
    const sheet = (await importXlsx(bytes)).sheets[0];
    expect([sheet.frozenRows, sheet.frozenCols]).toEqual([1, 2]);
  });

  it('writes hidden rows/columns', async () => {
    const back = await readBack({
      sheets: [
        {
          name: 'S',
          cells: new Map([['0:0', { value: 1 }]]),
          hiddenRows: new Set([0]),
          hiddenCols: new Set([0]),
        },
      ],
    });
    expect([...(back.sheets[0].hiddenRows ?? [])]).toEqual([0]);
    expect([...(back.sheets[0].hiddenCols ?? [])]).toEqual([0]);
  });

  it('writes multiple sheets in order', async () => {
    const back = await readBack({
      sheets: [
        { name: 'First', cells: new Map() },
        { name: 'Second', cells: new Map() },
      ],
    });
    expect(back.sheets.map((s) => s.name)).toEqual(['First', 'Second']);
  });

  it('writes a hyperlink', async () => {
    const back = await readBack({
      sheets: [{ name: 'S', cells: new Map([['0:0', { value: 'Spindle', hyperlink: 'https://example.com' }]]) }],
    });
    const cell = back.sheets[0].cells.get('0:0');
    expect(cell?.value).toBe('Spindle');
    expect(cell?.hyperlink).toBe('https://example.com');
  });
});

const sheetOf = (cells: Array<[string, import('@b32nio/spindle-shared/export/xlsx').SpreadsheetCell]>, extra: Partial<import('@b32nio/spindle-shared/export/xlsx').SpreadsheetSheet> = {}) =>
  ({ name: 'S', cells: new Map(cells), ...extra });

describe('exportXlsx: styles (S6)', () => {
  it('writes every border style per side with its colour', async () => {
    const styles = ['thin', 'hair', 'dotted', 'dashed', 'dashDot', 'dashDotDot', 'double', 'medium', 'mediumDashed', 'mediumDashDot', 'mediumDashDotDot', 'slantDashDot', 'thick'] as const;
    const back = await readBack({
      sheets: [sheetOf(styles.map((style, i) => [`${i}:0`, { value: 1, style: { border: { top: { style, color: '#ff0000' }, left: { style, color: '#00ff00' }, bottom: { style } } } }]))],
    });
    styles.forEach((style, i) => {
      const border = back.sheets[0].cells.get(`${i}:0`)?.style?.border;
      expect(border?.top).toEqual({ style, color: '#ff0000' });
      expect(border?.left).toEqual({ style, color: '#00ff00' });
      expect(border?.bottom?.style).toBe(style);
      expect(border?.right).toBeUndefined();
    });
  });

  it('writes pattern fills with both colours, solid fills, underline variants, strike, indent and shrink-to-fit', async () => {
    const back = await readBack({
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
    const style = (key: string) => back.sheets[0].cells.get(key)?.style;
    expect(style('0:0')).toMatchObject({ fillPattern: 'darkGrid', patternColor: '#112233', backgroundColor: '#445566' });
    expect(style('1:0')).toMatchObject({ fillPattern: 'lightGray', patternColor: '#112233' });
    expect(style('2:0')).toMatchObject({ backgroundColor: '#abcdef' });
    expect(style('2:0')?.fillPattern).toBeUndefined();
    expect(style('3:0')).toMatchObject({ underline: true, underlineStyle: 'double', strikethrough: true });
    expect(style('4:0')?.underline).toBe(true);
    expect(style('4:0')?.underlineStyle).toBeUndefined();
    expect(style('5:0')).toMatchObject({ indent: 3, shrinkToFit: true, horizontalAlign: 'left' });
  });

  it('writes column and row default formats (a row with nothing else is written without a height) and the default sizes', async () => {
    const bytes = await exportXlsx({
      sheets: [
        sheetOf([['0:0', { value: 'x' }]], {
          columnStyles: new Map([[2, { style: { bold: true, backgroundColor: '#ffeecc' }, numberFormat: { code: '0.00' } }]]),
          rowStyles: new Map([[6, { style: { italic: true, border: { bottom: { style: 'dashDot' } } } }]]),
          defaultColumnWidth: 64,
          defaultRowHeight: 30,
        }),
      ],
    });
    const sheet = (await importXlsx(bytes)).sheets[0];
    expect(sheet.columnStyles?.get(2)).toMatchObject({ style: { bold: true, backgroundColor: '#ffeecc' }, numberFormat: { code: '0.00' } });
    expect(sheet.rowStyles?.get(6)).toMatchObject({ style: { italic: true, border: { bottom: { style: 'dashDot' } } } });
    const xml = await partOf(bytes, 'xl/worksheets/sheet1.xml');
    // (the row is written with its format and no height: the sheet's default one applies)
    expect(rowTag(xml, 7)).toMatch(/^<row r="7" s="\d+" customFormat="1"\/>$/);
    expect(xml).toContain('<sheetFormatPr defaultColWidth="8.43" defaultRowHeight="22.5" customHeight="1"/>');
    expect([sheet.defaultColumnWidth, sheet.defaultRowHeight]).toEqual([64, 30]);
    // the row's format without a height of its own, and a default format with no style
    const plain = await exportXlsx({ sheets: [sheetOf([], { rowStyles: new Map([[2, { numberFormat: { code: '0%' } }]]) })] });
    expect((await importXlsx(plain)).sheets[0].rowStyles?.get(2)).toMatchObject({ numberFormat: { code: '0%' } });
    expect(rowTag(await partOf(plain, 'xl/worksheets/sheet1.xml'), 3)).not.toContain('ht=');
  });

  // a column that has a format and no width of its own gets the sheet's default width (the file format wants one), or the editor's 100 px
  it.each([[100, 100], [120, 120], [undefined, 100]])('writes the sheet default width (%s px) for a column that has a format and no width', async (defaultWidth, written) => {
    const bytes = await exportXlsx({
      sheets: [sheetOf([['0:2', { value: 'x' }]], { columnStyles: new Map([[2, { style: { bold: true } }]]), defaultColumnWidth: defaultWidth })],
    });
    const again = (await importXlsx(bytes)).sheets[0];
    expect(again.columnWidths?.get(2)).toBe(written);
    expect(again.columnStyles?.get(2)?.style?.bold).toBe(true);
    // the column is not marked as one with a width of its own
    expect(await partOf(bytes, 'xl/worksheets/sheet1.xml')).not.toContain('customWidth');
  });

  it('writes every part of a default format\'s style: font, fill, alignment and border', async () => {
    const back = await readBack({
      sheets: [
        sheetOf([], {
          columnStyles: new Map([[0, { style: { bold: true, underline: true, underlineStyle: 'double', strikethrough: true, fontFamily: 'Arial', fontSize: 14, fontColor: '#112233', horizontalAlign: 'center', verticalAlign: 'top', wrapText: true, indent: 2, border: { top: { style: 'thin', color: '#445566' } } } }]]),
        }),
      ],
    });
    expect(back.sheets[0].columnStyles?.get(0)?.style).toMatchObject({
      bold: true, underline: true, underlineStyle: 'double', strikethrough: true, fontFamily: 'Arial', fontSize: 14, fontColor: '#112233',
      horizontalAlign: 'center', verticalAlign: 'top', wrapText: true, indent: 2, border: { top: { style: 'thin', color: '#445566' } },
    });
  });

  it.each([
    ['a zero', 0, 0],
    ['a negative', -6, -10],
    ['a huge', 1e9, 1e9],
    ['a NaN', NaN, NaN],
    ['an Infinity', Infinity, Infinity],
    ['one just over the limit', 7 * 255 + 5 + 7, 409.5 / 0.75 + 1],
  ])('does not write %s default size (outside what the file format holds): the sheet is written without one, and says so', async (_name, width, height) => {
    const warnings: string[] = [];
    const bytes = await exportXlsx({ sheets: [sheetOf([['0:0', { value: 'x' }]], { defaultColumnWidth: width, defaultRowHeight: height })], onWarning: (m) => warnings.push(m) });
    expect(await partOf(bytes, 'xl/worksheets/sheet1.xml')).toContain('<sheetFormatPr defaultRowHeight="15"/>');
    const sheet = (await importXlsx(bytes)).sheets[0];
    expect(sheet.defaultColumnWidth).toBeUndefined();
    expect(warnings).toEqual(["2 size, frozen pane or colour setting(s) were left out of the file: outside what the file format holds."]);
  });

  it('writes the sizes at Excel\'s limits', async () => {
    const bytes = await exportXlsx({ sheets: [sheetOf([], { defaultColumnWidth: 7 * 255 + 5, defaultRowHeight: 409.5 / 0.75 })] });
    expect(await partOf(bytes, 'xl/worksheets/sheet1.xml')).toContain('<sheetFormatPr defaultColWidth="255" defaultRowHeight="409.5" customHeight="1"/>');
  });

  it('keeps the height of a row that has one and writes none for a row that has none', async () => {
    const bytes = await exportXlsx({
      sheets: [
        sheetOf([['3:0', { value: 'x' }]], {
          rowHeights: new Map([[1, 40]]),
          rowStyles: new Map([[1, { numberFormat: { code: '0%' } }], [2, { numberFormat: { code: '0%' } }], [3, { numberFormat: { code: '0%' } }]]),
        }),
      ],
    });
    const xml = await partOf(bytes, 'xl/worksheets/sheet1.xml');
    expect(rowTag(xml, 2)).toMatch(/ ht="30" customHeight="1"/);
    expect(rowTag(xml, 3)).not.toContain('ht=');
    expect(rowTag(xml, 4)).not.toContain('ht=');
    expect((await importXlsx(bytes)).sheets[0].cells.get('3:0')?.value).toBe('x');
  });

  it('writes a format-only row and a dynamic array in one workbook', async () => {
    const bytes = await exportXlsx({
      sheets: [
        sheetOf([['0:0', { value: 1, formula: 'SEQUENCE(2)', dynamicArray: true, arrayRef: 'A1:A2' }]], { rowStyles: new Map([[5, { numberFormat: { code: '0%' } }]]) }),
      ],
    });
    const xml = await partOf(bytes, 'xl/worksheets/sheet1.xml');
    expect(rowTag(xml, 6)).not.toContain('ht=');
    expect(xml).toContain('cm="1"');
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

describe('exportXlsx: a workbook that is not as the editor has it, and what the writer leaves out and says so', () => {
  const run = async (input: SpreadsheetExportInput): Promise<{ bytes: Uint8Array; warnings: string[] }> => {
    const warnings: string[] = [];
    const bytes = await exportXlsx({ ...input, onWarning: (m) => warnings.push(m) });
    return { bytes, warnings };
  };
  const one = (cells: Array<[string, import('@b32nio/spindle-shared/export/xlsx').SpreadsheetCell]>, extra = {}) => ({ sheets: [sheetOf(cells, extra)] });

  it('writes one empty sheet for a workbook with no sheet, sheets that are not a list, or an input that is not an object', async () => {
    for (const input of [{ sheets: [] }, {}, { sheets: 'x' }, { sheets: [null, 5, 'x'] }, null, undefined, 5]) {
      const bytes = await exportXlsx(input as never);
      expect((await importXlsx(bytes)).sheets.map((s) => s.name)).toEqual(['Sheet1']);
    }
    // a model that is not an object is left out, the others are written
    expect((await readBack({ sheets: [null, { name: 'A', cells: new Map() }, 5] as never })).sheets.map((s) => s.name)).toEqual(['A']);
    // no onWarning that is a function: nothing to call
    expect(await exportXlsx({ sheets: [sheetOf([['x', { value: 1 }]])], onWarning: 'no' as never })).toBeInstanceOf(Uint8Array);
  });

  it('writes at most 65,000 sheets and says how many were left out', async () => {
    const empty = { name: '', cells: new Map() };
    const sheets = Array.from({ length: 65_001 }, (_, i) => ({ ...empty, name: `s${i}` }));
    const { bytes, warnings } = await run({ sheets });
    expect(warnings).toEqual(['1 sheet(s) were left out of the file (at most 65000 are written).']);
    const workbook = await partOf(bytes, 'xl/workbook.xml');
    expect(workbook.match(/<sheet /g)).toHaveLength(65_000);
    expect(workbook).not.toContain('name="s65000"');
  }, 180_000);

  it('renames a sheet whose name the file format does not allow, one warning for each of the first twenty and one for the rest', async () => {
    const { bytes, warnings } = await run({ sheets: Array.from({ length: 25 }, () => ({ name: `a:${'b'.repeat(80)}`, cells: new Map() })) });
    expect(warnings).toHaveLength(21);
    expect(warnings[0]).toBe(`The sheet "a:${'b'.repeat(62)}" is named "a_${'b'.repeat(29)}" in the file: a name has at most 31 characters, none of [ ] : * ? / \\, no apostrophe at either end, is not "History" and differs from every other name in upper and lower case.`);
    expect(warnings[1]).toContain(`is named "a_${'b'.repeat(25)} (2)" in the file`);
    expect(warnings[20]).toBe('5 more sheets were renamed in the file in the same way.');
    expect((await importXlsx(bytes)).sheets).toHaveLength(25);
  });

  it('names each formula over 8,192 characters with the id the import reports the limit under, the sheet (as the file names it) and the cell, the first ten one by one and then a count', async () => {
    const long = `"${'a'.repeat(8200)}"`;
    const cell = (row: number): [string, { value: number; formula: string }] => [`${row}:1`, { value: 1, formula: long }];
    const warnings: string[] = [];
    const bytes = await exportXlsx({
      sheets: [
        { name: 'Data', cells: new Map([cell(0), cell(4), ['9:9', { value: 2, formula: '1+1' }]]) },
        { name: 'a:b', cells: new Map(Array.from({ length: 10 }, (_, i) => cell(i))) },
      ],
      onWarning: (m) => warnings.push(m),
    });
    const sizes = warnings.filter((m) => m.includes('xlsx.package.sizeLimit'));
    // the sheets keep their own order, the cells theirs: row by row
    expect(sizes.slice(0, 3)).toEqual([
      'xlsx.package.sizeLimit: the formula of cell B1 on the sheet "Data" has 8,202 characters, over the 8,192 a file holds, and was written as its value only.',
      'xlsx.package.sizeLimit: the formula of cell B5 on the sheet "Data" has 8,202 characters, over the 8,192 a file holds, and was written as its value only.',
      'xlsx.package.sizeLimit: the formula of cell B1 on the sheet "a_b" has 8,202 characters, over the 8,192 a file holds, and was written as its value only.',
    ]);
    expect(sizes).toHaveLength(11);
    expect(sizes[10]).toBe('xlsx.package.sizeLimit: 2 more formula(s) over 8,192 characters were written as their value only (the first 10 are named above).');
    expect(sizes.every((m) => m.startsWith('xlsx.package.sizeLimit: '))).toBe(true);
    // the other formula is still a formula, and nothing else is said about these
    expect(warnings.filter((m) => !m.includes('xlsx.package.sizeLimit'))).toEqual([expect.stringContaining('"a:b" is named "a_b" in the file')]);
    const zip = await JSZip.loadAsync(bytes);
    expect(await zip.file('xl/worksheets/sheet1.xml')!.async('string')).toContain('<f>1+1</f>');
    expect(await zip.file('xl/worksheets/sheet1.xml')!.async('string')).not.toContain(long);
  });

  it('says, without the id, how many formulas were written as their value because they have no text or a character the file cannot hold', async () => {
    const warnings: string[] = [];
    await exportXlsx({ sheets: [{ name: 'S', cells: new Map([['0:0', { value: 1, formula: '"a\u0001"' }], ['1:0', { value: 2, formula: '=' }], ['2:0', { value: 3, formula: '1+2' }]]) }], onWarning: (m) => warnings.push(m) });
    expect(warnings).toEqual(['2 formula(s) were written as their value only: they have no text or a character the file format cannot hold.']);
  });

  it('says what it left out of the cells and the sheet, each kind once with its count', async () => {
    const cells: Array<[string, import('@b32nio/spindle-shared/export/xlsx').SpreadsheetCell]> = [
      ['0:0', { value: 'ok' }],
      ['x:y', { value: 1 }],
      ['1048576:0', { value: 1 }],
      ['1:0', { value: 'x'.repeat(32_768) }],
      ['2:0', { value: NaN }],
      ['2:1', { value: -1e-320 }],
      ['2:2', { value: 1e308 }],
      ['2:3', { value: 'a\uD800' }],
      ['3:0', { value: 1, formula: `SUM(${'1,'.repeat(5000)}1)` }],
      ['4:0', { value: 1, formula: 'A1', arrayRef: 'B5:B6' }],
      ['5:0', { value: 1, formula: 'A1', arrayRef: 'A6:B7' }],
      ['5:1', { value: 1, formula: 'A1', arrayRef: 'B6:C7' }],
    ];
    const { bytes, warnings } = await run(one(cells, { mergedRanges: [{ startRow: 9, startCol: 0, endRow: 10, endCol: 1 }, { startRow: 10, startCol: 1, endRow: 11, endCol: 2 }, { startRow: 0, startCol: 5, endRow: 0, endCol: 5 }], defaultColumnWidth: -1 }));
    expect(warnings).toEqual([
      '2 cell(s) were left out of the file: not a position of the sheet (rows 1 to 1,048,576, columns A to XFD).',
      "1 text(s) were cut at Excel's limit of 32,767 characters.",
      '1 number(s) that are not finite were written as #NUM!.',
      "2 number(s) outside Excel's range were changed: a magnitude under 2.2251E-308 is written as 0, one over 9.99999999999999E+307 as #NUM!.",
      '1 text(s) had a lone surrogate half (half of a character, not valid text): it was left out.',
      'xlsx.package.sizeLimit: the formula of cell A4 on the sheet "S" has 10,006 characters, over the 8,192 a file holds, and was written as its value only.',
      '2 array formula(s) were written as plain formulas: their range is not valid, does not start at the cell, or meets another.',
      '2 merged range(s) were left out of the file: not a range of the sheet, one cell, or overlapping another.',
      '1 size, frozen pane or colour setting(s) were left out of the file: outside what the file format holds.',
    ]);
    const sheet = (await importXlsx(bytes)).sheets[0];
    expect(sheet.cells.get('0:0')?.value).toBe('ok');
    expect(sheet.mergedRanges).toEqual([{ startRow: 9, startCol: 0, endRow: 10, endCol: 1 }]);
  });

  it('says how many cell formats lost their number format (a workbook holds 200 custom ones), and how many were not written (64,000 at most)', async () => {
    const codes = Array.from({ length: 205 }, (_, i) => [`${i}:0`, { value: 1, numberFormat: { code: `0"n${i}"` } }] as [string, import('@b32nio/spindle-shared/export/xlsx').SpreadsheetCell]);
    const first = await run(one(codes));
    expect(first.warnings).toEqual(['5 cell format(s) were written without their number format: a workbook holds at most 200 custom number formats (or the code has a character the file format cannot hold, or is over 255 characters).']);
    const colors = Array.from({ length: 64_050 }, (_, i) => [`${i}:0`, { value: 1, style: { backgroundColor: `#${(i + 1).toString(16).padStart(6, '0')}` } }] as [string, import('@b32nio/spindle-shared/export/xlsx').SpreadsheetCell]);
    const second = await run(one(colors));
    expect(second.warnings).toEqual(['51 cell format(s) were not written: a workbook holds at most 64000; those cells have the default format.']);
    expect(await partOf(second.bytes, 'xl/styles.xml')).toContain('<cellXfs count="64000">');
  }, 180_000);
});
