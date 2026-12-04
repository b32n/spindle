import JSZip from 'jszip';
import { buildXlsx, readXlsx, type XlsxSpec } from './xlsx-package';
import { exportXlsx } from '../writer';
import { importXlsx } from '../reader';

// The reader and the builder the e2e specs use on the files the app downloads and opens (`xlsx-package.ts` here, which `e2e/support/xlsx-package.ts` gives the specs, and which replaced the `exceljs` calls of
// the specs, S14). The specs assert through them, so a wrong reader would hide a wrong file: they are tested here, on what the writer writes, on what the
// builder builds (the reader of the app reads it) and on hand-made parts with every shape of cell the reader tells apart.

const pack = async (parts: Record<string, string>): Promise<Uint8Array> => {
  const zip = new JSZip();
  for (const [name, data] of Object.entries(parts)) zip.file(name, data);
  return zip.generateAsync({ type: 'uint8array' });
};
const NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet';
const book = (sheets: string, extra = ''): Record<string, string> => ({
  'xl/workbook.xml': `<workbook ${NS}><bookViews><workbookView activeTab="1"/></bookViews><sheets>${sheets}</sheets>${extra}</workbook>`,
  'xl/_rels/workbook.xml.rels': `<Relationships xmlns="x"><Relationship Id="rId1" Type="${REL}" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${REL}" Target="/xl/worksheets/sheet2.xml"/><Relationship Id="rId3" Type="${REL}" Target="worksheets/sheet3.xml"/></Relationships>`,
});

describe('readXlsx on a file the writer wrote', () => {
  it('reads cells, formulas with their results, styles, number formats, merges, panes, widths, names, the active tab and hidden sheets', async () => {
    const bytes = await exportXlsx({
      sheets: [
        {
          name: 'Sales & <Costs>',
          cells: new Map([
            ['0:0', { value: 'Name', style: { bold: true, italic: true, underline: true, fontColor: '#FF0000', backgroundColor: '#00FF00', horizontalAlign: 'center' } }],
            ['0:1', { value: 1234.5, numberFormat: { code: '0.000' } }],
            ['1:0', { value: true }],
            ['1:1', { value: 3, formula: '=A1+2' }],
            ['2:0', { value: 'x < y & "z"', formula: 'UPPER("x < y")' }],
            ['2:1', { value: 'it\'s' }],
            ['3:0', { value: '#DIV/0!', formula: '1/0' }],
          ] as never),
          mergedRanges: [{ startRow: 5, startCol: 0, endRow: 5, endCol: 2 }],
          columnWidths: new Map([[0, 120], [2, 64]]),
          frozenRows: 1,
          frozenCols: 2,
        },
        { name: 'Second', cells: new Map() },
        { name: 'Hidden', cells: new Map(), visibility: 'hidden' },
      ] as never,
      activeSheetIndex: 1,
      definedNames: [{ name: 'Total', formula: "'Sales & <Costs>'!$B$1" }, { name: 'Local', formula: 'Hidden!$A$1', sheetIndex: 2 }] as never,
    } as never);
    const file = await readXlsx(bytes);
    expect(file.sheetNames).toEqual(['Sales & <Costs>', 'Second', 'Hidden']);
    expect(file.sheets.map((s) => s.state)).toEqual(['visible', 'visible', 'hidden']);
    expect(file.activeTab).toBe(1);
    const sheet = file.sheet('Sales & <Costs>');
    expect(sheet.cell('A1')).toMatchObject({ value: 'Name', bold: true, italic: true, underline: true, fontColor: 'ffff0000', fillColor: 'ff00ff00', horizontal: 'center', formula: undefined });
    expect(sheet.cell('B1')).toMatchObject({ value: 1234.5, numFmt: '0.000', bold: false, italic: false, underline: false });
    expect(sheet.cell('A2').value).toBe(true);
    expect(sheet.cell('B2')).toMatchObject({ value: undefined, formula: 'A1+2', result: 3 });
    expect(sheet.cell('A3')).toMatchObject({ formula: 'UPPER("x < y")', result: 'x < y & "z"' });
    expect(sheet.cell('B3').value).toBe("it's");
    expect(sheet.cell('A4')).toMatchObject({ formula: '1/0', result: '#DIV/0!' });
    expect(sheet.cell('Z99')).toMatchObject({ value: undefined, formula: undefined, bold: false });
    expect(sheet.merges).toEqual(['A6:C6']);
    expect(sheet.frozen).toEqual({ xSplit: 2, ySplit: 1 });
    expect(sheet.colWidth(1)).toBeGreaterThan(10);
    expect(sheet.colWidth(2)).toBeUndefined();
    expect(sheet.colWidth(3)).toBeGreaterThan(5);
    expect(sheet.rowCount).toBe(4);
    expect(file.sheet('Hidden').frozen).toBeUndefined();
    expect(file.sheet('Hidden').rowCount).toBe(0);
    expect(file.definedNames).toEqual(expect.arrayContaining([{ name: 'Total', localSheetId: undefined, value: "'Sales & <Costs>'!$B$1" }, { name: 'Local', localSheetId: 2, value: 'Hidden!$A$1' }]));
    expect(() => file.sheet('Nope')).toThrow('no sheet "Nope" in ["Sales & <Costs>","Second","Hidden"]');
  });
});

describe('readXlsx on hand-made parts', () => {
  it('reads every kind of cell: shared, inline and formula strings, booleans, errors, numbers, an empty cell, an entity', async () => {
    const sheet = `<worksheet ${NS}><sheetData><row r="1">` +
      '<c r="A1" t="s"><v>1</v></c><c r="B1" t="inlineStr"><is><t>in&#233;l &amp; &#x41;</t></is></c><c r="C1" t="inlineStr"/><c r="D1" t="b"><v>0</v></c>' +
      '<c r="E1" t="e"><v>#N/A</v></c><c r="F1"><v>-2.5</v></c><c r="G1"/><c r="H1" t="str"><f>"&quot;a&quot;&lt;b&gt;&apos;"</f><v>a&lt;b</v></c></row><row r="7"/></sheetData></worksheet>';
    const file = await readXlsx(await pack({
      ...book('<sheet name="One &amp; Two" sheetId="1" r:id="rId1"/><sheet name="Second" sheetId="2" state="veryHidden" r:id="rId2"/>'),
      'xl/worksheets/sheet1.xml': sheet,
      'xl/worksheets/sheet2.xml': `<worksheet ${NS}/>`,
      'xl/sharedStrings.xml': `<sst ${NS}><si><t>zero</t></si><si><r><t xml:space="preserve">one </t></r><r><t>part&lt;s&gt;</t></r></si></sst>`,
    }));
    expect(file.sheetNames).toEqual(['One & Two', 'Second']);
    expect(file.sheets[1].state).toBe('veryHidden');
    const s = file.sheet('One & Two');
    expect(s.cell('A1').value).toBe('one part<s>');
    expect(s.cell('B1').value).toBe('inél & A');
    expect(s.cell('C1').value).toBe('');
    expect(s.cell('D1').value).toBe(false);
    expect(s.cell('E1').value).toBe('#N/A');
    expect(s.cell('F1').value).toBe(-2.5);
    expect(s.cell('G1').value).toBeUndefined();
    expect(s.cell('H1')).toMatchObject({ formula: '""a"<b>\'"', result: 'a<b' });
    expect(s.rowCount).toBe(7);
    expect(file.activeTab).toBe(1);
    expect(file.definedNames).toEqual([]);
  });

  it('reads the style of a cell from its font, fill, border and alignment (a font with `val="0"`, a built-in format id, a style the file lacks)', async () => {
    const styles = `<styleSheet ${NS}><numFmts count="1"><numFmt numFmtId="164" formatCode="0.0&quot;x&quot;"/><numFmt numFmtId="165"/></numFmts>` +
      '<fonts count="4"><font><sz val="11"/></font><font><b val="0"/><i val="false"/><u val="none"/></font><font><b/><i/><u/><color rgb="FFAbCdEf"/></font><font><b val="1"/><u val="double"/></font></fonts>' +
      '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF112233"/></patternFill></fill></fills>' +
      '<borders count="2"><border><top/></border><border><top style="thin"/></border></borders>' +
      '<cellXfs count="5"><xf numFmtId="165"/><xf numFmtId="164" fontId="1"/><xf numFmtId="14" fontId="2" fillId="1" borderId="1"><alignment horizontal="right"/></xf><xf numFmtId="0" fontId="3"/><xf/></cellXfs></styleSheet>';
    const sheet = `<worksheet ${NS}><sheetData><row r="1"><c r="A1" s="1"><v>1</v></c><c r="B1" s="2"><v>2</v></c><c r="C1" s="3"><v>3</v></c><c r="D1" s="4"><v>4</v></c><c r="E1" s="9"><v>5</v></c><c r="F1" s="0"><v>6</v></c></row></sheetData></worksheet>`;
    const file = await readXlsx(await pack({ ...book('<sheet name="S" sheetId="1" r:id="rId1"/>'), 'xl/worksheets/sheet1.xml': sheet, 'xl/styles.xml': styles }));
    const s = file.sheet('S');
    expect(s.cell('A1')).toMatchObject({ numFmt: '0.0"x"', bold: false, italic: false, underline: false, fontColor: undefined, fillColor: undefined, horizontal: undefined, borderTop: undefined });
    expect(s.cell('B1')).toMatchObject({ numFmt: undefined, bold: true, italic: true, underline: true, fontColor: 'ffabcdef', fillColor: 'ff112233', horizontal: 'right', borderTop: 'thin' });
    expect(s.cell('C1')).toMatchObject({ bold: true, underline: true, italic: false });
    expect(s.cell('D1').numFmt).toBeUndefined();
    expect(s.cell('E1')).toMatchObject({ value: 5, bold: false });
    // a format with no code is the empty code
    expect(s.cell('F1').numFmt).toBe('');
  });

  it('reads panes that are not frozen as no pane, a pane with one split as the other split 0, columns by range, and a sheet whose part or relationship is missing as empty', async () => {
    const split = (pane: string, cols: string): string => `<worksheet ${NS}><sheetViews><sheetView>${pane}</sheetView></sheetViews><cols>${cols}</cols><sheetData/></worksheet>`;
    const file = await readXlsx(await pack({
      ...book('<sheet name="Split" sheetId="1" r:id="rId1"/><sheet name="Frozen" sheetId="2" r:id="rId2"/><sheet name="Lost" sheetId="3" r:id="rId9"/><sheet name="Columns" sheetId="4" r:id="rId3"/>', '<definedNames><definedName name="A" localSheetId="0">Split!$A$1</definedName><definedName name="B">1</definedName></definedNames>'),
      'xl/worksheets/sheet1.xml': split('<pane xSplit="100" ySplit="50" state="split"/>', '<col min="2" max="4" width="20"/><col min="6" max="6"/>'),
      'xl/worksheets/sheet2.xml': split('<pane ySplit="3" state="frozen"/>', ''),
      'xl/worksheets/sheet3.xml': split('<pane xSplit="2" state="frozen"/>', ''),
    }));
    expect(file.sheet('Split').frozen).toBeUndefined();
    expect(file.sheet('Split').colWidth(3)).toBe(20);
    expect(file.sheet('Split').colWidth(5)).toBeUndefined();
    expect(file.sheet('Split').colWidth(6)).toBeUndefined();
    expect(file.sheet('Frozen').frozen).toEqual({ xSplit: 0, ySplit: 3 });
    expect(file.sheet('Columns').frozen).toEqual({ xSplit: 2, ySplit: 0 });
    expect(file.sheet('Frozen').colWidth(1)).toBeUndefined();
    expect(file.sheet('Lost')).toMatchObject({ xml: '', merges: [], rowCount: 0 });
    expect(file.sheet('Lost').cell('A1')).toMatchObject({ value: undefined });
    expect(file.definedNames).toEqual([{ name: 'A', localSheetId: 0, value: 'Split!$A$1' }, { name: 'B', localSheetId: undefined, value: '1' }]);
  });

  it('reads a package with no workbook as no sheets, and the first tab as active', async () => {
    const file = await readXlsx(await pack({ 'other.txt': 'x' }));
    expect(file).toMatchObject({ sheetNames: [], activeTab: 0, definedNames: [], sheets: [] });
    expect(() => file.sheet('A')).toThrow('no sheet "A" in []');
  });
});

describe('buildXlsx', () => {
  const spec: XlsxSpec = {
    sheets: [
      {
        name: 'Data & more',
        cells: {
          B2: 'text <b>', A1: 5, C3: { value: 7, numFmt: '0.00' }, D4: { formula: 'A1*2', result: 10 }, E5: { formula: 'T("a")', result: 'a&b' }, F6: { formula: 'NOW()' },
          G7: { value: 'again' }, H8: { numFmt: '0.00' }, I9: 'text <b>', AA10: 1,
        },
        tabColor: 'FF336699',
      },
      { name: 'Hidden', hidden: true },
    ],
    activeTab: 1,
    definedNames: [{ name: 'One', value: "'Data & more'!$A$1" }, { name: 'Two', value: 'Hidden!$A$1', localSheetId: 1 }],
  };

  it('builds a package the reader of the app opens, with the shared strings, the formats and the names', async () => {
    const bytes = await buildXlsx(spec);
    expect(Buffer.isBuffer(bytes)).toBe(true);
    const result = await importXlsx(bytes);
    expect(result.sheets.map((s) => [s.name, s.visibility])).toEqual([['Data & more', undefined], ['Hidden', 'hidden']]);
    const cells = result.sheets[0].cells;
    expect(cells.get('1:1')?.value).toBe('text <b>');
    expect(cells.get('0:0')?.value).toBe(5);
    expect(cells.get('2:2')).toMatchObject({ value: 7, numberFormat: { code: '0.00' } });
    expect(cells.get('3:3')).toMatchObject({ formula: 'A1*2', value: 10 });
    expect(cells.get('4:4')).toMatchObject({ formula: 'T("a")', value: 'a&b' });
    expect(cells.get('5:5')?.formula).toBe('NOW()');
    expect(cells.get('6:6')?.value).toBe('again');
    expect(cells.get('8:8')?.value).toBe('text <b>');
    expect(cells.get('9:26')?.value).toBe(1);
  });

  it('reads back through readXlsx as it was specified (the rows and cells in order, one shared string for one text)', async () => {
    const file = await readXlsx(await buildXlsx(spec));
    expect(file.activeTab).toBe(1);
    expect(file.sheets.map((s) => s.state)).toEqual(['visible', 'hidden']);
    const s = file.sheet('Data & more');
    expect(s.cell('B2').value).toBe('text <b>');
    expect(s.cell('I9').value).toBe('text <b>');
    expect(s.cell('C3')).toMatchObject({ value: 7, numFmt: '0.00' });
    expect(s.cell('H8')).toMatchObject({ value: undefined, numFmt: '0.00' });
    expect(s.cell('D4')).toMatchObject({ formula: 'A1*2', result: 10 });
    expect(s.cell('E5')).toMatchObject({ formula: 'T("a")', result: 'a&b' });
    expect(s.cell('F6')).toMatchObject({ formula: 'NOW()', result: undefined });
    expect(s.xml).toContain('<tabColor rgb="FF336699"/>');
    expect(s.xml.indexOf('r="1"')).toBeLessThan(s.xml.indexOf('r="2"'));
    expect(file.definedNames).toEqual([{ name: 'One', localSheetId: undefined, value: "'Data & more'!$A$1" }, { name: 'Two', localSheetId: 1, value: 'Hidden!$A$1' }]);
    const zip = await JSZip.loadAsync(await buildXlsx(spec));
    expect(await zip.file('xl/sharedStrings.xml')?.async('string')).toContain('count="2" uniqueCount="2"');
  });

  it('builds an empty sheet list and a sheet with nothing in it, with the first tab active and no names, formats or tab colour', async () => {
    const empty = await buildXlsx({ sheets: [] });
    const zip = await JSZip.loadAsync(empty);
    expect(await zip.file('xl/workbook.xml')?.async('string')).toContain('<workbookView activeTab="0"/></bookViews><sheets></sheets></workbook>');
    expect(await zip.file('xl/styles.xml')?.async('string')).not.toContain('numFmts');
    const one = await readXlsx(await buildXlsx({ sheets: [{ name: 'Only' }] }));
    expect(one.sheetNames).toEqual(['Only']);
    expect(one.sheet('Only').xml).not.toContain('sheetPr');
    expect(one.definedNames).toEqual([]);
  });

  it('writes the cells of a row in column order whatever the order of the spec, and two cells of one format as one format', async () => {
    const file = await readXlsx(await buildXlsx({ sheets: [{ name: 'S', cells: { C1: { value: 3, numFmt: '0%' }, A1: { value: 1, numFmt: '0%' }, B2: 2 } }] }));
    const xml = file.sheet('S').xml;
    expect(xml.indexOf('r="A1"')).toBeLessThan(xml.indexOf('r="C1"'));
    expect(file.sheet('S').cell('A1').numFmt).toBe('0%');
    expect(file.sheet('S').cell('C1').numFmt).toBe('0%');
    expect((xml.match(/ s="1"/g) ?? []).length).toBe(2);
    expect(file.sheet('S').rowCount).toBe(2);
  });
});
