import JSZip from 'jszip';
import { exportXlsx } from './writer';
import { importXlsx } from './reader';
import type { SpreadsheetDefinedName, SpreadsheetSheet } from '@b32nio/spindle-shared/export/xlsx';

// The defined names the writer puts in the file (S8): each checked again against the rules of the file format and Excel.

const sheet = (name: string): SpreadsheetSheet => ({ name, cells: new Map([['0:0', { value: name }]]) });
const workbookXml = async (bytes: Uint8Array): Promise<string> => (await JSZip.loadAsync(bytes)).file('xl/workbook.xml')!.async('string');
const write = (definedNames: unknown, sheets = ['A', 'B']) => exportXlsx({ sheets: sheets.map(sheet), definedNames: definedNames as SpreadsheetDefinedName[] });
const written = async (definedNames: unknown, sheets?: string[]): Promise<string[]> => {
  const xml = await workbookXml(await write(definedNames, sheets));
  return [...xml.matchAll(/<definedName\b[^>]*>[^<]*<\/definedName>/g)].map((m) => m[0]);
};

describe('exportXlsx: defined names', () => {
  it('writes names after the sheets and before calcPr, with scope, hidden and comment, and the reader gets them back', async () => {
    const bytes = await write([
      { name: 'Total', formula: 'A!$A$1' },
      { name: 'Rate', formula: '=0.05', hidden: true, comment: 'the rate' },
      { name: 'Local', formula: 'B!$B$2:$C$3', sheetIndex: 1 },
      { name: '_xlnm.Print_Area', formula: 'A!$A$1:$D$20', sheetIndex: 0 },
      { name: '_xlnm.Print_Titles', formula: 'A!$1:$2,A!$A:$A', sheetIndex: 0 },
    ]);
    const xml = await workbookXml(bytes);
    expect(xml.indexOf('</sheets>')).toBeLessThan(xml.indexOf('<definedNames>'));
    expect(xml.indexOf('</definedNames>')).toBeLessThan(xml.indexOf('<calcPr'));
    const back = (await importXlsx(bytes)).workbook?.definedNames;
    expect(back).toEqual([
      { name: 'Total', ref: 'A!$A$1', builtin: false },
      { name: 'Rate', ref: '0.05', builtin: false, hidden: true, comment: 'the rate' },
      { name: 'Local', ref: 'B!$B$2:$C$3', builtin: false, localSheetId: 1 },
      { name: '_xlnm.Print_Area', ref: 'A!$A$1:$D$20', builtin: true, localSheetId: 0 },
      { name: '_xlnm.Print_Titles', ref: 'A!$1:$2,A!$A:$A', builtin: true, localSheetId: 0 },
    ]);
  });

  it('writes no element for no names, none for an empty list, none for a list that is not one', async () => {
    for (const names of [undefined, [], 'x', {}, 5, [{ name: 'A1', formula: '1' }]]) {
      expect(await workbookXml(await write(names))).not.toContain('definedName');
    }
  });

  it('escapes the characters of XML in a definition and a comment, and keeps line breaks in a comment', async () => {
    const [el] = await written([{ name: 'Esc', formula: `IF(A!$A$1<2,"a&b",'x'>"y")`, comment: 'say "hi" <b> & \n bye\t' }]);
    expect(el).toBe('<definedName name="Esc" comment="say &quot;hi&quot; &lt;b&gt; &amp; &#10; bye&#9;">IF(A!$A$1&lt;2,"a&amp;b",\'x\'&gt;"y")</definedName>');
    const back = (await importXlsx(await write([{ name: 'Esc', formula: `IF(A!$A$1<2,"a&b",'x'>"y")`, comment: 'say "hi" <b> & \n bye\t' }]))).workbook?.definedNames[0];
    expect(back).toMatchObject({ ref: `IF(A!$A$1<2,"a&b",'x'>"y")`, comment: 'say "hi" <b> & \n bye\t' });
  });

  it('leaves out what the rules refuse: invalid names, a reserved prefix, built-ins of no sheet or the wrong kind, a sheet that is not there', async () => {
    const names = [
      { name: 'Good', formula: '1' },
      { name: 'A1', formula: '1' },
      { name: 'R1C1', formula: '1' },
      { name: 'has space', formula: '1' },
      { name: '1st', formula: '1' },
      { name: 'x'.repeat(256), formula: '1' },
      { name: '', formula: '1' },
      { name: 'True', formula: '1' },
      { name: '_xlnm.Print_Area', formula: 'A!$A$1' }, // no sheet
      { name: '_xlnm._FilterDatabase', formula: 'A!$A$1', sheetIndex: 0 },
      { name: '_xlnm.Other', formula: '1', sheetIndex: 0 },
      { name: 'Local', formula: '1', sheetIndex: 2 },
      { name: 'Local', formula: '1', sheetIndex: -1 },
      { name: 'Local', formula: '1', sheetIndex: 0.5 },
      { name: 'Local', formula: '1', sheetIndex: '0' },
      { name: 'Local', formula: '1', sheetIndex: Number.NaN },
    ];
    expect(await written(names)).toEqual(['<definedName name="Good">1</definedName>']);
  });

  it('leaves out a definition that is empty, over the limit, or holds a character XML cannot', async () => {
    const names = [
      { name: 'Empty', formula: '' },
      { name: 'Blank', formula: '  =  ' },
      { name: 'Long', formula: `1${'+1'.repeat(4100)}` },
      { name: 'Control', formula: '1+\u0001' },
      { name: 'Lone', formula: '"\ud800"' },
      { name: 'LoneLow', formula: '"\udc00"' },
      { name: 'Nonchar', formula: '"￿"' },
      { name: 'Pair', formula: '"\u{1F600}"' },
      { name: 'Fine', formula: '1' },
    ];
    expect(await written(names)).toEqual(['<definedName name="Pair">"\u{1F600}"</definedName>', '<definedName name="Fine">1</definedName>']);
  });

  it('writes the first of a name repeated in its scope in any case, and the same name local to another sheet', async () => {
    expect(
      await written([
        { name: 'Rate', formula: '1' },
        { name: 'RATE', formula: '2' },
        { name: 'Rate', formula: '3', sheetIndex: 0 },
        { name: 'rate', formula: '4', sheetIndex: 0 },
        { name: 'Rate', formula: '5', sheetIndex: 1 },
      ])
    ).toEqual(['<definedName name="Rate">1</definedName>', '<definedName name="Rate" localSheetId="0">3</definedName>', '<definedName name="Rate" localSheetId="1">5</definedName>']);
  });

  it('drops a comment that is empty, not text or holds a character XML cannot, and cuts one to 255 characters without splitting a pair', async () => {
    const els = await written([
      { name: 'A_', formula: '1', comment: '' },
      { name: 'B_', formula: '1', comment: 7 },
      { name: 'C_', formula: '1', comment: 'bad\u0002' },
      { name: 'D_', formula: '1', comment: `${'x'.repeat(254)}\u{1F600}` },
      { name: 'E_', formula: '1', comment: 'y'.repeat(300) },
    ]);
    expect(els[0]).toBe('<definedName name="A_">1</definedName>');
    expect(els[1]).toBe('<definedName name="B_">1</definedName>');
    expect(els[2]).toBe('<definedName name="C_">1</definedName>');
    expect(els[3]).toBe(`<definedName name="D_" comment="${'x'.repeat(254)}">1</definedName>`);
    expect(els[4]).toContain(`comment="${'y'.repeat(255)}"`);
  });

  it('gives the file the future-function prefixes a definition needs, and tolerates entries that are not objects', async () => {
    const [el] = await written([null, 5, 'x', { name: 'Join', formula: 'TEXTJOIN(",",TRUE,A!$A$1:$A$3)' }, { formula: '1' }, { name: 'NoFormula' }]);
    expect(el).toBe('<definedName name="Join">_xlfn.TEXTJOIN(",",TRUE,A!$A$1:$A$3)</definedName>');
  });

  it('writes at most MAX_DEFINED_NAMES names', async () => {
    const names = Array.from({ length: 20_010 }, (_, i) => ({ name: `n_${i}`, formula: '1' }));
    expect((await written(names)).length).toBe(20_000);
  });

  it('writes a name that is a property of Object.prototype like any other', async () => {
    expect(await written([{ name: '__proto__', formula: '1' }, { name: 'constructor', formula: '2' }, { name: 'toString', formula: '3' }])).toHaveLength(3);
  });
});
