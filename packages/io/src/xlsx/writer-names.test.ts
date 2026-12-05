import JSZip from 'jszip';
import { exportXlsx as exportRaw } from './writer';
import { validateXlsxPackage } from './validate-package';
import { importXlsx } from './reader';
import type { SpreadsheetDefinedName, SpreadsheetSheet } from '@b32nio/spindle-shared/export/xlsx';

// The defined names the writer puts in the file (S8): each checked again against the rules of the file format and Excel.

/** Every package these tests write is checked structurally (validate-package.ts) as well as read back. */
const exportXlsx = async (input: Parameters<typeof exportRaw>[0]): Promise<Uint8Array> => {
  const bytes = await exportRaw(input);
  expect(await validateXlsxPackage(bytes)).toEqual([]);
  return bytes;
};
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
      { name: 'Nonchar', formula: '"\uFFFF"' },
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

  describe('every name or comment left out is reported to onWarning', () => {
    const run = async (definedNames: unknown, sheets = ['A', 'B']): Promise<string[]> => {
      const messages: string[] = [];
      await exportXlsx({ sheets: sheets.map(sheet), definedNames: definedNames as SpreadsheetDefinedName[], onWarning: (m) => messages.push(m) });
      return messages;
    };

    it('says why, by name, for each reason (and is quiet when nothing is left out)', async () => {
      expect(await run([{ name: 'Fine', formula: 'A!$A$1', comment: 'ok' }])).toEqual([]);
      expect(
        await run([
          { name: 'Ctl', formula: '"a\u0001b"' },
          { name: 'Empty', formula: '=' },
          { name: 'Long', formula: `1${'+1'.repeat(5000)}` },
          { name: 'A1', formula: '1' },
          { name: 'Gone', formula: '1', sheetIndex: 7 },
          { name: '_xlnm.Print_Area', formula: 'A!$A$1' },
          { name: 'Rep', formula: '1' },
          { name: 'rep', formula: '2' },
          { name: 'Note', formula: '3', comment: 'bad\u0002' },
        ])
      ).toEqual([
        'The defined name "Ctl" is not in the file: what it refers to has a character the file format cannot hold.',
        'The defined name "Empty" is not in the file: it refers to nothing.',
        'The defined name "Long" is not in the file: what it refers to is over 8192 characters in the file.',
        'The defined name "A1" is not in the file: a name the file format does not allow.',
        'The defined name "Gone" is not in the file: the sheet it is local to is not in the file.',
        'The defined name "_xlnm.Print_Area" is not in the file: a name the file format does not allow.',
        'The defined name "rep" is not in the file: another name of the same scope has it (names do not differ by case).',
        'The defined name "Note" is written without its comment: its comment has a character the file format cannot hold.',
      ]);
    });

    it('reports the first 20 one by one and counts the rest, and the names past MAX_DEFINED_NAMES are counted too', async () => {
      const bad = Array.from({ length: 25 }, (_, i) => ({ name: `A${i + 1}`, formula: '1' }));
      const messages = await run(bad);
      expect(messages).toHaveLength(21);
      expect(messages[20]).toBe('5 more defined names or comments were left out of the file in the same way.');
      const many = Array.from({ length: 20_003 }, (_, i) => ({ name: `n_${i}`, formula: '1' }));
      const cap = await run(many);
      expect(cap).toEqual([
        'The defined name "n_20000" is not in the file: a file holds at most 20000 names.',
        'The defined name "n_20001" is not in the file: a file holds at most 20000 names.',
        'The defined name "n_20002" is not in the file: a file holds at most 20000 names.',
      ]);
    });

    it('a name that is a long text is cut to 64 characters in the message, and a missing callback is fine', async () => {
      const long = `a${'b'.repeat(300)}`;
      const messages = await run([{ name: long, formula: '1' }]);
      expect(messages[0]).toBe(`The defined name "${long.slice(0, 64)}" is not in the file: a name the file format does not allow.`);
      await expect(write([{ name: 'A1', formula: '1' }])).resolves.toBeInstanceOf(Uint8Array);
    });
  });
});
