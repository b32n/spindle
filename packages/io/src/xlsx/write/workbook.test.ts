import JSZip from 'jszip';
import type { SpreadsheetDefinedName, SpreadsheetExportInput } from '@b32nio/spindle-shared/export/xlsx';
import { parseXml, type XmlElement } from '../xml';
import { importXlsx } from '../reader';
import { validateXlsxPackage } from '../validate-package';
import { exportXlsx } from '../writer';
import { definedNamesXml, DYNAMIC_ARRAY_METADATA, filterDatabaseName, workbookXml, type WorkbookParts } from './workbook';

// `workbook.xml` (S14): the sheets, the defined names the writer rechecks, the calculation settings, the date system and the dynamic-array metadata.

const names = (list: unknown, sheetCount = 2, extra: string[] = []): { xml: string | undefined; warnings: string[] } => {
  const warnings: string[] = [];
  const xml = definedNamesXml(list as SpreadsheetDefinedName[], sheetCount, (m) => warnings.push(m), extra);
  return { xml, warnings };
};
const elements = (xml: string | undefined): string[] => [...(xml ?? '').matchAll(/<definedName\b[^>]*>[^<]*<\/definedName>/g)].map((m) => m[0]);
const child = (el: XmlElement | null | undefined, name: string): XmlElement[] => el?.children.filter((c) => c.name === name) ?? [];

describe('definedNamesXml', () => {
  it('is nothing when there are no names: undefined, empty, not an array, or only entries that are not names', () => {
    for (const list of [undefined, [], 'x', {}, 5, null, [null, 1, 'a', [], { name: 5, formula: '1' }, { name: 'ok', formula: 5 }, { name: 'ok' }, { formula: '1' }]]) {
      expect(names(list).xml).toBeUndefined();
    }
  });
  it('writes a name with its definition, in the order given, with scope, hidden and comment', () => {
    const { xml, warnings } = names([
      { name: 'Total', formula: 'A!$A$1' },
      { name: 'Rate', formula: '=0.05', hidden: true, comment: 'the rate' },
      { name: 'Local', formula: 'B!$B$2', sheetIndex: 1 },
      { name: 'Shown', formula: '1', hidden: false },
      { name: '_xlnm.Print_Area', formula: 'A!$A$1:$D$20', sheetIndex: 0 },
    ]);
    expect(warnings).toEqual([]);
    expect(xml).toBe(
      '<definedNames><definedName name="Total">A!$A$1</definedName><definedName name="Rate" comment="the rate" hidden="1">0.05</definedName>' +
        '<definedName name="Local" localSheetId="1">B!$B$2</definedName><definedName name="Shown">1</definedName><definedName name="_xlnm.Print_Area" localSheetId="0">A!$A$1:$D$20</definedName></definedNames>'
    );
  });
  it('trims the formula and strips one leading =, and adds the prefixes of a future function the file needs', () => {
    expect(elements(names([{ name: 'a', formula: '  =SUM(A!$A$1:$A$3)  ' }]).xml)).toEqual(['<definedName name="a">SUM(A!$A$1:$A$3)</definedName>']);
    expect(elements(names([{ name: 'b', formula: '==1' }]).xml)).toEqual(['<definedName name="b">=1</definedName>']);
    expect(elements(names([{ name: 'look', formula: 'XLOOKUP(1,A!$A:$A,A!$B:$B)' }]).xml)[0]).toContain('_xlfn.XLOOKUP(');
  });
  it('escapes the definition, the name and the comment (including quotes, tabs and line breaks in the attributes)', () => {
    const { xml } = names([{ name: 'Esc', formula: `IF(1<2,"a&b",'x'>"y")`, comment: 'say "hi" <b> & \n bye\t\r' }]);
    expect(xml).toBe('<definedNames><definedName name="Esc" comment="say &quot;hi&quot; &lt;b&gt; &amp; &#10; bye&#9;&#13;">IF(1&lt;2,"a&amp;b",\'x\'&gt;"y")</definedName></definedNames>');
    expect(parseXml(xml!)).not.toBeNull();
  });
  it('leaves out an entry whose name, formula or sheet is not acceptable, telling why', () => {
    const { xml, warnings } = names([
      { name: 'Good', formula: '1' },
      { name: 'A1', formula: '1' },
      { name: 'has space', formula: '1' },
      { name: '1st', formula: '1' },
      { name: '', formula: '1' },
      { name: 'x'.repeat(256), formula: '1' },
    ]);
    expect(elements(xml)).toEqual(['<definedName name="Good">1</definedName>']);
    expect(warnings).toHaveLength(5);
    for (const w of warnings) expect(w).toContain('a name the file format does not allow');
    expect(warnings[0]).toBe('The defined name "A1" is not in the file: a name the file format does not allow.');
    expect(warnings[4]).toContain(`"${'x'.repeat(64)}"`);
    expect(warnings[4]).not.toContain('x'.repeat(65));
  });
  it('checks the sheet a name is local to: a whole number from 0 up to the sheet count, nothing else', () => {
    const bad = [-1, 2, 1.5, NaN, Infinity, '0', null, {}, []];
    const entries = [{ name: 'ok', formula: '1', sheetIndex: 1 }, ...bad.map((sheetIndex, i) => ({ name: `bad${i}`, formula: '1', sheetIndex }))];
    const { xml, warnings } = names(entries);
    expect(elements(xml)).toEqual(['<definedName name="ok" localSheetId="1">1</definedName>']);
    expect(warnings).toHaveLength(bad.length);
    for (const w of warnings) expect(w).toContain('the sheet it is local to is not in the file');
    expect(names([{ name: 'z', formula: '1', sheetIndex: 0 }], 0).xml).toBeUndefined();
  });
  it('keeps the two built-in names (in any case) only with a sheet, and leaves out any other that starts with _xlnm.', () => {
    const { xml, warnings } = names([
      { name: '_xlnm.Print_Area', formula: 'A!$A$1', sheetIndex: 0 },
      { name: '_XLNM.PRINT_TITLES', formula: 'A!$1:$1', sheetIndex: 1 },
      { name: '_xlnm.Print_Area', formula: 'A!$A$1' },
      { name: '_xlnm.Database', formula: 'A!$A$1', sheetIndex: 0 },
      { name: '_xlnm._FilterDatabase', formula: 'A!$A$1', sheetIndex: 0 },
      { name: '_xlnm.Nope', formula: 'A!$A$1' },
    ]);
    expect(elements(xml).map((e) => /name="([^"]*)"/.exec(e)![1])).toEqual(['_xlnm.Print_Area', '_XLNM.PRINT_TITLES']);
    expect(warnings).toHaveLength(4);
  });
  it('leaves out a definition that is empty, over 8,192 characters, or holds a character XML cannot hold; keeps one of exactly 8,192', () => {
    const long = `"${'a'.repeat(8190)}"`;
    expect(long).toHaveLength(8192);
    const { xml, warnings } = names([
      { name: 'empty', formula: '' },
      { name: 'blank', formula: '  =  ' },
      { name: 'long', formula: `${long}&1` },
      { name: 'exact', formula: long },
      { name: 'ctl', formula: '"a\u0001b"' },
      { name: 'lone', formula: '"a\uD800"' },
      { name: 'nonchar', formula: '"\uFFFF"' },
    ]);
    expect(elements(xml)).toHaveLength(1);
    expect(xml).toContain('name="exact"');
    expect(warnings).toEqual([
      'The defined name "empty" is not in the file: it refers to nothing.',
      'The defined name "blank" is not in the file: it refers to nothing.',
      'The defined name "long" is not in the file: what it refers to is over 8192 characters in the file.',
      'The defined name "ctl" is not in the file: what it refers to has a character the file format cannot hold.',
      'The defined name "lone" is not in the file: what it refers to has a character the file format cannot hold.',
      'The defined name "nonchar" is not in the file: what it refers to has a character the file format cannot hold.',
    ]);
  });
  it('keeps the first of two names of one scope, whatever the case, and lets the same name stand in another scope', () => {
    const { xml, warnings } = names([
      { name: 'Dup', formula: '1' },
      { name: 'DUP', formula: '2' },
      { name: 'dup', formula: '3', sheetIndex: 0 },
      { name: 'Dup', formula: '4', sheetIndex: 1 },
      { name: 'DUP', formula: '5', sheetIndex: 0 },
      { name: 'ß', formula: '6' },
      { name: 'SS', formula: '7' },
    ]);
    expect(elements(xml).map((e) => />([^<]*)</.exec(e)![1])).toEqual(['1', '3', '4', '6']); // (`ß` and `SS` upper-case alike, so they are one name)
    expect(warnings).toEqual([
      'The defined name "DUP" is not in the file: another name of the same scope has it (names do not differ by case).',
      'The defined name "DUP" is not in the file: another name of the same scope has it (names do not differ by case).',
      'The defined name "SS" is not in the file: another name of the same scope has it (names do not differ by case).',
    ]);
  });
  it('writes hostile names as names, or leaves them out, and never reads a prototype', () => {
    const { xml } = names([
      { name: '__proto__', formula: '1' },
      { name: 'constructor', formula: '2' },
      { name: 'toString', formula: '3' },
      { name: 'hasOwnProperty', formula: '4' },
      { name: 'constructor', formula: '5' },
    ]);
    expect(elements(xml)).toHaveLength(4);
    expect(names(Object.assign(Object.create({ name: 'p', formula: '1' }), {}) as never).xml).toBeUndefined();
    expect(names([Object.create({ name: 'p', formula: '1' })]).xml).toContain('name="p"');
  });
  it('cuts a comment to 255 characters, not through a pair; one that is empty or not text is none; one XML cannot hold is left out with a warning', () => {
    const { xml, warnings } = names([
      { name: 'long', formula: '1', comment: 'c'.repeat(300) },
      { name: 'pair', formula: '1', comment: `${'c'.repeat(254)}😀` },
      { name: 'exact', formula: '1', comment: 'c'.repeat(255) },
      { name: 'empty', formula: '1', comment: '' },
      { name: 'number', formula: '1', comment: 5 },
      { name: 'ctl', formula: '1', comment: 'a\u0001b' },
      { name: 'lone', formula: '1', comment: 'a\uD800b' },
      { name: 'late', formula: '1', comment: `${'c'.repeat(255)}\u0001` },
    ]);
    const els = elements(xml);
    expect(els).toHaveLength(8);
    expect(els[0]).toContain(`comment="${'c'.repeat(255)}"`);
    expect(els[1]).toContain(`comment="${'c'.repeat(254)}"`);
    expect(els[2]).toContain(`comment="${'c'.repeat(255)}"`);
    for (const i of [3, 4, 5, 6]) expect(els[i]).not.toContain('comment=');
    expect(els[7]).toContain(`comment="${'c'.repeat(255)}"`);
    expect(warnings).toEqual([
      'The defined name "ctl" is written without its comment: its comment has a character the file format cannot hold.',
      'The defined name "lone" is written without its comment: its comment has a character the file format cannot hold.',
    ]);
  });
  it('names the first 20 omissions one by one and counts the others in one last message', () => {
    const list = Array.from({ length: 25 }, (_, i) => ({ name: `A${i + 1}`, formula: '1' }));
    const { xml, warnings } = names(list);
    expect(xml).toBeUndefined();
    expect(warnings).toHaveLength(21);
    expect(warnings[19]).toContain('"A20"');
    expect(warnings[20]).toBe('5 more defined names or comments were left out of the file in the same way.');
    expect(names(list.slice(0, 20)).warnings).toHaveLength(20);
    expect(names(list.slice(0, 21)).warnings[20]).toBe('1 more defined names or comments were left out of the file in the same way.');
  });
  it('keeps at most 20,000 names and counts the rest as left out (also an entry that is not an object past the limit)', () => {
    const list: unknown[] = Array.from({ length: 20_000 }, (_, i) => ({ name: `name_${i}`, formula: '1' }));
    list.push({ name: 'over', formula: '1' }, null, 5);
    const { xml, warnings } = names(list);
    expect(elements(xml)).toHaveLength(20_000);
    expect(xml).not.toContain('"over"');
    expect(warnings[0]).toBe('The defined name "over" is not in the file: a file holds at most 20000 names.');
    expect(warnings[1]).toBe('The defined name "undefined" is not in the file: a file holds at most 20000 names.');
    expect(warnings).toHaveLength(3);
  });
  it('is silent without a warn function and does not throw', () => {
    expect(definedNamesXml([{ name: 'A1', formula: '1' }, { name: 'x', formula: '1', comment: '\u0001' }], 1)).toContain('name="x"');
    expect(definedNamesXml(Array.from({ length: 30 }, (_, i) => ({ name: `A${i + 1}`, formula: '1' })), 1)).toBeUndefined();
  });
  it('adds the extra definitions after the names, and writes them when there are no names', () => {
    const extra = ['<definedName name="E1" hidden="1">1</definedName>'];
    expect(names([{ name: 'a', formula: '1' }], 1, extra).xml).toBe('<definedNames><definedName name="a">1</definedName><definedName name="E1" hidden="1">1</definedName></definedNames>');
    expect(names(undefined, 1, extra).xml).toBe('<definedNames><definedName name="E1" hidden="1">1</definedName></definedNames>');
    expect(names([{ name: 'A1', formula: '1' }], 1, extra).xml).toBe('<definedNames><definedName name="E1" hidden="1">1</definedName></definedNames>');
  });
});

describe('filterDatabaseName', () => {
  it('is the hidden built-in name local to the sheet, with the sheet name quoted and an apostrophe doubled', () => {
    expect(filterDatabaseName(2, 'Data', '$A$1:$C$9')).toBe('<definedName name="_xlnm._FilterDatabase" hidden="1" localSheetId="2">\'Data\'!$A$1:$C$9</definedName>');
    expect(filterDatabaseName(0, "it's", '$A$1:$A$2')).toContain(`>'it''s'!$A$1:$A$2<`);
    expect(filterDatabaseName(0, 'a & <b>', '$A$1:$A$2')).toContain(`>'a &amp; &lt;b&gt;'!$A$1:$A$2<`);
  });
});

const part = (over: Partial<WorkbookParts> = {}): WorkbookParts => ({
  sheets: [{ name: 'Sheet1', relId: 'rId1', sheetId: 1, state: undefined }],
  active: 0,
  date1904: false,
  names: undefined,
  calc: 'calcId="171027"',
  ...over,
});

describe('workbookXml', () => {
  it('writes the sheets in order with counted sheet ids, the relationship ids they were given and no state for a visible sheet', () => {
    const xml = workbookXml(part({ sheets: [{ name: 'A', relId: 'rId1', sheetId: 1, state: undefined }, { name: 'B', relId: 'rId2', sheetId: 2, state: 'hidden' }, { name: 'C', relId: 'rId3', sheetId: 3, state: 'veryHidden' }], active: 0 }));
    expect(xml).toContain('<sheets><sheet name="A" sheetId="1" r:id="rId1"/><sheet name="B" sheetId="2" state="hidden" r:id="rId2"/><sheet name="C" sheetId="3" state="veryHidden" r:id="rId3"/></sheets>');
  });
  it('writes the children in the order of CT_Workbook: workbookPr, bookViews, sheets, definedNames, calcPr', () => {
    const root = parseXml(workbookXml(part({ date1904: true, names: '<definedNames><definedName name="x">1</definedName></definedNames>', active: 0 })));
    expect(root?.children.map((c) => c.name)).toEqual(['workbookPr', 'bookViews', 'sheets', 'definedNames', 'calcPr']);
    expect(child(root, 'workbookPr')[0].attrs.date1904).toBe('1');
  });
  it('writes no workbookPr for the 1900 date system and no definedNames for none; calcPr takes the attributes given', () => {
    const root = parseXml(workbookXml(part({ calc: 'calcId="1" fullCalcOnLoad="1"' })));
    expect(root?.children.map((c) => c.name)).toEqual(['bookViews', 'sheets', 'calcPr']);
    expect(child(root, 'calcPr')[0].attrs).toEqual({ calcId: '1', fullCalcOnLoad: '1' });
  });
  it('writes the active tab, and the root with the main and relationship namespaces', () => {
    const xml = workbookXml(part({ active: 7 }));
    expect(xml).toContain('activeTab="7"');
    expect(xml.startsWith('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">')).toBe(true);
    expect(xml.endsWith('</workbook>')).toBe(true);
  });
  it('escapes a sheet name (quotes, ampersands, angle brackets, tab) and the parser gives it back', () => {
    const name = 'a"b&c<d>\'e\tf';
    const root = parseXml(workbookXml(part({ sheets: [{ name, relId: 'rId1', sheetId: 1, state: undefined }] })));
    expect(child(child(root, 'sheets')[0], 'sheet')[0].attrs.name).toBe(name);
  });
});

describe('DYNAMIC_ARRAY_METADATA', () => {
  it('is well-formed, has the XLDAPR type and one cell metadata entry', () => {
    const root = parseXml(DYNAMIC_ARRAY_METADATA);
    expect(root?.name).toBe('metadata');
    expect(root?.children.map((c) => c.name)).toEqual(['metadataTypes', 'futureMetadata', 'cellMetadata']);
    expect(child(child(root, 'metadataTypes')[0], 'metadataType')[0].attrs.name).toBe('XLDAPR');
    expect(child(child(root, 'cellMetadata')[0], 'bk')).toHaveLength(1);
  });
});

describe('the workbook exportXlsx builds', () => {
  const sheets = (n: string[]) => n.map((name) => ({ name, cells: new Map([['0:0', { value: name }]]) }));
  const build = async (input: Partial<SpreadsheetExportInput> & { sheets: SpreadsheetExportInput['sheets'] }): Promise<{ bytes: Uint8Array; xml: string }> => {
    const bytes = await exportXlsx(input);
    expect(await validateXlsxPackage(bytes)).toEqual([]);
    return { bytes, xml: await (await JSZip.loadAsync(bytes)).file('xl/workbook.xml')!.async('string') };
  };

  it('writes names, print areas and the filter range, and the reader gets them back', async () => {
    const { bytes, xml } = await build({
      sheets: [{ ...sheets(['A'])[0], autoFilter: { range: { startRow: 0, startCol: 0, endRow: 8, endCol: 2 }, columns: [] } }, ...sheets(["B'c"])],
      definedNames: [
        { name: 'Total', formula: 'A!$A$1' },
        { name: '_xlnm.Print_Area', formula: 'A!$A$1:$D$20', sheetIndex: 0 },
      ],
    });
    const back = (await importXlsx(bytes)).workbook?.definedNames;
    expect(back?.map((n) => n.name)).toEqual(['Total', '_xlnm.Print_Area', '_xlnm._FilterDatabase']);
    expect(back?.[2]).toMatchObject({ ref: "'A'!$A$1:$C$9", localSheetId: 0, hidden: true });
    // (the filter's range is written after the names of the model, local to its sheet)
    expect(xml).toContain('</definedName><definedName name="_xlnm._FilterDatabase" hidden="1" localSheetId="0">\'A\'!$A$1:$C$9</definedName></definedNames>');
  });
  it('writes the date system, the active sheet, hidden sheets and ids that count from 1', async () => {
    const hidden = sheets(['A', 'B', 'C']);
    (hidden[0] as { visibility?: string }).visibility = 'hidden';
    (hidden[1] as { visibility?: string }).visibility = 'veryHidden';
    const { bytes, xml } = await build({ sheets: hidden, activeSheetIndex: 0, date1904: true });
    expect(xml).toContain('<workbookPr date1904="1"/>');
    expect(xml).toContain('activeTab="2"');
    expect(xml).toContain('<sheet name="A" sheetId="1" state="hidden" r:id="rId1"/><sheet name="B" sheetId="2" state="veryHidden" r:id="rId2"/><sheet name="C" sheetId="3" r:id="rId3"/>');
    expect((await importXlsx(bytes)).workbook?.date1904).toBe(true);
  });
  it('shows the sheet it opens on when every sheet is hidden, and says so', async () => {
    const warnings: string[] = [];
    const all = sheets(['A', 'B']);
    all.forEach((s) => ((s as { visibility?: string }).visibility = 'hidden'));
    const { xml } = await build({ sheets: all, activeSheetIndex: 1, onWarning: (m) => warnings.push(m) });
    expect(xml).toContain('<sheet name="A" sheetId="1" state="hidden"');
    expect(xml).toContain('<sheet name="B" sheetId="2" r:id="rId2"/>');
    expect(warnings.some((w) => w.includes('"B" is shown in the file'))).toBe(true);
  });
  it('has the dynamic-array metadata part only when a cell needs it', async () => {
    const cell = { value: 1, formula: 'SEQUENCE(2)', arrayRef: 'A1:A2', dynamicArray: true as const };
    const withIt = await build({ sheets: [{ name: 'A', cells: new Map([['0:0', cell]]) }] });
    expect(Object.keys((await JSZip.loadAsync(withIt.bytes)).files)).toContain('xl/metadata.xml');
    const without = await build({ sheets: sheets(['A']) });
    expect(Object.keys((await JSZip.loadAsync(without.bytes)).files)).not.toContain('xl/metadata.xml');
  });
  it('writes the calculation settings and the default calcId', async () => {
    expect((await build({ sheets: sheets(['A']) })).xml).toContain('<calcPr calcId="171027"/>');
    expect((await build({ sheets: sheets(['A']), calc: { fullCalcOnLoad: true } as never })).xml).toMatch(/<calcPr [^>]*fullCalcOnLoad="1"/);
  });
});
