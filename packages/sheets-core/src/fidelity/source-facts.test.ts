import type { OoxmlParts } from '../../../../scripts/fidelity-core/ooxml-package';
import {
  MAX_ADDRESS_CHARS,
  VOLATILE,
  addressKind,
  attrOf,
  functionsOf,
  hasExternalReference,
  hasTableReference,
  isOn,
  isUncalculable,
  isValidName,
  linkAddresses,
  problemNames,
  sheetParts,
  sourceFormulas,
  styleCounts,
  usedFormats,
  type LossEnv,
} from '../../../../scripts/xlsx-fidelity/source-facts';

const parts = (xml: Record<string, string> = {}): OoxmlParts => ({ kind: 'zip', raw: new Uint8Array(), names: Object.keys(xml), xml, sizes: {}, oversized: [] });
const ENV: LossEnv = { functions: new Set(['SUM', 'ABS', 'IF']) };
const SHEET = 'xl/worksheets/sheet1.xml';
const sheet = (rows: string): string => `<worksheet><sheetData>${rows}</sheetData></worksheet>`;

describe('attrOf and isOn', () => {
  it('reads an attribute in either quote style with its entities decoded, and nothing for an absent one', () => {
    expect(attrOf('a="1" b=\'two &amp; three\'', 'b')).toBe('two & three');
    expect(attrOf('a="1" b = "x"', 'b')).toBe('x');
    expect(attrOf('a="1"', 'b')).toBeUndefined();
    expect(attrOf('xr:id="7"', 'xr:id')).toBe('7');
    // a name that is the tail of another does not match
    expect(attrOf('sheetId="1"', 'Id')).toBeUndefined();
  });

  it('reads the XSD true values', () => {
    expect([isOn('1'), isOn('true'), isOn('0'), isOn('false'), isOn('yes'), isOn(undefined)]).toEqual([true, true, false, false, false, false]);
  });
});

describe('sheetParts', () => {
  it('lists the worksheet parts in name order and no other part', () => {
    const p = parts({ 'xl/worksheets/sheet2.xml': 'b', 'xl/worksheets/sheet1.xml': 'a', 'xl/worksheets/_rels/sheet1.xml.rels': 'r', 'xl/workbook.xml': 'w', 'xl/worksheets/sub/x.xml': 'x' });
    expect(sheetParts(p)).toEqual([['xl/worksheets/sheet1.xml', 'a'], ['xl/worksheets/sheet2.xml', 'b']]);
  });
});

describe('sourceFormulas', () => {
  it('reads the text, the type and the cell metadata of each formula cell, with a prefix on the elements too', () => {
    const p = parts({
      [SHEET]: sheet(
        '<row><c r="A1"><f>SUM(B1:B2)</f><v>3</v></c><c r="A2" cm="1"><f t="array" ref="A2:A3">SEQUENCE(2)</f></c><c r="A3"><v>5</v></c><c r="A4"/>' +
          '<x:c r="A5"><x:f>1+&amp;lt;</x:f></x:c></row>'
      ),
    });
    expect(sourceFormulas(p)).toEqual([
      { text: 'SUM(B1:B2)', type: undefined, hasMetadata: false },
      { text: 'SEQUENCE(2)', type: 'array', hasMetadata: true },
      { text: '1+&lt;', type: undefined, hasMetadata: false },
    ]);
  });

  it('gives a shared formula follower the text of its first cell, in its own sheet', () => {
    const p = parts({
      [SHEET]: sheet('<row><c r="A1"><f t="shared" ref="A1:A3" si="0">A1+NOW()</f></c><c r="A2"><f t="shared" si="0"/></c><c r="A3"><f t="shared" si="9"/></c></row>'),
      'xl/worksheets/sheet2.xml': sheet('<row><c r="A1"><f t="shared" si="0"/></c></row>'),
    });
    expect(sourceFormulas(p).map((f) => f.text)).toEqual(['A1+NOW()', 'A1+NOW()', '', '']);
  });

  it('finds none in a package without sheets', () => {
    expect(sourceFormulas(parts())).toEqual([]);
  });
});

describe('functionsOf', () => {
  it.each([
    ['SUM(A1)+abs(2)', ['SUM', 'ABS']],
    ['_xlfn.SEQUENCE(2)+_xlfn._xlws.FILTER(A1)', ['SEQUENCE', 'FILTER']],
    ['"NOW()"&IF(1,2)', ['IF']],
    ["'Sheet(1)'!A1+SUM(1)", ['SUM']],
    ['Table1[Total(x)]+ABS(1)', ['ABS']],
    ['_xlpm.x(1)+LET(2)', ['LET']],
    ['SUM(1)+SUM(2)', ['SUM']],
    ['A1+B1', []],
    ['IFS (1)', ['IFS']],
    ['STDEV.S(1)+x.y.z(1)', ['STDEV.S', 'X.Y.Z']],
    ['$A1(1)', []],
  ])('reads the calls of %s', (formula, expected) => {
    expect(functionsOf(formula)).toEqual(expected);
  });

  it('knows the volatile functions', () => {
    expect([...VOLATILE].sort()).toEqual(['INDIRECT', 'INFO', 'NOW', 'OFFSET', 'RAND', 'RANDARRAY', 'RANDBETWEEN', 'TODAY']);
  });
});

describe('references to another workbook and to tables', () => {
  it.each([
    ['[1]Sheet1!A1', true],
    ["'[2]Data'!B2+1", true],
    ['SUM([3]!Name)', true],
    ['Sales[2024]', false],
    ['T[[2024]]', false],
    ['"[1]Sheet1!A1"', false],
    ['A1+B1', false],
  ])('%s is an external reference: %s', (formula, expected) => {
    expect(hasExternalReference(formula)).toBe(expected);
  });

  it.each([
    ['Table1[Col]', true],
    ['SUM(Table1[[#This Row],[a]])', true],
    ['[@Col]*2', true],
    ['[#Headers]', true],
    ['Sales[2024]', true],
    ['_a.b\\c[x]', true],
    ['"Table1[Col]"+1', false],
    ["'Sheet[1]'!A1", false],
    ['[1]Sheet1!A1', false],
    ['A1+B1', false],
  ])('%s is a table reference: %s', (formula, expected) => {
    expect(hasTableReference(formula)).toBe(expected);
  });

  it('calls a formula uncalculable for an unknown function, a table or another workbook, and no other', () => {
    expect(isUncalculable('NOSUCH(1)', ENV)).toBe(true);
    expect(isUncalculable('Table1[Col]', ENV)).toBe(true);
    expect(isUncalculable('[1]Sheet1!A1', ENV)).toBe(true);
    expect(isUncalculable('SUM(A1)+IF(1,2,3)', ENV)).toBe(false);
  });
});

describe('the cell formats in use', () => {
  const rows = (inner: string): OoxmlParts => parts({ [SHEET]: `<worksheet><cols><col min="1" max="1" style="4"/><col min="2" max="2"/></cols><sheetData>${inner}</sheetData></worksheet>` });

  it('are the default format and those of a cell, a row that has its own format and a column', () => {
    const p = rows('<row r="1" s="2" customFormat="1"><c r="A1" s="1"/><c r="B1"/></row><row r="2" s="3"><c r="A2" s="x"/></row><row r="3" customFormat="true"/>');
    expect([...usedFormats(p)].sort()).toEqual([0, 1, 2, 4]);
  });

  it('are the default format alone in a package without sheets', () => {
    expect([...usedFormats(parts())]).toEqual([0]);
  });
});

describe('styleCounts', () => {
  const NONE = { patternFill: 0, gradientFill: 0, diagonalBorder: 0, approximateBorder: 0, shrinkToFit: 0, namedStyles: 0 };
  const book = (fills: string, borders: string, xfs: string, named: string, cell = '<c r="A1" s="1"/>'): OoxmlParts =>
    parts({
      [SHEET]: sheet(`<row r="1">${cell}</row>`),
      'xl/styles.xml': `<styleSheet><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>${fills}</fills><borders><border><left/><diagonal/></border>${borders}</borders><cellStyleXfs/><cellXfs><xf fillId="0" borderId="0" xfId="0"/>${xfs}</cellXfs><cellStyles>${named}</cellStyles></styleSheet>`,
    });
  const NORMAL = '<cellStyle name="Normal" xfId="0"/>';

  it('counts a pattern fill of any pattern but none and solid, a gradient and nothing for the rest', () => {
    const fill = (inner: string) => book(`<fill>${inner}</fill>`, '', '<xf fillId="2" xfId="0"/>', NORMAL);
    expect(styleCounts(fill('<patternFill patternType="darkGrid"/>'))).toEqual({ ...NONE, patternFill: 1 });
    expect(styleCounts(book('', '', '<xf fillId="1" xfId="0"/>', NORMAL))).toEqual({ ...NONE, patternFill: 1 });
    expect(styleCounts(fill('<patternFill patternType="solid"/>'))).toEqual(NONE);
    expect(styleCounts(fill('<patternFill patternType="bogus"/>'))).toEqual(NONE);
    expect(styleCounts(fill('<patternFill/>'))).toEqual(NONE);
    expect(styleCounts(fill('<gradientFill degree="90"><stop position="0"/></gradientFill>'))).toEqual({ ...NONE, gradientFill: 1 });
    // a fill index the list does not have is no fill
    expect(styleCounts(book('', '', '<xf fillId="9" xfId="0"/>', NORMAL))).toEqual(NONE);
  });

  it('counts a diagonal border with a style, and one of the approximately drawn line styles', () => {
    const border = (inner: string) => book('', `<border>${inner}</border>`, '<xf borderId="1" xfId="0"/>', NORMAL);
    expect(styleCounts(border('<diagonal style="thin"/>'))).toEqual({ ...NONE, diagonalBorder: 1 });
    expect(styleCounts(border('<diagonal style="none"/>'))).toEqual(NONE);
    expect(styleCounts(border('<diagonal/>'))).toEqual(NONE);
    expect(styleCounts(border('<left style="hair"><color auto="1"/></left>'))).toEqual({ ...NONE, approximateBorder: 1 });
    expect(styleCounts(border('<top style="slantDashDot"/>'))).toEqual({ ...NONE, approximateBorder: 1 });
    expect(styleCounts(border('<bottom style="thin"/><right style="dashed"/><diagonal style="hair"/>'))).toEqual({ ...NONE, diagonalBorder: 1 });
  });

  it('counts a format that shrinks the text to fit', () => {
    const align = (attr: string) => book('', '', `<xf xfId="0"><alignment ${attr}/></xf>`, NORMAL);
    expect(styleCounts(align('shrinkToFit="1"'))).toEqual({ ...NONE, shrinkToFit: 1 });
    expect(styleCounts(align('shrinkToFit="true"'))).toEqual({ ...NONE, shrinkToFit: 1 });
    expect(styleCounts(align('shrinkToFit="0"'))).toEqual(NONE);
    expect(styleCounts(book('', '', '<xf xfId="0"/>', NORMAL))).toEqual(NONE);
  });

  it('counts the distinct named styles other than Normal that a format in use is made from', () => {
    const named = '<cellStyle name="Normal" xfId="0"/><cellStyle name="Good" xfId="1"/><cellStyle name="Bad" xfId="2"/><cellStyle xfId="3"/><cellStyle name="Normal" xfId="4"/>';
    const two = '<c r="A1" s="1"/><c r="B1" s="2"/><c r="C1" s="3"/>';
    expect(styleCounts(book('', '', '<xf xfId="1"/><xf xfId="1"/><xf xfId="2"/>', named, two)).namedStyles).toBe(2);
    expect(styleCounts(book('', '', '<xf xfId="1"/>', named)).namedStyles).toBe(1);
    expect(styleCounts(book('', '', '<xf xfId="0"/>', named)).namedStyles).toBe(0);
    expect(styleCounts(book('', '', '<xf xfId="3"/>', named)).namedStyles).toBe(0);
    expect(styleCounts(book('', '', '<xf xfId="4"/>', named)).namedStyles).toBe(0);
    expect(styleCounts(book('', '', '<xf/>', named)).namedStyles).toBe(0);
  });

  it('counts only the formats in use', () => {
    const xfs = '<xf fillId="2" xfId="0"/>';
    const fills = '<fill><patternFill patternType="darkGrid"/></fill>';
    expect(styleCounts(book(fills, '', xfs, NORMAL, '<c r="A1" s="0"/>')).patternFill).toBe(0);
    expect(styleCounts(book(fills, '', xfs, NORMAL, '<c r="A1" s="9"/>')).patternFill).toBe(0);
    expect(styleCounts(book(fills, '', xfs, NORMAL, '<c r="A1" s="1"/><c r="B1" s="1"/>')).patternFill).toBe(1);
  });

  it('counts nothing in a package with no styles part', () => {
    expect(styleCounts(parts({ [SHEET]: sheet('<row><c r="A1" s="1"/></row>') }))).toEqual(NONE);
  });
});

describe('addressKind', () => {
  it.each([
    ['https://example.com/a?b=c', 'ok'],
    ['  HTTP://example.com  ', 'ok'],
    ['mailto:a@example.com', 'ok'],
    ['tel:+15551234', 'ok'],
    ['tel:+1 555 1234', 'encoded'],
    ['mailto:a b@example.com', 'encoded'],
    ['', 'unsafe'],
    ['   ', 'unsafe'],
    ['javascript:alert(1)', 'unsafe'],
    ['java\tscript:alert(1)', 'unsafe'],
    ['file:///etc/passwd', 'unsafe'],
    ['data:text/html,x', 'unsafe'],
    ['docs/readme.pdf', 'unsafe'],
    ['https://a b', 'unsafe'],
    ['https://', 'unsafe'],
    ['http:///x', 'unsafe'],
    ['https:', 'unsafe'],
    ['mailto: a@b', 'unsafe'],
    ['tel: 5', 'unsafe'],
    [`https://e.com/${'a'.repeat(MAX_ADDRESS_CHARS)}`, 'unsafe'],
    [`https://e.com/${'a'.repeat(MAX_ADDRESS_CHARS - 14)}`, 'ok'],
    [`tel:${'1 '.repeat(800)}1`, 'unsafe'],
  ])('reads %j as %s', (address, kind) => {
    expect(addressKind(address)).toBe(kind);
  });
});

describe('linkAddresses', () => {
  const rel = (id: string, target: string, extra = ''): string => `<Relationship Id="${id}" Type="x/hyperlink" Target="${target}"${extra}/>`;

  it('reads the address each hyperlink names in the relationships of its sheet', () => {
    const p = parts({
      [SHEET]: '<hyperlinks><hyperlink ref="A1" r:id="rId1"/><hyperlink ref="A2" r:id=\'rId2\'/><hyperlink ref="A3" r:id="rId3"/><hyperlink ref="A4" location="Sheet2!A1"/><hyperlink ref="A5" r:id="rId9"/><hyperlink ref="A6" r:id="rId1"/></hyperlinks>',
      'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships>${rel('rId1', 'https://example.com?a=1&amp;b=2')}${rel('rId2', 'javascript:x')}${rel('rId3', 'tel:1 2')}${rel('rId1', 'file:///x')}<Relationship Type="x"/></Relationships>`,
      'xl/worksheets/sheet2.xml': '<hyperlinks><hyperlink r:id="rId1"/></hyperlinks>',
    });
    expect(linkAddresses(p)).toEqual(['ok', 'unsafe', 'encoded', 'ok']);
  });

  it('reads a relationship with no target as an empty address, and a sheet with no relationships as no links', () => {
    expect(linkAddresses(parts({ [SHEET]: '<hyperlink r:id="rId1"/>', 'xl/worksheets/_rels/sheet1.xml.rels': '<Relationship Id="rId1"/>' }))).toEqual(['unsafe']);
    expect(linkAddresses(parts({ [SHEET]: '<hyperlink r:id="rId1"/>' }))).toEqual([]);
  });
});

describe('isValidName', () => {
  it.each([
    ['Rate', true],
    ['_x', true],
    ['\\x', true],
    ['Quarter1', true],
    ['my.name?', true],
    ['Größe', true],
    ['A', true],
    ['XFE1', true],
    ['TAX1048577', true],
    ['', false],
    ['1abc', false],
    ['my name', false],
    ['a-b', false],
    ['A1', false],
    ['tax10', false],
    ['XFD1048576', false],
    ['R1C1', false],
    ['r', false],
    ['RC', false],
    ['R2C', false],
    ['c', false],
    ['C', false],
    ['x'.repeat(256), false],
    ['x'.repeat(255), true],
  ])('%j is a name: %s', (name, valid) => {
    expect(isValidName(name)).toBe(valid);
  });
});

describe('problemNames', () => {
  const book = (names: string, sheets = 2): OoxmlParts =>
    parts({ 'xl/workbook.xml': `<workbook><sheets>${'<sheet name="S" sheetId="1"/>'.repeat(sheets)}</sheets><definedNames>${names}</definedNames></workbook>` });
  const names = (xml: string, sheets?: number) => problemNames(book(xml, sheets), ENV);

  it('counts a name that is kept and can be calculated as no problem, whatever the scope and built-in names', () => {
    expect(names('<definedName name="Rate">0.2</definedName><definedName name="Rate" localSheetId="1">S!$A$1</definedName><definedName name="_xlnm.Print_Area" localSheetId="0">S!$A$1</definedName><definedName name="Calc">=SUM(S!A1)</definedName>')).toEqual({ leftOut: 0, textOnly: 0 });
  });

  it('counts the names the editor leaves out', () => {
    expect(names('<definedName name="A1">S!$B$3</definedName>')).toEqual({ leftOut: 1, textOnly: 0 });
    expect(names('<definedName name="Total">1</definedName><definedName name="total">2</definedName>')).toEqual({ leftOut: 1, textOnly: 0 });
    expect(names('<definedName name="Empty"> </definedName><definedName name="Self"/>')).toEqual({ leftOut: 2, textOnly: 0 });
    expect(names(`<definedName name="Long">${'1+'.repeat(4096)}1</definedName>`)).toEqual({ leftOut: 1, textOnly: 0 });
    expect(names('<definedName name="Away" localSheetId="2">1</definedName><definedName name="Odd" localSheetId="x">1</definedName>')).toEqual({ leftOut: 2, textOnly: 0 });
    expect(names('<definedName name="X" localSheetId="0">1</definedName>', 1)).toEqual({ leftOut: 0, textOnly: 0 });
    expect(names('<definedName>1</definedName>')).toEqual({ leftOut: 1, textOnly: 0 });
  });

  it('counts the names it keeps as text', () => {
    expect(names('<definedName name="Odd">SUM(Table1[Col])</definedName><definedName name="Far">[1]Sheet1!$A$1</definedName><definedName name="New">NOSUCH(1)</definedName>')).toEqual({ leftOut: 0, textOnly: 3 });
  });

  it('finds none in a package with no workbook part', () => {
    expect(problemNames(parts(), ENV)).toEqual({ leftOut: 0, textOnly: 0 });
  });
});
