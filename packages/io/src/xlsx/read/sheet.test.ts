import type { SpreadsheetCell, SpreadsheetSheet, XlsxRelationship, XlsxSharedString, XlsxSheetRef } from '@b32nio/spindle-shared/export/xlsx';
import { DEFAULT_THEME_COLORS } from './colors';
import { DEFAULT_IMPORT_LIMITS, type ImportLimits } from '../../common/safe-zip';
import { LookCache } from './cell-style';
import { isoToSerial, MAX_EXT_CHARS, MAX_HYPERLINKS, MAX_MERGES, MAX_TREE_CHARS, readBudget, readFormats, readSheet, type ReadBudget } from './sheet';
import { parseStyles } from './styles';
import { el, MAIN_NS, REL_NS } from './test-support';

const STYLES =
  '<fonts><font><sz val="11"/><name val="Calibri"/></font><font><b/><color rgb="FFFF0000"/></font></fonts>' +
  '<fills><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="solid"><fgColor theme="5"/></patternFill></fill></fills>' +
  '<borders><border/></borders>' +
  '<numFmts count="2"><numFmt numFmtId="164" formatCode="0.0&quot; kg&quot;"/><numFmt numFmtId="165" formatCode="0\\ \\d"/></numFmts>' +
  '<cellXfs><xf/><xf fontId="1" fillId="1"/><xf numFmtId="14"/><xf numFmtId="164"/><xf numFmtId="22"/><xf numFmtId="165"/></cellXfs>';

interface Options {
  head?: string;
  tail?: string;
  strings?: Array<string | XlsxSharedString>;
  rels?: XlsxRelationship[];
  state?: XlsxSheetRef['state'];
  name?: string;
  maxFormulaChars?: number;
  /** The package's budget for merged ranges and hyperlinks (`maxRanges`). */
  ranges?: number;
  /** The package's budget for rows with settings (`maxRows`). */
  rows?: number;
  /** Any other limit of the package's budgets. */
  limits?: Partial<ImportLimits>;
  /** A budget shared with other sheets read in the test. */
  budget?: ReadBudget;
  /** The cell formats' looks shared with other sheets read in the test. */
  formats?: LookCache;
  /** The workbook counts days from 1904-01-01. */
  date1904?: boolean;
}

const refOf = (over: Partial<XlsxSheetRef> = {}): XlsxSheetRef => ({
  name: 'S',
  sheetId: 1,
  state: 'visible',
  relId: 'rId1',
  kind: 'worksheet',
  part: 'xl/worksheets/sheet1.xml',
  rels: [],
  commentParts: { threadedComments: [] },
  ...over,
});

function read(body: string, o: Options = {}): { sheet: SpreadsheetSheet; warnings: string[] } {
  const warnings: string[] = [];
  const ref = refOf({ name: o.name ?? 'S', state: o.state ?? 'visible', rels: o.rels ?? [] });
  const xml = `<worksheet ${MAIN_NS} ${REL_NS}>${o.head ?? ''}<sheetData>${body}</sheetData>${o.tail ?? ''}</worksheet>`;
  return { sheet: run(xml, ref, o, warnings), warnings };
}

function run(xml: string | undefined, ref: XlsxSheetRef, o: Options, warnings: string[]): SpreadsheetSheet {
  return readSheet(xml, ref, {
    styles: parseStyles(el(`<styleSheet ${MAIN_NS}>${STYLES}</styleSheet>`), DEFAULT_THEME_COLORS),
    sharedStrings: (o.strings ?? []).map((s) => (typeof s === 'string' ? { text: s } : s)),
    colors: { themeColors: DEFAULT_THEME_COLORS },
    maxSheetFormulaChars: o.maxFormulaChars,
    budget: o.budget ?? (o.ranges === undefined && o.rows === undefined && o.limits === undefined ? undefined : readBudget({ ...DEFAULT_IMPORT_LIMITS, maxRanges: o.ranges ?? DEFAULT_IMPORT_LIMITS.maxRanges, maxRows: o.rows ?? DEFAULT_IMPORT_LIMITS.maxRows, ...o.limits })),
    formats: o.formats,
    date1904: o.date1904,
    warn: (m) => warnings.push(m),
  });
}

const cell = (sheet: SpreadsheetSheet, key: string): SpreadsheetCell | undefined => sheet.cells.get(key);
const row = (r: number, cells: string, attrs = '') => `<row r="${r}"${attrs}>${cells}</row>`;

describe('readSheet: values', () => {
  it('reads numbers (the default type), strings from the table, formula strings, booleans and errors', () => {
    const { sheet, warnings } = read(
      row(1, '<c r="A1"><v>42.5</v></c><c r="B1" t="n"><v>-1e3</v></c><c r="C1" t="s"><v>1</v></c><c r="D1" t="str"><f>"x"&amp;"y"</f><v>xy</v></c><c r="E1" t="b"><v>1</v></c><c r="F1" t="b"><v>0</v></c><c r="G1" t="e"><v>#DIV/0!</v></c>'),
      { strings: ['zero', { text: 'one rich', runs: [{ text: 'one ' }, { text: 'rich' }] }] }
    );
    expect(warnings).toEqual([]);
    expect(cell(sheet, '0:0')).toEqual({ value: 42.5 });
    expect(cell(sheet, '0:1')).toEqual({ value: -1000 });
    expect(cell(sheet, '0:2')).toEqual({ value: 'one rich', sharedString: 1 });
    expect(cell(sheet, '0:3')).toEqual({ value: 'xy', formula: '"x"&"y"' });
    expect(cell(sheet, '0:4')).toEqual({ value: true });
    expect(cell(sheet, '0:5')).toEqual({ value: false });
    expect(cell(sheet, '0:6')).toEqual({ value: '#DIV/0!' });
  });

  it('reads inline strings, joining runs and leaving phonetic text out', () => {
    const { sheet } = read(
      row(1, '<c r="A1" t="inlineStr"><is><t>plain</t></is></c><c r="B1" t="inlineStr"><is><r><t>ru</t></r><r><rPr><b/></rPr><t>ns</t></r><rPh sb="0" eb="1"><t>ふり</t></rPh><phoneticPr fontId="0"/></is></c><c r="C1" t="inlineStr"><v>from v</v></c><c r="D1" t="inlineStr"/>')
    );
    expect(cell(sheet, '0:0')).toEqual({ value: 'plain' });
    expect(cell(sheet, '0:1')).toEqual({ value: 'runs' });
    expect(cell(sheet, '0:2')).toEqual({ value: 'from v' });
    expect(cell(sheet, '0:3')).toBeUndefined();
  });

  it('decodes entities and CDATA in values', () => {
    const { sheet } = read(row(1, '<c r="A1" t="inlineStr"><is><t xml:space="preserve"> a &amp; b &lt;<![CDATA[<c>]]></t></is></c>'));
    expect(cell(sheet, '0:0')?.value).toBe(' a & b <<c>');
  });

  it('reads ISO dates (t="d") as serial numbers', () => {
    const { sheet, warnings } = read(row(1, '<c r="A1" t="d"><v>1900-01-01</v></c><c r="B1" t="d"><v>2024-03-15T12:00:00</v></c><c r="C1" t="d"><v>nonsense</v></c><c r="D1" t="d"/>'));
    expect(cell(sheet, '0:0')?.value).toBe(1);
    expect(cell(sheet, '0:1')?.value).toBe(45366.5);
    expect(cell(sheet, '0:2')?.value).toBe('nonsense');
    expect(warnings).toEqual(['S!C1: "nonsense" is not a date; imported as text']);
    expect(cell(sheet, '0:3')).toBeUndefined();
  });

  it('reads ISO dates (t="d") of a 1904 workbook as serials of that system, and keeps one before 1904-01-01 as text with a warning', () => {
    const { sheet, warnings } = read(
      row(1, '<c r="A1" t="d"><v>1904-01-01</v></c><c r="B1" t="d"><v>2024-03-15T12:00:00</v></c><c r="C1" t="d"><v>1903-12-31</v></c><c r="D1" t="d"><v>1900-01-01</v></c><c r="E1" t="d"><v>nonsense</v></c>'),
      { date1904: true }
    );
    expect(cell(sheet, '0:0')?.value).toBe(0);
    expect(cell(sheet, '0:1')?.value).toBe(45366.5 - 1462);
    expect(cell(sheet, '0:2')?.value).toBe('1903-12-31');
    expect(cell(sheet, '0:3')?.value).toBe('1900-01-01');
    const why = ' is not a date on or after 1904-01-01 (the first day of this workbook\'s date system); imported as text';
    expect(warnings).toEqual([`S!C1: "1903-12-31"${why}`, `S!D1: "1900-01-01"${why}`, `S!E1: "nonsense"${why}`]);
  });

  it('keeps a date that does not exist as text, with a warning', () => {
    const { sheet, warnings } = read(row(1, '<c r="A1" t="d"><v>2020-02-30</v></c><c r="B1" t="d"><v>0099-05-05</v></c>'));
    expect([...sheet.cells.values()].map((c) => c.value)).toEqual(['2020-02-30', '0099-05-05']);
    expect(warnings).toEqual(['S!A1: "2020-02-30" is not a date; imported as text', 'S!B1: "0099-05-05" is not a date; imported as text']);
  });

  it('does not keep an empty cell, and keeps a formula without a result', () => {
    const { sheet } = read(
      row(1, '<c r="A1"/><c r="B1" s="1"/><c r="C1"><v/></c><c r="D1"><v>  </v></c><c r="E1" t="s"><v></v></c><c r="F1"><f>A1+1</f></c><c r="G1" t="str"><f>"x"</f></c><c r="H1" t="b"><f>TRUE</f></c><c r="I1" t="e"><f>NA()</f></c><c r="J1" t="d"><f>NOW()</f></c>')
    );
    expect([...sheet.cells.keys()]).toEqual(['0:5', '0:6', '0:7', '0:8', '0:9']);
    expect(cell(sheet, '0:5')).toEqual({ value: null, formula: 'A1+1' });
    expect(cell(sheet, '0:9')).toEqual({ value: null, formula: 'NOW()' });
  });

  it('warns about text in a number cell and keeps it as text', () => {
    const { sheet, warnings } = read(row(1, '<c r="A1"><v>12abc</v></c>'));
    expect(cell(sheet, '0:0')?.value).toBe('12abc');
    expect(warnings).toEqual(['S!A1: "12abc" is not a number; imported as text']);
  });

  it('reads only plain decimals as numbers: no Infinity, hex, digit separators or empty text', () => {
    const texts = ['Infinity', '-Infinity', '1e999', '0x10', '1_000', 'NaN', '1,5', '+', '.', 'e5', '1e', '1 2'];
    const { sheet, warnings } = read(row(1, texts.map((t, i) => `<c r="${String.fromCharCode(65 + i)}1"><v>${t}</v></c>`).join('')));
    expect([...sheet.cells.values()].map((c) => c.value)).toEqual(texts);
    expect(warnings).toHaveLength(texts.length);
    const ok = read(row(1, ['12', ' 12 ', '-1.5', '+2', '.5', '5.', '1E-3', '1e+3', '0', '-0.0'].map((t, i) => `<c r="${String.fromCharCode(65 + i)}1"><v>${t}</v></c>`).join('')));
    expect([...ok.sheet.cells.values()].map((c) => c.value)).toEqual([12, 12, -1.5, 2, 0.5, 5, 0.001, 1000, 0, -0]);
    expect(ok.warnings).toEqual([]);
  });

  it('does not take 0x0, 1e0 or a signed index for a shared string index', () => {
    const { sheet, warnings } = read(row(1, '<c r="A1" t="s"><v>0x0</v></c><c r="B1" t="s"><v>1e0</v></c><c r="C1" t="s"><v>+1</v></c><c r="D1" t="s"><v> 1 </v></c>'), { strings: ['a', 'b'] });
    expect([...sheet.cells.entries()]).toEqual([['0:3', { value: 'b', sharedString: 1 }]]);
    expect(warnings).toEqual(['S: 3 cell(s) refer to a shared string the file does not have; imported as empty.']);
  });

  it('decodes _xHHHH_ escapes in inline strings and formula strings, as shared strings do', () => {
    const { sheet } = read(
      row(1, '<c r="A1" t="inlineStr"><is><t>a_x000D_b_x005F_x0041_c</t></is></c><c r="B1" t="str"><f>"x"</f><v>t_x0009_ab</v></c><c r="C1" t="inlineStr"><v>v_x000A_</v></c><c r="D1" t="inlineStr"><is><r><t>_x0041_</t></r><r><t>_xD800_</t></r></is></c><c r="E1" t="e"><v>_x0041_</v></c>')
    );
    expect(cell(sheet, '0:0')?.value).toBe('a\rb_x0041_c');
    expect(cell(sheet, '0:1')?.value).toBe('t\tab');
    expect(cell(sheet, '0:2')?.value).toBe('v\n');
    expect(cell(sheet, '0:3')?.value).toBe('A_xD800_');
    // an error text is not decoded
    expect(cell(sheet, '0:4')?.value).toBe('_x0041_');
  });

  it('treats a shared string index the table does not have as an empty cell, with one warning per sheet', () => {
    const { sheet, warnings } = read(row(1, '<c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>7</v></c><c r="C1" t="s"><v>-1</v></c><c r="D1" t="s"><v>x</v></c><c r="E1" t="s"><v>1.5</v></c><c r="F1" t="s"><v>__proto__</v></c><c r="G1" t="s"><v>constructor</v></c>'), { strings: ['ok'] });
    expect([...sheet.cells.keys()]).toEqual(['0:0']);
    expect(warnings).toEqual(['S: 6 cell(s) refer to a shared string the file does not have; imported as empty.']);
  });

  it('keeps a serial as the file has it: a 1904 workbook counts from 1904-01-01 and says so with date1904, nothing is moved', () => {
    const { sheet } = read(row(1, '<c r="A1" s="2"><v>0</v></c><c r="B1"><v>5</v></c><c r="C1" s="3"><v>5</v></c><c r="D1" s="2"><f>NOW()</f><v>10</v></c><c r="E1" s="2" t="str"><v>text</v></c>'));
    expect([0, 1, 2, 3, 4].map((c) => cell(sheet, `0:${c}`)?.value)).toEqual([0, 5, 5, 10, 'text']);
    expect(cell(sheet, '0:0')?.numberFormat).toEqual({ code: 'm/d/yyyy' });
  });
});

describe('isoToSerial', () => {
  it.each([
    ['1900-01-01', 1],
    ['2000-01-01', 36526],
    ['2000-01-01T06:00', 36526.25],
    ['2000-01-01T06:00:30Z', 36526 + 6 / 24 + 30 / 86400],
    ['2000-01-01T00:00:01.5', 36526 + 1.5 / 86400],
  ])('%s', (text, serial) => {
    expect(isoToSerial(text)).toBeCloseTo(serial, 9);
  });

  // Excel's 1900 leap-year bug: it has a 1900-02-29 (serial 60) that never existed, so the days before it are one lower than
  // the days since 1899-12-30, and from 1900-03-01 (61) the two agree
  it.each([
    ['1900-01-01', 1],
    ['1900-01-02', 2],
    ['1900-01-31', 31],
    ['1900-02-01', 32],
    ['1900-02-28', 59],
    ['1900-03-01', 61],
    ['1900-03-02', 62],
    ['1900-12-31', 366],
    ['1901-01-01', 367],
    ['1900-01-01T12:00', 1.5],
    ['1900-02-28T18:00', 59.75],
  ])('%s: the 1900 quirk is Excel\'s serial %p', (text, serial) => {
    expect(isoToSerial(text)).toBeCloseTo(serial, 9);
  });

  it.each([
    ['2020-02-29', 43890],
    ['2000-02-29', 36585],
    ['2024-12-31T23:59', 45657 + 1439 / 1440],
    ['1999-12-31', 36525],
  ])('%s is a date (leap days included)', (text, serial) => {
    expect(isoToSerial(text)).toBeCloseTo(serial, 9);
  });

  it.each([
    '2020-02-30', '2021-02-29', '1900-02-29', '2100-02-29', '2020-04-31', '2020-00-10', '2020-13-01', '2020-01-00', '2020-01-32',
    '2020-01-01T24:00', '2020-01-01T10:60', '2020-01-01T10:00:60', '1899-12-29', '1899-12-30', '1899-12-31', '0099-12-31', '0000-01-01', '0001-01-01',
  ])('%s is not a date: it does not exist or Excel has no serial for it (a year under 100 is not read as 19xx)', (text) => {
    expect(isoToSerial(text)).toBeUndefined();
  });

  // the 1904 system: serial 0 is 1904-01-01, which is serial 1462 of the 1900 system
  it.each([
    ['1904-01-01', 0],
    ['1904-01-02', 1],
    ['1904-02-29', 59],
    ['2000-01-01', 36526 - 1462],
    ['2000-01-01T06:00', 36526.25 - 1462],
    ['2024-12-31T23:59', 45657 + 1439 / 1440 - 1462],
    ['9999-12-31', 2958465 - 1462],
  ])('%s is serial %p in a 1904 workbook', (text, serial) => {
    expect(isoToSerial(text, true)).toBeCloseTo(serial, 9);
    expect(isoToSerial(text, false)).toBeCloseTo(serial + 1462, 9);
  });

  it.each(['1903-12-31', '1903-12-31T23:59', '1900-03-01', '1900-01-01', '1899-12-31', '0001-01-01', '2020-02-30'])('%s has no serial in a 1904 workbook', (text) => {
    expect(isoToSerial(text, true)).toBeUndefined();
  });

  it.each(['', 'x', '2000-1-1', '2000-01-01T6:00', '01/01/2000', '2000-13-45x'])('%j is not a date', (text) => {
    expect(isoToSerial(text)).toBeUndefined();
  });
});

describe('readSheet: cell addresses', () => {
  it('follows r, and counts on from the previous cell or row when r is missing', () => {
    const { sheet } = read('<row><c><v>1</v></c><c><v>2</v></c><c r="D1"><v>3</v></c><c><v>4</v></c></row><row><c><v>5</v></c></row><row r="10"><c r="B10"><v>6</v></c></row><row><c><v>7</v></c></row>');
    expect([...sheet.cells.entries()].map(([k, c]) => [k, c.value])).toEqual([
      ['0:0', 1], ['0:1', 2], ['0:3', 3], ['0:4', 4], ['1:0', 5], ['9:1', 6], ['10:0', 7],
    ]);
  });

  it('lets the cell address win over the row, and counts on past a bad address', () => {
    const { sheet } = read('<row r="3"><c r="A5"><v>1</v></c><c r="oops"><v>2</v></c><c r="A0"><v>3</v></c></row>');
    expect([...sheet.cells.keys()]).toEqual(['4:0', '4:1', '4:2']);
  });

  it('reads a row r of zero, a bad r and a huge r as "the next row", with a warning', () => {
    const { sheet, warnings } = read('<row r="0"><c><v>1</v></c></row><row r="x"><c><v>2</v></c></row><row r="1099511627776"><c><v>3</v></c></row><row r="1048577"><c><v>4</v></c></row>');
    expect([...sheet.cells.keys()]).toEqual(['0:0', '1:0', '2:0', '3:0']);
    expect(warnings).toEqual([
      'S!row 0: the row number is not a row of the sheet; the row follows the previous one',
      'S!row x: the row number is not a row of the sheet; the row follows the previous one',
      'S!row 1099511627776: the row number is not a row of the sheet; the row follows the previous one',
      'S!row 1048577: the row number is not a row of the sheet; the row follows the previous one',
    ]);
  });

  it('clamps rows and columns counted on past the sheet limits, with a warning', () => {
    const rows = read('<row r="1048576"><c><v>1</v></c></row><row><c><v>2</v></c><c><v>3</v></c></row>');
    expect([...rows.sheet.cells.keys()]).toEqual(['1048575:0', '1048575:1']);
    expect(cell(rows.sheet, '1048575:0')?.value).toBe(2);
    expect(rows.warnings).toEqual(['S!row 1048577: the row is past the last row of the sheet; its cells are placed on the last row']);

    const many = Array.from({ length: 20_000 }, (_, i) => `<c><v>${i}</v></c>`).join('');
    const cols = read(row(1, many));
    expect(cols.sheet.cells.size).toBe(16_384);
    expect(Math.max(...[...cols.sheet.cells.keys()].map((k) => Number(k.split(':')[1])))).toBe(16_383);
    expect(cell(cols.sheet, '0:16383')?.value).toBe(19_999);
    expect(cols.warnings).toHaveLength(21);
    expect(cols.warnings[0]).toBe('S!row 1: a cell is past the last column of the sheet; it is placed in the last column');
    expect(cols.warnings[20]).toBe('S: 3596 more cell warnings were left out.');
  });

  it('keeps a cell with a valid address where it says, whatever the count', () => {
    const { sheet, warnings } = read(row(1, '<c r="XFD1"><v>1</v></c><c><v>2</v></c><c r="A2"><v>3</v></c>'));
    expect([...sheet.cells.keys()]).toEqual(['0:16383', '1:0']);
    expect(warnings).toHaveLength(1);
  });

  it('reads prefixed markup like plain markup', () => {
    const xml = `<x:worksheet xmlns:x="${'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}"><x:sheetData><x:row r="2"><x:c r="B2" t="s"><x:v>0</x:v></x:c></x:row></x:sheetData></x:worksheet>`;
    const sheet = run(xml, refOf({ name: 'P' }), { strings: ['hi'] }, []);
    expect(cell(sheet, '1:1')).toEqual({ value: 'hi', sharedString: 0 });
  });

  it('treats attribute and key names that are Object.prototype members as ordinary', () => {
    const { sheet, warnings } = read('<row __proto__="1" constructor="2" r="1"><c __proto__="x" constructor="y" toString="z" r="A1"><v>1</v></c></row>');
    expect(cell(sheet, '0:0')).toEqual({ value: 1 });
    expect(warnings).toEqual([]);
    expect(({} as Record<string, unknown>).polluted).toBeUndefined();
  });
});

describe('readSheet: hostile names in the small elements', () => {
  it('reads elements whose attributes are named like Object.prototype members', () => {
    const rels: XlsxRelationship[] = [{ id: 'rId1', type: 'x/hyperlink', kind: 'hyperlink', target: 'https://example.com/', external: true }];
    const { sheet, warnings } = read(row(1, '<c r="A1"><v>1</v></c>'), {
      rels,
      head: '<sheetViews><sheetView __proto__="1" constructor="2"><pane __proto__="x" toString="y" ySplit="1" state="frozen"/></sheetView></sheetViews><cols><col __proto__="x" constructor="y" valueOf="z" min="1" max="1" width="5"/></cols>',
      tail: '<hyperlinks><hyperlink hasOwnProperty="x" __proto__="y" ref="A1" r:id="rId1"/></hyperlinks><mergeCells><mergeCell constructor="x" ref="A1:B1"/></mergeCells>',
    });
    expect(warnings).toEqual([]);
    expect(sheet.frozenRows).toBe(1);
    expect(sheet.columnWidths?.get(0)).toBe(40);
    expect(cell(sheet, '0:0')?.hyperlink).toBe('https://example.com/');
    expect(sheet.mergedRanges).toHaveLength(1);
    expect(Object.keys(Object.prototype)).toEqual([]);
  });
});

describe('readSheet: formulas', () => {
  it('reads the text of a plain formula and ignores an empty one', () => {
    const { sheet } = read(row(1, '<c r="A1"><f>SUM(B1:B2)</f><v>3</v></c><c r="B1"><f></f><v>1</v></c><c r="C1"><f/><v>2</v></c>'));
    expect(cell(sheet, '0:0')).toEqual({ value: 3, formula: 'SUM(B1:B2)' });
    expect(cell(sheet, '0:1')).toEqual({ value: 1 });
    expect(cell(sheet, '0:2')).toEqual({ value: 2 });
  });

  it('does not make a cell of `<f/>` alone: with a value it is a plain value, without one there is no cell', () => {
    const { sheet, warnings } = read(
      row(1, '<c r="A1"><f/></c><c r="B1"><f></f></c><c r="C1" t="str"><f/></c><c r="D1"><f/><v>7</v></c><c r="E1" t="str"><f/><v/></c><c r="F1" t="s"><f/></c><c r="G1" t="b"><f/><v>1</v></c><c r="H1"><f t="array" ref="H1"/></c><c r="I1"><f t="dataTable" ref="I1:J2"/></c><c r="J1"><f t="shared" si="9"/></c><c r="K1"><f t="shared" si="9"/><v>3</v></c>')
    );
    expect([...sheet.cells.entries()]).toEqual([
      ['0:3', { value: 7 }],
      ['0:4', { value: '' }],
      ['0:6', { value: true }],
      ['0:7', { value: null, formulaInfo: { type: 'array', ref: 'H1' } }],
      ['0:8', { value: null, formulaInfo: { type: 'dataTable', ref: 'I1:J2' } }],
      ['0:10', { value: 3 }],
    ]);
    expect(warnings).toEqual(['S!J1: shared formula without a resolvable expression; imported as a plain value', 'S!K1: shared formula without a resolvable expression; imported as a plain value']);
  });

  it('marks an array formula whose cell has metadata (`cm`) as dynamic', () => {
    const { sheet } = read(row(1, '<c r="A1" cm="1"><f t="array" ref="A1:A3">SORT(B1:B3)</f><v>1</v></c><c r="B1"><f t="array" ref="B1">1+1</f><v>2</v></c><c r="C1" cm="1"><f>1+1</f><v>2</v></c>'));
    expect(cell(sheet, '0:0')?.formulaInfo).toEqual({ type: 'array', ref: 'A1:A3', dynamic: true });
    expect(cell(sheet, '0:1')?.formulaInfo).toEqual({ type: 'array', ref: 'B1' });
    expect(cell(sheet, '0:2')?.formulaInfo).toBeUndefined();
  });

  it('expands shared formulas: each cell of the group gets the master formula moved by its distance', () => {
    const { sheet, warnings } = read(
      row(1, '<c r="A1"><v>1</v></c><c r="B1"><f t="shared" ref="B1:B3" si="0">A1*2+$A$1</f><v>2</v></c>') +
        row(2, '<c r="A2"><v>2</v></c><c r="B2"><f t="shared" si="0"/><v>4</v></c><c r="C2"><f t="shared" si="0"/><v>9</v></c>') +
        row(3, '<c r="B3"><f t="shared" si="0"/><v>6</v></c><c r="D3"><f t="shared" ref="D3:D4" si="1">B3</f><v>0</v></c>') +
        row(4, '<c r="D4"><f t="shared" si="1"></f><v>0</v></c>')
    );
    expect(warnings).toEqual([]);
    expect(cell(sheet, '0:1')).toEqual({ value: 2, formula: 'A1*2+$A$1', formulaInfo: { type: 'shared', si: 0, ref: 'B1:B3' } });
    expect(cell(sheet, '1:1')).toEqual({ value: 4, formula: 'A2*2+$A$1', formulaInfo: { type: 'shared', si: 0 } });
    expect(cell(sheet, '1:2')?.formula).toBe('B2*2+$A$1');
    expect(cell(sheet, '2:1')?.formula).toBe('A3*2+$A$1');
    expect(cell(sheet, '3:3')?.formula).toBe('B4');
  });

  it('keeps a shared master without a ref, and expands a group whose master comes later in the file as unresolved', () => {
    const { sheet, warnings } = read(row(1, '<c r="A1"><f t="shared" si="3"/><v>1</v></c><c r="B1"><f t="shared" si="3">X1</f><v>2</v></c><c r="C1"><f t="shared" si="3"/><v>3</v></c>'));
    expect(cell(sheet, '0:0')).toEqual({ value: 1 });
    expect(cell(sheet, '0:1')?.formulaInfo).toEqual({ type: 'shared', si: 3 });
    expect(cell(sheet, '0:2')?.formula).toBe('Y1');
    expect(warnings).toEqual(['S!A1: shared formula without a resolvable expression; imported as a plain value']);
  });

  it('reads a shared formula with a missing or unusable si as a plain formula', () => {
    const { sheet, warnings } = read(row(1, '<c r="A1"><f t="shared">B1</f><v>1</v></c><c r="B1"><f t="shared" si="__proto__">C1</f><v>1</v></c><c r="C1"><f t="shared" si="1.5"/><v>1</v></c>'));
    expect(cell(sheet, '0:0')).toEqual({ value: 1, formula: 'B1' });
    expect(cell(sheet, '0:1')).toEqual({ value: 1, formula: 'C1' });
    expect(cell(sheet, '0:2')).toEqual({ value: 1 });
    expect(warnings).toEqual([]);
  });

  it('keeps the text and the range of an array formula on its cell and leaves the cells it covers as values', () => {
    const { sheet } = read(row(1, '<c r="A1"><f t="array" ref="A1:A3">ROW(1:3)</f><v>1</v></c>') + row(2, '<c r="A2"><v>2</v></c>') + row(3, '<c r="A3"><v>3</v></c><c r="B3"><f t="array">SUM(A1:A3)</f><v>6</v></c><c r="C3"><f t="array" ref="C3"/><v>0</v></c>'));
    expect(cell(sheet, '0:0')).toEqual({ value: 1, formula: 'ROW(1:3)', formulaInfo: { type: 'array', ref: 'A1:A3' } });
    expect(cell(sheet, '1:0')).toEqual({ value: 2 });
    expect(cell(sheet, '2:1')).toEqual({ value: 6, formula: 'SUM(A1:A3)', formulaInfo: { type: 'array' } });
    expect(cell(sheet, '2:2')).toEqual({ value: 0, formulaInfo: { type: 'array', ref: 'C3' } });
  });

  it('notes a data table without making a formula of it', () => {
    const { sheet } = read(row(1, '<c r="A1"><f t="dataTable" ref="A1:B2" dt2D="1" r1="X1" r2="Y1"/><v>5</v></c><c r="B1"><f t="dataTable"/><v>6</v></c>'));
    expect(cell(sheet, '0:0')).toEqual({ value: 5, formulaInfo: { type: 'dataTable', ref: 'A1:B2' } });
    expect(cell(sheet, '0:1')).toEqual({ value: 6, formulaInfo: { type: 'dataTable' } });
  });
});

describe('readSheet: formats', () => {
  it('gives each cell its format: style, number format and the format index; the default format adds nothing', () => {
    const { sheet, warnings } = read(row(1, '<c r="A1"><v>1</v></c><c r="B1" s="0"><v>1</v></c><c r="C1" s="1"><v>1</v></c><c r="D1" s="3"><v>1</v></c>'));
    expect(warnings).toEqual([]);
    expect(cell(sheet, '0:0')).toEqual({ value: 1 });
    expect(cell(sheet, '0:1')).toEqual({ value: 1, styleIndex: 0 });
    expect(cell(sheet, '0:2')).toEqual({ value: 1, styleIndex: 1, style: { bold: true, fontColor: '#ff0000', backgroundColor: '#ed7d31' } });
    expect(cell(sheet, '0:3')).toEqual({ value: 1, styleIndex: 3, style: { fontFamily: 'Calibri', fontSize: 11 }, numberFormat: { code: '0.0" kg"' } });
  });

  it('shares one style object between the cells of a format', () => {
    const { sheet } = read(row(1, '<c r="A1" s="1"><v>1</v></c><c r="B1" s="1"><v>2</v></c>'));
    expect(cell(sheet, '0:0')?.style).toBe(cell(sheet, '0:1')?.style);
  });

  it('warns once about formats the file does not have, and reads the cell unformatted', () => {
    const { sheet, warnings } = read(row(1, '<c r="A1" s="99"><v>1</v></c><c r="B1" s="-1"><v>2</v></c><c r="C1" s="x"><v>3</v></c><c r="D1" s="1.5"><v>4</v></c><c r="E1" s="__proto__"><v>5</v></c>'));
    expect([...sheet.cells.values()]).toEqual([{ value: 1 }, { value: 2 }, { value: 3 }, { value: 4 }, { value: 5 }]);
    expect(warnings).toEqual(['S: 5 cell(s) use a format the file does not have; imported unformatted.']);
  });
});

describe('readSheet: merges', () => {
  it('reads the ranges and drops the cells a merge covers but its first', () => {
    const { sheet } = read(row(1, '<c r="A1"><v>1</v></c><c r="B1"><v>2</v></c><c r="C1"><v>3</v></c>') + row(2, '<c r="A2"><v>4</v></c><c r="B2"><v>5</v></c><c r="D2"><v>6</v></c>'), {
      tail: '<mergeCells count="3"><mergeCell ref="A1:B2"/><mergeCell ref="bad"/><mergeCell/><mergeCell ref="D2:C1"/></mergeCells>',
    });
    expect(sheet.mergedRanges).toEqual([
      { startRow: 0, startCol: 0, endRow: 1, endCol: 1 },
      { startRow: 0, startCol: 2, endRow: 1, endCol: 3 },
    ]);
    expect([...sheet.cells.keys()]).toEqual(['0:0', '0:2']);
  });

  it('walks the cells instead of the range for a huge merge', () => {
    const { sheet } = read(row(1, '<c r="A1"><v>1</v></c><c r="C3"><v>2</v></c><c r="XFD1048576"><v>3</v></c>'), {
      tail: '<mergeCells><mergeCell ref="A1:XFD1048576"/></mergeCells>',
    });
    expect([...sheet.cells.keys()]).toEqual(['0:0']);
    expect(sheet.mergedRanges).toHaveLength(1);
  });

  it('recomputes the extent from what is left: the cells a merge covers go, the widths of the columns the file sets stay', () => {
    const { sheet } = read(row(1, '<c r="A1"><v>1</v></c><c r="Z1"><v>2</v></c>'), {
      head: '<cols><col min="1" max="30" width="10"/></cols>',
      tail: '<mergeCells><mergeCell ref="A1:Z1"/><mergeCell ref="A1:B1"/></mergeCells>',
    });
    expect([...sheet.cells.keys()]).toEqual(['0:0']);
    expect([...(sheet.columnWidths as Map<number, number>).keys()]).toEqual(Array.from({ length: 30 }, (_, i) => i));
  });

  it('has no mergedRanges without merges', () => {
    expect(read(row(1, '<c r="A1"><v>1</v></c>')).sheet.mergedRanges).toBeUndefined();
  });
});

describe('readSheet: hyperlinks', () => {
  const rels: XlsxRelationship[] = [{ id: 'rId1', type: 'x/hyperlink', kind: 'hyperlink', target: 'https://example.com/a', external: true }];

  it('links a cell by its relationship target, keeping its value and formula', () => {
    const { sheet, warnings } = read(row(1, '<c r="A1" t="s"><v>0</v></c><c r="B1"><f>A1&amp;"!"</f><v>1</v></c><c r="C1"><v>3</v></c>'), {
      strings: ['click'],
      rels,
      tail: '<hyperlinks><hyperlink ref="A1" r:id="rId1" display="d" tooltip="t"/><hyperlink ref="B1" r:id="rId1"/></hyperlinks>',
    });
    expect(warnings).toEqual([]);
    expect(cell(sheet, '0:0')).toMatchObject({ value: 'click', hyperlink: { url: 'https://example.com/a', tooltip: 't' } });
    expect(cell(sheet, '0:1')).toMatchObject({ value: 1, formula: 'A1&"!"', hyperlink: 'https://example.com/a' });
    expect(cell(sheet, '0:2')?.hyperlink).toBeUndefined();
    expect(sheet.details?.hyperlinks).toEqual([
      { ref: 'A1', target: 'https://example.com/a', display: 'd', tooltip: 't' },
      { ref: 'B1', target: 'https://example.com/a' },
    ]);
  });

  it('links every kept cell of a range, whichever of range and cells is smaller', () => {
    const body = row(1, '<c r="A1"><v>1</v></c><c r="B1"><v>2</v></c><c r="C1"><v>3</v></c>');
    const small = read(body, { rels, tail: '<hyperlinks><hyperlink ref="A1:B2" r:id="rId1"/></hyperlinks>' }).sheet;
    expect([...small.cells.values()].map((c) => c.hyperlink)).toEqual(['https://example.com/a', 'https://example.com/a', undefined]);
    const huge = read(body, { rels, tail: '<hyperlinks><hyperlink ref="A1:XFD100" r:id="rId1"/></hyperlinks>' }).sheet;
    expect([...huge.cells.values()].map((c) => c.hyperlink)).toEqual(Array(3).fill('https://example.com/a'));
  });

  it('keeps an internal link (location) as an internal link, and ignores a link with no usable reference', () => {
    const { sheet, warnings } = read(row(1, '<c r="A1"><v>1</v></c>'), {
      rels,
      tail: '<hyperlinks><hyperlink ref="A1" location="Sheet2!A1"/><hyperlink ref="nonsense" r:id="rId1"/><hyperlink r:id="rId1"/></hyperlinks>',
    });
    expect(cell(sheet, '0:0')?.hyperlink).toEqual({ location: 'Sheet2!A1' });
    expect(sheet.details?.hyperlinks).toEqual([{ ref: 'A1', location: 'Sheet2!A1' }, { ref: 'nonsense', target: 'https://example.com/a' }]);
    expect(warnings).toEqual([]);
  });

  it('warns about a link whose relationship the sheet does not have', () => {
    const { sheet, warnings } = read(row(1, '<c r="A1"><v>1</v></c>'), { tail: '<hyperlinks><hyperlink ref="A1" r:id="rId9"/></hyperlinks>' });
    expect(cell(sheet, '0:0')?.hyperlink).toBeUndefined();
    expect(warnings).toEqual(['The hyperlink at A1 names the relationship rId9, which the sheet does not have.']);
  });

  it('does not let a relationship id like __proto__ find anything', () => {
    const { warnings } = read(row(1, '<c r="A1"><v>1</v></c>'), { rels, tail: '<hyperlinks><hyperlink ref="A1" r:id="__proto__"/><hyperlink ref="A1" r:id="constructor"/></hyperlinks>' });
    expect(warnings).toHaveLength(2);
  });
});

describe('readSheet: columns and rows', () => {
  it('reads widths and hidden columns, past the last column with a cell too', () => {
    const { sheet } = read(row(1, '<c r="A1"><v>1</v></c><c r="D1"><v>1</v></c>'), {
      head:
        '<cols><col min="1" max="2" width="10"/><col min="3" max="3" hidden="1" width="20" customWidth="1"/><col min="2" max="2" hidden="0"/>' +
        '<col min="4" max="16384" width="30" hidden="true"/><col min="0" max="1" width="5"/><col min="5" max="3" width="5"/><col min="x" max="3"/><col max="3"/></cols>',
    });
    const widths = sheet.columnWidths as Map<number, number>;
    expect([...widths].slice(0, 5)).toEqual([[0, 75], [1, 75], [2, 145], [3, 215], [4, 215]]);
    expect(widths.size).toBe(16384);
    expect(widths.get(16383)).toBe(215);
    const hidden = sheet.hiddenCols as Set<number>;
    expect(hidden.size).toBe(16382);
    expect(hidden.has(1)).toBe(false);
    expect(hidden.has(2) && hidden.has(3) && hidden.has(16383)).toBe(true);
    expect(sheet.details?.columns).toHaveLength(4);
  });

  it('keeps the width, hidden state and format of the columns past the last cell, as it keeps those of the rows (one rule)', () => {
    const { sheet, warnings } = read(row(1, '<c r="A1"><v>1</v></c>') + row(10, '', ' ht="30" customHeight="1" hidden="1"'), {
      head: '<cols><col min="3" max="3" width="9" customWidth="1" style="1"/><col min="5" max="5" width="9" customWidth="1" style="1"/><col min="7" max="7" hidden="1"/></cols>',
    });
    expect([...(sheet.columnWidths as Map<number, number>)]).toEqual([[2, 68], [4, 68]]);
    expect([...(sheet.hiddenCols as Set<number>)]).toEqual([6]);
    expect([...(sheet.rowHeights as Map<number, number>)]).toEqual([[9, 40]]);
    expect([...(sheet.hiddenRows as Set<number>)]).toEqual([9]);
    expect(warnings).toEqual([]);
  });

  it('un-hides a column a later entry shows', () => {
    const { sheet } = read(row(1, '<c r="C1"><v>1</v></c>'), { head: '<cols><col min="1" max="3" hidden="1"/><col min="2" max="2" hidden="0"/></cols>' });
    expect([...(sheet.hiddenCols as Set<number>)]).toEqual([0, 2]);
  });

  it('reads every column attribute into details', () => {
    const { sheet } = read('', { head: '<cols><col min="2" max="4" width="12.5" hidden="1" customWidth="1" bestFit="1" style="3" outlineLevel="2" collapsed="1"/><col min="9" max="9"/></cols>' });
    expect(sheet.details?.columns).toEqual([
      { min: 2, max: 4, width: 12.5, hidden: true, customWidth: true, bestFit: true, style: 3, outlineLevel: 2, collapsed: true },
      { min: 9, max: 9 },
    ]);
  });

  it('reads row heights (points to px) and hidden rows, past the last row with a cell too, and every row attribute into details', () => {
    const { sheet } = read(
      row(1, '<c r="A1"><v>1</v></c>', ' ht="15" customHeight="1" hidden="1" s="2" customFormat="1" outlineLevel="1" collapsed="0" spans="1:1"') +
        row(2, '<c r="A2"><v>1</v></c>', ' ht="30"') +
        row(3, '', ' hidden="1"') +
        row(4, '', ' ht="45"') +
        row(5, '<c r="A5"><v>1</v></c>') +
        row(9, '', ' ht="60" hidden="1"')
    );
    expect([...(sheet.rowHeights as Map<number, number>)]).toEqual([[0, 20], [1, 40], [3, 60], [8, 80]]);
    expect([...(sheet.hiddenRows as Set<number>)]).toEqual([0, 2, 8]);
    expect(sheet.details?.rows).toEqual([
      { row: 0, height: 15, hidden: true, customHeight: true, style: 2, customFormat: true, outlineLevel: 1, collapsed: false },
      { row: 1, height: 30 },
      { row: 2, hidden: true },
      { row: 3, height: 45 },
      { row: 8, height: 60, hidden: true },
    ]);
  });

  it('has empty tables for a sheet with neither', () => {
    const { sheet } = read(row(1, '<c r="A1"><v>1</v></c>'));
    expect(sheet.columnWidths?.size).toBe(0);
    expect(sheet.rowHeights?.size).toBe(0);
    expect(sheet.details?.columns).toEqual([]);
    expect(sheet.details?.rows).toEqual([]);
  });
});

describe('readSheet: views, properties, defaults, extensions', () => {
  it('reads frozen panes', () => {
    const view = (pane: string) => read('', { head: `<sheetViews><sheetView workbookViewId="0">${pane}</sheetView></sheetViews>` }).sheet;
    const a = view('<pane xSplit="2" ySplit="3" topLeftCell="C4" activePane="bottomRight" state="frozen"/>');
    expect([a.frozenRows, a.frozenCols]).toEqual([3, 2]);
    expect(view('<pane ySplit="1" state="frozen"/>').frozenCols).toBeUndefined();
    expect(view('<pane xSplit="1" state="frozen"/>').frozenRows).toBeUndefined();
    expect(view('<pane xSplit="0" ySplit="0" state="frozen"/>').frozenRows).toBeUndefined();
    expect(view('<pane xSplit="2" ySplit="3" state="split"/>').frozenRows).toBeUndefined();
    // frozenSplit (ECMA-376 18.3.1.66) is frozen, split before it was frozen
    const split = view('<pane xSplit="2" ySplit="3" state="frozenSplit"/>');
    expect([split.frozenRows, split.frozenCols]).toEqual([3, 2]);
    expect(view('').frozenRows).toBeUndefined();
  });

  it('finds a frozen pane in any of several views', () => {
    const { sheet } = read('', { head: '<sheetViews><sheetView/><sheetView><pane ySplit="2" state="frozen"/></sheetView></sheetViews>' });
    expect(sheet.frozenRows).toBe(2);
    expect(sheet.details?.views).toHaveLength(2);
  });

  it('reads view attributes, the pane and the active cells into details', () => {
    const { sheet } = read('', {
      head:
        '<sheetViews><sheetView showGridLines="0" showRowColHeaders="0" showZeros="0" rightToLeft="1" tabSelected="1" zoomScale="150" zoomScaleNormal="100" view="pageBreakPreview" topLeftCell="B2">' +
        '<pane xSplit="1" ySplit="2" topLeftCell="B3" activePane="bottomRight" state="frozen"/><selection activeCell="C5" sqref="C5"/><selection pane="topRight"/><selection activeCell="A1"/></sheetView><sheetView/></sheetViews>',
    });
    expect(sheet.details?.views).toEqual([
      {
        showGridLines: false, showRowColHeaders: false, showZeros: false, rightToLeft: true, tabSelected: true, zoomScale: 150, zoomScaleNormal: 100, view: 'pageBreakPreview', topLeftCell: 'B2',
        pane: { xSplit: 1, ySplit: 2, topLeftCell: 'B3', activePane: 'bottomRight', state: 'frozen' },
        activeCells: ['C5', 'A1'],
      },
      { activeCells: [] },
    ]);
  });

  it('reads sheet properties, with the tab colour resolved', () => {
    const { sheet } = read('', { head: '<sheetPr codeName="Sheet1" filterMode="1"><tabColor theme="5" tint="0.4"/><outlinePr summaryBelow="0" summaryRight="1"/><pageSetUpPr fitToPage="1"/></sheetPr>' });
    expect(sheet.details?.properties).toEqual({
      codeName: 'Sheet1',
      filterMode: true,
      tabColor: { theme: 5, tint: 0.4, resolved: '#f4b183' },
      summaryBelow: false,
      summaryRight: true,
      fitToPage: true,
    });
    expect(read('', { head: '<sheetPr><outlinePr/></sheetPr>' }).sheet.details?.properties).toEqual({});
    expect(read('').sheet.details?.properties).toEqual({});
  });

  it('reads a self-closing sheetPr and dimension', () => {
    const { sheet } = read('', { head: '<sheetPr codeName="X"/><dimension ref="A1:C9"/>' });
    expect(sheet.details?.properties).toEqual({ codeName: 'X' });
    expect(sheet.details?.dimension).toBe('A1:C9');
  });

  it('reads the format defaults', () => {
    const { sheet } = read('', { head: '<sheetFormatPr baseColWidth="8" defaultColWidth="9.5" defaultRowHeight="15" customHeight="1" zeroHeight="1" outlineLevelRow="2" outlineLevelCol="3"/>' });
    expect(sheet.details?.format).toEqual({ baseColWidth: 8, defaultColWidth: 9.5, defaultRowHeight: 15, customHeight: true, zeroHeight: true, outlineLevelRow: 2, outlineLevelCol: 3 });
    expect(read('').sheet.details?.format).toEqual({});
  });

  it('captures extLst raw, as written, and the state and part of the sheet', () => {
    const ext = '<extLst><ext uri="{X}" xmlns:x14="urn:x14"><x14:sparklineGroups><x14:sparklineGroup/></x14:sparklineGroups></ext></extLst>';
    const { sheet } = read('', { tail: ext, state: 'hidden' });
    expect(sheet.details?.extLst).toBe(ext);
    expect(sheet.details?.state).toBe('hidden');
    expect(sheet.details?.part).toBe('xl/worksheets/sheet1.xml');
    expect(sheet.details?.wellFormed).toBe(true);
    expect(read('').sheet.details?.extLst).toBeUndefined();
    expect(read('').sheet.details?.dimension).toBeUndefined();
  });

  it('gives the sheet name as given and an empty part when the reference has none', () => {
    const noPart = run('<worksheet><sheetData/></worksheet>', refOf({ name: 'N', part: undefined }), {}, []);
    expect(noPart.name).toBe('N');
    expect(noPart.details?.part).toBe('');
  });
});

describe('readSheet: sheet properties the editor keeps (S7)', () => {
  const view = (attrs: string, extra = '') => read('', { head: `${extra}<sheetViews><sheetView ${attrs}/></sheetViews>` });

  it('reads the zoom, hidden grid lines and the right-to-left view of the first view, and the tab colour as #rrggbb', () => {
    const { sheet } = read('', { head: '<sheetPr><tabColor rgb="FF00B050"/></sheetPr><sheetViews><sheetView zoomScale="150" showGridLines="0" rightToLeft="1"/></sheetViews>' });
    expect([sheet.zoom, sheet.showGridLines, sheet.rtl, sheet.tabColor]).toEqual([150, false, true, '#00b050']);
    // a theme colour with a tint and an indexed colour are resolved to RGB
    expect(read('', { head: '<sheetPr><tabColor theme="5" tint="0.4"/></sheetPr>' }).sheet.tabColor).toBe('#f4b183');
    expect(read('', { head: '<sheetPr><tabColor indexed="10"/></sheetPr>' }).sheet.tabColor).toBe('#ff0000');
  });

  it('leaves out what is the default: 100% zoom, shown grid lines, left to right, no tab colour, a visible sheet', () => {
    const { sheet } = view('zoomScale="100" showGridLines="1" rightToLeft="0"');
    expect(Object.keys(sheet).filter((k) => ['zoom', 'showGridLines', 'rtl', 'tabColor', 'visibility'].includes(k))).toEqual([]);
    expect(Object.keys(read('').sheet).filter((k) => ['zoom', 'showGridLines', 'rtl', 'tabColor', 'visibility'].includes(k))).toEqual([]);
    expect(read('', { head: '<sheetPr><tabColor auto="1"/></sheetPr>' }).sheet.tabColor).toBeUndefined();
  });

  it('takes the state of the sheet: hidden and very hidden are kept, anything else the reader made visible is not carried', () => {
    expect(read('', { state: 'hidden' }).sheet.visibility).toBe('hidden');
    expect(read('', { state: 'veryHidden' }).sheet.visibility).toBe('veryHidden');
    expect(read('', { state: 'visible' }).sheet.visibility).toBeUndefined();
  });

  it.each(['NaN', '-5', '0', '9', '401', '1e9', '99999999999999999999', 'abc', '', '0x40', 'Infinity'])('zoomScale="%s" is outside Excel\'s 10 to 400 or not a number: the sheet is shown at 100%, with one warning', (zoom) => {
    const { sheet, warnings } = view(`zoomScale="${zoom}"`);
    expect(sheet.zoom).toBeUndefined();
    const parsed = Number(zoom);
    if (zoom !== '' && Number.isFinite(parsed) && /^[-\d.e]+$/i.test(zoom)) expect(warnings.some((w) => /zoom .* outside Excel's range/.test(w))).toBe(true);
  });

  it('rounds a fractional zoom and keeps the bounds 10 and 400', () => {
    expect(view('zoomScale="149.6"').sheet.zoom).toBe(150);
    expect(view('zoomScale="10"').sheet.zoom).toBe(10);
    expect(view('zoomScale="400"').sheet.zoom).toBe(400);
  });

  it('ignores a tab colour that cannot be resolved (garbage attributes)', () => {
    expect(read('', { head: '<sheetPr><tabColor rgb="zzzzzzzz"/></sheetPr>' }).sheet.tabColor).toBeUndefined();
    expect(read('', { head: '<sheetPr><tabColor theme="999"/></sheetPr>' }).sheet.tabColor).toBeUndefined();
    expect(read('', { head: '<sheetPr><tabColor/></sheetPr>' }).sheet.tabColor).toBeUndefined();
  });
});

describe('readSheet: damage', () => {
  it('reads an absent part as an empty sheet', () => {
    const sheet = run(undefined, refOf({ name: 'Gone' }), {}, []);
    expect(sheet.cells.size).toBe(0);
    expect(sheet.details?.wellFormed).toBe(true);
  });

  it('keeps what precedes the damage, drops the cell the damage cut off, and says so', () => {
    const warnings: string[] = [];
    const xml = `<worksheet ${MAIN_NS}><sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c></row><row r="2"><c r="A2"><v>3</v></c><c r="B2"><v>4</v></row></sheetData></worksheet>`;
    const sheet = run(xml, refOf(), {}, warnings);
    expect([...sheet.cells.keys()]).toEqual(['0:0', '0:1', '1:0']);
    expect(sheet.details?.wellFormed).toBe(false);
    expect(warnings).toEqual(['The sheet "S" is not well-formed XML; it was read as far as the damage (3 cells).']);
  });

  it('reads nothing from a sheet nested past the depth cap', () => {
    const warnings: string[] = [];
    const sheet = run('<a>'.repeat(300), refOf({ name: 'D' }), {}, warnings);
    expect(sheet.cells.size).toBe(0);
    expect(warnings).toHaveLength(1);
  });

  it('limits the single-cell warnings of a sheet and counts the rest', () => {
    const cells = Array.from({ length: 25 }, (_, i) => `<c r="A${i + 1}"><v>x${i}</v></c>`).join('');
    const { warnings } = read(row(1, cells));
    expect(warnings).toHaveLength(21);
    expect(warnings[20]).toBe('S: 5 more cell warnings were left out.');
  });

  it('ignores small elements that are not well-formed on their own, and unknown elements', () => {
    const { sheet } = read(row(1, '<c r="A1"><v>1</v></c>'), { head: '<cols><col min="1" max="1" width="5"/></cols><unknownThing a="1"><c r="Z9"><v>9</v></c></unknownThing>', tail: '<mergeCells><mergeCell ref="B2:C3"/></mergeCells><pageMargins left="1"/>' });
    expect([...sheet.cells.keys()]).toEqual(['0:0']);
    expect(sheet.mergedRanges).toHaveLength(1);
  });

  it('keeps the first of a small element that is written twice', () => {
    const { sheet } = read('', { head: '<dimension ref="A1"/><dimension ref="B2"/><mergeCells><mergeCell ref="A1:B1"/></mergeCells><mergeCells><mergeCell ref="A2:B2"/></mergeCells>' });
    expect(sheet.details?.dimension).toBe('A1');
    expect(sheet.mergedRanges).toEqual([{ startRow: 0, startCol: 0, endRow: 0, endCol: 1 }]);
  });
});

describe('readSheet: counts and sizes are bounded', () => {
  const rels: XlsxRelationship[] = [{ id: 'rId1', type: 'x/hyperlink', kind: 'hyperlink', target: 'https://example.com/a', external: true }];
  const merge = (i: number) => `<mergeCell ref="A${i + 1}:B${i + 2}"/>`;
  const link = (i: number, id = 'rId1') => `<hyperlink ref="A${i + 1}" r:id="${id}"/>`;
  const one = row(1, '<c r="A1"><v>1</v></c>');

  it('keeps the merged ranges up to the package budget (maxRanges) and counts the rest in one warning', () => {
    const { sheet, warnings } = read(one, { ranges: 3, tail: `<mergeCells>${Array.from({ length: 5 }, (_, i) => merge(i)).join('')}</mergeCells>` });
    expect(sheet.mergedRanges).toHaveLength(3);
    expect(warnings).toEqual([`S: 2 merged range(s) were left out (the limit is ${MAX_MERGES} per sheet and maxRanges for the workbook).`]);
  });

  it('draws merges and hyperlinks on the same budget, and the budget on all the sheets that share it', () => {
    const budget = readBudget({ ...DEFAULT_IMPORT_LIMITS, maxRanges: 4 });
    const warnings: string[] = [];
    const ctx = { styles: parseStyles(el(`<styleSheet ${MAIN_NS}/>`), DEFAULT_THEME_COLORS), sharedStrings: [], colors: { themeColors: DEFAULT_THEME_COLORS }, budget, warn: (m: string) => warnings.push(m) };
    const xml = `<worksheet ${MAIN_NS} ${REL_NS}><sheetData/><mergeCells>${merge(0)}${merge(1)}${merge(2)}</mergeCells><hyperlinks>${link(0)}${link(1)}</hyperlinks></worksheet>`;
    const first = readSheet(xml, refOf({ name: 'One', rels }), ctx);
    expect(first.mergedRanges).toHaveLength(3);
    expect(first.details?.hyperlinks).toHaveLength(1);
    expect(budget.ranges).toBe(0);
    const second = readSheet(xml, refOf({ name: 'Two', rels }), ctx);
    expect(second.mergedRanges).toBeUndefined();
    expect(second.details?.hyperlinks).toEqual([]);
    expect(warnings).toEqual([
      `One: 1 hyperlink(s) were left out (the limit is ${MAX_HYPERLINKS} per sheet and maxRanges for the workbook).`,
      `Two: 3 merged range(s) were left out (the limit is ${MAX_MERGES} per sheet and maxRanges for the workbook).`,
      `Two: 2 hyperlink(s) were left out (the limit is ${MAX_HYPERLINKS} per sheet and maxRanges for the workbook).`,
    ]);
  });

  it('does not count an unreadable merge or a link without a ref against the budget or as left out', () => {
    const { sheet, warnings } = read(one, {
      ranges: 1,
      rels,
      tail: `<mergeCells><mergeCell ref="bad"/><mergeCell/>${merge(0)}<mergeCell ref="${'A1:'.repeat(1_000_000)}"/></mergeCells><hyperlinks><hyperlink r:id="rId1"/></hyperlinks>`,
    });
    expect(sheet.mergedRanges).toHaveLength(1);
    expect(sheet.details?.hyperlinks).toEqual([]);
    expect(warnings).toEqual([]);
  });

  it('reads at most MAX_MERGES merges from one sheet, and says how many were left out', () => {
    const merges = Array.from({ length: MAX_MERGES + 3 }, (_, i) => `<mergeCell ref="A${(i % 1_000_000) + 1}:B${(i % 1_000_000) + 2}"/>`).join('');
    const { sheet, warnings } = read(one, { ranges: 3_000_000, tail: `<mergeCells>${merges}</mergeCells>` });
    expect(sheet.mergedRanges).toHaveLength(MAX_MERGES);
    expect(warnings).toEqual([`S: 3 merged range(s) were left out (the limit is ${MAX_MERGES} per sheet and maxRanges for the workbook).`]);
  }, 120_000);

  it('reads at most MAX_HYPERLINKS (Excel\'s own limit, 65,530) from one sheet', () => {
    expect(MAX_HYPERLINKS).toBe(65_530);
    const links = Array.from({ length: MAX_HYPERLINKS + 2 }, (_, i) => link(i)).join('');
    const { sheet, warnings } = read(one, { rels, tail: `<hyperlinks>${links}</hyperlinks>` });
    expect(sheet.details?.hyperlinks).toHaveLength(MAX_HYPERLINKS);
    expect(cell(sheet, '0:0')?.hyperlink).toBe('https://example.com/a');
    expect(warnings).toEqual([`S: 2 hyperlink(s) were left out (the limit is ${MAX_HYPERLINKS} per sheet and maxRanges for the workbook).`]);
  });

  it('warns about links with no relationship for the first few, then counts the rest', () => {
    const links = Array.from({ length: 100 }, (_, i) => link(i, `rId${i + 10}`)).join('');
    const { warnings } = read(one, { rels, tail: `<hyperlinks>${links}</hyperlinks>` });
    expect(warnings).toHaveLength(21);
    expect(warnings[0]).toBe('The hyperlink at A1 names the relationship rId10, which the sheet does not have.');
    expect(warnings[19]).toBe('The hyperlink at A20 names the relationship rId29, which the sheet does not have.');
    expect(warnings[20]).toBe('80 more S hyperlink warnings were left out.');
  });

  it('reads only the first mergeCells and hyperlinks element, and only the children they own', () => {
    const { sheet } = read(one, {
      rels,
      tail:
        `<hyperlinks>${link(0)}</hyperlinks><hyperlinks>${link(1)}</hyperlinks><mergeCells>${merge(0)}</mergeCells><mergeCells>${merge(5)}</mergeCells>` +
        `<cols>${merge(7)}${link(8)}</cols><mergeCells/><sheetPr>${merge(9)}</sheetPr>`,
    });
    expect(sheet.details?.hyperlinks.map((h) => h.ref)).toEqual(['A1']);
    expect(sheet.mergedRanges).toEqual([{ startRow: 0, startCol: 0, endRow: 1, endCol: 1 }]);
  });

  it('does not read a mergeCell or hyperlink that sits anywhere but directly in its own list', () => {
    const { sheet } = read(one, { rels, tail: `<mergeCells><x>${merge(0)}</x></mergeCells><hyperlinks><x>${link(0)}</x></hyperlinks>` });
    expect(sheet.mergedRanges).toBeUndefined();
    expect(sheet.details?.hyperlinks).toEqual([]);
  });

  it.each([
    ['sheetViews', (pad: string) => `<sheetViews><sheetView workbookViewId="0" topLeftCell="${pad}"/></sheetViews>`],
    ['sheetPr', (pad: string) => `<sheetPr codeName="${pad}"/>`],
    ['dimension', (pad: string) => `<dimension ref="${pad}"/>`],
    ['sheetFormatPr', (pad: string) => `<sheetFormatPr x="${pad}"></sheetFormatPr>`],
  ])('leaves out a %s element over MAX_TREE_CHARS, with one warning, and reads one at the limit', (tag, make) => {
    const fixed = make('').length;
    const atLimit = read('', { head: make('x'.repeat(MAX_TREE_CHARS - fixed)) });
    expect(atLimit.warnings).toEqual([]);
    const over = read('', { head: make('x'.repeat(MAX_TREE_CHARS - fixed + 1)) });
    expect(over.warnings).toEqual([`S: the ${tag} element is over ${MAX_TREE_CHARS} characters; it was not read.`]);
  });

  it('leaves out an over-long element and reads nothing of it (here sheetViews: no views, no frozen panes)', () => {
    const long = `<sheetViews><sheetView workbookViewId="0"><pane state="frozen" xSplit="1"/>${'<selection activeCell="A1"/>'.repeat(5_000)}</sheetView></sheetViews>`;
    expect(long.length).toBeGreaterThan(MAX_TREE_CHARS);
    const { sheet, warnings } = read('', { head: long });
    expect(sheet.details?.views).toEqual([]);
    expect(sheet.frozenCols).toBeUndefined();
    expect(warnings).toHaveLength(1);
    // the over-long one is said once however often it comes (a second, normal one is not read either: the first of a name counts)
    const second = read('', { head: `${long}<sheetViews><sheetView workbookViewId="0"/></sheetViews>${long}` });
    expect(second.sheet.details?.views).toEqual([]);
    expect(second.warnings).toHaveLength(1);
  });

  it('keeps extLst up to MAX_EXT_CHARS, and leaves a longer one out with a warning', () => {
    const wrap = (n: number) => `<extLst>${'a'.repeat(n - '<extLst></extLst>'.length)}</extLst>`;
    const ok = read('', { tail: wrap(MAX_EXT_CHARS) });
    expect(ok.sheet.details?.extLst?.length).toBe(MAX_EXT_CHARS);
    expect(ok.warnings).toEqual([]);
    const over = read('', { tail: wrap(MAX_EXT_CHARS + 1) });
    expect(over.sheet.details?.extLst).toBeUndefined();
    expect(over.warnings).toEqual([`S: the extension list (extLst) is over ${MAX_EXT_CHARS} characters; it was not kept.`]);
  });
});

describe('readSheet: formula limits', () => {
  const longFormula = (n: number): string => `A1+"${'x'.repeat(n - 5)}"`;

  it('keeps a formula of exactly 8192 characters and drops one of 8193, keeping the value and saying so once', () => {
    expect(longFormula(8192)).toHaveLength(8192);
    const { sheet, warnings } = read(
      row(1, `<c r="A1"><f>${longFormula(8192)}</f><v>1</v></c><c r="B1"><f>${longFormula(8193)}</f><v>2</v></c><c r="C1"><f>${longFormula(20_000)}</f><v>3</v></c><c r="D1"><f>${longFormula(9000)}</f></c>`)
    );
    expect(cell(sheet, '0:0')?.formula).toHaveLength(8192);
    expect(cell(sheet, '0:1')).toEqual({ value: 2 });
    expect(cell(sheet, '0:2')).toEqual({ value: 3 });
    expect(sheet.cells.has('0:3')).toBe(false);
    expect(warnings).toEqual(['S: formulas left out, their values kept: 3 over 8192 characters (and the cells of a shared formula with such a master).']);
  });

  it('keeps the anchor of an array or data-table formula whose text is too long', () => {
    const { sheet } = read(row(1, `<c r="A1"><f t="array" ref="A1:A2">${longFormula(9000)}</f><v>1</v></c><c r="B1"><f t="dataTable" ref="B1">${longFormula(9000)}</f><v>2</v></c>`));
    expect(cell(sheet, '0:0')).toEqual({ value: 1, formulaInfo: { type: 'array', ref: 'A1:A2' } });
    expect(cell(sheet, '0:1')).toEqual({ value: 2, formulaInfo: { type: 'dataTable', ref: 'B1' } });
  });

  it('drops the cells of a shared formula whose master is too long without a warning each, keeping their values', () => {
    const { sheet, warnings } = read(
      row(1, `<c r="A1"><f t="shared" ref="A1:A3" si="0">${longFormula(9000)}</f><v>1</v></c>`) + row(2, '<c r="A2"><f t="shared" si="0"/><v>2</v></c>') + row(3, '<c r="A3"><f t="shared" si="0"/></c>')
    );
    expect([...sheet.cells.entries()]).toEqual([['0:0', { value: 1 }], ['1:0', { value: 2 }]]);
    expect(warnings).toEqual(['S: formulas left out, their values kept: 1 over 8192 characters (and the cells of a shared formula with such a master); 2 past the limit of 33554432 characters of expanded shared formulas.']);
  });

  it('stops expanding shared formulas at the budget of the sheet: the rest keep their values, one warning', () => {
    const children = Array.from({ length: 30 }, (_, i) => row(i + 2, `<c r="B${i + 2}"><f t="shared" si="0"/><v>${i}</v></c>`)).join('');
    const { sheet, warnings } = read(row(1, '<c r="B1"><f t="shared" ref="B1:B31" si="0">A1*2+$A$1</f><v>9</v></c>') + children, { maxFormulaChars: 100 });
    const formulas = [...sheet.cells.values()].map((c) => c.formula).filter((f): f is string => f !== undefined);
    // the master is not part of the budget; each child costs its length (9) and FORMULA_OVERHEAD (16), so four fit in 100
    expect(formulas).toHaveLength(1 + 4);
    expect(sheet.cells.size).toBe(31);
    expect([...sheet.cells.values()].filter((c) => c.formula === undefined)).toHaveLength(31 - formulas.length);
    expect(warnings).toEqual([`S: formulas left out, their values kept: ${31 - formulas.length} past the limit of 100 characters of expanded shared formulas.`]);
  });

  it('keeps the value-less cells of a shared group that is over budget out of the sheet', () => {
    const { sheet } = read(row(1, '<c r="B1"><f t="shared" ref="B1:B3" si="0">A1</f></c>') + row(2, '<c r="B2"><f t="shared" si="0"/></c>') + row(3, '<c r="B3"><f t="shared" si="0"/><v>5</v></c>'), { maxFormulaChars: 0 });
    expect([...sheet.cells.keys()]).toEqual(['0:1', '2:1']);
    expect(cell(sheet, '2:1')).toEqual({ value: 5 });
  });

  it('survives 30,000 children of a 21 KB master, without holding a copy of the formula per cell (the heap is proved by the child-process tests of hostile-memory.test.ts, not read here)', () => {
    const master = `<c r="A1"><f t="shared" ref="A1:A30001" si="0">${'1+'.repeat(10_500)}A1</f><v>0</v></c>`;
    const children = Array.from({ length: 30_000 }, (_, i) => `<row r="${i + 2}"><c r="A${i + 2}"><f t="shared" si="0"/><v>${i}</v></c></row>`).join('');
    const xml = `<worksheet ${MAIN_NS}><sheetData>${row(1, master)}${children}</sheetData></worksheet>`;
    const warnings: string[] = [];
    const sheet = run(xml, refOf(), {}, warnings);
    expect(sheet.cells.size).toBe(30_001);
    expect([...sheet.cells.values()].filter((c) => c.formula !== undefined)).toHaveLength(0);
    expect(warnings).toEqual(['S: formulas left out, their values kept: 1 over 8192 characters (and the cells of a shared formula with such a master); 30000 past the limit of 33554432 characters of expanded shared formulas.']);
  }, 120_000);

  it('stops 30,000 children of a master just under the cap at the budget (about 32 Mi characters)', () => {
    const text = `${'1+'.repeat(4000)}A1`;
    const children = Array.from({ length: 30_000 }, (_, i) => `<row r="${i + 2}"><c r="A${i + 2}"><f t="shared" si="0"/><v>${i}</v></c></row>`).join('');
    const xml = `<worksheet ${MAIN_NS}><sheetData>${row(1, `<c r="A1"><f t="shared" ref="A1:A30001" si="0">${text}</f><v>0</v></c>`)}${children}</sheetData></worksheet>`;
    const warnings: string[] = [];
    const sheet = run(xml, refOf(), {}, warnings);
    const chars = [...sheet.cells.values()].reduce((n, c) => n + (c.formula?.length ?? 0), 0);
    expect(chars).toBeGreaterThan(33_000_000);
    expect(chars).toBeLessThan(33_554_432 + 2 * 8200);
    expect(warnings).toHaveLength(1);
  }, 120_000);

  it('still expands a large legitimate shared column in full: 50,000 rows of a short formula', () => {
    const rows = Array.from({ length: 50_000 }, (_, i) => {
      const r = i + 2;
      return `<row r="${r}"><c r="A${r}"><v>${r}</v></c><c r="B${r}"><f t="shared" si="0"/><v>${r * 2}</v></c></row>`;
    }).join('');
    const head = row(1, '<c r="A1"><v>1</v></c><c r="B1"><f t="shared" ref="B1:B50001" si="0">A1*2+IF(A1&gt;0,1,0)</f><v>2</v></c>');
    const warnings: string[] = [];
    const sheet = run(`<worksheet ${MAIN_NS}><sheetData>${head}${rows}</sheetData></worksheet>`, refOf(), {}, warnings);
    expect(warnings).toEqual([]);
    expect(sheet.cells.size).toBe(100_002);
    expect(cell(sheet, '1:1')?.formula).toBe('A2*2+IF(A2>0,1,0)');
    expect(cell(sheet, '50000:1')?.formula).toBe('A50001*2+IF(A50001>0,1,0)');
    expect([...sheet.cells.values()].filter((c) => c.formula !== undefined)).toHaveLength(50_001);
  }, 120_000);
});

describe('readSheet: merges and hyperlinks at scale and in overlap', () => {
  const rels: XlsxRelationship[] = [{ id: 'rId1', type: 'x/hyperlink', kind: 'hyperlink', target: 'https://example.com/a', external: true }, { id: 'rId2', type: 'x/hyperlink', kind: 'hyperlink', target: 'https://example.com/b', external: true }];
  const colName = (c: number): string => {
    let out = '';
    for (let n = c + 1; n > 0; n = Math.floor((n - 1) / 26)) out = String.fromCharCode(65 + ((n - 1) % 26)) + out;
    return out;
  };
  /** `rows` x `cols` numeric cells, as the XML of the sheet's data. */
  const grid = (rows: number, cols: number): string => {
    const out: string[] = [];
    for (let r = 1; r <= rows; r++) {
      const cells: string[] = [];
      for (let c = 0; c < cols; c++) cells.push(`<c r="${colName(c)}${r}"><v>${r * c}</v></c>`);
      out.push(`<row r="${r}">${cells.join('')}</row>`);
    }
    return out.join('');
  };
  const sheetXml = (data: string, tail: string): string => `<worksheet ${MAIN_NS} ${REL_NS}><sheetData>${data}</sheetData>${tail}</worksheet>`;

  it('drops what each merge covers when merges overlap, share a first cell or sit inside one another', () => {
    const { sheet } = read(grid(4, 4), {
      tail: '<mergeCells><mergeCell ref="A1:B2"/><mergeCell ref="A1:A3"/><mergeCell ref="B2:C3"/><mergeCell ref="D4:D4"/><mergeCell ref="D1:D2"/></mergeCells>',
    });
    // A1 starts two merges and is covered by neither as a non-first cell; B2 starts one but lies in another, so it goes; D4 is a one-cell merge
    expect([...sheet.cells.keys()].sort()).toEqual(['0:0', '0:2', '0:3', '2:3', '3:0', '3:1', '3:2', '3:3']);
  });

  it('reads cells that are not in row order', () => {
    const { sheet } = read('<row r="3"><c r="A3"><v>1</v></c><c r="B3"><v>2</v></c></row><row r="1"><c r="A1"><v>3</v></c><c r="B1"><v>4</v></c></row>', {
      rels,
      tail: '<mergeCells><mergeCell ref="A1:B1"/></mergeCells><hyperlinks><hyperlink ref="A3:B3" r:id="rId1"/></hyperlinks>',
    });
    expect([...sheet.cells.keys()].sort()).toEqual(['0:0', '2:0', '2:1']);
    expect(cell(sheet, '2:1')?.hyperlink).toBe('https://example.com/a');
    expect(cell(sheet, '0:0')?.hyperlink).toBeUndefined();
  });

  it('lets the last of overlapping links win, and ignores links with no target or an unusable ref', () => {
    const { sheet } = read(grid(3, 3), {
      rels,
      tail:
        '<hyperlinks><hyperlink ref="A1:C3" r:id="rId1"/><hyperlink ref="B2:C3" r:id="rId2"/><hyperlink ref="C3" location="X!A1"/><hyperlink ref="nonsense" r:id="rId2"/><hyperlink ref="A1" r:id="rId1"/><hyperlink ref="B2" r:id="rId2"/></hyperlinks>',
    });
    // (the internal link written after the others on C3 is the one C3 has: the last link written wins, whatever its kind)
    const links = [...sheet.cells.entries()].map(([k, c]) => [k, typeof c.hyperlink === 'string' ? c.hyperlink.slice(-1) : c.hyperlink]);
    expect(Object.fromEntries(links)).toEqual({ '0:0': 'a', '0:1': 'a', '0:2': 'a', '1:0': 'a', '1:1': 'b', '1:2': 'b', '2:0': 'a', '2:1': 'b', '2:2': { location: 'X!A1' } });
  });

  it('agrees with applying the merges and links one by one, over generated sheets', () => {
    let seed = 7;
    const next = () => ((seed = (seed * 1103515245 + 12345) & 0x7fffffff) / 0x7fffffff);
    const int = (n: number) => Math.floor(next() * n);
    for (let round = 0; round < 40; round++) {
      const rows = 2 + int(12);
      const cols = 2 + int(8);
      const keys = new Set<string>();
      const data: string[] = [];
      for (let k = 0; k < 40; k++) {
        const r = int(rows);
        const c = int(cols);
        if (keys.has(`${r}:${c}`)) continue;
        keys.add(`${r}:${c}`);
        data.push(`<row r="${r + 1}"><c r="${colName(c)}${r + 1}"><v>1</v></c></row>`);
      }
      const rangeRef = () => {
        const r = int(rows);
        const c = int(cols);
        const [r2, c2] = [r + int(4), c + int(4)];
        return { text: `${colName(c)}${r + 1}:${colName(c2)}${r2 + 1}`, r, c, r2, c2 };
      };
      const merges = Array.from({ length: int(5) }, rangeRef);
      const links = Array.from({ length: int(6) }, () => ({ ...rangeRef(), id: int(2) === 0 ? 'rId1' : 'rId2' }));
      const expectedKeys = new Set(keys);
      for (const m of merges) for (const k of keys) {
        const [r, c] = k.split(':').map(Number);
        if (r >= m.r && r <= m.r2 && c >= m.c && c <= m.c2 && !(r === m.r && c === m.c)) expectedKeys.delete(k);
      }
      const expectedLinks = new Map<string, string>();
      for (const l of links) for (const k of expectedKeys) {
        const [r, c] = k.split(':').map(Number);
        if (r >= l.r && r <= l.r2 && c >= l.c && c <= l.c2) expectedLinks.set(k, l.id === 'rId1' ? 'https://example.com/a' : 'https://example.com/b');
      }
      const tail =
        `<mergeCells>${merges.map((m) => `<mergeCell ref="${m.text}"/>`).join('')}</mergeCells>` + `<hyperlinks>${links.map((l) => `<hyperlink ref="${l.text}" r:id="${l.id}"/>`).join('')}</hyperlinks>`;
      const { sheet } = read(data.join(''), { rels, tail });
      expect(new Set(sheet.cells.keys())).toEqual(expectedKeys);
      for (const k of expectedKeys) expect(sheet.cells.get(k)?.hyperlink).toBe(expectedLinks.get(k));
    }
  });

  // (the tests below end only if the work is linear: the test's own timeout, not a reading of the clock, is the failure)
  it('drops merge-covered cells in linear time: 200,000 cells under 500 huge merges', () => {
    const merges = Array.from({ length: 500 }, (_, i) => `<mergeCell ref="${colName(i % 100)}${(i % 50) + 1}:XFD1048576"/>`).join('');
    const xml = sheetXml(grid(2000, 100), `<mergeCells>${merges}</mergeCells>`);
    const sheet = run(xml, refOf(), {}, []);
    // only the first cells of the merges stay (at most 500 of them), plus what lies outside every merge (rows 1-50 left of their column start)
    expect(sheet.cells.size).toBeLessThan(2000);
    expect(sheet.mergedRanges).toHaveLength(500);
  }, 120_000);

  it('applies hyperlinks in linear time: 200,000 cells under 500 huge links', () => {
    const links = Array.from({ length: 500 }, (_, i) => `<hyperlink ref="A${i + 1}:XFD1048576" r:id="${i % 2 === 0 ? 'rId1' : 'rId2'}"/>`).join('');
    const xml = sheetXml(grid(2000, 100), `<hyperlinks>${links}</hyperlinks>`);
    const sheet = run(xml, refOf({ rels }), {}, []);
    expect(sheet.cells.size).toBe(200_000);
    expect(cell(sheet, '0:0')?.hyperlink).toBe('https://example.com/a');
    expect(cell(sheet, '1:5')?.hyperlink).toBe('https://example.com/b');
    expect(cell(sheet, '1999:99')?.hyperlink).toBe('https://example.com/b');
  }, 120_000);

  it('handles 20,000 merges and 20,000 links over 200,000 cells in bounded time', () => {
    const merges = Array.from({ length: 20_000 }, (_, i) => `<mergeCell ref="${colName(i % 90)}${Math.floor(i / 90) * 9 + 1}:${colName((i % 90) + 1)}${Math.floor(i / 90) * 9 + 2}"/>`).join('');
    const links = Array.from({ length: 20_000 }, (_, i) => `<hyperlink ref="${colName(i % 100)}${(i % 2000) + 1}:XFD${(i % 2000) + 2}" r:id="rId1"/>`).join('');
    const xml = sheetXml(grid(2000, 100), `<mergeCells>${merges}</mergeCells><hyperlinks>${links}</hyperlinks>`);
    const sheet = run(xml, refOf({ rels }), {}, []);
    expect(sheet.mergedRanges).toHaveLength(20_000);
    expect(sheet.details?.hyperlinks).toHaveLength(20_000);
    expect(sheet.cells.size).toBeLessThan(200_000);
  }, 120_000);
});

describe('readSheet: warnings quote the file\'s text shortened', () => {
  const total = (warnings: string[]) => warnings.reduce((n, w) => n + w.length, 0);

  it('quotes a 10 MB sheet name in every warning at 64 characters, not in full', () => {
    const name = 'N'.repeat(10_000_000);
    const body = row(1, '<c r="A1" t="s"><v>9</v></c><c r="B1" s="9"><v>1</v></c><c r="C1"><v>x</v></c><c r="D1" t="d"><v>x</v></c>');
    const { warnings } = read(body, { name });
    expect(warnings.length).toBeGreaterThanOrEqual(4);
    for (const w of warnings) expect(w.length).toBeLessThan(300);
    expect(total(warnings)).toBeLessThan(2_000);
    expect(warnings.some((w) => w.startsWith(`${'N'.repeat(63)}…!C1: "x" is not a number`))).toBe(true);
  });

  it('quotes the name in the warnings of a damaged sheet, over-long elements, limits and link problems, shortened', () => {
    const name = 'M'.repeat(100_000);
    const label = `${'M'.repeat(63)}…`;
    const big = `<sheetViews>${' '.repeat(MAX_TREE_CHARS + 1)}</sheetViews>`;
    const links = Array.from({ length: 21 }, (_, i) => `<hyperlink ref="A${i + 1}" r:id="nope"/>`).join('');
    const { warnings } = read('<row r="1"><c r="A1"', {
      name,
      head: big,
      tail: `<hyperlinks>${links}</hyperlinks>`,
      ranges: 0,
    });
    expect(warnings.some((w) => w.includes(`The sheet "${label}" is not well-formed XML`))).toBe(true);
    expect(warnings.some((w) => w.startsWith(`${label}: the sheetViews element is over`))).toBe(true);
    for (const w of warnings) expect(w.length).toBeLessThan(300);
    const merges = read(row(1, '<c r="A1"><v>1</v></c>'), { name, ranges: 0, tail: '<mergeCells><mergeCell ref="A1:B2"/></mergeCells><hyperlinks><hyperlink ref="A1" r:id="rId9"/></hyperlinks>', rels: [{ id: 'rId9', type: 't', kind: 'hyperlink', target: 'http://a', external: true }] });
    expect(merges.warnings).toEqual([`${label}: 1 merged range(s) were left out (the limit is ${MAX_MERGES} per sheet and maxRanges for the workbook).`, `${label}: 1 hyperlink(s) were left out (the limit is ${MAX_HYPERLINKS} per sheet and maxRanges for the workbook).`]);
  });

  it('quotes a 1,000,000-digit value, and an address and a row number of any length, at 64 characters', () => {
    const digits = '9'.repeat(1_000_000);
    const address = 'A'.repeat(100_000) + '1';
    const body = `<row r="${'7'.repeat(50)}"><c r="A1"><v>${digits}</v></c><c r="B1" t="d"><v>${digits}</v></c><c r="${address}"><v>x</v></c></row>`;
    const { warnings } = read(body);
    expect(warnings).toHaveLength(4);
    expect(warnings[0]).toBe(`S!row ${'7'.repeat(50)}: the row number is not a row of the sheet; the row follows the previous one`);
    expect(warnings[1]).toBe(`S!A1: "${'9'.repeat(63)}…" is not a number; imported as text`);
    expect(warnings[2]).toBe(`S!B1: "${'9'.repeat(63)}…" is not a date; imported as text`);
    expect(warnings[3]).toBe(`S!${'A'.repeat(63)}…: "x" is not a number; imported as text`);
    expect(total(warnings)).toBeLessThan(1_000);
  });

  it('quotes a row number past 64 characters', () => {
    const { warnings } = read(`<row r="${'1'.repeat(100)}"/>`);
    expect(warnings).toEqual([`S!row ${'1'.repeat(59)}…: the row number is not a row of the sheet; the row follows the previous one`]);
  });

  it('quotes a hyperlink\'s ref and relationship id shortened', () => {
    const { warnings } = read('', { tail: `<hyperlinks><hyperlink ref="${'A'.repeat(500)}1" r:id="${'r'.repeat(500)}"/></hyperlinks>` });
    expect(warnings).toEqual([`The hyperlink at ${'A'.repeat(63)}… names the relationship ${'r'.repeat(63)}…, which the sheet does not have.`]);
  });
});

describe('readSheet: rows with settings are bounded by the package budget (maxRows)', () => {
  const rows = (n: number) => Array.from({ length: n }, (_, i) => `<row r="${i + 1}" ht="20" customHeight="1"/>`).join('');

  it('keeps the settings of the first rows up to the budget and counts the rest in one warning', () => {
    const { sheet, warnings } = read(rows(10) + row(11, '<c r="A11"><v>1</v></c>'), { rows: 4 });
    expect(sheet.details?.rows.map((r) => r.row)).toEqual([0, 1, 2, 3]);
    expect(warnings).toEqual(['S: the settings of 6 row(s) were left out (the import limit maxRows).']);
    // the cells are not affected, and a row with no settings costs nothing
    expect(cell(sheet, '10:0')?.value).toBe(1);
    expect(read(row(1, '<c r="A1"><v>1</v></c>') + row(2, '<c r="A2"><v>1</v></c>'), { rows: 0 }).warnings).toEqual([]);
  });

  it('is not over at exactly the budget, and a row given twice replaces its entry at no cost', () => {
    expect(read(rows(4), { rows: 4 }).warnings).toEqual([]);
    const twice = read(`<row r="1" ht="20"/><row r="1" ht="30"/><row r="2" ht="20"/>`, { rows: 2 });
    expect(twice.warnings).toEqual([]);
    expect(twice.sheet.details?.rows.map((r) => [r.row, r.height])).toEqual([[0, 30], [1, 20]]);
  });

  it('shares the budget over the sheets of a package', () => {
    const budget = readBudget({ ...DEFAULT_IMPORT_LIMITS, maxRows: 5 });
    const warnings: string[] = [];
    const ctx = { styles: parseStyles(el(`<styleSheet ${MAIN_NS}/>`), DEFAULT_THEME_COLORS), sharedStrings: [], colors: { themeColors: DEFAULT_THEME_COLORS }, budget, warn: (m: string) => warnings.push(m) };
    const xml = `<worksheet ${MAIN_NS}><sheetData>${rows(3)}</sheetData></worksheet>`;
    expect(readSheet(xml, refOf({ name: 'A' }), ctx).details?.rows).toHaveLength(3);
    expect(readSheet(xml, refOf({ name: 'B' }), ctx).details?.rows).toHaveLength(2);
    expect(budget.rows).toBe(0);
    expect(warnings).toEqual(['B: the settings of 1 row(s) were left out (the import limit maxRows).']);
  });
});

describe('readSheet: rows and cells are read only directly in sheetData', () => {
  it('does not read a row, or a cell, of another top-level element', () => {
    const xml = `<worksheet ${MAIN_NS}><foo><row r="1" ht="9"><c r="A1"><v>1</v></c></row></foo><sheetData><row r="2"><c r="A2"><v>2</v></c></row></sheetData><bar><row r="3"><c r="A3"><v>3</v></c></row></bar></worksheet>`;
    const warnings: string[] = [];
    const sheet = readSheet(xml, refOf(), { styles: parseStyles(undefined, DEFAULT_THEME_COLORS), sharedStrings: [], colors: { themeColors: DEFAULT_THEME_COLORS }, warn: (m) => warnings.push(m) });
    expect([...sheet.cells.keys()]).toEqual(['1:0']);
    expect(sheet.details?.rows).toEqual([]);
    expect(warnings).toEqual([]);
  });

  it('does not read a cell nested deeper than the children of a row', () => {
    const { sheet } = read('<row r="2"><y><c r="A2"><v>2</v></c></y><c r="A3"><v>3</v></c></row>');
    expect([...sheet.cells.keys()]).toEqual(['2:0']);
  });

  it('takes a cell\'s own address as its place, whatever row element it is in', () => {
    const { sheet } = read('<row r="1"><c r="B5"><v>1</v></c><c><v>2</v></c></row>');
    expect([...sheet.cells.keys()]).toEqual(['4:1', '4:2']);
  });
});

describe('readSheet: the package budgets and what they cut', () => {
  const rows = (n: number, perRow: number) => Array.from({ length: n }, (_, r) => row(r + 1, Array.from({ length: perRow }, (_, c) => `<c r="${String.fromCharCode(65 + c)}${r + 1}"/>`).join(''))).join('');
  const budgetOf = (limits: Partial<ImportLimits>) => readBudget({ ...DEFAULT_IMPORT_LIMITS, ...limits });

  it('draws every row and cell element on the scan budget, kept or not, and stops at the first one over it, with one warning that names the limit and the option', () => {
    const budget = budgetOf({ maxScannedElements: 12 });
    const { sheet, warnings } = read(rows(4, 3), { budget });
    // 4 rows and 12 cells are 16 elements: the scan ends at the 13th
    expect(budget.scanned).toBe(-1);
    expect(budget.cuts).toBe(1);
    expect(sheet.cells.size).toBe(0);
    expect(warnings).toEqual([
      'S: the workbook has more cell, row and column elements than the import limit allows (maxScannedElements, 12; raise it with the limits option); the rest of this sheet, and of the sheets after it, was not read (0 cells kept here).',
    ]);
    expect(budget.loss.items()).toMatchObject([{ label: 'sheet(s) cut at the scan limit', count: 1, where: ['S'] }]);
    // a second sheet that is cut adds to the count and not to the warnings
    const again = read(rows(1, 1), { budget });
    expect(again.warnings).toEqual([]);
    expect(budget.cuts).toBe(2);
    expect(budget.loss.items()).toMatchObject([{ count: 2, where: ['S'] }]);
  });

  it('can run out on a cell as well as on a row', () => {
    const budget = budgetOf({ maxScannedElements: 11 });
    // row 1 and its three cells, row 2 and its three cells, row 3 and its first cell: 10; the second cell of row 3 is the 11th
    const { warnings } = read(rows(4, 3), { budget });
    expect(budget.scanned).toBe(-1);
    expect(warnings).toHaveLength(1);
    expect(budget.cuts).toBe(1);
  });

  it('is not over at exactly the scan budget, and counts <col> elements too', () => {
    const exact = budgetOf({ maxScannedElements: 8 });
    expect(read(rows(2, 3), { budget: exact }).warnings).toEqual([]);
    expect(exact.scanned).toBe(0);
    const budget = budgetOf({ maxScannedElements: 3 });
    const { warnings } = read(row(1, '<c r="A1"><v>1</v></c>'), { head: '<cols><col min="1" max="1" width="9"/><col min="2" max="2" width="9"/><col min="3" max="3" width="9"/><col min="4" max="4" width="9"/></cols>', budget });
    expect(warnings).toHaveLength(1);
    expect(budget.cuts).toBe(1);
  });

  it('cuts at the cell budget with one warning that names the limit and the option, counts the sheet, and says so again in no later sheet of the package', () => {
    const budget = budgetOf({ maxTotalCells: 3 });
    const cells = Array.from({ length: 5 }, (_, i) => `<c r="${String.fromCharCode(65 + i)}1"><v>${i}</v></c>`).join('');
    const first = read(row(1, cells), { budget });
    expect(first.sheet.cells.size).toBe(3);
    expect(first.warnings).toEqual(['S: the workbook has more cells than the import limit allows (maxTotalCells, 3; raise it with the limits option); the rest of this sheet, and of the sheets after it, was not read (3 cells kept here).']);
    const second = read(row(1, cells), { budget, name: 'T' });
    expect(second.sheet.cells.size).toBe(0);
    expect(second.warnings).toEqual([]);
    expect(budget.cuts).toBe(2);
    expect(budget.loss.items()).toMatchObject([{ id: 'xlsx.package.sizeLimit', label: 'sheet(s) cut at the cell limit', count: 2, where: ['S', 'T'] }]);
  });

  it('draws the <col> ranges and the columns they set on one budget: ranges past it are left out, and the columns of a sheet are set up to its last cell as far as the budget goes', () => {
    const cols = '<cols><col min="1" max="2" width="9"/><col min="3" max="9" width="10"/><col min="10" max="12" hidden="1"/></cols>';
    const wide = row(1, '<c r="F1"><v>1</v></c>');
    const budget = budgetOf({ maxColumns: 7 });
    const a = read(wide, { head: cols, budget });
    // 3 ranges cost 3, the 6 columns up to F would cost 6: 4 are set, and the 6 more the ranges set (G to L) have no room
    expect(a.sheet.columnWidths?.size).toBe(4);
    expect(budget.columns).toBe(0);
    expect(a.warnings).toEqual(['S: the widths, hidden state and default formats of 2 column(s) were left out (the import limit maxColumns, 7, for the workbook); the other sheets that lose some are counted in the import report.']);
    const b = read(wide, { head: cols, budget, name: 'T' });
    expect(b.sheet.details?.columns).toEqual([]);
    expect(b.sheet.columnWidths?.size).toBe(0);
    expect(b.warnings).toEqual([]);
    expect(budget.loss.items()).toMatchObject([{ label: 'column setting(s) left out', count: 2 + 6 + 3, where: ['S', 'T'] }]);
    // a sheet with no ranges costs no column
    const none = budgetOf({ maxColumns: 7 });
    read(wide, { budget: none });
    expect(none.columns).toBe(7);
  });

  it('draws the extension lists on one budget of characters: one that does not fit is not kept (with one warning) and costs nothing, a smaller one later still fits', () => {
    const ext = (n: number) => `<extLst><ext uri="x">${'e'.repeat(n)}</ext></extLst>`;
    const budget = budgetOf({ maxExtensionChars: 200 });
    const a = read('', { tail: ext(40), budget });
    expect(a.sheet.details?.extLst).toHaveLength(40 + '<extLst><ext uri="x"></ext></extLst>'.length);
    expect(a.warnings).toEqual([]);
    const spent = budget.extensionChars;
    const b = read('', { tail: ext(130), budget, name: 'T' });
    expect(b.sheet.details?.extLst).toBeUndefined();
    expect(b.warnings).toEqual(['T: the extension lists of the workbook are over the import limit maxExtensionChars (200 characters); from this sheet on those that do not fit were not kept.']);
    expect(budget.extensionChars).toBe(spent);
    const c = read('', { tail: ext(10), budget, name: 'U' });
    expect(c.sheet.details?.extLst).toContain('eeeeeeeeee');
    const d = read('', { tail: ext(130), budget, name: 'V' });
    expect(d.warnings).toEqual([]);
    expect(budget.loss.items()).toMatchObject([{ label: 'extension list(s) not kept', count: 2, where: ['T', 'V'] }]);
  });

  it('counts an extension list or a small element over its own size as a loss too', () => {
    const budget = budgetOf({});
    read('', { tail: `<extLst><ext>${'e'.repeat(MAX_EXT_CHARS)}</ext></extLst>`, budget });
    read('', { head: `<sheetViews><sheetView>${' '.repeat(MAX_TREE_CHARS)}</sheetView></sheetViews>`, budget, name: 'T' });
    expect(budget.loss.items()).toMatchObject([
      { label: 'extension list(s) not kept', count: 1, where: ['S'] },
      { label: 'sheet element(s) not read', count: 1, where: ['T'] },
    ]);
  });

  it('counts the formulas it leaves out, the rows whose settings are left out and the merges and links left out as losses, by sheet', () => {
    const budget = budgetOf({ maxRows: 1, maxRanges: 1, maxFormulaChars: 40 });
    const body = [row(1, '<c r="A1"><f t="shared" ref="A1:A9" si="0">SUM(B1:B2)+SUM(C1:C2)</f><v>1</v></c>', ' ht="20"'), row(2, '<c r="A2"><f t="shared" si="0"/><v>2</v></c><c r="A3"><f t="shared" si="0"/><v>2</v></c>', ' ht="30"')].join('');
    read(body, { budget, tail: '<mergeCells><mergeCell ref="A1:B2"/><mergeCell ref="A5:B6"/></mergeCells><hyperlinks><hyperlink ref="A8" location="B1"/></hyperlinks>' });
    expect(budget.loss.items().map((i) => [i.label, i.count, i.where])).toEqual([
      ['row(s) with settings left out', 1, ['S']],
      ['merged range(s) and hyperlink(s) left out', 2, ['S']],
      ['formula(s) not imported', 1, ['S']],
    ]);
  });

  it('shares the looks of the cell formats between sheets, and warns once of a number format code over 255 characters however many sheets and formats use it', () => {
    const warnings: string[] = [];
    const long = 'x'.repeat(300);
    const styles = parseStyles(el(`<styleSheet ${MAIN_NS}><numFmts><numFmt numFmtId="164" formatCode="${long}"/></numFmts><cellXfs><xf/><xf numFmtId="164"/><xf numFmtId="164" fontId="0"/></cellXfs></styleSheet>`), DEFAULT_THEME_COLORS);
    const budget = readBudget(DEFAULT_IMPORT_LIMITS);
    const formats = readFormats(styles, budget, (m) => warnings.push(m));
    const cells = '<c r="A1" s="1"><v>1</v></c><c r="B1" s="2"><v>1</v></c>';
    const one = read(row(1, cells), { formats });
    const two = read(row(1, cells), { formats });
    expect(one.sheet.cells.get('0:0')?.numberFormat).toBe(formats.get(1)?.numberFormat);
    expect(two.sheet.cells.get('0:1')?.numberFormat).toEqual({ code: long });
    expect(warnings).toEqual(['A number format code is over 255 characters (Excel allows no more); it is kept as written and not read as a date or time.']);
    expect(budget.loss.items()).toMatchObject([{ label: 'number format code(s) over 255 characters', count: 1 }]);
  });
});

describe('readSheet: column and row default formats and default sizes', () => {
  const wide = row(1, '<c r="C1"><v>1</v></c>');
  const budgetOf = (limits: Partial<ImportLimits>): ReadBudget => readBudget({ ...DEFAULT_IMPORT_LIMITS, ...limits });

  it('reads the format of the columns a <col style> names, past the last cell too, the last range winning and style 0 clearing', () => {
    const head = '<cols><col min="1" max="2" width="9" style="1"/><col min="2" max="2" style="0"/><col min="5" max="6" style="3"/></cols>';
    const { sheet } = read(wide, { head });
    expect([...(sheet.columnStyles?.keys() ?? [])]).toEqual([0, 4, 5]);
    expect(sheet.columnStyles?.get(0)?.style).toMatchObject({ bold: true, fontColor: '#ff0000' });
    expect(sheet.columnStyles?.get(4)).toMatchObject({ numberFormat: { code: '0.0" kg"' } });
    // the cells and widths are as before
    expect(sheet.columnWidths?.get(0)).toBe(Math.round(9 * 7) + 5);
    // one look object per format, shared
    expect(sheet.columnStyles?.get(4)).toBe(sheet.columnStyles?.get(4));
  });

  it('has no column formats for columns without a style or with an unknown one, and none for style 0', () => {
    expect(read(wide, { head: '<cols><col min="1" max="3" width="9"/><col min="4" max="4" style="0"/><col min="5" max="5" style="99"/></cols>' }).sheet.columnStyles).toBeUndefined();
    expect(read(wide).sheet.columnStyles).toBeUndefined();
  });

  it('reads the format of a row that says customFormat, and not of one that only has an s', () => {
    const { sheet } = read(row(1, '', ' s="1" customFormat="1"') + row(2, '', ' s="1"') + row(3, '', ' s="0" customFormat="1"') + row(9, '', ' s="2" customFormat="true"'));
    expect([...(sheet.rowStyles?.keys() ?? [])]).toEqual([0, 8]);
    expect(sheet.rowStyles?.get(8)?.numberFormat).toEqual({ code: 'm/d/yyyy' });
  });

  it('reads the default column width and row height in pixels, and nothing when the file gives none', () => {
    const a = read(wide, { tail: '' , head: '<sheetFormatPr defaultColWidth="9.140625" defaultRowHeight="30"/>' }).sheet;
    expect(a.defaultColumnWidth).toBe(Math.round(9.140625 * 7) + 5);
    expect(a.defaultRowHeight).toBe(40);
    const b = read(wide, { head: '<sheetFormatPr defaultRowHeight="15" baseColWidth="8"/>' }).sheet;
    expect(b.defaultColumnWidth).toBeUndefined();
    expect(b.defaultRowHeight).toBe(20);
    const c = read(wide, { head: '<sheetFormatPr defaultColWidth="0"/>' }).sheet;
    expect(c.defaultColumnWidth).toBeUndefined();
    expect(read(wide).sheet.defaultRowHeight).toBeUndefined();
  });

  describe.each([
    ['defaultRowHeight', '0'],
    ['defaultRowHeight', '-5'],
    ['defaultRowHeight', '0.01'],
    ['defaultRowHeight', '0.99'],
    ['defaultRowHeight', '1e9'],
    ['defaultRowHeight', '1e12'],
    ['defaultRowHeight', '409.51'],
    ['defaultRowHeight', 'NaN'],
    ['defaultRowHeight', 'Infinity'],
    ['defaultColWidth', '0'],
    ['defaultColWidth', '-5'],
    ['defaultColWidth', '1e12'],
    ['defaultColWidth', '255.5'],
    ['defaultColWidth', 'NaN'],
    ['defaultColWidth', '-Infinity'],
    ['baseColWidth', '-1'],
    ['baseColWidth', '1e9'],
  ])('a sheetFormatPr %s of %s', (name, value) => {
    it('is ignored: the editor default stays, with one warning, and nothing out of range is kept', () => {
      const { sheet, warnings } = read(wide, { head: `<sheetFormatPr ${name}="${value}"/>` });
      expect(sheet.defaultColumnWidth).toBeUndefined();
      expect(sheet.defaultRowHeight).toBeUndefined();
      expect(sheet.details?.format?.[name as 'defaultRowHeight']).toBeUndefined();
      const mine = warnings.filter((w) => w.includes('sheetFormatPr'));
      // (a value that is not a number at all is not an "out of range" one: it is simply not read)
      expect(mine).toHaveLength(Number.isNaN(Number(value)) || !Number.isFinite(Number(value)) ? 0 : 1);
    });
  });

  it('keeps sizes at Excel\'s limits and a default row height of one point, and a zero baseColWidth', () => {
    const { sheet, warnings } = read(wide, { head: '<sheetFormatPr defaultRowHeight="409.5" defaultColWidth="255" baseColWidth="0"/>' });
    expect(sheet.defaultRowHeight).toBe(409.5 / 0.75);
    expect(sheet.defaultColumnWidth).toBe(Math.round(255 * 7) + 5);
    expect(sheet.details?.format?.baseColWidth).toBe(0);
    expect(warnings).toEqual([]);
    const tiny = read(wide, { head: '<sheetFormatPr defaultRowHeight="1"/>' });
    expect(tiny.sheet.defaultRowHeight).toBeCloseTo(1 / 0.75);
    expect(tiny.warnings).toEqual([]);
  });

  it('names every ignored attribute in one warning per sheet and keeps the sane ones', () => {
    const { sheet, warnings } = read(wide, { head: '<sheetFormatPr defaultRowHeight="0" defaultColWidth="1e12" baseColWidth="8"/>' });
    expect(sheet.details?.format).toEqual({ baseColWidth: 8 });
    const mine = warnings.filter((w) => w.includes('sheetFormatPr'));
    expect(mine).toHaveLength(1);
    expect(mine[0]).toContain('defaultRowHeight="0"');
    expect(mine[0]).toContain('defaultColWidth="1e12"');
  });

  it('reports rows hidden by default (zeroHeight) once for the sheet and still ignores it', () => {
    const { sheet, warnings } = read(wide, { head: '<sheetFormatPr defaultRowHeight="15" zeroHeight="1"/>' });
    expect(sheet.defaultRowHeight).toBe(20);
    expect(sheet.hiddenRows?.size).toBe(0);
    expect(warnings.filter((w) => w.includes('zeroHeight'))).toHaveLength(1);
    expect(read(wide, { head: '<sheetFormatPr zeroHeight="0"/>' }).warnings).toEqual([]);
  });

  it('warns once about overlapping <col> ranges and not about adjacent or nested-free ones', () => {
    const cols = (...c: string[]): string => `<cols>${c.join('')}</cols>`;
    const col = (min: number, max: number): string => `<col min="${min}" max="${max}" width="10" customWidth="1"/>`;
    const overlap = read(wide, { head: cols(col(1, 3), col(2, 5), col(4, 4)) }).warnings.filter((w) => w.includes('overlap'));
    expect(overlap).toHaveLength(1);
    expect(overlap[0]).toContain('2 <col> range(s)');
    expect(read(wide, { head: cols(col(1, 3), col(4, 5), col(7, 7)) }).warnings.filter((w) => w.includes('overlap'))).toEqual([]);
    expect(read(wide, { head: cols(col(1, 1)) }).warnings.filter((w) => w.includes('overlap'))).toEqual([]);
  });

  it('shares one default format object between the columns and rows of one look', () => {
    const { sheet } = read('<row r="1" s="1" customFormat="1"><c r="A1"/></row>', { head: '<cols><col min="1" max="40" style="1"/></cols>' });
    const objects = new Set(sheet.columnStyles?.values());
    expect(sheet.columnStyles?.size).toBe(40);
    expect(objects.size).toBe(1);
    expect(sheet.rowStyles?.get(0)).toBe([...objects][0]);
  });

  it('draws the formats of columns past the last cell on the column budget and reports the ones it has no room for', () => {
    const budget = budgetOf({ maxColumns: 10 });
    const a = read(wide, { head: '<cols><col min="1" max="40" style="1"/></cols>', budget });
    // the range costs 1, the 3 columns up to C 3, and 6 more of the 40 fit
    expect(a.sheet.columnStyles?.size).toBe(9);
    expect(budget.columns).toBe(0);
    expect(a.warnings).toEqual(['S: the widths, hidden state and default formats of 31 column(s) past the last cell were left out (the import limit maxColumns, 10, for the workbook); the other sheets that lose some are counted in the import report.']);
    expect(budget.loss.items()).toMatchObject([{ id: 'xlsx.package.sizeLimit', label: 'column setting(s) left out', count: 31 }]);
  });

  it('is bounded when every column of the sheet has a format, whatever ranges say it', () => {
    const ranges = Array.from({ length: 3000 }, (_, i) => `<col min="${(i % 16384) + 1}" max="16384" style="${1 + (i % 3)}"/>`).join('');
    const { sheet } = read(wide, { head: `<cols>${ranges}</cols>` });
    expect(sheet.columnStyles?.size).toBeLessThanOrEqual(16384);
    expect(sheet.columnStyles?.size).toBeGreaterThan(0);
  });
});
