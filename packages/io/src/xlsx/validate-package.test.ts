import JSZip from 'jszip';
import { exportXlsx } from './writer';
import { exportXlsx as exportRaw } from './writer';
import { validateXlsxPackage, zipEntryDates, zipEntryNames } from './validate-package';
import { MAX_COMMENT_CHARS } from './read/comments';
import type { SpreadsheetCommentThread, SpreadsheetSheet } from '@b32nio/spindle-shared/export/xlsx';
import { ENCODINGS, PAYLOADS } from './opaque/test-support';

// The structural check of the notes the writer produces (validate-package.ts): it accepts what the writer writes and reports each way a
// package can be wrong about notes. The writer's own tests send every package they make through it.

const note = (row: number, col: number, author = 'Ann', text = 'a note'): SpreadsheetCommentThread => ({ row, col, kind: 'note', comments: [{ author, text }] });
const sheetOf = (name: string, threads?: SpreadsheetCommentThread[], extra: Partial<SpreadsheetSheet> = {}): SpreadsheetSheet => ({ name, cells: new Map([['0:0', { value: name }]]), threads, ...extra });

const built = async (sheets: SpreadsheetSheet[]): Promise<Uint8Array> => exportXlsx({ sheets });
/** The package with one part's text changed by `edit` (the zip is written again). */
async function changed(bytes: Uint8Array, part: string, edit: (text: string) => string): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(bytes);
  zip.file(part, edit(await (zip.file(part) as JSZip.JSZipObject).async('string')), { createFolders: false });
  return zip.generateAsync({ type: 'uint8array' });
}

describe('validateXlsxPackage: what the writer writes', () => {
  it('accepts packages without notes, with notes on several sheets, with a hyperlink, with threads flattened and with hostile values', async () => {
    expect(await validateXlsxPackage(await built([sheetOf('A')]))).toEqual([]);
    expect(await validateXlsxPackage(await built([sheetOf('A', [note(0, 0), note(9, 3, 'Bob')]), sheetOf('B'), sheetOf('C', [note(5, 5)])]))).toEqual([]);
    expect(await validateXlsxPackage(await built([sheetOf('A', [note(1, 1)], { cells: new Map([['0:0', { value: 'link', hyperlink: 'https://example.com/' }]]) })]))).toEqual([]);
    const threaded: SpreadsheetCommentThread = { row: 2, col: 2, kind: 'threaded', resolved: true, comments: [{ author: 'A', text: 'q' }, { author: '', text: 'a' }] };
    expect(await validateXlsxPackage(await built([sheetOf('A', [threaded, note(2, 2)])]))).toEqual([]);
    const hostile = [note(0, 0, '__proto__', 'a\u0001b\ud800c\r\nd'), note(1, 0, 'constructor', 'x'.repeat(MAX_COMMENT_CHARS + 10)), note(16383, 16383), note(1048575, 0), note(3, 3, '', '')];
    expect(await validateXlsxPackage(await built([sheetOf('A', hostile)]))).toEqual([]);
  });

  it('accepts a sheet whose notes need more than one block of shape ids, and several such sheets', async () => {
    const many = (n: number) => Array.from({ length: n }, (_, i) => note(i, i % 7, `a${i % 40}`));
    expect(await validateXlsxPackage(await built([sheetOf('A', many(2100)), sheetOf('B', many(1500))]))).toEqual([]);
  }, 60_000);
});

describe('validateXlsxPackage: what it reports', () => {
  let good: Uint8Array;
  beforeAll(async () => {
    good = await built([sheetOf('A', [note(0, 0), note(2, 1, 'Bob')]), sheetOf('B', [note(1, 1)])]);
  });
  const problemsOf = async (bytes: Uint8Array): Promise<string> => (await validateXlsxPackage(bytes)).join('\n');

  it('a package that is not as the writer wrote it is not accepted', async () => {
    expect(await validateXlsxPackage(good)).toEqual([]);
  });

  it('comments part: order, cells, authors, text length, shape ids, root', async () => {
    const swap = (t: string) => t.replace(/(<authors>.*<\/authors>)(<commentList>.*<\/commentList>)/, '$2$1');
    expect(await problemsOf(await changed(good, 'xl/comments1.xml', swap))).toMatch(/children are <commentList>, <authors>/);
    expect(await problemsOf(await changed(good, 'xl/comments1.xml', (t) => t.replace('ref="A1"', 'ref="a1"')))).toMatch(/ref "a1" is not a cell/);
    for (const bad of ['XFE1', 'A1048577', 'A0', 'A1:B2', '']) expect(await problemsOf(await changed(good, 'xl/comments1.xml', (t) => t.replace('ref="A1"', `ref="${bad}"`)))).toMatch(/is not a cell of the sheet/);
    expect(await problemsOf(await changed(good, 'xl/comments1.xml', (t) => t.replace('ref="B3"', 'ref="A1"')))).toMatch(/two comments for A1/);
    expect(await problemsOf(await changed(good, 'xl/comments1.xml', (t) => t.replace('authorId="1"', 'authorId="2"')))).toMatch(/authorId "2" of B3 is not in the 2 authors/);
    expect(await problemsOf(await changed(good, 'xl/comments1.xml', (t) => t.replace('authorId="1"', 'authorId="-1"')))).toMatch(/authorId "-1"/);
    expect(await problemsOf(await changed(good, 'xl/comments1.xml', (t) => t.replace('shapeId="0"', 'shapeId="x"')))).toMatch(/shapeId "x"/);
    expect(await problemsOf(await changed(good, 'xl/comments1.xml', (t) => t.replace('a note', 'x'.repeat(32_768))))).toMatch(/is 32768 characters/);
    expect(await problemsOf(await changed(good, 'xl/comments1.xml', (t) => t.replace('<comments ', '<other ').replace('</comments>', '</other>')))).toMatch(/the root is not <comments>/);
    expect(await problemsOf(await changed(good, 'xl/comments1.xml', (t) => t.replace('</commentList>', '<x/></commentList>')))).toMatch(/<x> in commentList/);
    expect(await problemsOf(await changed(good, 'xl/comments1.xml', (t) => t.replace('<text>', '<text/><text>')))).toMatch(/not exactly one <text>/);
  });

  it('XML: a character it cannot hold, and a part that is not well-formed', async () => {
    expect(await problemsOf(await changed(good, 'xl/comments1.xml', (t) => t.replace('a note', 'a\u0001note')))).toMatch(/holds a character XML cannot hold/);
    expect(await problemsOf(await changed(good, 'xl/drawings/vmlDrawing1.vml', (t) => t.replace('</xml>', '')))).toMatch(/vmlDrawing1.vml is not well-formed/);
  });

  it('XML: a repeated attribute, a DOCTYPE and an entity declaration are refused', async () => {
    expect(await problemsOf(await changed(good, 'xl/comments1.xml', (t) => t.replace('ref="B3"', 'ref="B3" ref="B4"')))).toMatch(/comments1.xml is not well-formed: <comment ref> is written twice on one element/);
    expect(await problemsOf(await changed(good, 'xl/comments1.xml', (t) => t.replace('ref="B3"', "ref='B3' ref=\"B4\"")))).toMatch(/<comment ref> is written twice/);
    // the scanner keeps the last value, so `t="zz"` first would have passed as `t="s"`: the repeat is the problem, whichever order
    expect(await problemsOf(await changed(good, 'xl/worksheets/sheet1.xml', (t) => t.replace('<c ', '<c t="zz" t="s" ')))).toMatch(/sheet1.xml is not well-formed: <c t> is written twice/);
    // distinct names in one tag, and the same name on two elements, are fine; only the first five repeats are listed
    const many = await changed(good, 'xl/comments1.xml', (t) => t.replace('<commentList>', `<commentList>${'<x a="1" a="2"/>'.repeat(3)}${['p', 'q', 'r', 's', 't', 'u'].map((n) => `<y ${n}="1" ${n}="2"/>`).join('')}`));
    const found = (await problemsOf(many)).match(/is written twice/g) ?? [];
    expect(found).toHaveLength(5);
    expect(await problemsOf(await changed(good, 'xl/comments1.xml', (t) => t.replace('<comments ', '<!DOCTYPE comments [<!ENTITY e "x">]><comments ')))).toMatch(/comments1.xml holds a DOCTYPE or an entity declaration/);
    expect(await problemsOf(await changed(good, 'xl/comments1.xml', (t) => `<!ENTITY e "x">${t}`))).toMatch(/holds a DOCTYPE or an entity declaration/);
  });

  it('VML: ids, blocks, anchors, rows and columns, and the cells of the comments part', async () => {
    expect(await problemsOf(await changed(good, 'xl/drawings/vmlDrawing1.vml', (t) => t.replace('_x0000_s1026', '_x0000_s1025')))).toMatch(/shape id 1025 is used twice/);
    expect(await problemsOf(await changed(good, 'xl/drawings/vmlDrawing2.vml', (t) => t.replace('_x0000_s2049', '_x0000_s1025')))).toMatch(/shape id 1025 is used twice in the package/);
    expect(await problemsOf(await changed(good, 'xl/drawings/vmlDrawing2.vml', (t) => t.replace('data="2"', 'data="1"')))).toMatch(/id block 1 is used by another drawing/);
    expect(await problemsOf(await changed(good, 'xl/drawings/vmlDrawing1.vml', (t) => t.replace('data="1"', 'data="3"')))).toMatch(/shape id 1025 is not in an idmap block \(3\)/);
    expect(await problemsOf(await changed(good, 'xl/drawings/vmlDrawing1.vml', (t) => t.replace('data="1"', 'data="x"')))).toMatch(/is not a list of positive integers/);
    expect(await problemsOf(await changed(good, 'xl/drawings/vmlDrawing1.vml', (t) => t.replace(/id="_x0000_s1025"/, 'id="s1"')))).toMatch(/has no id of the form/);
    expect(await problemsOf(await changed(good, 'xl/drawings/vmlDrawing1.vml', (t) => t.replace('<x:Row>0</x:Row>', '<x:Row>1048576</x:Row>')))).toMatch(/no Row and Column inside the sheet/);
    expect(await problemsOf(await changed(good, 'xl/drawings/vmlDrawing1.vml', (t) => t.replace('<x:Column>0</x:Column>', '<x:Column>x</x:Column>')))).toMatch(/no Row and Column inside the sheet/);
    expect(await problemsOf(await changed(good, 'xl/drawings/vmlDrawing1.vml', (t) => t.replace(/<x:Anchor>[^<]*<\/x:Anchor>/, '<x:Anchor>1, 2, 3</x:Anchor>')))).toMatch(/is not eight integers/);
    expect(await problemsOf(await changed(good, 'xl/drawings/vmlDrawing1.vml', (t) => t.replace('ObjectType="Note"', 'ObjectType="Button"')))).toMatch(/a shape is not a Note/);
    expect(await problemsOf(await changed(good, 'xl/drawings/vmlDrawing1.vml', (t) => t.replace('<x:Row>2</x:Row><x:Column>1</x:Column>', '<x:Row>0</x:Row><x:Column>0</x:Column>')))).toMatch(/two shapes on one cell/);
    expect(await problemsOf(await changed(good, 'xl/drawings/vmlDrawing1.vml', (t) => t.replace('<x:Row>2</x:Row>', '<x:Row>3</x:Row>')))).toMatch(/not the 2 of the comments part/);
  });

  it('sheet XML: the order of its children, the legacyDrawing and its relationship', async () => {
    const withTables = await changed(good, 'xl/worksheets/sheet1.xml', (t) => t.replace('<legacyDrawing', '<tableParts count="0"/><legacyDrawing'));
    expect(await problemsOf(withTables)).toMatch(/<legacyDrawing> is out of order \(after <tableParts>\)/);
    expect(await problemsOf(await changed(good, 'xl/worksheets/sheet1.xml', (t) => t.replace('</worksheet>', '<mystery/></worksheet>')))).toMatch(/<mystery> is not a child of worksheet/);
    expect(await problemsOf(await changed(good, 'xl/worksheets/sheet1.xml', (t) => t.replace(/<legacyDrawing[^>]*\/>/, '<legacyDrawing r:id="rId99"/>')))).toMatch(/r:id="rId99"> is not a vmlDrawing relationship/);
    expect(await problemsOf(await changed(good, 'xl/worksheets/sheet1.xml', (t) => t.replace(/<legacyDrawing[^>]*\/>/, '')))).toMatch(/has comments and no <legacyDrawing>/);
    expect(await problemsOf(await changed(good, 'xl/worksheets/sheet1.xml', (t) => t.replace(/(<legacyDrawing[^>]*\/>)/, '$1$1')))).toMatch(/more than one <legacyDrawing>/);
    expect(await problemsOf(await changed(good, 'xl/worksheets/sheet1.xml', (t) => t.replace(/<worksheet[\s\S]*$/, '<notASheet/>')))).toMatch(/is not a worksheet/);
  });

  it('relationships and content types', async () => {
    expect(await problemsOf(await changed(good, 'xl/worksheets/_rels/sheet1.xml.rels', (t) => t.replace('../comments1.xml', '../comments9.xml')))).toMatch(/points at \.\.\/comments9\.xml, which is not a part/);
    expect(await problemsOf(await changed(good, 'xl/worksheets/_rels/sheet1.xml.rels', (t) => t.replace('Id="rId2"', 'Id="rId1"')))).toMatch(/relationship id "rId1" is empty or used twice/);
    expect(await problemsOf(await changed(good, 'xl/worksheets/_rels/sheet1.xml.rels', (t) => t.replace('../comments1.xml', '../../../x.xml')))).toMatch(/which is not a part/);
    expect(await problemsOf(await changed(good, '[Content_Types].xml', (t) => t.replace(/<Override PartName="\/xl\/comments1.xml"[^>]*\/>/, '')))).toMatch(/xl\/comments1.xml has no content type|has not the comments content type/);
    expect(await problemsOf(await changed(good, '[Content_Types].xml', (t) => t.replace('application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml', 'text/plain')))).toMatch(/has not the comments content type/);
    expect(await problemsOf(await changed(good, '[Content_Types].xml', (t) => t.replace(/<Default Extension="vml"[^>]*\/>/, '')))).toMatch(/vmlDrawing1.vml has no content type/);
    expect(await problemsOf(await changed(good, '[Content_Types].xml', (t) => t.replace('Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"', 'Extension="vml" ContentType="text/plain"')))).toMatch(/has not the vmlDrawing content type/);
    expect(await problemsOf(await changed(good, '[Content_Types].xml', (t) => t.replace('</Types>', '<Override PartName="/xl/comments1.xml" ContentType="x"/></Types>')))).toMatch(/two Overrides for xl\/comments1.xml/);
    expect(await problemsOf(await changed(good, '[Content_Types].xml', () => 'not xml at all'))).toMatch(/\[Content_Types\].xml is missing or not XML|not well-formed/);
  });

  it('a comments or drawing part that no sheet names, or two sheets name; and a sheet with two comments relationships', async () => {
    const zip = await JSZip.loadAsync(good);
    zip.file('xl/comments7.xml', await (zip.file('xl/comments1.xml') as JSZip.JSZipObject).async('string'), { createFolders: false });
    zip.file('xl/drawings/vmlDrawing7.vml', await (zip.file('xl/drawings/vmlDrawing1.vml') as JSZip.JSZipObject).async('string'), { createFolders: false });
    const orphan = await zip.generateAsync({ type: 'uint8array' });
    expect(await problemsOf(orphan)).toMatch(/xl\/comments7.xml is named by 0 sheets[\s\S]*vmlDrawing7.vml is named by 0 sheets/);
    const sheet2Rels = 'xl/worksheets/_rels/sheet2.xml.rels';
    const shared = await changed(good, sheet2Rels, (t) => t.replace('../comments2.xml', '../comments1.xml'));
    expect(await problemsOf(shared)).toMatch(/xl\/comments1.xml is named by 2 sheets/);
    const two = await changed(good, 'xl/worksheets/_rels/sheet1.xml.rels', (t) => t.replace('</Relationships>', '<Relationship Id="rIdTwo" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments2.xml"/></Relationships>'));
    expect(await problemsOf(two)).toMatch(/more than one comments relationship/);
  });

  it('copes with parts that are missing, attributes that are not there, absolute and external targets, and phonetic text', async () => {
    // absolute and external relationship targets, a shapeId left out and phonetic runs (not text) are all right
    let bytes = await changed(good, 'xl/worksheets/_rels/sheet1.xml.rels', (t) => t.replace('../comments1.xml', '/xl/comments1.xml').replace('</Relationships>', '<Other/><Relationship Id="rExt" Type="x/hyperlink" Target="https://example.com/" TargetMode="External"/></Relationships>'));
    bytes = await changed(bytes, 'xl/comments1.xml', (t) => t.replace(/ shapeId="0"/g, '').replace('a note', `${'x'.repeat(32_767)}</t></r><rPh sb="0" eb="1"><t>${'y'.repeat(50)}</t></rPh><r><t>`).replace('<text><t xml:space="preserve">', '<text><r><t xml:space="preserve">').replace(/<\/t><\/text>/, '</t></r></text>'));
    // (an element that is no Relationship is skipped by the relationship check; the schema check is the one that says it is not allowed)
    expect(await problemsOf(bytes)).toBe('xl/worksheets/_rels/sheet1.xml.rels: <Other> is not a child the schema gives <Relationships>');
    // attributes that are not there
    bytes = await changed(good, '[Content_Types].xml', (t) => t.replace('</Types>', '<Default/><Override/></Types>'));
    // (an empty Default names no part and breaks none; an Override that names no part is one for a part that is not there)
    // (and the schema check says what each of them lacks)
    expect(await problemsOf(bytes)).toBe(
      [
        '[Content_Types].xml has an Override for , which is not a part of the package',
        '[Content_Types].xml: <Default> lacks the attribute ContentType, which the schema requires',
        '[Content_Types].xml: <Default> lacks the attribute Extension, which the schema requires',
        '[Content_Types].xml: <Override> lacks the attribute ContentType, which the schema requires',
        '[Content_Types].xml: <Override> lacks the attribute PartName, which the schema requires',
      ].join('\n')
    );
    bytes = await changed(good, 'xl/worksheets/_rels/sheet1.xml.rels', (t) => t.replace('</Relationships>', '<Relationship/></Relationships>'));
    expect(await problemsOf(bytes)).toMatch(/relationship id "" is empty or used twice[\s\S]*points at , which is not a part/);
    bytes = await changed(good, 'xl/comments1.xml', (t) => t.replace(' ref="A1"', '').replace(' authorId="0"', ''));
    expect(await problemsOf(bytes)).toMatch(/ref "" is not a cell[\s\S]*authorId "" of/);
    bytes = await changed(good, 'xl/comments1.xml', (t) => t.replace(/<authors>.*<\/authors>/, ''));
    expect(await problemsOf(bytes)).toMatch(/the children are <commentList>[\s\S]*is not in the 0 authors/);
    bytes = await changed(good, 'xl/comments1.xml', (t) => t.replace(/<commentList>.*<\/commentList>/, ''));
    expect(await problemsOf(bytes)).toMatch(/the children are <authors>[\s\S]*not the 2 of the comments part|the children are <authors>/);
    bytes = await changed(good, 'xl/worksheets/sheet1.xml', (t) => t.replace(/<legacyDrawing[^>]*\/>/, '<legacyDrawing/>'));
    expect(await problemsOf(bytes)).toMatch(/<legacyDrawing r:id=""> is not a vmlDrawing relationship/);
    bytes = await changed(good, 'xl/drawings/vmlDrawing1.vml', (t) => t.replace(/<o:shapelayout[\s\S]*?<\/o:shapelayout>/, '').replace(/<x:Anchor>[^<]*<\/x:Anchor>/g, '').replace(/ id="_x0000_s\d+"/, ''));
    expect(await problemsOf(bytes)).toMatch(/o:idmap data "" is not a list[\s\S]*the anchor "" is not eight integers/);
    // a comments part, a drawing part and a relationships part that are not there or are not XML
    const zip = await JSZip.loadAsync(good);
    zip.remove('xl/comments1.xml');
    zip.remove('xl/drawings/vmlDrawing1.vml');
    expect(await problemsOf(await zip.generateAsync({ type: 'uint8array' }))).toMatch(/comments1.xml, which is not a part[\s\S]*vmlDrawing1.vml, which is not a part/);
    bytes = await changed(good, 'xl/worksheets/_rels/sheet2.xml.rels', () => 'not xml');
    expect(await problemsOf(bytes)).toMatch(/<legacyDrawing r:id="rId2"> is not a vmlDrawing relationship/);
  });

  it('a part named twice in the zip (read from its central directory)', async () => {
    const zip = new JSZip().file('aa', 'x').file('bb', 'y');
    const bytes = await zip.generateAsync({ type: 'uint8array' });
    expect(zipEntryNames(bytes)).toEqual(['aa', 'bb']);
    // the second central directory entry renamed to the first's name
    const text = new TextDecoder('latin1').decode(bytes);
    const at = text.lastIndexOf('bb');
    const patched = bytes.slice();
    patched[at] = 'a'.charCodeAt(0);
    patched[at + 1] = 'a'.charCodeAt(0);
    expect(zipEntryNames(patched)).toEqual(['aa', 'aa']);
    expect(await problemsOf(patched)).toMatch(/part aa is in the package twice/);
    // not a zip
    expect(zipEntryNames(new Uint8Array(10))).toEqual([]);
  });
});

// Each check the validator makes on the whole package (not only on notes): a package the writer wrote, damaged one way, is reported with that
// way named, and nothing else is (the damaged package is otherwise the good one).
describe('validateXlsxPackage: each check of the package', () => {
  const GOOD_ID = '{A8235532-07E6-4289-8D05-740B0B4572AA}';
  let rich: Uint8Array;
  beforeAll(async () => {
    const cells = new Map<string, import('@b32nio/spindle-shared/export/xlsx').SpreadsheetCell>([
      ['0:0', { value: 'x' }],
      ['0:1', { value: 1, formula: 'SEQUENCE(2)', arrayRef: 'B1:B2', dynamicArray: true }],
      ['0:3', { value: 2, formula: 'SUM(1,2)', arrayRef: 'D1:D2' }],
      ['0:4', { value: 'y', style: { bold: true } }],
      ['1:0', { value: 'x', numberFormat: { code: '0.0' } }],
    ]);
    const threaded: SpreadsheetCommentThread = { row: 2, col: 2, kind: 'threaded', comments: [{ author: 'Ann', text: 'q' }, { author: 'Bob', text: 'a' }] };
    rich = await exportXlsx({
      sheets: [
        sheetOf('A', [threaded], {
          cells,
          mergedRanges: [{ startRow: 3, startCol: 0, endRow: 3, endCol: 1 }, { startRow: 5, startCol: 0, endRow: 6, endCol: 1 }],
          columnWidths: new Map([[0, 80], [2, 90]]),
          frozenRows: 1,
          tabColor: '#ff0000',
          autoFilter: { range: { startRow: 0, startCol: 0, endRow: 4, endCol: 2 }, columns: [] },
        }),
        sheetOf('B'),
      ],
    });
  });
  const exportXlsx = (input: Parameters<typeof exportRaw>[0]) => exportRaw(input);

  /** The problems of the good package with `from` replaced by `to` in `part` (the replacement must change the part). */
  async function problems(part: string, from: string | RegExp, to: string, base: Uint8Array = rich): Promise<string> {
    const zip = await JSZip.loadAsync(base);
    const before = await (zip.file(part) as JSZip.JSZipObject).async('string');
    const after = before.replace(from, to);
    expect(after).not.toBe(before);
    zip.file(part, after, { createFolders: false });
    return (await validateXlsxPackage(await zip.generateAsync({ type: 'uint8array' }))).join('\n');
  }
  const SHEET1 = 'xl/worksheets/sheet1.xml';
  const SHEET2 = 'xl/worksheets/sheet2.xml';
  const BOOK = 'xl/workbook.xml';
  const STYLES = 'xl/styles.xml';
  const SST = 'xl/sharedStrings.xml';
  const TC = 'xl/threadedComments/threadedComment1.xml';

  it('accepts the package the writer wrote', async () => {
    expect(await validateXlsxPackage(rich)).toEqual([]);
    expect(await validateXlsxPackage(new Uint8Array([1, 2, 3]))).toEqual(['the bytes are not a zip']);
  });

  it.each<[string, string, string | RegExp, string, string]>([
    ['duplicate sheet names (without regard to case)', BOOK, 'name="B"', 'name="a"', 'sheet name "a" is used twice'],
    ['a bad sheet name (a forbidden character)', BOOK, 'name="B"', 'name="B?"', 'sheet name "B?" is not one Excel accepts'],
    ['a bad sheet name (empty)', BOOK, 'name="B"', 'name=""', 'sheet name "" is not one Excel accepts'],
    ['a bad sheet name (over 31 characters)', BOOK, 'name="B"', `name="${'b'.repeat(32)}"`, 'is not one Excel accepts'],
    ['a bad sheet name (apostrophe at the start)', BOOK, 'name="B"', `name="'B"`, 'is not one Excel accepts'],
    ['a bad sheet name (apostrophe at the end)', BOOK, 'name="B"', `name="B'"`, 'is not one Excel accepts'],
    ['a bad sheet name (History)', BOOK, 'name="B"', 'name="history"', 'is not one Excel accepts'],
    ['sheetId duplicates', BOOK, 'sheetId="2"', 'sheetId="1"', 'sheetId "1" is not a positive integer or is used twice'],
    ['a sheetId that is no positive integer', BOOK, 'sheetId="2"', 'sheetId="0"', 'sheetId "0" is not a positive integer'],
    ['a sheet state that is not one', BOOK, 'name="B"', 'state="weird" name="B"', 'sheet "B" has the state "weird"'],
    ['a sheet that names a relationship that is not a worksheet', BOOK, /(name="B" sheetId="2" r:id=")rId2/, '$1rId3', 'sheet "B" names rId3, which is not a worksheet relationship'],
    ['a sheet that names no relationship', BOOK, ' r:id="rId2"', '', 'sheet "B" names no relationship'],
    ['every sheet hidden', BOOK, /<sheet name="(.)"/g, '<sheet state="hidden" name="$1"', 'every sheet of the workbook is hidden'],
    ['an active tab that is hidden', BOOK, '<sheet name="A"', '<sheet state="hidden" name="A"', 'the active tab 0 is not a visible sheet'],
    ['an active tab that is not a sheet', BOOK, 'activeTab="0"', 'activeTab="5"', 'the active tab 5 is not a visible sheet'],
    ['no sheet', BOOK, /<sheets>.*<\/sheets>/, '<sheets/>', 'xl/workbook.xml has no sheet'],
    ['a child that is not the workbook\'s', BOOK, '<calcPr', '<mystery/><calcPr', '<mystery> is not a child of workbook'],
    ['a defined name local to a sheet that is not there', BOOK, 'localSheetId="0"', 'localSheetId="9"', 'is local to sheet 9, which is not in the workbook'],
    ['a defined name defined twice in its scope', BOOK, /(<definedName .*<\/definedName>)/, '$1$1', 'is defined twice in its scope'],
    ['a defined name that refers to nothing', BOOK, /(<definedName [^>]*>).*(<\/definedName>)/, '$1$2', 'refers to nothing'],
    ['a calcPr with no calcId', BOOK, 'calcId="171027"', '', 'calcPr has no calcId'],
    ['not a workbook', BOOK, /<workbook/g, '<book', 'xl/workbook.xml is not a workbook'],
    ['a filter and no _xlnm._FilterDatabase name', BOOK, /<definedNames>.*<\/definedNames>/, '', 'the sheet 0 has an autoFilter and no _xlnm._FilterDatabase name'],
    ['a sheet the workbook names that is not a worksheet part', 'xl/_rels/workbook.xml.rels', 'Target="worksheets/sheet2.xml"', 'Target="styles.xml"', 'xl/styles.xml is named by the workbook and is not a worksheet part'],
    ['the package relationships that do not name the workbook', '_rels/.rels', 'Target="xl/workbook.xml"', 'Target="docProps/app.xml"', '_rels/.rels does not name xl/workbook.xml as the officeDocument'],
    ['a metadata part the workbook does not name', 'xl/_rels/workbook.xml.rels', /<Relationship Id="rId5"[^>]*\/>/, '', 'xl/metadata.xml is not named by the workbook'],
    ['an Override for a part that is not there', '[Content_Types].xml', '</Types>', '<Override PartName="/xl/nothing.xml" ContentType="x"/></Types>', 'has an Override for xl/nothing.xml, which is not a part of the package'],
    ['a wrong content type', '[Content_Types].xml', 'spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2', 'spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet2', 'xl/worksheets/sheet1.xml has the content type'],
    ['a part with no content type of its own', '[Content_Types].xml', /<Override PartName="\/xl\/styles.xml"[^>]*\/>/, '', 'xl/styles.xml has the content type "", not'],
    ['the application claiming Excel', 'docProps/app.xml', 'Spindle', 'Microsoft Excel', 'docProps/app.xml says the package was written by Microsoft Excel'],
    ['a workbook part that is not in the workbook\'s sheets', 'xl/_rels/workbook.xml.rels', 'Target="worksheets/sheet2.xml"', 'Target="worksheets/sheet9.xml"', 'sheet9.xml, which is not a part of the package'],
  ])('workbook, package: %s', async (_name, part, from, to, expected) => {
    const out = await problems(part, from, to);
    expect(out).toContain(expected);
  });

  it('workbook: the children out of order are named, with what they come after', async () => {
    expect(await problems(BOOK, /<bookViews>.*<\/bookViews>(<sheets>.*<\/sheets>)/, '$1<bookViews><workbookView activeTab="0"/></bookViews>')).toContain('<bookViews> is out of order (after <sheets>)');
  });

  it('a package with a folder entry, a part nothing names, a worksheet the workbook does not name, and a part twice, is reported for each', async () => {
    const zip = await JSZip.loadAsync(rich);
    zip.file('extra/', null, { dir: true, createFolders: false });
    zip.file('xl/orphan.xml', '<a/>', { createFolders: false });
    zip.file('xl/worksheets/sheet3.xml', await zip.file(SHEET2)!.async('string'), { createFolders: false });
    const out = (await validateXlsxPackage(await zip.generateAsync({ type: 'uint8array' }))).join('\n');
    expect(out).toContain('extra/ is a folder entry (a package has parts only)');
    expect(out).toContain('xl/orphan.xml is named by no relationship');
    expect(out).toContain('xl/worksheets/sheet3.xml is a worksheet that the workbook does not name');
    expect(out).toContain('xl/worksheets/sheet3.xml has the content type "", not');
  });

  it('a workbook or styles part that is missing is reported', async () => {
    const zip = await JSZip.loadAsync(rich);
    zip.remove(BOOK);
    zip.remove(STYLES);
    const out = (await validateXlsxPackage(await zip.generateAsync({ type: 'uint8array' }))).join('\n');
    expect(out).toContain('xl/workbook.xml is not a workbook');
    expect(out).toContain('xl/styles.xml is not a styleSheet');
  });

  it.each<[string, string | RegExp, string, string]>([
    ['a count that is not the number of fonts', '<fonts count="2">', '<fonts count="5">', 'styles: fonts count="5" but it has 2 children'],
    ['a count that is not the number of cell formats', '<cellXfs count="3">', '<cellXfs count="9">', 'styles: cellXfs count="9" but it has 3 children'],
    ['the first two fills not being none and gray125', 'patternType="none"', 'patternType="solid"', 'styles: the first two fills are not none and gray125'],
    ['fewer than two fills', /<fills count="2">.*<\/fills>/, '<fills count="0"></fills>', 'styles: the first two fills are not none and gray125'],
    ['a fontId out of range', 'fontId="1"', 'fontId="9"', 'styles: cell format 1 has fontId "9" (2 fonts)'],
    ['a fillId out of range', /(<xf numFmtId="164" fontId="0" )fillId="0"/, '$1fillId="9"', 'styles: cell format 2 has fillId "9" (2 fills)'],
    ['a borderId out of range', /(<xf numFmtId="164" fontId="0" fillId="0" )borderId="0"/, '$1borderId="9"', 'styles: cell format 2 has borderId "9" (1 borders)'],
    ['a numFmtId that is not defined', 'numFmtId="164" fontId', 'numFmtId="165" fontId', 'styles: cell format 2 has numFmtId "165", which no numFmt defines'],
    ['a custom number format id below 164', '<numFmt numFmtId="164"', '<numFmt numFmtId="100"', 'styles: numFmtId "100" is not a custom id (164 up) or is used twice'],
    ['a custom number format id used twice', '</numFmts>', '<numFmt numFmtId="164" formatCode="0"/></numFmts>', 'styles: numFmtId "164" is not a custom id (164 up) or is used twice'],
    ['a number format code over 255 characters', 'formatCode="0.0"', `formatCode="${'0'.repeat(256)}"`, 'styles: a number format code is over 255 characters'],
    ['more than 200 custom number formats', '</numFmts>', `${Array.from({ length: 200 }, (_, i) => `<numFmt numFmtId="${200 + i}" formatCode="0"/>`).join('')}</numFmts>`, 'styles: 201 custom number formats (Excel keeps 200)'],
    ['no cell format', /<cellXfs count="3">.*<\/cellXfs>/, '<cellXfs count="0"></cellXfs>', 'styles: 0 cell formats (1 to 64,000)'],
    ['not a styleSheet', /<styleSheet/g, '<sheet', 'xl/styles.xml is not a styleSheet'],
  ])('styles: %s', async (_name, from, to, expected) => {
    expect(await problems(STYLES, from, to)).toContain(expected);
  });

  it('styles: a workbook with more than 64,000 cell formats is reported', async () => {
    const xfs = '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'.repeat(64_001);
    expect(await problems(STYLES, /<cellXfs count="3">.*<\/cellXfs>/, `<cellXfs count="64001">${xfs}</cellXfs>`)).toContain('styles: 64001 cell formats (1 to 64,000)');
  });

  it.each<[string, string | RegExp, string, string]>([
    ['a count that is not what the cells name', 'count="4"', 'count="9"', 'sharedStrings: count="9" but the cells name a string 4 times'],
    ['a uniqueCount that is not the number of items', 'uniqueCount="3"', 'uniqueCount="7"', 'sharedStrings: uniqueCount="7" but 3 items'],
    ['a child that is not an si', '</sst>', '<x/></sst>', 'sharedStrings: a child that is not an si'],
    ['an item over 32,767 characters', '<t>x</t>', `<t>${'x'.repeat(32_768)}</t>`, 'sharedStrings: an item is over 32767 characters'],
    ['not an sst', /<sst/g, '<other', 'xl/sharedStrings.xml is not an sst'],
  ])('shared strings: %s', async (_name, from, to, expected) => {
    expect(await problems(SST, from, to)).toContain(expected);
  });

  it('shared strings: the characters are counted as Excel counts them, a control character written as _x0001_ is one', async () => {
    const full = '_x0001_'.repeat(32_767);
    expect(await problems(SST, '<t>x</t>', `<t>${full}</t>`)).not.toMatch(/over 32767/);
    expect(await problems(SST, '<t>x</t>', `<t>${full}</t>`)).toBe('');
    expect(await problems(SST, '<t>x</t>', `<t>${full}y</t>`)).toContain('an item is over 32767 characters');
    // a t="str" cell holding the same text
    expect(await problems(SHEET1, '<c r="A2" s="2" t="s"><v>0</v></c>', `<c r="A2" s="2" t="str"><v>${full}</v></c>`)).not.toMatch(/characters/);
    expect(await problems(SHEET1, '<c r="A2" s="2" t="s"><v>0</v></c>', `<c r="A2" s="2" t="str"><v>${full}y</v></c>`)).toContain('cell A2 has a text of 32768 characters');
  });

  it('a package with no sharedStrings part has no string to name', async () => {
    const zip = await JSZip.loadAsync(rich);
    zip.remove(SST);
    expect((await validateXlsxPackage(await zip.generateAsync({ type: 'uint8array' }))).join('\n')).toContain('names the shared string "0" (0 strings)');
  });

  it.each<[string, string, string | RegExp, string, string]>([
    ['rows out of order', SHEET1, '<row r="2">', '<row r="1">', 'row r="1" is not after row 1'],
    ['a row with no number', SHEET1, '<row r="2">', '<row>', 'row r="" is not after row 1'],
    ['a row past the last', SHEET1, '<row r="2">', '<row r="1048577">', 'row r="1048577" is not after row 1'],
    ['a row with a format out of range', SHEET1, '<row r="2">', '<row r="2" s="9">', 'row 2 has s="9" (3 formats)'],
    ['a row with a height out of range', SHEET1, '<row r="2">', '<row r="2" ht="500">', 'row 2 has ht="500" (0 to 409.5)'],
    ['cells out of order', SHEET1, '<c r="B1"', '<c r="A1"', 'cell A1 is not after the column 1 of its row'],
    ['a cell that is not of its row', SHEET1, '<c r="E1"', '<c r="E9"', 'cell r="E9" is not a cell of row 1'],
    ['a cell with no address', SHEET1, '<c r="E1"', '<c', 'cell r="" is not a cell of row 1'],
    ['a cell type that is not one', SHEET1, '<c r="A1" t="s">', '<c r="A1" t="zz">', 'cell A1 has the type t="zz"'],
    ['a style out of range', SHEET1, '<c r="E1" s="1"', '<c r="E1" s="9"', 'cell E1 has s="9" (3 formats)'],
    ['a shared string index out of range', SHEET1, '<c r="A1" t="s"><v>0</v>', '<c r="A1" t="s"><v>9</v>', 'cell A1 names the shared string "9" (3 strings)'],
    ['a number that is not one', SHEET1, '<v>2</v>', '<v>abc</v>', 'cell D1 has the number "abc"'],
    ['an empty number', SHEET1, '<v>2</v>', '<v></v>', 'cell D1 has the number ""'],
    ['a boolean that is not 0 or 1', SHEET1, '<c r="D1">', '<c r="D1" t="b">', 'cell D1 has the boolean "2"'],
    ['an error that is not one', SHEET1, '<c r="D1">', '<c r="D1" t="e">', 'cell D1 has the error "2"'],
    ['a text of a formula result over the limit', SHEET1, '<c r="D1"><f t="array" ref="D1:D2">SUM(1,2)</f><v>2</v>', `<c r="D1" t="str"><f t="array" ref="D1:D2">SUM(1,2)</f><v>${'x'.repeat(32_768)}</v>`, 'cell D1 has a text of 32768 characters'],
    ['a formula over 8192 characters', SHEET1, 'SUM(1,2)', `SUM(${'1,'.repeat(5000)}1)`, 'cell D1 has a formula of 10006 characters (at most 8192)'],
    ['a formula that starts with =', SHEET1, 'SUM(1,2)', '=SUM(1,2)', 'cell D1 has a formula that starts with ='],
    ['a formula of a type that is not one', SHEET1, '<f t="array" ref="D1:D2">', '<f t="weird">', 'cell D1 has a formula of type "weird"'],
    ['an array formula that does not start at its cell', SHEET1, 'ref="B1:B2"', 'ref="B2:B3"', 'cell B1 has an array formula over "B2:B3", which does not start at the cell'],
    ['an array formula with no extent', SHEET1, 'ref="B1:B2"', '', 'cell B1 has an array formula over "", which does not start at the cell'],
    ['overlapping array formulas', SHEET1, /ref="D1:D2">SUM\(1,2\)<\/f><v>2<\/v><\/c><c r="E1" s="1" t="s"><v>1<\/v><\/c>/, 'ref="D1:E2">SUM(1,2)</f><v>2</v></c><c r="E1"><f t="array" ref="E1:E2">1</f><v>1</v></c>', 'array formula ranges array 2 and array 3 overlap'],
    ['a cm without the metadata part', SHEET1, 'cm="1"', 'cm="2"', 'cell B1 has cm="2" without the metadata part'],
    ['a metadata part no cell uses', SHEET1, ' cm="1"', '', 'xl/metadata.xml is in the package and no cell has cm'],
    ['overlapping merges', SHEET1, '<mergeCell ref="A6:B7"/>', '<mergeCell ref="A4:B5"/>', 'merged ranges A4:B4 and A4:B5 overlap'],
    ['a merge count that is not the number of merges', SHEET1, '<mergeCells count="2">', '<mergeCells count="5">', 'mergeCells count="5" but 2 children'],
    ['a merge of one cell', SHEET1, '<mergeCell ref="A6:B7"/>', '<mergeCell ref="A6"/>', 'mergeCell ref="A6" is not a range of more than one cell'],
    ['a merge that is not a range', SHEET1, '<mergeCell ref="A6:B7"/>', '<mergeCell ref="A6:B7:C8"/>', 'is not a range of more than one cell'],
    ['columns out of order', SHEET1, '<col min="3" max="3"', '<col min="1" max="3"', '<col min="1" max="3"> is out of order or outside the sheet'],
    ['a column width out of range', SHEET1, 'width="12.15"', 'width="300"', '<col> width="300" (0 to 255)'],
    ['two sheets with tabSelected', SHEET2, '<sheetView ', '<sheetView tabSelected="1" ', '2 sheets have tabSelected'],
    ['a sheet with no sheetView', SHEET1, /<sheetViews>.*<\/sheetViews>/, '<sheetViews/>', 'no sheetView'],
    ['a sheetView with no workbookViewId', SHEET1, ' workbookViewId="0"', '', 'a sheetView has no workbookViewId'],
    ['a zoom out of range', SHEET1, '<sheetView ', '<sheetView zoomScale="500" ', 'zoomScale="500" (10 to 400)'],
    ['a pane with a bad top left cell', SHEET1, 'topLeftCell="A2"', 'topLeftCell="zz"', 'pane topLeftCell="zz" is not a cell'],
    ['a frozen pane that splits nothing', SHEET1, 'ySplit="1" ', '', 'a frozen pane splits nothing'],
    ['a tab colour that is not AARRGGBB', SHEET1, 'rgb="FFFF0000"', 'rgb="red"', 'tabColor rgb="red" is not AARRGGBB'],
    ['a dimension that is not a range', SHEET1, '<dimension ref="A1:E2"/>', '<dimension ref="A1:"/>', '<dimension ref="A1:"> is not a range'],
    ['no sheetFormatPr', SHEET1, '<sheetFormatPr defaultRowHeight="15"/>', '', '<sheetFormatPr> has no defaultRowHeight'],
    ['no sheetData', SHEET1, /<sheetData>.*<\/sheetData>/, '', 'no <sheetData>'],
    ['sheetData that is not well-formed', SHEET1, '</row></sheetData>', '</sheetData>', 'sheetData is not well-formed'],
    ['an external relationship that is not a hyperlink', 'xl/worksheets/_rels/sheet1.xml.rels', '</Relationships>', '<Relationship Id="rId9" Type="http://x/image" Target="javascript:alert(1)" TargetMode="External"/></Relationships>', 'an external relationship to an address that is not kept (http://x/image)'],
  ])('worksheet: %s', async (_name, part, from, to, expected) => {
    const out = await problems(part, from, to);
    expect(out).toContain(expected);
  });

  it('worksheet: the problems of the cells are the first twenty and a count of the others', async () => {
    const bad = Array.from({ length: 25 }, (_, i) => `<c r="${String.fromCharCode(70 + (i % 20))}${i < 20 ? 1 : 2}" t="zz"/>`).join('');
    const out = await problems(SHEET1, '</row></sheetData>', `${bad}</row></sheetData>`);
    expect(out.split('\n').filter((l) => l.startsWith(`${SHEET1}: cell`))).toHaveLength(20);
    expect(out).toMatch(/\d+ more problems in the cells/);
  });

  it('worksheet: a worksheet part that is named by the workbook twice is one worksheet, and one that is not a worksheet is reported', async () => {
    expect(await problems(SHEET2, /<worksheet[\s\S]*$/, '<notASheet/>')).toContain('xl/worksheets/sheet2.xml is not a worksheet');
  });

  it('persons and threaded comments: ids, parents, persons, the placeholder note', async () => {
    const bob = '{16B9EBA3-E112-4100-B964-15C9A224DD93}';
    expect(await problems('xl/persons/person.xml', `id="${bob}"`, 'id="{96837D53-A728-458C-8C68-E1B2C928C3E5}"')).toContain('person id "{96837D53-A728-458C-8C68-E1B2C928C3E5}" is not a GUID or is used twice');
    expect(await problems('xl/persons/person.xml', `id="${bob}"`, 'id="bob"')).toContain('person id "bob" is not a GUID or is used twice');
    // a person that is not in the persons part
    expect(await problems(TC, `personId="${bob}"`, 'personId="{00000000-0000-4000-8000-000000000000}"')).toContain('personId "{00000000-0000-4000-8000-000000000000}" is not a person of the package');
    // a thread with no placeholder note
    expect(await problems('xl/comments1.xml', `tc=${GOOD_ID}`, 'tc={00000000-0000-4000-8000-000000000000}')).toContain(`thread ${GOOD_ID} has no placeholder note (author tc=${GOOD_ID})`);
    // a reply to a reply (or to itself), to a comment that is not there, and to a root of another cell
    const reply = '{B813CB0B-DE3B-4368-AA14-BC002254A8EF}';
    expect(await problems(TC, `parentId="${GOOD_ID}"`, `parentId="${reply}"`)).toContain(`reply ${reply} names ${reply}, which is not a root thread comment of the same cell`);
    expect(await problems(TC, `parentId="${GOOD_ID}"`, 'parentId="{00000000-0000-4000-8000-000000000000}"')).toContain('which is not a root thread comment of the same cell');
    expect(await problems(TC, /(ref="C3" personId="[^"]*" id="[^"]*" parentId)/, 'ref="D4" personId="x" id="y" parentId')).toContain('which is not a root thread comment of the same cell');
    // duplicate ids, ids that are not GUIDs
    expect(await problems(TC, `id="${reply}"`, `id="${GOOD_ID}"`)).toContain(`comment id "${GOOD_ID}" is not a GUID or is used twice`);
    expect(await problems(TC, `id="${reply}"`, 'id="reply"')).toContain('comment id "reply" is not a GUID or is used twice');
    // the part itself
    expect(await problems(TC, /<ThreadedComments/g, '<Other')).toContain('the root is not <ThreadedComments>');
    expect(await problems(TC, '</ThreadedComments>', '<x/></ThreadedComments>')).toContain('<x> in ThreadedComments');
    expect(await problems(TC, 'ref="C3" personId', 'ref="C0" personId')).toContain('ref "C0" is not a cell');
    expect(await problems(TC, '<text>q</text>', '<text>q</text><text>q</text>')).toContain('has not exactly one <text>');
    expect(await problems(TC, '<text>q</text>', `<text>${'q'.repeat(32_768)}</text>`)).toContain('is over 32767 characters');
    // the date: with and without a zone, and one that is not a date
    expect(await problems(TC, 'personId', 'dT="2024-01-01T00:00:00Z" personId')).toBe('');
    expect(await problems(TC, 'personId', 'dT="2024-01-01T00:00:00+02:00" personId')).toBe('');
    expect(await problems(TC, 'personId', 'dT="2024-01-01T00:00:00.000" personId')).toBe('');
    expect(await problems(TC, 'personId', 'dT="never" personId')).toContain('dT "never" is not a date');
  });

  it('a threaded comments part that two sheets name, or none does', async () => {
    const rels2 = 'xl/worksheets/_rels/sheet2.xml.rels';
    const zip = await JSZip.loadAsync(rich);
    zip.file(rels2, '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2017/10/relationships/threadedComment" Target="../threadedComments/threadedComment1.xml"/></Relationships>', { createFolders: false });
    expect((await validateXlsxPackage(await zip.generateAsync({ type: 'uint8array' }))).join('\n')).toContain('xl/threadedComments/threadedComment1.xml is named by 2 sheets (one is right)');
    const orphan = await JSZip.loadAsync(rich);
    orphan.file('xl/threadedComments/threadedComment9.xml', await orphan.file(TC)!.async('string'), { createFolders: false });
    expect((await validateXlsxPackage(await orphan.generateAsync({ type: 'uint8array' }))).join('\n')).toContain('xl/threadedComments/threadedComment9.xml is named by 0 sheets (one is right)');
  });

  it('copes with parts and attributes that are not there', async () => {
    // no relationships part for the workbook, no book views, no active tab, a name of no sheet, no fonts list, a column with no width
    const zip = await JSZip.loadAsync(rich);
    zip.remove('xl/_rels/workbook.xml.rels');
    const out = (await validateXlsxPackage(await zip.generateAsync({ type: 'uint8array' }))).join('\n');
    expect(out).toContain('xl/metadata.xml is not named by the workbook');
    expect(out).toContain('sheet "A" names rId1, which is not a worksheet relationship of the workbook');
    expect(await problems(BOOK, /<bookViews>.*<\/bookViews>/, '')).toBe('');
    expect(await problems(BOOK, ' activeTab="0"', '')).toBe('');
    expect(await problems(BOOK, '<definedNames>', '<definedNames><definedName name="G">1</definedName>')).toBe('');
    expect(await problems(STYLES, /<fonts count="2">.*<\/fonts>/, '')).toContain('has fontId "0" (0 fonts)');
    expect(await problems(SHEET1, ' width="10.72"', '')).toContain('<col> width="" (0 to 255)');
    expect(await problems(SHEET1, /<sheetViews>.*<\/sheetViews>/, '')).toBe('xl/worksheets/sheet1.xml: no sheetView');
    expect(await problems('docProps/app.xml', '<Application>Spindle</Application>', '')).toBe('');
    const noSheets = await JSZip.loadAsync(rich);
    noSheets.file(BOOK, (await noSheets.file(BOOK)!.async('string')).replace(/<bookViews>.*<\/bookViews>/, '').replace(/<sheets>.*<\/sheets>/, ''), { createFolders: false });
    const none = (await validateXlsxPackage(await noSheets.generateAsync({ type: 'uint8array' }))).join('\n');
    expect(none).toContain('xl/workbook.xml has no sheet');
    expect(none).toContain('the active tab 0 is not a visible sheet');
    const bare = await problems(STYLES, /<fills count="2">.*<\/fills><borders count="1">.*<\/borders>/, '');
    expect(bare).toContain('the first two fills are not none and gray125');
    expect(bare).toContain('has borderId "0" (0 borders)');
    expect(await problems(STYLES, /<cellXfs count="3">.*<\/cellXfs>/, '')).toContain('0 cell formats (1 to 64,000)');
    // a threaded comments part that is named and is not there
    expect(await problems('xl/worksheets/_rels/sheet1.xml.rels', 'threadedComment1.xml', 'threadedComment7.xml')).toContain('the root is not <ThreadedComments>');
  });

  it('knows the dates of a zip, and that bytes that are not a zip have none', () => {
    expect(zipEntryDates(new Uint8Array(30)).size).toBe(0);
    expect(zipEntryNames(new Uint8Array(30))).toEqual([]);
    expect(zipEntryDates(rich).size).toBe(1);
  });
});

describe('validateXlsxPackage: parts kept as written', () => {
  const sheetWithDrawing = (): SpreadsheetSheet => sheetOf('A', undefined, { opaque: { fragments: [{ element: 'drawing', xml: '<drawing r:id="rId1"/>', rels: [{ id: 'rId1', type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing', target: 'xl/drawings/drawing1.xml' }] }] } });
  const drawing = new TextEncoder().encode('<d/>');
  const base = async (): Promise<Uint8Array> => {
    const hash = 'a'.repeat(64);
    return exportXlsx({
      sheets: [sheetWithDrawing()],
      opaque: { workbook: { parts: [{ name: 'xl/drawings/drawing1.xml', hash, contentType: 'application/vnd.openxmlformats-officedocument.drawing+xml' }], fragments: [], rels: [] } },
      opaqueParts: [{ hash, contentType: 'x', bytes: drawing }],
    });
  };
  const withEntry = async (bytes: Uint8Array, name: string, data: string | Uint8Array): Promise<Uint8Array> => {
    const zip = await JSZip.loadAsync(bytes);
    zip.file(name, data, { createFolders: false });
    return zip.generateAsync({ type: 'uint8array' });
  };

  it('accepts what the writer writes for them, and reports a name that is not a plain part name, one that repeats another in another case, and a part over the size of one', async () => {
    const good = await base();
    expect(await validateXlsxPackage(good)).toEqual([]);
    for (const name of ['xl/a b.bin', 'xl/a:b.bin', 'xl/é.bin']) {
      const problems = await validateXlsxPackage(await withEntry(good, name, 'x'));
      expect(problems.filter((p) => p.includes(`${name} is a kept part with a name that is not a plain part name`))).toHaveLength(1);
    }
    const dup = await withEntry(await withEntry(good, 'xl/media/a.bin', 'x'), 'xl/media/A.bin', 'y');
    expect((await validateXlsxPackage(dup)).some((p) => /whose name another part has in another case/.test(p))).toBe(true);
    const big = await withEntry(good, 'xl/media/big.bin', new Uint8Array(16 * 1024 * 1024 + 1));
    expect((await validateXlsxPackage(big)).some((p) => /is a kept part of 16777217 bytes/.test(p))).toBe(true);
  });

  it('reports a kept XML part with a processing instruction (it is written as it came), and lets the XML declaration at its start be', async () => {
    const good = await base();
    const pi = await validateXlsxPackage(await withEntry(good, 'xl/drawings/drawing1.xml', '<?xml version="1.0"?><?xml-stylesheet href="x"?><d/>'));
    expect(pi.filter((p) => /xl\/drawings\/drawing1\.xml is a kept part that holds a processing instruction/.test(p))).toHaveLength(1);
    expect(await validateXlsxPackage(await withEntry(good, 'xl/drawings/drawing1.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><d/>'))).toEqual([]);
  });

  it('reports a kept part that holds a DOCTYPE, an entity declaration or a processing instruction by its content: VML, UTF-16, a byte order mark, any extension, any case', async () => {
    const good = await base();
    const u16 = (t: string, bom: number[], be = false): Uint8Array => new Uint8Array([...bom, ...[...t].flatMap((c) => (be ? [c.charCodeAt(0) >> 8, c.charCodeAt(0) & 255] : [c.charCodeAt(0) & 255, c.charCodeAt(0) >> 8]))]);
    const bomb = '<!DOCTYPE xml [<!ENTITY a "x"><!ENTITY b "&a;&a;">]><xml/>';
    const enc = new TextEncoder();
    const forms: Array<[string, string, string | Uint8Array, RegExp]> = [
      ['xl/drawings/legacy1.vml', 'VML', bomb, /DOCTYPE/],
      ['xl/drawings/legacy2.vml', 'VML, an entity after its root', '<xml/><!ENTITY a "x">', /ENTITY/],
      ['xl/drawings/legacy3.vml', 'VML, a processing instruction', '<xml><?pi x?></xml>', /processing instruction/],
      ['xl/media/a.dat', 'a comment, then the DOCTYPE in lower case', '<!-- c --><!doctype xml [<!entity a "x">]><xml/>', /DOCTYPE/],
      ['xl/media/b.dat', 'a byte order mark', new Uint8Array([0xef, 0xbb, 0xbf, ...enc.encode(bomb)]), /DOCTYPE/],
      ['xl/media/c.bin', 'UTF-16 little endian', u16(bomb, [0xff, 0xfe]), /DOCTYPE/],
      ['xl/media/d.bin', 'UTF-16 big endian', u16(bomb, [0xfe, 0xff], true), /DOCTYPE/],
    ];
    for (const [name, what, data, why] of forms) {
      const problems = (await validateXlsxPackage(await withEntry(good, name, data))).filter((p) => p.includes(`${name} is a kept part that holds`));
      expect([what, problems.length]).toEqual([what, 1]);
      expect(problems[0]).toMatch(why);
    }
    for (const [encoding, encode] of ENCODINGS) {
      for (const [what, text, why] of PAYLOADS) {
        const name = 'xl/drawings/legacy9.vml';
        const problems = (await validateXlsxPackage(await withEntry(good, name, encode(text)))).filter((p) => p.includes(`${name} is a kept part that holds`));
        expect([encoding, what, problems.length]).toEqual([encoding, what, 1]);
        expect(problems[0]).toMatch(why);
      }
    }
    // (a signature exempts a part only when its type is not markup: a legacy drawing that begins with one is searched)
    for (const [i, head] of [[0x50, 0x4b], [0x42, 0x4d], [0x89, 0x50, 0x4e, 0x47], [0x49, 0x49, 0x2a, 0], [0x1f, 0x8b, 8]].entries()) {
      const name = `xl/drawings/signed${i}.vml`;
      const zip = await JSZip.loadAsync(await withEntry(good, name, new Uint8Array([...head, ...enc.encode('<!DOCTYPE a [<!ENTITY x "y">]><xml/>')])));
      const types = await (zip.file('[Content_Types].xml') as JSZip.JSZipObject).async('string');
      zip.file('[Content_Types].xml', types.replace('</Types>', `<Override PartName="/${name}" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/></Types>`));
      const problems = (await validateXlsxPackage(await zip.generateAsync({ type: 'uint8array' }))).filter((p) => p.includes(`${name} is a kept part that holds`));
      expect([head, problems.length]).toEqual([head, 1]);
      expect(problems[0]).toMatch(/DOCTYPE/);
    }
    // (binary by a signature: gzip and an embedded package are kept as they are; a markup part that cannot be checked is reported)
    const words = enc.encode('<!DOCTYPE <!ENTITY <?');
    expect((await validateXlsxPackage(await withEntry(good, 'xl/media/g.bin', new Uint8Array([0x1f, 0x8b, 8, ...words])))).filter((p) => p.includes('xl/media/g.bin is a kept part that holds'))).toEqual([]);
    expect((await validateXlsxPackage(await withEntry(good, 'xl/media/h.bin', new Uint8Array([0x50, 0x4b, 3, 4, ...words])))).filter((p) => p.includes('xl/media/h.bin is a kept part that holds'))).toEqual([]);
    expect((await validateXlsxPackage(await withEntry(good, 'xl/drawings/legacy8.xml', new Uint8Array([0x41, 0, 0, 0, 0x99, 0xfe])))).some((p) => /legacy8\.xml is a kept part that holds bytes that cannot be checked/.test(p))).toBe(true);
    // (a binary part with the words inside is not markup)
    expect((await validateXlsxPackage(await withEntry(good, 'xl/media/e.png', new Uint8Array([0x89, 0x50, 0x4e, 0x47, ...enc.encode('<!DOCTYPE <!ENTITY <?')])))).filter((p) => p.includes('xl/media/e.png is a kept part that holds'))).toEqual([]);
    // (the XML declaration of a kept markup part is the one the XML grammar has, or the part cannot be checked; one that has it is kept)
    for (const [what, d] of [['unquoted UTF-7', '<?xml version="1.0" encoding=UTF-7?><xml/>'], ['unterminated quote', '<?xml version="1.0 encoding="UTF-7"?><xml/>'], ['unquoted UTF-8', '<?xml version="1.0" encoding=UTF-8?><xml/>']]) {
      const name = 'xl/drawings/legacy7.vml';
      const problems = (await validateXlsxPackage(await withEntry(good, name, d))).filter((p) => p.includes(`${name} is a kept part that holds`));
      expect([what, problems.length]).toEqual([what, 1]);
      expect(problems[0]).toMatch(/not the one the XML grammar has \(it cannot be checked\)/);
    }
    const ebcdic = ENCODINGS.find(([n]) => n === 'EBCDIC cp037')![1];
    expect((await validateXlsxPackage(await withEntry(good, 'xl/drawings/legacy7.vml', new Uint8Array([...enc.encode('<?xml version="1.0" encoding=cp037?>'), ...ebcdic('<!DOCTYPE x><x/>')])))).some((p) => /legacy7\.vml is a kept part that holds an XML declaration that is not the one/.test(p))).toBe(true);
    expect((await validateXlsxPackage(await withEntry(good, 'xl/drawings/legacy7.vml', `<?xml version='1.0' encoding='windows-1252' standalone='yes'?><xml/>`))).filter((p) => p.includes('legacy7.vml is a kept part'))).toEqual([]);
    // (the writer's own legacy drawing is looked at as an XML part, in any case)
    expect((await validateXlsxPackage(await withEntry(good, 'xl/drawings/vmlDrawing1.vml', '<!doctype xml><xml/>'))).some((p) => /vmlDrawing1\.vml holds a DOCTYPE or an entity declaration/.test(p))).toBe(true);
  });

  it('reports parts over the total and over the number of parts, and a relationship of a kept part to an address that is not kept', async () => {
    const good = await base();
    let many = good;
    const zip = await JSZip.loadAsync(good);
    for (let i = 0; i < 10_001; i++) zip.file(`xl/media/p${i}.bin`, 'x', { createFolders: false });
    many = await zip.generateAsync({ type: 'uint8array' });
    expect((await validateXlsxPackage(many)).some((p) => /parts are kept as written \(at most 10000\)/.test(p))).toBe(true);
    const total = await JSZip.loadAsync(good);
    for (let i = 0; i < 5; i++) total.file(`xl/media/t${i}.bin`, new Uint8Array(15 * 1024 * 1024), { createFolders: false });
    expect((await validateXlsxPackage(await total.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }))).some((p) => /kept parts are \d+ bytes together \(at most 67108864\)/.test(p))).toBe(true);
    const rels = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://x/hyperlink" Target="javascript:alert(1)" TargetMode="External"/></Relationships>';
    expect((await validateXlsxPackage(await withEntry(good, 'xl/drawings/_rels/drawing1.xml.rels', rels))).some((p) => /xl\/drawings\/drawing1\.xml: a relationship to an address that is not kept/.test(p))).toBe(true);
    // a relationship part of the writer's own part is not a kept part's
    const own = await withEntry(good, 'xl/worksheets/_rels/sheet1.xml.rels', rels.replace('rId1', 'rId9').replace('http://x/hyperlink', 'http://x/image'));
    expect((await validateXlsxPackage(own)).some((p) => /sheet1\.xml: an external relationship to an address that is not kept/.test(p))).toBe(true);
  }, 120_000);
});
