import JSZip from 'jszip';
import { exportXlsx } from './writer';
import { validateNotesPackage, zipEntryNames } from './validate-notes';
import { MAX_COMMENT_CHARS } from './read/comments';
import type { SpreadsheetCommentThread, SpreadsheetSheet } from '@b32nio/spindle-shared/export/xlsx';

// The structural check of the notes the writer produces (validate-notes.ts): it accepts what the writer writes and reports each way a
// package can be wrong about notes. The writer's own tests send every package they make through it.

const note = (row: number, col: number, author = 'Ann', text = 'a note'): SpreadsheetCommentThread => ({ row, col, kind: 'note', comments: [{ author, text }] });
const sheetOf = (name: string, threads?: SpreadsheetCommentThread[], extra: Partial<SpreadsheetSheet> = {}): SpreadsheetSheet => ({ name, cells: new Map([['0:0', { value: name }]]), threads, ...extra });

const built = async (sheets: SpreadsheetSheet[]): Promise<Uint8Array> => exportXlsx({ sheets });
/** The package with one part's text changed by `edit` (the zip is written again). */
async function changed(bytes: Uint8Array, part: string, edit: (text: string) => string): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(bytes);
  zip.file(part, edit(await (zip.file(part) as JSZip.JSZipObject).async('string')));
  return zip.generateAsync({ type: 'uint8array' });
}

describe('validateNotesPackage: what the writer writes', () => {
  it('accepts packages without notes, with notes on several sheets, with a hyperlink, with threads flattened and with hostile values', async () => {
    expect(await validateNotesPackage(await built([sheetOf('A')]))).toEqual([]);
    expect(await validateNotesPackage(await built([sheetOf('A', [note(0, 0), note(9, 3, 'Bob')]), sheetOf('B'), sheetOf('C', [note(5, 5)])]))).toEqual([]);
    expect(await validateNotesPackage(await built([sheetOf('A', [note(1, 1)], { cells: new Map([['0:0', { value: 'link', hyperlink: 'https://example.com/' }]]) })]))).toEqual([]);
    const threaded: SpreadsheetCommentThread = { row: 2, col: 2, kind: 'threaded', resolved: true, comments: [{ author: 'A', text: 'q' }, { author: '', text: 'a' }] };
    expect(await validateNotesPackage(await built([sheetOf('A', [threaded, note(2, 2)])]))).toEqual([]);
    const hostile = [note(0, 0, '__proto__', 'a\u0001b\ud800c\r\nd'), note(1, 0, 'constructor', 'x'.repeat(MAX_COMMENT_CHARS + 10)), note(16383, 16383), note(1048575, 0), note(3, 3, '', '')];
    expect(await validateNotesPackage(await built([sheetOf('A', hostile)]))).toEqual([]);
  });

  it('accepts a sheet whose notes need more than one block of shape ids, and several such sheets', async () => {
    const many = (n: number) => Array.from({ length: n }, (_, i) => note(i, i % 7, `a${i % 40}`));
    expect(await validateNotesPackage(await built([sheetOf('A', many(2100)), sheetOf('B', many(1500))]))).toEqual([]);
  }, 60_000);
});

describe('validateNotesPackage: what it reports', () => {
  let good: Uint8Array;
  beforeAll(async () => {
    good = await built([sheetOf('A', [note(0, 0), note(2, 1, 'Bob')]), sheetOf('B', [note(1, 1)])]);
  });
  const problemsOf = async (bytes: Uint8Array): Promise<string> => (await validateNotesPackage(bytes)).join('\n');

  it('a package that is not as the writer wrote it is not accepted', async () => {
    expect(await validateNotesPackage(good)).toEqual([]);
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
    expect(await problemsOf(await changed(good, 'xl/worksheets/_rels/sheet1.xml.rels', (t) => t.replace('Id="rIdNotesVml"', 'Id="rIdNotesComments"')))).toMatch(/relationship id "rIdNotesComments" is empty or used twice/);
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
    zip.file('xl/comments7.xml', await (zip.file('xl/comments1.xml') as JSZip.JSZipObject).async('string'));
    zip.file('xl/drawings/vmlDrawing7.vml', await (zip.file('xl/drawings/vmlDrawing1.vml') as JSZip.JSZipObject).async('string'));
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
    bytes = await changed(bytes, 'xl/comments1.xml', (t) => t.replace(/ shapeId="0"/g, '').replace('a note', `${'x'.repeat(32_767)}</t></r><rPh><t>${'y'.repeat(50)}</t></rPh><r><t>`).replace('<text><t xml:space="preserve">', '<text><r><t xml:space="preserve">').replace(/<\/t><\/text>/, '</t></r></text>'));
    expect(await problemsOf(bytes)).toBe('');
    // attributes that are not there
    bytes = await changed(good, '[Content_Types].xml', (t) => t.replace('</Types>', '<Default/><Override/></Types>'));
    expect(await problemsOf(bytes)).toBe(''); // (an empty Default or Override names no part and breaks none)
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
    expect(await problemsOf(bytes)).toMatch(/<legacyDrawing r:id="rIdNotesVml"> is not a vmlDrawing relationship/);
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
