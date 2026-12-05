import { ImportError } from '../../common/import-error';
import { decodePart, XlsxPackage } from './package';
import { corpus, relsXml, zipOf } from './test-support';

const code = async (bytes: Uint8Array): Promise<string | undefined> => {
  try {
    await XlsxPackage.open(bytes);
    return undefined;
  } catch (e) {
    expect(e).toBeInstanceOf(ImportError);
    return (e as ImportError).code;
  }
};

describe('XlsxPackage.open', () => {
  it.each([
    ['edge-encrypted.xlsx', 'encrypted'],
    ['edge-legacy-xls.xls', 'legacy-binary'],
    ['edge-truncated-zip.xlsx', 'corrupt'],
  ])('refuses %s with the named error (%s)', async (file, expected) => expect(await code(corpus(file))).toBe(expected));
  it('refuses empty bytes and bytes that are not a zip', async () => {
    expect(await code(new Uint8Array())).toBe('not-a-package');
    expect(await code(new TextEncoder().encode('hello'))).toBe('not-a-package');
  });
  it('applies the limits it is given', async () => {
    await expect(XlsxPackage.open(await zipOf({ 'a.xml': '<a/>' }), { limits: { maxEntries: 1 } })).rejects.toMatchObject({ code: 'size-limit' });
  });
  it('opens a package whose content types are not well-formed, with a warning', async () => {
    const pkg = await XlsxPackage.open(await zipOf({ '[Content_Types].xml': '<Types><oops' }));
    expect(pkg.contentTypes.defaults.size).toBe(0);
    expect(pkg.warnings).toEqual(['The part [Content_Types].xml is not well-formed XML; it was read as far as the damage.']);
  });
  it('reads the content types', async () => {
    const pkg = await XlsxPackage.open(corpus('openpyxl-comment.xlsx'));
    expect(pkg.contentType('xl/workbook.xml')).toMatch(/spreadsheetml\.sheet\.main\+xml$/);
    expect(pkg.warnings).toEqual([]);
  });
});

describe('XlsxPackage: the element budget and the entry budget', () => {
  const NS = 'xmlns="http://schemas.openxmlformats.org/package/2006/relationships"';
  const pkgWith = (files: Record<string, string>, maxPartElements: number) => zipOf(files).then((bytes) => XlsxPackage.open(bytes, { limits: { maxPartElements } }));

  it('builds a tree of a part of exactly maxPartElements elements and skips one element over, with one warning that names the part', async () => {
    const pkg = await pkgWith({ 'xl/a.xml': '<a><b/><b/></a>', 'xl/b.xml': '<a><b/><b/><b/></a>' }, 3);
    expect((await pkg.xml('xl/a.xml'))?.children).toHaveLength(2);
    expect(pkg.warnings).toEqual([]);
    expect(await pkg.xml('xl/b.xml')).toBeUndefined();
    expect(pkg.warnings).toEqual(['The part xl/b.xml has more than 3 elements (the import limit maxPartElements) and was skipped.']);
  });

  it('quotes a long part name shortened', async () => {
    const name = `xl/${'p'.repeat(500)}.xml`;
    const pkg = await pkgWith({ [name]: '<a/><' }, 10);
    expect(await pkg.xml(name)).toBeUndefined();
    expect(pkg.warnings).toEqual([`The part xl/${'p'.repeat(60)}… is not well-formed XML and was skipped.`]);
  });

  const OD = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const relsOf = (n: number, kind = 'worksheet') => relsXml(Array.from({ length: n }, (_, i) => [`r${i}`, kind, `t${i}.xml`] as [string, string, string]));

  it('keeps the first relationships up to the budget, with one warning and a loss item', async () => {
    const pkg = await pkgWith({ '_rels/.rels': relsOf(5), 'xl/workbook.xml': '<workbook/>' }, 3);
    expect((await pkg.rels('')).map((r) => r.id)).toEqual(['r0', 'r1', 'r2']);
    expect(pkg.warnings).toEqual(['The part _rels/.rels has more than 3 entries (the import limit maxPartElements); the rest were not read.']);
    expect(pkg.loss.items()).toMatchObject([{ id: 'xlsx.package.sizeLimit', label: 'part(s) over the element limit', where: ['_rels/.rels'] }]);
  });

  it('reads the relationships that precede damage, with one warning', async () => {
    const pkg = await pkgWith({ '_rels/.rels': `<Relationships ${NS}><Relationship Id="r0" Type="${OD}/worksheet" Target="t.xml"/><Relationship Id="r1"` }, 10);
    expect((await pkg.rels('')).map((r) => r.id)).toEqual(['r0']);
    expect(pkg.warnings).toEqual(['The part _rels/.rels is not well-formed XML; it was read as far as the damage.']);
  });

  it('keeps only the relationships the reader uses (by kind, any case) and those named by id: the rest are read, counted and dropped', async () => {
    const kinds = ['officeDocument', 'worksheet', 'sharedStrings', 'styles', 'theme', 'person', 'hyperlink', 'comments', 'vmlDrawing', 'threadedComment', 'drawing', 'CHARTSHEET', 'image', 'printerSettings', 'table', 'externalLink'];
    const rels = relsXml(kinds.map((k, i) => [`r${i}`, k, `t${i}.xml`] as [string, string, string]));
    const pkg = await pkgWith({ 'xl/_rels/workbook.xml.rels': rels, 'xl/workbook.xml': '<workbook/>' }, 100);
    expect((await pkg.rels('xl/workbook.xml')).map((r) => r.kind)).toEqual(kinds.slice(0, 12));
    // the sheet entries name theirs: whatever kind a sheet is, its relationship is kept
    const named = await pkgWith({ 'xl/_rels/workbook.xml.rels': rels, 'xl/workbook.xml': '<workbook/>' }, 100);
    expect((await named.rels('xl/workbook.xml', new Set(['r14', 'r15']))).map((r) => r.id)).toEqual([...kinds.slice(0, 12).map((_, i) => `r${i}`), 'r14', 'r15']);
  });

  it('draws every relationship read (kept or not) on one budget for the package: the part it runs out in is read as far as it goes, the next ones not at all, one warning and one loss item', async () => {
    const bytes = await zipOf({
      'xl/workbook.xml': '<workbook/>',
      'xl/_rels/workbook.xml.rels': relsOf(2),
      'xl/worksheets/_rels/sheet1.xml.rels': relsOf(3, 'image'),
      'xl/worksheets/_rels/sheet2.xml.rels': relsOf(3, 'hyperlink'),
      'xl/worksheets/_rels/sheet3.xml.rels': relsOf(3, 'hyperlink'),
    });
    const pkg = await XlsxPackage.open(bytes, { limits: { maxRelationships: 6 } });
    expect(await pkg.rels('xl/workbook.xml')).toHaveLength(2);
    expect(await pkg.rels('xl/worksheets/sheet1.xml')).toHaveLength(0);
    expect(pkg.warnings).toEqual([]);
    expect((await pkg.rels('xl/worksheets/sheet2.xml')).map((r) => r.id)).toEqual(['r0']);
    expect(await pkg.rels('xl/worksheets/sheet3.xml')).toEqual([]);
    expect(pkg.warnings).toEqual(['The package has more than 6 relationships (the import limit maxRelationships); the rest, from xl/worksheets/_rels/sheet2.xml.rels on, were not read.']);
    expect(pkg.loss.items()).toMatchObject([{ id: 'xlsx.package.sizeLimit', label: 'part(s) with relationships not read', count: 2, where: ['xl/worksheets/_rels/sheet2.xml.rels', 'xl/worksheets/_rels/sheet3.xml.rels'] }]);
  });

  it('reports a tree over the element budget as a loss, and a damaged one only as a warning (report)', async () => {
    const pkg = await pkgWith({ 'xl/a.xml': '<a><b/><b/><b/></a>', 'xl/b.xml': '<a><' }, 3);
    expect(await pkg.xml('xl/a.xml')).toBeUndefined();
    expect(await pkg.xml('xl/b.xml')).toBeUndefined();
    expect(pkg.loss.items()).toMatchObject([{ label: 'part(s) over the element limit', where: ['xl/a.xml'] }]);
    expect(pkg.report('xl/c.xml', { root: undefined, overLimit: false })).toBeUndefined();
    expect(pkg.warnings).toHaveLength(3);
  });

  it('keeps the first content types up to the budget, with one warning', async () => {
    const types = `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">${Array.from({ length: 5 }, (_, i) => `<Override PartName="/p${i}.xml" ContentType="t"/>`).join('')}</Types>`;
    const pkg = await pkgWith({ '[Content_Types].xml': types }, 2);
    expect(pkg.contentTypes.overrides.size).toBe(2);
    expect(pkg.warnings).toEqual(['The part [Content_Types].xml has more than 2 entries (the import limit maxPartElements); the rest were not read.']);
  });

  it('has a default budget of a million elements', async () => {
    expect((await XlsxPackage.open(await zipOf({ 'a.xml': '<a/>' }))).limits.maxPartElements).toBe(1_000_000);
  });
});

describe('XlsxPackage parts', () => {
  const open = async () =>
    XlsxPackage.open(
      await zipOf({
        'xl/Worksheets/Sheet1.xml': '<a><b/></a>',
        'xl/bad.xml': '<a><b',
        'xl/text.txt': 'plain',
        'dir/': '',
        '_rels/.rels': relsXml([['rId1', 'officeDocument', 'xl/workbook.xml']]),
        'xl/_rels/book.xml.rels': relsXml([['rId1', 'worksheet', 'Worksheets/Sheet1.xml']]),
        'xl/book.xml': '<book/>',
      }),
    );

  it('lists file entries without directories', async () => {
    const names = (await open()).partNames;
    expect(names).toContain('xl/text.txt');
    expect(names).not.toContain('dir/');
  });
  it('finds a part by exact name, with a leading slash, or in another case', async () => {
    const pkg = await open();
    expect(pkg.resolve('xl/Worksheets/Sheet1.xml')).toBe('xl/Worksheets/Sheet1.xml');
    expect(pkg.resolve('/xl/Worksheets/Sheet1.xml')).toBe('xl/Worksheets/Sheet1.xml');
    expect(pkg.resolve('XL/worksheets/sheet1.XML')).toBe('xl/Worksheets/Sheet1.xml');
    expect(pkg.resolve('xl/none.xml')).toBeUndefined();
    expect(pkg.has('xl/text.txt')).toBe(true);
    expect(pkg.has('nope')).toBe(false);
  });
  it('reads text, bytes and parsed XML; absent parts are undefined', async () => {
    const pkg = await open();
    expect(await pkg.text('xl/text.txt')).toBe('plain');
    expect(Array.from((await pkg.bytes('xl/text.txt')) ?? [])).toEqual([112, 108, 97, 105, 110]);
    expect((await pkg.xml('xl/Worksheets/Sheet1.xml'))?.children[0].name).toBe('b');
    expect(await pkg.text('xl/none.xml')).toBeUndefined();
    expect(await pkg.bytes('xl/none.xml')).toBeUndefined();
    expect(await pkg.xml('xl/none.xml')).toBeUndefined();
    expect(pkg.warnings).toEqual([]);
  });
  it('warns and answers undefined for XML that is not well-formed, never throws', async () => {
    const pkg = await open();
    expect(await pkg.xml('xl/bad.xml')).toBeUndefined();
    expect(pkg.warnings).toEqual(['The part xl/bad.xml is not well-formed XML and was skipped.']);
  });
  it('warns when an entry cannot be inflated after the open check', async () => {
    const pkg = await open();
    // the safe zip inflated every entry once at open, so this is a guard for a failure after that
    const file = (pkg as unknown as { zip: { file(n: string): { async: () => Promise<never> } } }).zip.file('xl/text.txt');
    file.async = () => Promise.reject(new Error('boom'));
    expect(await pkg.bytes('xl/text.txt')).toBeUndefined();
    expect(pkg.warnings).toEqual(['The part xl/text.txt could not be read.']);
  });
  it('reads relationships of the package, of a part, and caches them; none for a part without a rels file', async () => {
    const pkg = await open();
    expect((await pkg.rels('')).map((r) => r.target)).toEqual(['xl/workbook.xml']);
    expect((await pkg.rels('/')).map((r) => r.target)).toEqual(['xl/workbook.xml']);
    const first = await pkg.rels('xl/book.xml');
    expect(first.map((r) => r.target)).toEqual(['xl/Worksheets/Sheet1.xml']);
    expect(await pkg.rels('xl/book.xml')).toBe(first);
    expect(await pkg.rels('/xl/book.xml')).toBe(first); // the leading slash is the same part: one cache entry
    expect(await pkg.rels('xl/text.txt')).toEqual([]);
  });
  it('freezes the cached relationship list and its entries (shared by every caller)', async () => {
    const pkg = await open();
    const list = await pkg.rels('xl/book.xml');
    expect(Object.isFrozen(list)).toBe(true);
    expect(list.every((r) => Object.isFrozen(r))).toBe(true);
    expect(() => (list as unknown as unknown[]).push({})).toThrow(TypeError);
    expect(Object.isFrozen(await pkg.rels('xl/text.txt'))).toBe(true);
  });
  it.each(['constructor', '__proto__', 'toString', 'hasOwnProperty'])('inherited object key %s is not a part, a content type or a relationship', async (key) => {
    const pkg = await open();
    expect(pkg.resolve(key)).toBeUndefined();
    expect(pkg.has(`/${key}`)).toBe(false);
    expect(pkg.contentType(key)).toBeUndefined();
    expect(pkg.contentType(`x.${key}`)).toBeUndefined();
    expect(await pkg.bytes(key)).toBeUndefined();
    expect(await pkg.rels(key)).toEqual([]);
    expect(pkg.partNames).not.toContain(key);
  });
  it('keeps the first of two entries whose names differ only by case', async () => {
    const pkg = await XlsxPackage.open(await zipOf({ 'xl/A.xml': '<first/>', 'xl/a.xml': '<second/>' }));
    expect((await pkg.xml('XL/A.XML'))?.name).toBe('first');
  });
});

describe('decodePart', () => {
  it('decodes UTF-8 with or without a byte order mark', () => {
    expect(decodePart(new TextEncoder().encode('héllo'))).toBe('héllo');
    expect(decodePart(Uint8Array.from([0xef, 0xbb, 0xbf, 0x61]))).toBe('a');
    expect(decodePart(new Uint8Array())).toBe('');
  });
  it('decodes UTF-16 in either byte order when it has a mark', () => {
    expect(decodePart(Uint8Array.from([0xff, 0xfe, 0x61, 0x00, 0xe9, 0x00]))).toBe('aé');
    expect(decodePart(Uint8Array.from([0xfe, 0xff, 0x00, 0x61, 0x00, 0xe9]))).toBe('aé');
  });
  it('reads a UTF-16 part as XML through the package', async () => {
    const xml = '<?xml version="1.0" encoding="UTF-16"?><a><b/></a>';
    const bytes = new Uint8Array(2 + xml.length * 2);
    bytes.set([0xff, 0xfe]);
    for (let i = 0; i < xml.length; i++) {
      bytes[2 + i * 2] = xml.charCodeAt(i);
    }
    const pkg = await XlsxPackage.open(await zipOf({ 'u.xml': bytes }));
    expect((await pkg.xml('u.xml'))?.name).toBe('a');
  });
});

describe('XlsxPackage: what the kept content reads', () => {
  const OD = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  it('knows the size a part is declared with, and 0 for a part that is not there', async () => {
    const pkg = await XlsxPackage.open(await zipOf({ 'a.xml': '<a>1234</a>' }));
    expect(pkg.declaredSize('a.xml')).toBe(11);
    expect(pkg.declaredSize('/A.XML')).toBe(11);
    expect(pkg.declaredSize('nope.xml')).toBe(0);
  });

  it('reads every relationship of a part, of any kind, once (the list is shared and frozen), and the package\'s own', async () => {
    const pkg = await XlsxPackage.open(await zipOf({ '_rels/.rels': relsXml([['r1', 'officeDocument', 'xl/workbook.xml']]), 'xl/d.xml': '<d/>', 'xl/_rels/d.xml.rels': relsXml([['a', 'image', '../media/a.png'], ['b', 'hyperlink', 'https://x', 'External']]) }));
    const rels = await pkg.relsAll('xl/d.xml');
    expect(rels.map((r) => [r.id, r.kind, r.external])).toEqual([['a', 'image', false], ['b', 'hyperlink', true]]);
    expect(await pkg.relsAll('/xl/d.xml')).toBe(rels);
    expect(Object.isFrozen(rels[0])).toBe(true);
    expect((await pkg.relsAll('')).map((r) => r.id)).toEqual(['r1']);
    expect(await pkg.relsAll('xl/none.xml')).toEqual([]);
  });

  it('says when a relationships part is damaged, or is over a limit its own pass did not count, and counts the limit once', async () => {
    const damaged = await XlsxPackage.open(await zipOf({ 'xl/d.xml': '<d/>', 'xl/_rels/d.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="a" Type="${OD}/image" Target="x.png"/><Relationship` }));
    expect((await damaged.relsAll('xl/d.xml')).map((r) => r.id)).toEqual(['a']);
    expect(damaged.warnings).toEqual(['The part xl/_rels/d.xml.rels is not well-formed XML; it was read as far as the damage.']);
    const many = relsXml(Array.from({ length: 5 }, (_, i) => [`r${i}`, 'image', `p${i}.png`] as [string, string, string]));
    // (the reader's own pass over this part has not run: the limit is counted by this one)
    const over = await XlsxPackage.open(await zipOf({ 'xl/d.xml': '<d/>', 'xl/_rels/d.xml.rels': many }), { limits: { maxPartElements: 3 } });
    expect(await over.relsAll('xl/d.xml')).toHaveLength(3);
    expect(over.loss.items()).toEqual([expect.objectContaining({ label: 'part(s) and element(s) kept as written that are over a limit', where: ['xl/_rels/d.xml.rels'] })]);
    expect(over.warnings).toHaveLength(1);
    // the reader's own pass counted it: this one does not count it again
    const counted = await XlsxPackage.open(await zipOf({ 'xl/d.xml': '<d/>', 'xl/_rels/d.xml.rels': many }), { limits: { maxPartElements: 3 } });
    await counted.rels('xl/d.xml');
    const before = counted.warnings.length;
    expect(await counted.relsAll('xl/d.xml')).toHaveLength(3);
    expect(counted.warnings).toHaveLength(before);
    expect(counted.loss.items().map((i) => i.label)).toEqual(['part(s) over the element limit']);
  });
});
