import { XML_LIMITS } from '../../common/safe-xml';
import { XlsxPackage } from '../read/package';
import { MAX_ATTRIBUTES } from '../read/sax';
import { relsXml, zipOf } from '../read/test-support';
import { ENCODINGS, PAYLOADS } from './test-support';
import { closeOver, isWellFormed, isWellFormedText, MAX_DEPTH, MAX_ROOT_PARTS, unsafeBytes, unsafeMarkup, type ClosureBudget } from './closure';

const CT = (extra = ''): string =>
  `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="bin" ContentType="application/octet-stream"/>${extra}</Types>`;

const open = async (files: Record<string, string | Uint8Array>, types = CT()): Promise<XlsxPackage> => XlsxPackage.open(await zipOf({ '[Content_Types].xml': types, ...files }));

const budget = (over: Partial<ClosureBudget> = {}): ClosureBudget => ({ kept: new Set(), structural: new Set(), bytes: 1_000_000, parts: 1000, partBytes: 1_000_000, ...over });

const text = (bytes: Uint8Array): string => new TextDecoder().decode(bytes);

describe('closeOver', () => {
  it('collects a part, its relationships\' targets and theirs, with the ids as written, each part once', async () => {
    const pkg = await open({
      'xl/drawings/drawing1.xml': '<d/>',
      'xl/drawings/_rels/drawing1.xml.rels': relsXml([['rId1', 'chart', '../charts/chart1.xml'], ['rId2', 'image', '/xl/media/image1.png'], ['rId3', 'hyperlink', 'https://example.com/', 'External']]),
      'xl/charts/chart1.xml': '<c/>',
      'xl/charts/_rels/chart1.xml.rels': relsXml([['rId1', 'package', '../embeddings/book.bin'], ['rId2', 'image', '../media/image1.png']]),
      'xl/media/image1.png': new Uint8Array([1, 2, 3]),
      'xl/embeddings/book.bin': new Uint8Array([9]),
    });
    const closure = await closeOver(pkg, ['xl/drawings/drawing1.xml'], budget(), new Set());
    if (!closure.ok) throw new Error('not ok');
    expect(closure.parts.map((p) => p.name).sort()).toEqual(['xl/charts/chart1.xml', 'xl/drawings/drawing1.xml', 'xl/embeddings/book.bin', 'xl/media/image1.png']);
    const drawing = closure.parts.find((p) => p.name === 'xl/drawings/drawing1.xml');
    expect(text(drawing!.bytes)).toBe('<d/>');
    expect(drawing!.contentType).toBe('application/xml');
    expect(drawing!.rels).toEqual([
      { id: 'rId1', type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart', target: 'xl/charts/chart1.xml' },
      { id: 'rId2', type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image', target: 'xl/media/image1.png' },
      { id: 'rId3', type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink', target: 'https://example.com/', external: true },
    ]);
  });

  it('follows a cycle once and does not walk into what is already kept', async () => {
    const pkg = await open({
      'a.xml': '<a/>',
      '_rels/a.xml.rels': relsXml([['r', 'x', 'b.xml']]),
      'b.xml': '<b/>',
      '_rels/b.xml.rels': relsXml([['r', 'x', 'a.xml'], ['s', 'x', 'k.xml']]),
      'k.xml': '<k/>',
      '_rels/k.xml.rels': relsXml([['r', 'x', 'never-read-missing.xml']]),
    });
    const closure = await closeOver(pkg, ['a.xml'], budget({ kept: new Set(['k.xml']) }), new Set());
    if (!closure.ok) throw new Error('not ok');
    expect(closure.parts.map((p) => p.name).sort()).toEqual(['a.xml', 'b.xml']);
    expect(closure.parts.find((p) => p.name === 'b.xml')!.rels.map((r) => r.target)).toEqual(['a.xml', 'k.xml']);
  });

  it('spells a name as the package does, whatever case the relationship used', async () => {
    const pkg = await open({ 'xl/Drawings/Drawing1.xml': '<d/>' });
    const closure = await closeOver(pkg, ['XL/drawings/drawing1.XML'], budget(), new Set());
    expect(closure.ok && closure.parts[0].name).toBe('xl/Drawings/Drawing1.xml');
  });

  describe('fails whole, with the reason', () => {
    const drop = async (files: Record<string, string | Uint8Array>, roots: string[], over: Partial<ClosureBudget> = {}) => {
      const closure = await closeOver(await open(files), roots, budget(over), new Set());
      if (closure.ok) throw new Error('ok');
      return closure;
    };

    it('a part that is not there, and a name that is not a safe part name', async () => {
      expect(await drop({}, ['xl/missing.xml'])).toMatchObject({ kind: 'drop', reason: 'invalid', detail: expect.stringContaining('not a part of the package') });
      expect(await drop({ 'x.xml': '<x/>' }, ['../x.xml'])).toMatchObject({ kind: 'drop', reason: 'invalid' });
      expect(await drop({ 'x.xml': '<x/>' }, ['/x.xml'])).toMatchObject({ kind: 'drop', reason: 'invalid' });
      expect(await drop({ 'x.xml': '<x/>' }, ['a\\x.xml'])).toMatchObject({ kind: 'drop', reason: 'invalid' });
    });

    it('a relationship to a part that is not there, to a name outside the package, and to the workbook\'s own parts', async () => {
      const files = { 'a.xml': '<a/>', '_rels/a.xml.rels': relsXml([['r', 'x', 'gone.xml']]) };
      expect(await drop(files, ['a.xml'])).toMatchObject({ reason: 'invalid', detail: expect.stringContaining('gone.xml') });
      const up = { 'a.xml': '<a/>', '_rels/a.xml.rels': relsXml([['r', 'x', 'x\\..\\y.xml']]) };
      expect(await drop(up, ['a.xml'])).toMatchObject({ reason: 'invalid' });
      // (a percent-encoded NUL is a character no part name has)
      const nul = { 'a.xml': '<a/>', '_rels/a.xml.rels': relsXml([['r', 'x', 'b%00.xml']]) };
      expect(await drop(nul, ['a.xml'])).toMatchObject({ reason: 'invalid', detail: expect.stringContaining('not a part of the package') });
      const own = { 'a.xml': '<a/>', '_rels/a.xml.rels': relsXml([['r', 'x', 'xl/styles.xml']]), 'xl/styles.xml': '<s/>' };
      expect(await drop(own, ['a.xml'], { structural: new Set(['xl/styles.xml']) })).toMatchObject({ reason: 'invalid', detail: expect.stringContaining("workbook's own") });
      expect(await drop(own, ['xl/styles.xml'], { structural: new Set(['xl/styles.xml']) })).toMatchObject({ reason: 'invalid' });
    });

    it('an external address with an unsafe scheme, a control character or over 4,096 characters', async () => {
      for (const target of ['javascript:alert(1)', 'file:///C:/x.xlsx', 'FILE:///etc/passwd', 'ftp://h/x', ' \u00a0ftp://h/x', '\u0001file:///x', 'java\tscript:x', `http://x/${'a'.repeat(5000)}`]) {
        const files = { 'a.xml': '<a/>', '_rels/a.xml.rels': relsXml([['r', 'hyperlink', target, 'External']]) };
        expect(await drop(files, ['a.xml'])).toMatchObject({ kind: 'drop', reason: 'invalid', detail: expect.stringContaining('address that is not kept') });
      }
    });

    it('nesting past the depth the importers bound, and more attributes on an element than they bound, are damage like any other', async () => {
      const deep = `${'<a>'.repeat(XML_LIMITS.maxDepth + 1)}${'</a>'.repeat(XML_LIMITS.maxDepth + 1)}`;
      expect(await drop({ 'a.xml': deep }, ['a.xml'])).toMatchObject({ reason: 'invalid', detail: expect.stringContaining('not well-formed') });
      const attrs = (n: number): string => `<d ${Array.from({ length: n }, (_, i) => `a${i}="1"`).join(' ')}/>`;
      expect(await drop({ 'a.xml': attrs(MAX_ATTRIBUTES + 1) }, ['a.xml'])).toMatchObject({ reason: 'invalid', detail: expect.stringContaining('not well-formed') });
      const fine = { 'a.xml': `${'<a>'.repeat(XML_LIMITS.maxDepth)}${'</a>'.repeat(XML_LIMITS.maxDepth)}`, 'b.xml': attrs(MAX_ATTRIBUTES) };
      expect((await closeOver(await open(fine), ['a.xml', 'b.xml'], budget(), new Set())).ok).toBe(true);
    });

    it('executable content and what depends on a data connection, by relationship type, part name or content type', async () => {
      const kinds: Array<[string, string, string]> = [
        ['vbaProject', 'xl/vbaProject.bin', 'macro project'],
        ['control', 'xl/activeX/activeX1.xml', 'ActiveX control'],
        ['connections', 'xl/connections.xml', 'data connection'],
      ];
      for (const [kind, target, what] of kinds) {
        const files = { 'a.xml': '<a/>', '_rels/a.xml.rels': relsXml([['r', kind, `/${target}`]]), [target]: '<x/>' };
        expect(await drop(files, ['a.xml'])).toMatchObject({ kind: 'drop', reason: 'never-kept', detail: expect.stringContaining(what) });
      }
      // named as a root, or by a type of its own
      expect(await drop({ 'xl/vbaProject.bin': 'x' }, ['xl/vbaProject.bin'])).toMatchObject({ reason: 'never-kept' });
      // or by the content type it is registered under
      const typed = await open({ 'x.dat': 'x' }, CT('<Override PartName="/x.dat" ContentType="application/vnd.ms-office.vbaProject"/>'));
      expect(await closeOver(typed, ['x.dat'], budget(), new Set())).toMatchObject({ ok: false, reason: 'never-kept' });
    });

    it('a part with a DOCTYPE, an entity declaration (internal or external) or a processing instruction: it would be written back as it came', async () => {
      const bomb = '<?xml version="1.0"?><!DOCTYPE d [<!ENTITY a "x"><!ENTITY b "&a;&a;">]><d>&b;</d>';
      expect(await drop({ 'a.xml': bomb }, ['a.xml'])).toMatchObject({ reason: 'invalid', detail: expect.stringContaining('document type declaration') });
      expect(await drop({ 'a.xml': '<!DOCTYPE d SYSTEM "file:///etc/passwd"><d/>' }, ['a.xml'])).toMatchObject({ reason: 'invalid', detail: expect.stringContaining('document type declaration') });
      expect(await drop({ 'a.xml': '<!ENTITY x SYSTEM "file:///etc/passwd"><d/>' }, ['a.xml'])).toMatchObject({ reason: 'invalid', detail: expect.stringContaining('entity declaration') });
      expect(await drop({ 'a.xml': '<?xml version="1.0"?><?xml-stylesheet href="x"?><d/>' }, ['a.xml'])).toMatchObject({ reason: 'invalid', detail: expect.stringContaining('processing instruction') });
      expect(await drop({ 'a.xml': '<!DOCTYPE d PUBLIC "-//X//EN" "http://x/d.dtd"><d/>' }, ['a.xml'])).toMatchObject({ reason: 'invalid', detail: expect.stringContaining('document type declaration') });
      expect(await drop({ 'a.xml': '<!ENTITY % p "x"><d/>' }, ['a.xml'])).toMatchObject({ reason: 'invalid', detail: expect.stringContaining('entity declaration') });
      expect(await drop({ 'a.xml': '<d/><?php x?>' }, ['a.xml'])).toMatchObject({ reason: 'invalid', detail: expect.stringContaining('processing instruction') });
      // (by its content, not its type: VML is not XML, and a part of any extension may be markup)
      const vml = `<xml xmlns:v="urn:schemas-microsoft-com:vml"></xml>`;
      expect(await drop({ 'xl/drawings/legacy.vml': `<!DOCTYPE xml [<!ENTITY a "x"><!ENTITY b "&a;&a;">]>${vml}` }, ['xl/drawings/legacy.vml'])).toMatchObject({ reason: 'invalid', detail: expect.stringContaining('document type declaration') });
      expect(await drop({ 'xl/drawings/legacy.vml': `${vml}<!ENTITY a "x">` }, ['xl/drawings/legacy.vml'])).toMatchObject({ reason: 'invalid', detail: expect.stringContaining('entity declaration') });
      expect(await drop({ 'xl/drawings/legacy.vml': `<?xml version="1.0"?><?pi x?>${vml}` }, ['xl/drawings/legacy.vml'])).toMatchObject({ reason: 'invalid', detail: expect.stringContaining('processing instruction') });
      expect(await drop({ 'xl/a.dat': `<!doctype xml [<!entity a "x">]>${vml}` }, ['xl/a.dat'])).toMatchObject({ reason: 'invalid', detail: expect.stringContaining('document type declaration') });
      const utf16 = (t: string, bom: number[]): Uint8Array => new Uint8Array([...bom, ...[...t].flatMap((c) => [c.charCodeAt(0) & 255, c.charCodeAt(0) >> 8])]);
      expect(await drop({ 'xl/b.bin': utf16(`<!DOCTYPE x>${vml}`, [0xff, 0xfe]) }, ['xl/b.bin'])).toMatchObject({ reason: 'invalid', detail: expect.stringContaining('document type declaration') });
      expect(await drop({ 'xl/b.bin': utf16(`<!DOCTYPE x>${vml}`, []) }, ['xl/b.bin'])).toMatchObject({ reason: 'invalid', detail: expect.stringContaining('document type declaration') });
      // (a binary part that has the words inside is not markup)
      const image = new Uint8Array([0x89, 0x50, 0x4e, 0x47, ...new TextEncoder().encode('<!DOCTYPE <!ENTITY <?')]);
      const kept = await closeOver(await open({ 'xl/media/i.png': image }), ['xl/media/i.png'], budget(), new Set());
      expect(kept.ok).toBe(true);
      // (one reached through a relationship of a part that is fine itself is refused the same way)
      const via = { 'a.xml': '<a/>', '_rels/a.xml.rels': relsXml([['r', 'x', 'b.xml']]), 'b.xml': bomb };
      expect(await drop(via, ['a.xml'])).toMatchObject({ reason: 'invalid', detail: expect.stringContaining('b.xml') });
    });

    it('a part that is not well-formed XML (a binary part is not looked at)', async () => {
      expect(await drop({ 'a.xml': '<a><b></a>' }, ['a.xml'])).toMatchObject({ reason: 'invalid', detail: expect.stringContaining('not well-formed XML') });
      expect(await drop({ 'a.xml': '' }, ['a.xml'])).toMatchObject({ reason: 'invalid' });
      const ok = await closeOver(await open({ 'a.bin': new Uint8Array([60, 60, 0, 1]) }), ['a.bin'], budget(), new Set());
      expect(ok.ok).toBe(true);
    });

    it('a part over the size of one part, and more bytes in all than may be kept (judged by the declared sizes)', async () => {
      const files = { 'a.xml': '<a>' + 'x'.repeat(100) + '</a>', '_rels/a.xml.rels': relsXml([['r', 'x', 'b.bin']]), 'b.bin': new Uint8Array(100) };
      expect(await drop(files, ['a.xml'], { partBytes: 50 })).toMatchObject({ kind: 'limit', what: 'part' });
      expect(await drop(files, ['a.xml'], { bytes: 150 })).toMatchObject({ kind: 'limit', what: 'parts', detail: 'more bytes than the package may keep' });
      expect((await closeOver(await open(files), ['a.xml'], budget({ bytes: 300 }), new Set())).ok).toBe(true);
    });

    it('more parts than one element may gather, or than the package may keep, and relationships followed too deep', async () => {
      const wide: Record<string, string> = { 'a.xml': '<a/>', '_rels/a.xml.rels': relsXml(Array.from({ length: MAX_ROOT_PARTS + 1 }, (_, i) => [`r${i}`, 'x', `p${i}.bin`] as [string, string, string])) };
      for (let i = 0; i <= MAX_ROOT_PARTS; i++) wide[`p${i}.bin`] = 'x';
      expect(await drop(wide, ['a.xml'])).toMatchObject({ kind: 'limit', what: 'parts', detail: expect.stringContaining(`${MAX_ROOT_PARTS} parts`) });
      expect(await drop({ 'a.xml': '<a/>', '_rels/a.xml.rels': relsXml([['r', 'x', 'b.xml']]), 'b.xml': '<b/>' }, ['a.xml'], { parts: 1 })).toMatchObject({ kind: 'limit', detail: 'more parts than the package may keep' });
      const deep: Record<string, string> = {};
      for (let i = 0; i <= MAX_DEPTH + 1; i++) {
        deep[`p${i}.xml`] = '<p/>';
        deep[`_rels/p${i}.xml.rels`] = relsXml([['r', 'x', `p${i + 1}.xml`]]);
      }
      deep[`p${MAX_DEPTH + 2}.xml`] = '<p/>';
      expect(await drop(deep, ['p0.xml'])).toMatchObject({ kind: 'limit', what: 'relationship chain' });
      // a chain that ends where depth allows is fine
      const exact: Record<string, string> = {};
      for (let i = 0; i <= MAX_DEPTH; i++) exact[`p${i}.xml`] = '<p/>';
      for (let i = 0; i < MAX_DEPTH; i++) exact[`_rels/p${i}.xml.rels`] = relsXml([['r', 'x', `p${i + 1}.xml`]]);
      expect((await closeOver(await open(exact), ['p0.xml'], budget(), new Set())).ok).toBe(true);
    });

    it('a part that cannot be read from the archive', async () => {
      const pkg = await open({ 'a.xml': '<a/>' });
      jest.spyOn(pkg, 'bytes').mockResolvedValue(undefined);
      const closure = await closeOver(pkg, ['a.xml'], budget(), new Set());
      expect(closure).toMatchObject({ ok: false, kind: 'drop', reason: 'invalid', detail: expect.stringContaining('could not be read') });
    });
  });

  it('a content type that is not there is octet-stream', async () => {
    const pkg = await open({ 'x/y.dat': new Uint8Array([1]) });
    const closure = await closeOver(pkg, ['x/y.dat'], budget(), new Set());
    expect(closure.ok && closure.parts[0].contentType).toBe('application/octet-stream');
  });
});

describe('isWellFormed', () => {
  it('is true for balanced markup with a root and false for damage or no element', () => {
    expect(isWellFormedText('<a><b/></a>')).toBe(true);
    expect(isWellFormedText('<a>')).toBe(false);
    expect(isWellFormedText('text')).toBe(false);
    expect(isWellFormedText('')).toBe(false);
    expect(isWellFormed(new TextEncoder().encode('<a/>'))).toBe(true);
    expect(isWellFormed(new Uint8Array([0xef, 0xbb, 0xbf, 60, 97, 47, 62]))).toBe(true);
  });
});

describe('unsafeBytes: decode, then search; binary only by a signature', () => {
  const enc = (t: string): Uint8Array => new TextEncoder().encode(t);
  const bomb = '<!DOCTYPE xml [<!ENTITY a "x"><!ENTITY b "&a;&a;">]><xml/>';

  it.each(ENCODINGS)('refuses each form of the payload in %s', (_name, encode) => {
    for (const [what, text, why] of PAYLOADS) expect([what, unsafeBytes(encode(text), 'application/vnd.openxmlformats-officedocument.vmlDrawing')]).toEqual([what, expect.stringMatching(why)]);
  });

  it.each(ENCODINGS)('lets a part with only the XML declaration be, in %s', (_name, encode) => {
    expect(unsafeBytes(encode('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><x><y/></x>'), 'application/vnd.openxmlformats-officedocument.vmlDrawing')).toBeUndefined();
  });

  it('names what is unsafe wherever it is in a markup part, in any case', () => {
    for (const [what, text, why] of [
      ['at the start', bomb, /DOCTYPE/],
      ['after white space', `\n\t ${bomb}`, /DOCTYPE/],
      ['after a comment', `<!-- c -->${bomb}`, /DOCTYPE/],
      ['after the XML declaration', `<?xml version="1.0"?>${bomb}`, /DOCTYPE/],
      ['in mixed case', '<!DocType xml><xml/>', /DOCTYPE/],
      ['lower case', '<!doctype xml [<!entity a "x">]><xml/>', /DOCTYPE/],
      ['an entity alone', '<xml/><!Entity a "x">', /ENTITY/],
    ] as const) expect([what, unsafeBytes(enc(text))]).toEqual([what, expect.stringMatching(why)]);
    expect(unsafeBytes(enc('<xml/>'))).toBeUndefined();
  });

  it('takes a part for binary only by a signature: images, OLE, an embedded package, a PDF, gzip, EMF and WMF are kept as they are', () => {
    const emf = new Uint8Array(48);
    emf.set([1, 0, 0, 0], 0);
    emf.set([0x20, 0x45, 0x4d, 0x46], 40);
    emf.set(enc('<!DOCTYPE <!ENTITY <?'), 0);
    emf.set([1, 0, 0, 0], 0);
    for (const head of [[0x89, 0x50, 0x4e, 0x47], [0xff, 0xd8, 0xff], [0x47, 0x49, 0x46, 0x38], [0x42, 0x4d], [0x49, 0x49, 0x2a, 0], [0x4d, 0x4d, 0, 0x2a], [0xd7, 0xcd, 0xc6, 0x9a], [1, 0, 9, 0], [2, 0, 9, 0], [0x50, 0x4b, 3, 4], [0xd0, 0xcf, 0x11, 0xe0], [0x25, 0x50, 0x44, 0x46], [0x1f, 0x8b, 8]]) {
      expect([head, unsafeBytes(new Uint8Array([...head, ...enc('<!DOCTYPE <!ENTITY <?')]))]).toEqual([head, undefined]);
    }
    expect(unsafeBytes(emf)).toBeUndefined();
    expect(unsafeBytes(new Uint8Array([0, 1, 2, ...enc('<!DOCTYPE')]))).toMatch(/DOCTYPE/);
    expect(unsafeBytes(new Uint8Array([]))).toBeUndefined();
  });

  it('searches a part of a markup type that begins with a binary signature, and keeps one of any other type', () => {
    const vml = 'application/vnd.openxmlformats-officedocument.vmlDrawing';
    const doctype = enc('<!DOCTYPE a [<!ENTITY x "y">]>');
    const heads: Array<[string, number[]]> = [['PK', [0x50, 0x4b]], ['BM', [0x42, 0x4d]], ['PNG', [0x89, 0x50, 0x4e, 0x47]], ['TIFF', [0x49, 0x49, 0x2a, 0]], ['gzip', [0x1f, 0x8b, 8]]];
    for (const [name, head] of heads) {
      for (const type of [vml, 'application/xml', 'application/x-foo+xml']) {
        expect([name, type, unsafeBytes(new Uint8Array([...head, ...doctype]), type)]).toEqual([name, type, expect.stringMatching(/DOCTYPE/)]);
        expect([name, type, unsafeBytes(new Uint8Array([...head, ...enc('<x/><!ENTITY a "b">')]), type)]).toEqual([name, type, expect.stringMatching(/ENTITY/)]);
        expect([name, type, unsafeBytes(new Uint8Array([...head, ...enc('<x/><?pi x?>')]), type)]).toEqual([name, type, expect.stringMatching(/processing instruction/)]);
      }
      expect([name, unsafeBytes(new Uint8Array([...head, ...doctype]), 'image/png')]).toEqual([name, undefined]);
      expect([name, unsafeBytes(new Uint8Array([...head, ...doctype]), 'application/octet-stream')]).toEqual([name, undefined]);
      // (a signed part of a markup type with no payload is searched and kept: nothing in it to refuse)
      expect([name, unsafeBytes(new Uint8Array([...head, 0, 1, 2, 3]), vml)]).toEqual([name, undefined]);
    }
  });

  it('refuses markup that declares an encoding no search decodes, and keeps one that declares an encoding it searched', () => {
    const decl = (e: string): Uint8Array => enc(`<?xml version="1.0" encoding="${e}"?><x/>`);
    const vml = 'application/vnd.openxmlformats-officedocument.vmlDrawing';
    for (const e of ['UTF-7', 'utf-7', 'ISO-2022-JP', 'SCSU', 'BOCU-1', 'Shift_JIS', 'x-unknown', 'UTF-8x', '']) {
      expect([e, unsafeBytes(decl(e), vml)]).toEqual([e, expect.stringMatching(/cannot be checked/)]);
      expect([e, unsafeBytes(enc(`<?xml version='1.0' encoding='${e}'?><x/>`), 'application/xml')]).toEqual([e, expect.stringMatching(/cannot be checked/)]);
    }
    for (const e of ['UTF-8', 'utf8', 'UTF-16', 'UTF-16LE', 'UTF-16BE', 'UTF-32', 'UTF-32LE', 'UCS-2', 'US-ASCII', 'ISO-8859-1', 'ISO-8859-15', 'windows-1252', 'cp1251', 'IBM037', 'cp500', 'EBCDIC-CP-US']) {
      expect([e, unsafeBytes(decl(e), vml)]).toEqual([e, undefined]);
    }
    // (every encoding of the declaration is looked at: a value that holds `>` or `encoding=` is a value, and a later one counts; the first searched one does not excuse the rest)
    for (const d of [`<?xml version="1.0" a=">" encoding="UTF-7"?><x/>`, `<?xml version="1.0" foo="encoding='UTF-8'" encoding="UTF-7"?><x/>`, `<?xml encoding="UTF-8" encoding="UTF-7"?><x/>`, `<?xml version='1.0' a='>' ENCODING = 'SCSU' ?><x/>`,
      // (the declaration must be the one the XML grammar has: a value that is not quoted, a quote never closed, names out of order or in another case, an attribute it has not)
      `<?xml version="1.0" encoding=UTF-7?><x/>`, `<?xml version="1.0 encoding="UTF-7"?><x/>`, `<?xml version="1.0" encoding="UTF-7?><x/>`, `<?xml version="1.0" encoding='UTF-7"?><x/>`, `<?xml version=1.0 encoding="UTF-8"?><x/>`,
      `<?xml encoding="UTF-8" version="1.0"?><x/>`, `<?xml version="1.0" standalone="yes" encoding="UTF-8"?><x/>`, `<?xml version="1.0" ENCODING="UTF-8"?><x/>`, `<?xml version="1.0"encoding="UTF-8"?><x/>`,
      `<?xml version="1.0" encoding="UTF-8" standalone=yes?><x/>`, `<?xml version="1.0" encoding="UTF-8" standalone="maybe"?><x/>`, `<?xml version="2.0" encoding="UTF-8"?><x/>`, `<?xml version="1.0" encoding="UTF-8" foo="x"?><x/>`, `<?xml version="1.0" encoding="UTF-8"><x/>`, '<?xml?><x/>', '<?xml ?><x/>',
      `<?xml version="1.0" encoding="UTF&#45;8"?><x/>`, `<?xml version="1.0" encoding=""?><x/>`, `<?xml version="1.0" encoding="8bit"?><x/>`]) {
      expect([d, unsafeBytes(enc(d), vml)]).toEqual([d, expect.stringMatching(/cannot be checked/)]);
    }
    for (const d of [`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><x/>`, `<?xml version='1.0' encoding='UTF-8' standalone='no'?><x/>`, `<?xml version = "1.0"\n encoding\t=\r\n'windows-1252' ?><x/>`, `<?xml version="1.1" encoding="ISO-8859-2"?><x/>`, `<?xml version="1.0" standalone="yes" ?><x/>`, `<?xml version="1.0"?><x/>`, `<?xml version="1.0" encoding="UTF-8"?><x a="encoding='UTF-7'"/>`]) {
      expect([d, unsafeBytes(enc(d), vml)]).toEqual([d, undefined]);
    }
    // (another case of the name is no XML declaration: the processing instruction check refuses it first)
    expect(unsafeBytes(enc('<?XML version="1.0" encoding="UTF-8"?><x/>'), vml)).toMatch(/processing instruction/);
    expect(unsafeBytes(enc('<?xml version="1.0" encoding=UTF-7?><x/>'), vml)).toMatch(/not the one the XML grammar has/);
    expect(unsafeBytes(enc('<?xml version="1.0"?><x/>'), vml)).toBeUndefined();
    expect(unsafeBytes(enc('<x encoding="UTF-7"/>'), vml)).toBeUndefined();
    // (the name is shortened in the reason)
    expect(unsafeBytes(decl('x'.repeat(500)), vml)?.length).toBeLessThan(200);
  });

  it('searches the EBCDIC view when an ASCII XML declaration names an EBCDIC encoding, whatever the first bytes', () => {
    const vml = 'application/vnd.openxmlformats-officedocument.vmlDrawing';
    const ebcdic = ENCODINGS.find(([name]) => name === 'EBCDIC cp037')![1];
    const join = (a: Uint8Array, b: Uint8Array): Uint8Array => new Uint8Array([...a, ...b]);
    for (const e of ['cp037', 'IBM037', 'cp500', 'EBCDIC-CP-US', 'ibm-500']) {
      const head = enc(`<?xml version="1.0" encoding="${e}"?>`);
      for (const [what, text, why] of PAYLOADS.slice(0, 3)) {
        const body = text.replace('<?xml version="1.0"?>', '');
        expect([e, what, unsafeBytes(join(head, ebcdic(body)), vml)]).toEqual([e, what, expect.stringMatching(why)]);
        // (also behind a declaration the first bytes of a markup part: a part of any other type is searched the same)
        expect([e, what, unsafeBytes(join(head, ebcdic(body)), 'application/xml')]).toEqual([e, what, expect.stringMatching(why)]);
      }
      // (ASCII bytes after the declaration stay kept: the EBCDIC view of them holds nothing)
      expect(unsafeBytes(join(head, enc('<x a="b">text</x>')), vml)).toBeUndefined();
    }
    // (an unquoted encoding is no declaration of EBCDIC and no view of it is built: the part is refused for its declaration, so the payload is not kept)
    expect(unsafeBytes(join(enc('<?xml version="1.0" encoding=cp037?>'), ebcdic('<!DOCTYPE x><x/>')), vml)).toMatch(/not the one the XML grammar has/);
    // (no EBCDIC name declared, no EBCDIC view: the same bytes are not searched as EBCDIC)
    const hidden = join(enc('<?xml version="1.0" encoding="UTF-8"?>'), ebcdic('<!DOCTYPE x><x/>'));
    expect(unsafeBytes(hidden, vml)).toBeUndefined();
  });

  it('refuses a part of a markup type that has zero bytes and is markup in no encoding (it cannot be checked), and keeps printer settings the same shape', () => {
    const odd = new Uint8Array([0x41, 0, 0, 0, 0x99, 0, 0xfe, 0xfe, 0, 0]);
    expect(unsafeBytes(odd, 'application/vnd.openxmlformats-officedocument.vmlDrawing')).toMatch(/cannot be checked/);
    expect(unsafeBytes(odd, 'application/xml')).toMatch(/cannot be checked/);
    expect(unsafeBytes(odd, 'application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings')).toBeUndefined();
    expect(unsafeBytes(odd)).toBeUndefined();
    expect(unsafeBytes(enc('not markup at all'), 'application/xml')).toBeUndefined();
  });

  it('does not take text that has "Lo" for an EBCDIC processing instruction', () => {
    expect(unsafeBytes(enc('Lorem ipsum, a text that is no markup'))).toBeUndefined();
    expect(unsafeBytes(enc('<x>Lorem</x>'))).toBeUndefined();
  });
});

describe('unsafeMarkup', () => {
  it('names a DOCTYPE, an entity declaration and a processing instruction, and lets the XML declaration at the start be', () => {
    expect(unsafeMarkup('<a/>')).toBeUndefined();
    expect(unsafeMarkup('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<a/>')).toBeUndefined();
    expect(unsafeMarkup('\uFEFF<?xml version="1.0"?><a/>')).toBeUndefined();
    expect(unsafeMarkup('<?xml?><a/>')).toBeUndefined();
    expect(unsafeMarkup('<?xml version="1.0"?><a><?pi x?></a>')).toMatch(/processing instruction/);
    expect(unsafeMarkup('<a><?pi x?></a>')).toMatch(/processing instruction/);
    expect(unsafeMarkup('<?xmlfoo?><a/>')).toMatch(/processing instruction/);
    expect(unsafeMarkup('<!DOCTYPE a><a/>')).toMatch(/DOCTYPE/);
    expect(unsafeMarkup('<a/><!ENTITY x "y">')).toMatch(/ENTITY/);
  });
});
