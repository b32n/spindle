import { createHash } from 'node:crypto';
import JSZip from 'jszip';
import type { OpaquePart } from '@b32nio/spindle-shared/opaque';
import type { SpreadsheetSheet, XlsxOpaqueContent, XlsxOpaqueFragment, XlsxOpaquePart, XlsxOpaqueRel } from '@b32nio/spindle-shared/export/xlsx';
import { exportXlsx } from '../writer';
import { validateXlsxPackage } from '../validate-package';
import { breaksXml, ignoredErrorsXml, INVALID_PARTS_ID, OpaqueWriter, plannedNames, relativeTarget, type WriterPlan } from './opaque';
import { PackageBuilder } from './package';
import { ENCODINGS, PAYLOADS } from '../opaque/test-support';

const sha = (b: Uint8Array): string => createHash('sha256').update(b).digest('hex');
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const rel = (id: string, kind: string, target: string, external = false): XlsxOpaqueRel => ({ id, type: `${R}/${kind}`, target, ...(external ? { external: true as const } : {}) });

interface Made {
  graph: XlsxOpaquePart[];
  bytes: OpaquePart[];
}
/** The graph and bytes of parts: `[name, text or bytes, rels, content type]`. */
function parts(...list: Array<[string, string | Uint8Array, XlsxOpaqueRel[]?, string?]>): Made {
  const graph: XlsxOpaquePart[] = [];
  const bytes: OpaquePart[] = [];
  for (const [name, data, rels, contentType = 'application/xml'] of list) {
    const b = typeof data === 'string' ? new TextEncoder().encode(data) : data;
    const hash = sha(b);
    graph.push({ name, hash, contentType, ...(rels ? { rels } : {}) });
    if (!bytes.some((p) => p.hash === hash)) bytes.push({ hash, contentType, bytes: b });
  }
  return { graph, bytes };
}

const content = (graph: XlsxOpaquePart[], fragments: XlsxOpaqueFragment[] = [], rels: XlsxOpaqueRel[] = []): XlsxOpaqueContent => ({ workbook: { parts: graph, fragments, rels } });
const frag = (element: string, xml: string, rels?: XlsxOpaqueRel[]): XlsxOpaqueFragment => ({ element, xml, ...(rels ? { rels } : {}) });
const sheetOf = (opaque?: SpreadsheetSheet['opaque'], cells: SpreadsheetSheet['cells'] = new Map()): SpreadsheetSheet => ({ name: 'Data', cells, ...(opaque ? { opaque } : {}) });

function writer(made: Made, c?: XlsxOpaqueContent, plan?: WriterPlan) {
  const warnings: string[] = [];
  const pkg = new PackageBuilder();
  const w = new OpaqueWriter(pkg, c ?? content(made.graph), made.bytes, (m) => warnings.push(m), plan);
  return { w, pkg, warnings };
}

async function names(pkg: PackageBuilder): Promise<string[]> {
  return Object.keys((await JSZip.loadAsync(await pkg.toBytes())).files).sort();
}

describe('relativeTarget', () => {
  it.each([
    ['xl/worksheets/sheet1.xml', 'xl/drawings/drawing1.xml', '../drawings/drawing1.xml'],
    ['xl/drawings/drawing1.xml', 'xl/charts/chart1.xml', '../charts/chart1.xml'],
    ['xl/workbook.xml', 'xl/externalLinks/e1.xml', 'externalLinks/e1.xml'],
    ['xl/workbook.xml', 'customXml/item1.xml', '../customXml/item1.xml'],
    ['xl/charts/chart1.xml', 'xl/charts/style1.xml', 'style1.xml'],
    ['a/b/c/d.xml', 'a/x.xml', '../../x.xml'],
    ['d.xml', 'a/x.xml', 'a/x.xml'],
  ])('%s to %s is %s', (from, to, expected) => {
    expect(relativeTarget(from, to)).toBe(expected);
  });
});

describe('breaksXml and ignoredErrorsXml', () => {
  it('write the valid breaks by position, with the counts of the file format, and count what is not valid', () => {
    const left = { n: 0 };
    expect(breaksXml('row', [{ id: 9, max: 16383, man: true }, { id: 3, min: 1, max: 5, pt: true }, { id: 3 }, { id: -1 }, { id: 1_048_576 }, { id: 1.5 }, { id: 4, min: 16384 }, null as never], left)).toBe(
      '<rowBreaks count="3" manualBreakCount="1"><brk id="3" min="1" max="5" pt="1"/><brk id="4"/><brk id="9" max="16383" man="1"/></rowBreaks>'
    );
    expect(left.n).toBe(5);
    expect(breaksXml('col', [{ id: 16383, max: 1048575 }, { id: 16384 }], left)).toBe('<colBreaks count="1" manualBreakCount="0"><brk id="16383" max="1048575"/></colBreaks>');
    expect(breaksXml('row', [], left)).toBeUndefined();
    expect(breaksXml('row', undefined, left)).toBeUndefined();
    expect(breaksXml('row', 'x' as never, left)).toBeUndefined();
    expect(breaksXml('row', [{ id: -2 }], left)).toBeUndefined();
  });
  it('write the valid ranges with the checks of the file format, and leave out an entry with none', () => {
    const left = { n: 0 };
    const r = (startRow: number, startCol: number, endRow: number, endCol: number) => ({ startRow, startCol, endRow, endCol });
    expect(ignoredErrorsXml([{ ranges: [r(0, 0, 1, 1), r(5, 5, 5, 5), r(2, 2, 1, 1) as never], flags: ['numberStoredAsText', 'formula', 'formula', 'bogus', 7 as never] }, { ranges: [], flags: [] }, { ranges: 'x' as never, flags: [] }, null as never], left)).toBe(
      '<ignoredErrors><ignoredError sqref="A1:B2 F6" numberStoredAsText="1" formula="1"/></ignoredErrors>'
    );
    expect(left.n).toBe(3);
    expect(ignoredErrorsXml([{ ranges: [r(0, 0, 0, 0)], flags: 'x' as never }], left)).toBe('<ignoredErrors><ignoredError sqref="A1"/></ignoredErrors>');
    expect(ignoredErrorsXml([], left)).toBeUndefined();
    expect(ignoredErrorsXml(undefined, left)).toBeUndefined();
  });
});

describe('the graph of parts', () => {
  it('writes a part under its name, with its content type and its relationships (ids as given, targets relative), whatever order they are listed in', async () => {
    const made = parts(
      ['xl/charts/chart1.xml', '<chart/>', [rel('rId9', 'package', 'xl/embeddings/book.bin')], 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml'],
      ['xl/embeddings/book.bin', new Uint8Array([1, 2]), undefined, 'application/octet-stream'],
      ['xl/drawings/drawing1.xml', '<d/>', [rel('rId1', 'chart', 'xl/charts/chart1.xml'), rel('rId2', 'hyperlink', 'https://example.com', true)], 'application/vnd.openxmlformats-officedocument.drawing+xml']
    );
    const { w, pkg, warnings } = writer(made, content(made.graph, [], [rel('rId5', 'drawing', 'xl/drawings/drawing1.xml')]));
    const wbRels = pkg.rels('xl/workbook.xml');
    w.workbook(wbRels, 'xl/workbook.xml');
    w.finish();
    expect(warnings).toEqual([]);
    expect(wbRels.list).toEqual([{ id: 'rId5', type: `${R}/drawing`, target: 'drawings/drawing1.xml', external: false }]);
    const zip = await JSZip.loadAsync(await pkg.toBytes());
    expect(Object.keys(zip.files).sort()).toEqual(['[Content_Types].xml', 'xl/charts/_rels/chart1.xml.rels', 'xl/charts/chart1.xml', 'xl/drawings/_rels/drawing1.xml.rels', 'xl/drawings/drawing1.xml', 'xl/embeddings/book.bin']);
    expect(await zip.file('xl/drawings/_rels/drawing1.xml.rels')!.async('string')).toContain('<Relationship Id="rId1" Type="' + R + '/chart" Target="../charts/chart1.xml"/><Relationship Id="rId2" Type="' + R + '/hyperlink" Target="https://example.com" TargetMode="External"/>');
    expect(await zip.file('xl/charts/_rels/chart1.xml.rels')!.async('string')).toContain('Target="../embeddings/book.bin"');
    expect(await zip.file('[Content_Types].xml')!.async('string')).toContain('<Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>');
    expect(sha(await zip.file('xl/embeddings/book.bin')!.async('uint8array'))).toBe(made.graph[1].hash);
  });

  it('gives a part another name when it would meet one the writer makes, and makes names plain (two parts that differ only in case are one name: the second is left out)', async () => {
    const made = parts(
      ['xl/worksheets/sheet1.xml', '<a/>'],
      ['xl/styles.xml', '<b/>'],
      ['xl/media/Image.png', new Uint8Array([1]), undefined, 'image/png'],
      ['xl/media/image.PNG', new Uint8Array([2]), undefined, 'image/png'],
      ['xl/media/image-2.PNG', new Uint8Array([3]), undefined, 'image/png'],
      ['xl/media/my image é.png', new Uint8Array([4]), undefined, 'image/png'],
      ['xl/drawings/vmlDrawing1.vml', 'x', undefined, 'application/vnd.openxmlformats-officedocument.vmlDrawing'],
      ['xl/_rels/x.rels', '<r/>'],
      ['noext', 'y', undefined, 'application/octet-stream'],
      ['docProps/core.xml', '<c/>'],
      ['xl/comments3.xml', '<c/>'],
      ['xl/persons/person.xml', '<p/>']
    );
    const all = made.graph.map((p, i) => rel(`r${i}`, 'x', p.name));
    // (a workbook of one sheet, whose first and third sheets have notes (the plan is of a workbook of three sheets))
    const { w, pkg } = writer(made, content(made.graph, [], all), { sheets: 3, notes: [1, 3] });
    w.workbook(pkg.rels('xl/workbook.xml'), 'xl/workbook.xml');
    w.finish();
    expect(await names(pkg)).toEqual(
      [
        '[Content_Types].xml',
        'noext',
        'opaque/part-1.bin',
        'opaque/part-2.bin',
        'opaque/part-3.bin',
        'xl/comments3-2.xml',
        'xl/drawings/vmlDrawing1-2.vml',
        'xl/media/Image.png',
        'xl/media/image-2.PNG',
        'xl/media/my_image__.png',
        'xl/styles-2.xml',
        'xl/worksheets/sheet1-2.xml',
      ].sort()
    );
  });

  it('leaves out, and tells, a part whose name is not a part name, a name another part has in some case, an invalid content type, or whose bytes are not there', () => {
    const good = parts(['xl/a.xml', '<a/>']);
    const bytes = good.bytes;
    const graph: XlsxOpaquePart[] = [
      ...good.graph,
      { name: '../x.xml', hash: good.graph[0].hash, contentType: 'application/xml' },
      { name: 'XL/A.XML', hash: good.graph[0].hash, contentType: 'application/xml' },
      { name: '', hash: good.graph[0].hash, contentType: 'application/xml' },
      { name: 'x'.repeat(300), hash: good.graph[0].hash, contentType: 'application/xml' },
      { name: 'xl/ctl\u0001.xml', hash: good.graph[0].hash, contentType: 'application/xml' },
      { name: 'xl/b.xml', hash: good.graph[0].hash, contentType: 'not a type' },
      { name: 'xl/c.xml', hash: 'f'.repeat(64), contentType: 'application/xml' },
      null as never,
    ];
    const { w, pkg, warnings } = writer({ graph, bytes }, content(graph, [], graph.map((p, i) => rel(`r${i}`, 'x', p?.name ?? 'x'))));
    w.workbook(pkg.rels('xl/workbook.xml'), 'xl/workbook.xml');
    w.finish();
    expect(warnings.filter((m) => m.startsWith(`${INVALID_PARTS_ID}: a part of the workbook`)).length).toBeGreaterThan(0);
    expect(warnings.some((m) => /its content type is not valid/.test(m))).toBe(true);
    expect(warnings.some((m) => /its bytes are not in this workbook \(it was left out of the shared workbook/.test(m))).toBe(true);
  });

  it('says a part the model names but holds no bytes for was left out of the shared workbook (not that it is not valid), and the same for what needs it', async () => {
    const made = parts(['xl/charts/chart1.xml', '<c/>'], ['xl/drawings/drawing1.xml', '<d/>', [rel('r1', 'x', 'xl/charts/chart1.xml')]], ['customXml/ok.xml', '<ok/>'], ['xl/slicers/s.xml', '<s/>', [rel('r1', 'x', 'xl/drawings/drawing1.xml')]]);
    // the chart's bytes did not make it to this peer (they were over what a room carries)
    const bytes = made.bytes.filter((p) => p.hash !== made.graph[0].hash);
    const { w, pkg, warnings } = writer({ graph: made.graph, bytes }, content(made.graph, [], [rel('rId1', 'x', 'xl/drawings/drawing1.xml'), rel('rId2', 'customXml', 'customXml/ok.xml'), rel('rId3', 'customXml', 'xl/charts/chart1.xml'), rel('rId4', 'x', 'xl/slicers/s.xml')]));
    w.workbook(pkg.rels('xl/workbook.xml'), 'xl/workbook.xml');
    w.finish();
    expect(warnings.filter((m) => /not valid/.test(m) && !/not there or is not valid/.test(m))).toEqual([]);
    expect(warnings.some((m) => m.includes('the part xl/charts/chart1.xml') && m.includes('its bytes are not in this workbook (it was left out of the shared workbook'))).toBe(true);
    // (the drawing needs the chart and the slicer part needs the drawing, and the workbook's relationships name all three: each is told as left out, never as not valid)
    expect(warnings.filter((m) => m.includes('is not in this workbook (it was left out of the shared workbook'))).toHaveLength(3);
    expect(warnings.some((m) => m.includes('is not there or is not valid'))).toBe(false);
    const written = await names(pkg);
    expect(written).toContain('customXml/ok.xml');
    expect(written).not.toContain('xl/charts/chart1.xml');
    expect(written).not.toContain('xl/drawings/drawing1.xml');
  });

  it('leaves out a part whose relationships are not valid, and every part that needs one (a cycle is fine)', async () => {
    const made = parts(
      ['a.xml', '<a/>', [rel('r1', 'x', 'b.xml')]],
      ['b.xml', '<b/>', [rel('r1', 'x', 'a.xml'), rel('r2', 'x', 'c.xml')]],
      ['c.xml', '<c/>', [{ id: 'bad id', type: `${R}/x`, target: 'd.xml' }]],
      ['d.xml', '<d/>'],
      ['e.xml', '<e/>', [rel('r1', 'x', 'E.XML')]],
      ['f.xml', '<f/>', [rel('r1', 'x', 'g.xml'), rel('r1', 'y', 'g.xml')]],
      ['g.xml', '<g/>', [rel('r1', 'x', 'g.xml')]],
      ['h.xml', '<h/>', [rel('r1', 'hyperlink', 'javascript:alert(1)', true)]],
      ['i.xml', '<i/>', 'x' as never],
      ['j.xml', '<j/>', [rel('r1', 'x', 'missing.xml')]]
    );
    const { w, pkg } = writer(made, content(made.graph, [], made.graph.map((p, i) => rel(`w${i}`, 'x', p.name))));
    w.workbook(pkg.rels('xl/workbook.xml'), 'xl/workbook.xml');
    w.finish();
    // (a and b need c, which has a bad relationship id; e names itself in another case; f repeats an id; h's address is unsafe; i has no list; j's target is not there)
    expect(await names(pkg)).toEqual(['[Content_Types].xml', '_rels/g.xml.rels', 'd.xml', 'g.xml']);
  });

  it('keeps the names of the parts the writer does not make for this workbook: a legacy drawing of a sheet with no notes, a sheet past the last', async () => {
    const made = parts(['xl/drawings/vmlDrawing1.vml', 'x', undefined, 'application/vnd.openxmlformats-officedocument.vmlDrawing'], ['xl/worksheets/sheet99.xml', '<w/>'], ['xl/comments2.xml', '<c/>']);
    const { w, pkg } = writer(made, content(made.graph, [], made.graph.map((p, i) => rel(`r${i}`, 'x', p.name))), { sheets: 3, notes: [1] });
    w.workbook(pkg.rels('xl/workbook.xml'), 'xl/workbook.xml');
    w.finish();
    expect(await names(pkg)).toEqual(['[Content_Types].xml', 'xl/comments2.xml', 'xl/drawings/vmlDrawing1-2.vml', 'xl/worksheets/sheet99.xml']);
    const none = writer(made, content(made.graph, [], made.graph.map((p, i) => rel(`r${i}`, 'x', p.name))), { sheets: 3, notes: [] });
    none.w.workbook(none.pkg.rels('xl/workbook.xml'), 'xl/workbook.xml');
    none.w.finish();
    expect(await names(none.pkg)).toEqual(['[Content_Types].xml', 'xl/comments2.xml', 'xl/drawings/vmlDrawing1.vml', 'xl/worksheets/sheet99.xml']);
    expect([...plannedNames({ sheets: 2, notes: [2] })].sort()).toEqual(['xl/comments2.xml', 'xl/drawings/vmldrawing2.vml', 'xl/threadedcomments/threadedcomment2.xml', 'xl/worksheets/sheet1.xml', 'xl/worksheets/sheet2.xml']);
  });

  it('numbers a name that has no extension, and one that plain characters made the same as another', async () => {
    const made = parts(['xl/x y', 'a', undefined, 'application/octet-stream'], ['xl/x_y', 'b', undefined, 'application/octet-stream'], ['xl/q.bin', 'c', [null as never, rel('r1', 'x', 'xl/q.bin')], 'application/octet-stream']);
    const { w, pkg } = writer(made, content(made.graph, [], made.graph.map((p, i) => rel(`r${i}`, 'x', p.name))));
    w.workbook(pkg.rels('xl/workbook.xml'), 'xl/workbook.xml');
    w.finish();
    expect(await names(pkg)).toEqual(['[Content_Types].xml', 'xl/x_y', 'xl/x_y-2']);
  });

  it('is not misled by a model that is not what it should be: no content, no parts, a part list that is not a list', async () => {
    for (const bad of [undefined, {} as XlsxOpaqueContent, { workbook: {} } as XlsxOpaqueContent, { workbook: { parts: 'x', fragments: 'y', rels: 'z' } } as unknown as XlsxOpaqueContent]) {
      const warnings: string[] = [];
      const pkg = new PackageBuilder();
      const w = new OpaqueWriter(pkg, bad, 'x' as never, (m) => warnings.push(m));
      expect(w.workbook(pkg.rels('xl/workbook.xml'), 'xl/workbook.xml')).toEqual({});
      expect(w.sheet(sheetOf(), pkg.rels('xl/worksheets/sheet1.xml'), 'xl/worksheets/sheet1.xml', false)).toEqual({ children: {} });
      w.finish();
      expect(warnings).toEqual([]);
    }
    const w = new OpaqueWriter(new PackageBuilder(), undefined, [null as never, { hash: 'x', bytes: new Uint8Array(1) } as never], undefined);
    w.finish();
  });
});

describe('the parts a model holds (they are written as they are, so they are looked at again)', () => {
  const nested = (n: number): string => `${'<a>'.repeat(n)}${'</a>'.repeat(n)}`;
  const bomb = `<?xml version="1.0"?><!DOCTYPE d [<!ENTITY e0 "lol">${Array.from({ length: 8 }, (_, i) => `<!ENTITY e${i + 1} "${`&e${i};`.repeat(10)}">`).join('')}]><d>&e8;</d>`;
  const bad: Array<[string, string, RegExp]> = [
    ['a nested-entity DOCTYPE (10^8 at &e8;)', bomb, /document type declaration/],
    ['an external DOCTYPE', '<!DOCTYPE d SYSTEM "file:///etc/passwd"><d/>', /document type declaration/],
    ['a public DOCTYPE', '<!DOCTYPE d PUBLIC "-//X//EN" "http://x/d.dtd"><d/>', /document type declaration/],
    ['an external entity', '<!ENTITY x SYSTEM "file:///etc/passwd"><d/>', /entity declaration/],
    ['a parameter entity', '<!ENTITY % p "x"><d/>', /entity declaration/],
    ['a processing instruction', '<?xml version="1.0"?><?xml-stylesheet href="x"?><d/>', /processing instruction/],
    ['a processing instruction with no XML declaration', '<?php x?><d/>', /processing instruction/],
    ['nesting past the depth the importers bound', nested(300), /not well-formed/],
    ['more attributes than the importers bound', `<d ${Array.from({ length: 1100 }, (_, i) => `a${i}="1"`).join(' ')}/>`, /not well-formed/],
    ['markup that is not well-formed', '<d><e></d>', /not well-formed/],
    ['an unquoted encoding in the XML declaration', '<?xml version="1.0" encoding=UTF-7?><d/>', /not the one the XML grammar has/],
    ['an unterminated quote in the XML declaration', '<?xml version="1.0 encoding="UTF-7"?><d/>', /not the one the XML grammar has/],
    ['the XML declaration names out of order', '<?xml encoding="UTF-8" version="1.0"?><d/>', /not the one the XML grammar has/],
    ['an upper-case XML declaration', '<?xml VERSION="1.0"?><d/>', /not the one the XML grammar has/],
  ];

  it.each(bad)('does not write a part with %s, and tells it', async (_what, text, why) => {
    const made = parts(['customXml/ok.xml', '<ok/>'], ['customXml/bad.xml', text]);
    const { w, pkg, warnings } = writer(made, content(made.graph, [], [rel('rId1', 'customXml', 'customXml/ok.xml'), rel('rId2', 'customXml', 'customXml/bad.xml')]));
    w.workbook(pkg.rels('xl/workbook.xml'), 'xl/workbook.xml');
    w.finish();
    // (the part, and the relationship that names it)
    expect(warnings).toEqual([expect.stringMatching(why), expect.stringContaining('is not there or is not valid')]);
    expect(warnings[0]).toContain(INVALID_PARTS_ID);
    expect(warnings[0]).toContain('customXml/bad.xml');
    const written = await names(pkg);
    expect(written).toContain('customXml/ok.xml');
    expect(written).not.toContain('customXml/bad.xml');
  });

  const u16 = (t: string, bom: number[], be = false): Uint8Array => new Uint8Array([...bom, ...[...t].flatMap((c) => (be ? [c.charCodeAt(0) >> 8, c.charCodeAt(0) & 255] : [c.charCodeAt(0) & 255, c.charCodeAt(0) >> 8]))]);
  const vmlBomb = '<!DOCTYPE xml [<!ENTITY a "x"><!ENTITY b "&a;&a;">]><xml xmlns:v="urn:schemas-microsoft-com:vml"></xml>';
  const content_ = new TextEncoder();
  const byContent: Array<[string, string, Uint8Array, string, RegExp]> = [
    ['legacy VML with a nested-entity DOCTYPE', 'xl/drawings/vmlDrawing1.vml', content_.encode(vmlBomb), 'application/vnd.openxmlformats-officedocument.vmlDrawing', /document type declaration/],
    ['legacy VML with an entity declaration after its root', 'xl/drawings/vmlDrawing2.vml', content_.encode('<xml/><!ENTITY a "x">'), 'application/vnd.openxmlformats-officedocument.vmlDrawing', /entity declaration/],
    ['legacy VML with a processing instruction', 'xl/drawings/vmlDrawing3.vml', content_.encode('<?xml version="1.0"?><?pi x?><xml/>'), 'application/vnd.openxmlformats-officedocument.vmlDrawing', /processing instruction/],
    ['a mixed-case DOCTYPE', 'xl/drawings/vmlDrawing4.vml', content_.encode('<!DocType xml [<!entity a "x">]><xml/>'), 'application/vnd.openxmlformats-officedocument.vmlDrawing', /document type declaration/],
    ['a DOCTYPE after a comment and white space', 'xl/a.dat', content_.encode(`<!-- c -->\n ${vmlBomb}`), 'application/x-unknown+xml', /document type declaration/],
    ['a byte order mark and a DOCTYPE', 'xl/b.dat', new Uint8Array([0xef, 0xbb, 0xbf, ...content_.encode(vmlBomb)]), 'application/octet-stream', /document type declaration/],
    ['UTF-16 (little endian, with a mark)', 'xl/c.bin', u16(vmlBomb, [0xff, 0xfe]), 'application/octet-stream', /document type declaration/],
    ['UTF-16 (big endian, with a mark)', 'xl/d.bin', u16(vmlBomb, [0xfe, 0xff], true), 'application/octet-stream', /document type declaration/],
    ['UTF-16 (no mark)', 'xl/e.bin', u16(vmlBomb, []), 'application/octet-stream', /document type declaration/],
  ];

  it.each(byContent)('does not write a part that is %s (by what it holds, not its name or type), and tells it', async (_what, name, data, type, why) => {
    const made = parts(['customXml/ok.xml', '<ok/>'], [name, data, undefined, type]);
    const { w, pkg, warnings } = writer(made, content(made.graph, [], [rel('rId1', 'customXml', 'customXml/ok.xml'), rel('rId2', 'customXml', name)]));
    w.workbook(pkg.rels('xl/workbook.xml'), 'xl/workbook.xml');
    w.finish();
    expect(warnings[0]).toMatch(why);
    expect(warnings[0]).toContain(INVALID_PARTS_ID);
    expect(warnings[0]).toContain(name);
    expect(await names(pkg)).not.toContain(name);
  });

  const VML_TYPE = 'application/vnd.openxmlformats-officedocument.vmlDrawing';
  const everyEncoding = ENCODINGS.flatMap(([name, encode]) => PAYLOADS.map(([what, text, why]) => [name, what, encode(text), why] as const));
  it.each(everyEncoding)('does not write a legacy drawing that holds a payload in %s (%s), and tells it', async (_name, _what, data, why) => {
    const name = 'xl/drawings/vmlDrawing1.vml';
    const made = parts(['customXml/ok.xml', '<ok/>'], [name, data, undefined, VML_TYPE]);
    const { w, pkg, warnings } = writer(made, content(made.graph, [], [rel('rId1', 'customXml', 'customXml/ok.xml'), rel('rId2', 'customXml', name)]));
    w.workbook(pkg.rels('xl/workbook.xml'), 'xl/workbook.xml');
    w.finish();
    expect(warnings[0]).toMatch(why);
    expect(warnings[0]).toContain(INVALID_PARTS_ID);
    expect(await names(pkg)).not.toContain(name);
  });

  const SIGNED: Array<[string, number[]]> = [['PK', [0x50, 0x4b]], ['BM', [0x42, 0x4d]], ['PNG', [0x89, 0x50, 0x4e, 0x47]], ['TIFF', [0x49, 0x49, 0x2a, 0]], ['gzip', [0x1f, 0x8b, 8]]];
  it.each(SIGNED)('does not write a legacy drawing that has a %s signature before a DOCTYPE, and tells it', async (_name, head) => {
    const name = 'xl/drawings/vmlDrawing1.vml';
    const made = parts(['customXml/ok.xml', '<ok/>'], [name, new Uint8Array([...head, ...new TextEncoder().encode('<!DOCTYPE a [<!ENTITY x "y">]><xml/>')]), undefined, VML_TYPE]);
    const { w, pkg, warnings } = writer(made, content(made.graph, [], [rel('rId1', 'customXml', 'customXml/ok.xml'), rel('rId2', 'customXml', name)]));
    w.workbook(pkg.rels('xl/workbook.xml'), 'xl/workbook.xml');
    w.finish();
    expect(warnings[0]).toMatch(/DOCTYPE/);
    expect(warnings[0]).toContain(INVALID_PARTS_ID);
    expect(await names(pkg)).not.toContain(name);
  });

  it('writes a gzip-looking part and an embedded package as binary (kept as they are: a signature, not a name, makes a part binary), and a legacy drawing it cannot check is left out', async () => {
    const text = new TextEncoder().encode('<!DOCTYPE x><?pi?>');
    const made = parts(['xl/embeddings/a.bin', new Uint8Array([0x1f, 0x8b, 8, ...text]), undefined, 'application/octet-stream'], ['xl/embeddings/b.xlsx', new Uint8Array([0x50, 0x4b, 3, 4, ...text]), undefined, 'application/octet-stream'], ['xl/drawings/vmlDrawing9.vml', new Uint8Array([0x41, 0, 0, 0, 0x99, 0xfe]), undefined, VML_TYPE]);
    const { w, pkg, warnings } = writer(made, content(made.graph, [], [rel('rId1', 'customXml', 'xl/embeddings/a.bin'), rel('rId2', 'customXml', 'xl/embeddings/b.xlsx'), rel('rId3', 'customXml', 'xl/drawings/vmlDrawing9.vml')]));
    w.workbook(pkg.rels('xl/workbook.xml'), 'xl/workbook.xml');
    w.finish();
    expect(warnings).toEqual([expect.stringMatching(/cannot be checked/), expect.any(String)]);
    const written = await names(pkg);
    expect(written).toEqual(expect.arrayContaining(['xl/embeddings/a.bin', 'xl/embeddings/b.xlsx']));
    expect(written).not.toContain('xl/drawings/vmlDrawing9.vml');
  });

  it('writes a legacy VML part with no DOCTYPE as it is (it is not well-formed XML to a parser, and is not refused for that)', async () => {
    const vml = '<xml xmlns:v="urn:schemas-microsoft-com:vml"><br></xml>';
    const made = parts(['xl/drawings/vmlDrawing1.vml', vml, undefined, 'application/vnd.openxmlformats-officedocument.vmlDrawing']);
    const { w, pkg, warnings } = writer(made, content(made.graph, [], [rel('rId1', 'customXml', 'xl/drawings/vmlDrawing1.vml')]));
    w.workbook(pkg.rels('xl/workbook.xml'), 'xl/workbook.xml');
    w.finish();
    expect(warnings).toEqual([]);
    expect(await names(pkg)).toContain('xl/drawings/vmlDrawing1.vml');
  });

  it('writes a part with only the XML declaration at its start (and a byte order mark), and one that is not XML (binary)', async () => {
    const made = parts(['customXml/a.xml', '\uFEFF<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<d><!-- a comment --></d>'], ['xl/media/a.png', new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x3c, 0x3f, 0x3c, 0x21]), undefined, 'image/png']);
    const { w, pkg, warnings } = writer(made, content(made.graph, [], [rel('rId1', 'customXml', 'customXml/a.xml')]));
    w.workbook(pkg.rels('xl/workbook.xml'), 'xl/workbook.xml');
    w.finish();
    expect(warnings).toEqual([]);
    expect(await names(pkg)).toContain('customXml/a.xml');
  });

  it.each(['file:///C:/x.xlsx', 'FILE:///etc/passwd', 'ftp://h/x', ' \u00a0ftp://h/x', '\u0001file:///x', 'javascript:alert(1)'])('does not write a part whose relationship goes to %p, nor an element that names such a relationship', async (target) => {
    const made = parts(['customXml/a.xml', '<a/>', [rel('rId1', 'externalLinkPath', target, true)]], ['customXml/b.xml', '<b/>']);
    const { w, pkg, warnings } = writer(made, content(made.graph, [frag('extLst', '<extLst r:id="rId1"/>', [rel('rId1', 'hyperlink', target, true)])], [rel('rId5', 'customXml', 'customXml/a.xml'), rel('rId6', 'customXml', 'customXml/b.xml')]));
    expect(Object.keys(w.workbook(pkg.rels('xl/workbook.xml'), 'xl/workbook.xml'))).toEqual([]);
    w.finish();
    expect(warnings.length).toBeGreaterThanOrEqual(2);
    expect(warnings.every((m) => m.startsWith(`${INVALID_PARTS_ID}: `))).toBe(true);
    expect(await names(pkg)).not.toContain('customXml/a.xml');
    expect(await names(pkg)).toContain('customXml/b.xml');
  });
});

describe('the elements of the workbook', () => {
  const draw = parts(['xl/externalLinks/e1.xml', '<e/>', [rel('rId1', 'externalLinkPath', 'Book2.xlsx', true)]]);

  it('writes each element where the workbook has it, with its relationships under the ids it names', async () => {
    const f = [frag('externalReferences', '<externalReferences><externalReference r:id="rId7"/></externalReferences>', [rel('rId7', 'externalLink', 'xl/externalLinks/e1.xml')]), frag('workbookProtection', '<workbookProtection lockStructure="1"/>')];
    const { w, pkg, warnings } = writer(draw, content(draw.graph, f, [rel('rId8', 'customXml', 'xl/externalLinks/e1.xml')]));
    const rels = pkg.rels('xl/workbook.xml');
    const out = w.workbook(rels, 'xl/workbook.xml');
    expect(out).toEqual({ externalReferences: f[0].xml, workbookProtection: f[1].xml });
    expect(rels.list.map((r) => r.id)).toEqual(['rId7']);
    // (the custom XML relationship names the same part: one part, one claim)
    expect(warnings).toEqual([`${INVALID_PARTS_ID}: custom XML of the workbook was not written: the part xl/externalLinks/e1.xml belongs to another element.`]);
    // the writer's own ids go round the kept ones
    expect(rels.add('t', 'styles.xml')).toBe('rId1');
    w.finish();
  });

  it('tells and leaves out an element that is repeated, not one of the workbook\'s, not valid XML, or whose relationships are not there', () => {
    const bad: XlsxOpaqueFragment[] = [
      frag('oleSize', '<oleSize ref="A1"/>'),
      frag('oleSize', '<oleSize ref="B2"/>'),
      frag('sheetData', '<sheetData/>'),
      frag('workbookProtection', '<workbookProtection'),
      frag('customWorkbookViews', '<!DOCTYPE x><customWorkbookViews/>'),
      frag('extLst', '<?pi?><extLst/>'),
      frag('pivotCaches', '<other/>'),
      frag('externalReferences', '<externalReferences><externalReference r:id="rId1"/></externalReferences>'),
      frag('externalReferences', '<externalReferences><externalReference r:id="rId2"/></externalReferences>', [rel('rId2', 'externalLink', 'xl/nowhere.xml')]),
      { element: 'oleSize', xml: 5 as never },
      null as never,
      frag('oleSize', `<oleSize ref="A1" note="${'x'.repeat(9 * 1024 * 1024)}"/>`),
      frag('extLst', '<extLst r:id="rId1" xmlns:r="urn:other"/>', [rel('rId1', 'x', 'Book.xlsx', true)]),
      frag('extLst', '<extLst r:id="rId1"/>', [{ id: 'rId1', type: `${R}/x`, target: 'x', external: 'yes' as never }]),
    ];
    const { w, pkg, warnings } = writer({ graph: [], bytes: [] }, content([], bad));
    const out = w.workbook(pkg.rels('xl/workbook.xml'), 'xl/workbook.xml');
    expect(Object.keys(out)).toEqual(['oleSize']);
    expect(warnings.length).toBeGreaterThanOrEqual(10);
    expect(warnings.every((m) => m.startsWith(`${INVALID_PARTS_ID}: `))).toBe(true);
    w.finish();
  });

  it('refuses markup that does not start at its root element, a block that wraps another element, and a relationship id used for two relationships', () => {
    const made = parts(['xl/a.xml', '<a/>'], ['xl/b.xml', '<b/>']);
    const mc = '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="x14"><oleObjects/></mc:Choice></mc:AlternateContent>';
    const { w, pkg, warnings } = writer(made, content(made.graph, [frag('extLst', ' <extLst/>'), frag('pivotCaches', mc), frag('externalReferences', '<externalReferences r:id="rId1"/>', [rel('rId1', 'externalLink', 'xl/a.xml')]), frag('oleSize', '<oleSize r:id="rId1"/>', [rel('rId1', 'other', 'xl/b.xml')])]));
    const out = w.workbook(pkg.rels('xl/workbook.xml'), 'xl/workbook.xml');
    expect(Object.keys(out)).toEqual(['externalReferences']);
    expect(warnings.map((m) => m.replace(/^.*?: /, '').replace(/ of the workbook.*/, ''))).toEqual(['extLst', 'pivotCaches', 'oleSize']);
    expect(warnings[2]).toContain('the relationship id rId1 is used twice');
  });

  it('writes an element that names an address outside the package under the id it gives, and the same relationship twice', async () => {
    const made = parts(['xl/a.xml', '<a/>']);
    const link = rel('rId1', 'oleObject', '..\\x.xls', true);
    const { w, pkg, warnings } = writer(made, content(made.graph, [frag('oleSize', '<oleSize r:id="rId1"/>', [link]), frag('extLst', '<extLst r:id="rId1"/>', [link])]));
    const rels = pkg.rels('xl/workbook.xml');
    expect(Object.keys(w.workbook(rels, 'xl/workbook.xml'))).toEqual(['oleSize', 'extLst']);
    expect(rels.list).toEqual([{ id: 'rId1', type: link.type, target: '..\\x.xls', external: true }]);
    expect(warnings).toEqual([]);
  });

  it('refuses a relationship that is not valid, in the list of the workbook\'s own', () => {
    const { w, pkg, warnings } = writer(draw, content(draw.graph, [], [{ id: 'bad id', type: `${R}/customXml`, target: 'xl/externalLinks/e1.xml' }, rel('ok', 'customXml', 'xl/nowhere.xml')]));
    w.workbook(pkg.rels('xl/workbook.xml'), 'xl/workbook.xml');
    expect(warnings).toEqual([
      `${INVALID_PARTS_ID}: a relationship of the workbook was not written: it is not valid.`,
      `${INVALID_PARTS_ID}: custom XML of the workbook was not written: the part xl/nowhere.xml is not there or is not valid.`,
    ]);
  });
});

describe('the elements of a sheet', () => {
  const made = parts(['xl/drawings/drawing1.xml', '<d/>', undefined, 'application/vnd.openxmlformats-officedocument.drawing+xml'], ['xl/drawings/vmlDrawing1.vml', '<xml/>', undefined, 'application/vnd.openxmlformats-officedocument.vmlDrawing']);

  it('writes the elements by name, the pageSetUpPr for sheetPr, the breaks and ignored errors, and the relationships of the sheet under their ids', async () => {
    const { w, pkg, warnings } = writer(made);
    const rels = pkg.rels('xl/worksheets/sheet1.xml');
    const out = w.sheet(
      sheetOf({
        fragments: [frag('pageSetUpPr', '<pageSetUpPr fitToPage="1"/>'), frag('drawing', '<drawing r:id="rId4"/>', [rel('rId4', 'drawing', 'xl/drawings/drawing1.xml')]), frag('pageSetup', '<pageSetup orientation="landscape"/>')],
        rels: [rel('rId9', 'pivotTable', 'xl/drawings/vmlDrawing1.vml')],
        rowBreaks: [{ id: 3, man: true }],
        colBreaks: [{ id: 1 }],
        ignoredErrors: [{ ranges: [{ startRow: 0, startCol: 0, endRow: 0, endCol: 0 }], flags: ['formula'] }],
      }),
      rels,
      'xl/worksheets/sheet1.xml',
      false
    );
    expect(warnings).toEqual([]);
    expect(out.pageSetUpPr).toBe('<pageSetUpPr fitToPage="1"/>');
    expect(out.children).toEqual({
      drawing: '<drawing r:id="rId4"/>',
      pageSetup: '<pageSetup orientation="landscape"/>',
      rowBreaks: '<rowBreaks count="1" manualBreakCount="1"><brk id="3" man="1"/></rowBreaks>',
      colBreaks: '<colBreaks count="1" manualBreakCount="0"><brk id="1"/></colBreaks>',
      ignoredErrors: '<ignoredErrors><ignoredError sqref="A1" formula="1"/></ignoredErrors>',
    });
    expect(rels.list.map((r) => [r.id, r.target])).toEqual([['rId4', '../drawings/drawing1.xml'], ['rId9', '../drawings/vmlDrawing1.vml']]);
    w.finish();
  });

  it('writes the form controls and the legacy drawing only when the sheet has no notes, and says so when it has', () => {
    const f = { fragments: [frag('legacyDrawing', '<legacyDrawing r:id="rId1"/>', [rel('rId1', 'vmlDrawing', 'xl/drawings/vmlDrawing1.vml')]), frag('controls', '<controls/>'), frag('oleObjects', '<oleObjects/>')] };
    const withNotes = writer(made);
    expect(withNotes.w.sheet(sheetOf(f), withNotes.pkg.rels('s'), 's', true).children).toEqual({});
    expect(withNotes.warnings).toEqual([
      `${INVALID_PARTS_ID}: the legacy drawing of the sheet "Data" was not written: the sheet has notes, which are written in the same legacy drawing.`,
      `${INVALID_PARTS_ID}: controls of the sheet "Data" was not written: the sheet has notes, which are written in the same legacy drawing.`,
      `${INVALID_PARTS_ID}: oleObjects of the sheet "Data" was not written: the sheet has notes, which are written in the same legacy drawing.`,
    ]);
    const without = writer(made);
    expect(Object.keys(without.w.sheet(sheetOf(f), without.pkg.rels('s'), 's', false).children)).toEqual(['legacyDrawing', 'controls', 'oleObjects']);
  });

  it('refuses a pageSetUpPr that is not the one the reader makes, an element twice, one of the wrong name and a model that is not a sheet', () => {
    const { w, pkg, warnings } = writer(made);
    const out = w.sheet(
      sheetOf({ fragments: [frag('pageSetUpPr', '<pageSetUpPr evil="1"/>'), frag('pageSetUpPr', '<pageSetUpPr fitToPage="1"/>'), frag('pageSetUpPr', '<pageSetUpPr fitToPage="1"/>'), frag('pageSetup', '<pageSetup/>'), frag('pageSetup', '<pageSetup/>'), frag('cols', '<cols/>'), frag('dimension', '<dimension/>')], rowBreaks: [{ id: -1 }] }),
      pkg.rels('s'),
      's',
      false
    );
    expect(out.pageSetUpPr).toBe('<pageSetUpPr fitToPage="1"/>');
    expect(Object.keys(out.children)).toEqual(['pageSetup']);
    expect(warnings.filter((m) => /pageSetUpPr/.test(m))).toHaveLength(2);
    expect(warnings.some((m) => /page breaks and ignored errors of the sheet "Data" was not written: 1 entry\(ies\)/.test(m))).toBe(true);
    for (const opaque of [null, 5, 'x', { fragments: 'x', rels: 'y' }]) expect(w.sheet(sheetOf(opaque as never), pkg.rels('t'), 't', false)).toEqual({ children: {} });
  });

  it('refuses a relationship that is not valid in the list of the sheet\'s own, and names the sheet by its first 64 characters', () => {
    const { w, pkg, warnings } = writer(made);
    w.sheet({ name: 'N'.repeat(100), cells: new Map(), opaque: { fragments: [], rels: [{ id: '1', type: 'x', target: 'y' } as XlsxOpaqueRel, rel('r1', 'pivotTable', 'xl/nowhere.xml')] } }, pkg.rels('s'), 's', false);
    expect(warnings).toHaveLength(2);
    expect(warnings[0]).toContain(`the sheet "${'N'.repeat(64)}"`);
  });

  it('writes a tableParts element as it is when every table holds, and one with no relationships or with a part that is no table definition', () => {
    const t = (cols: string[]) => `<table xmlns="x" ref="A1:A1" name="T"><tableColumns>${cols.map((c, i) => `<tableColumn id="${i}" name="${c}"/>`).join('')}</tableColumns></table>`;
    const tables = parts(['xl/tables/t1.xml', t(['H'])], ['xl/tables/t2.xml', '<other/>']);
    const cells = new Map([['0:0', { value: 'H' }]]);
    const all = frag('tableParts', '<tableParts count="2"><tablePart r:id="rId1"/><tablePart r:id="rId2"/></tableParts>', [rel('rId1', 'table', 'xl/tables/t1.xml'), rel('rId2', 'table', 'xl/tables/t2.xml')]);
    const a = writer(tables);
    expect(a.w.sheet(sheetOf({ fragments: [all] }, cells), a.pkg.rels('s'), 's', false).children.tableParts).toBe(all.xml);
    expect(a.warnings).toEqual([]);
    const b = writer(tables);
    expect(b.w.sheet(sheetOf({ fragments: [frag('tableParts', '<tableParts count="0"/>')] }, cells), b.pkg.rels('s'), 's', false).children.tableParts).toBe('<tableParts count="0"/>');
    // relationships that are not relationships of a table part in the model are the writer's other checks' to refuse
    const c = writer(tables);
    c.w.sheet(sheetOf({ fragments: [frag('tableParts', '<tableParts r:id="rId1"/>', [null as never, rel('rId1', 'table', 'xl/tables/nowhere.xml'), rel('rId3', 'table', 'x.xlsx', true), { id: 'rId4', type: 'x', target: 5 as never }])] }, cells), c.pkg.rels('s'), 's', false);
  });

  it('writes the tables whose header the cells still hold, leaves out the others and says which', async () => {
    const t = (name: string, ref: string, cols: string[], extra = '') =>
      `<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="${name}" displayName="${name}" ref="${ref}"${extra}><tableColumns count="${cols.length}">${cols.map((c, i) => `<tableColumn id="${i + 1}" name="${c}"/>`).join('')}</tableColumns></table>`;
    const tables = parts(['xl/tables/t1.xml', t('Sales', 'A1:B3', ['Region', 'Total'])], ['xl/tables/t2.xml', t('Old', 'A5:B7', ['X', 'Y'])], ['xl/tables/t3.xml', t('Plain', 'D1:E2', ['P', 'Q'], ' headerRowCount="0"')]);
    const cells = new Map<string, { value: string | number | boolean | null }>([['0:0', { value: 'Region' }], ['0:1', { value: 'Total' }], ['4:0', { value: 'X' }], ['4:1', { value: 'changed' }]]);
    const fragment = frag('tableParts', '<tableParts count="3"><tablePart r:id="rId1"/><tablePart r:id="rId2"/><tablePart r:id="rId3"/></tableParts>', [rel('rId1', 'table', 'xl/tables/t1.xml'), rel('rId2', 'table', 'xl/tables/t2.xml'), rel('rId3', 'table', 'xl/tables/t3.xml')]);
    const { w, pkg, warnings } = writer(tables);
    const out = w.sheet(sheetOf({ fragments: [fragment] }, cells), pkg.rels('xl/worksheets/sheet1.xml'), 'xl/worksheets/sheet1.xml', false);
    expect(out.children.tableParts).toBe('<tableParts count="2"><tablePart r:id="rId1"/><tablePart r:id="rId3"/></tableParts>');
    expect(warnings).toEqual([`xlsx.tables: the table "Old" of the sheet "Data" was not written: its header cells no longer hold the names of its columns (the cells were edited, or rows or columns moved).`]);
    w.finish();
    expect(await names(pkg)).toEqual(['[Content_Types].xml', 'xl/tables/t1.xml', 'xl/tables/t3.xml']);
    // all of them left out: the element is not written and no part is
    const none = writer(tables);
    expect(none.w.sheet(sheetOf({ fragments: [{ ...fragment, rels: [rel('rId2', 'table', 'xl/tables/t2.xml')], xml: '<tableParts count="1"><tablePart r:id="rId2"/></tableParts>' }] }, cells), none.pkg.rels('s'), 's', false).children).toEqual({});
    none.w.finish();
    expect(await names(none.pkg)).toEqual(['[Content_Types].xml']);
  });
});

describe('exportXlsx with kept content', () => {
  it('writes a package that passes the validator, with the parts as given and the relationships valid', async () => {
    const made = parts(
      ['xl/drawings/drawing1.xml', '<xdr:wsDr xmlns:xdr="urn:xdr"/>', [rel('rId1', 'image', 'xl/media/a.png')], 'application/vnd.openxmlformats-officedocument.drawing+xml'],
      ['xl/media/a.png', new Uint8Array([137, 80, 78, 71]), undefined, 'image/png']
    );
    const warnings: string[] = [];
    const bytes = await exportXlsx({
      sheets: [sheetOf({ fragments: [frag('drawing', '<drawing r:id="rId1"/>', [rel('rId1', 'drawing', 'xl/drawings/drawing1.xml')]), frag('pageSetUpPr', '<pageSetUpPr fitToPage="1"/>')] })],
      opaque: content(made.graph),
      opaqueParts: made.bytes,
      onWarning: (m) => warnings.push(m),
    });
    expect(warnings).toEqual([]);
    expect(await validateXlsxPackage(bytes)).toEqual([]);
    const zip = await JSZip.loadAsync(bytes);
    const sheet = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
    expect(sheet).toContain('<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>');
    expect(sheet.indexOf('<sheetData>')).toBeLessThan(sheet.indexOf('<drawing r:id="rId1"/>'));
    expect(sheet).toContain('xmlns:r=');
    expect(sha(await zip.file('xl/media/a.png')!.async('uint8array'))).toBe(made.graph[1].hash);
  });

  it('gives the same bytes for the same model, and a hostile model never throws', async () => {
    const made = parts(['xl/a.xml', '<a/>']);
    const input = { sheets: [sheetOf({ fragments: [frag('drawing', '<drawing r:id="rId1"/>', [rel('rId1', 'drawing', 'xl/a.xml')])] })], opaque: content(made.graph), opaqueParts: made.bytes };
    expect(Buffer.from(await exportXlsx(input)).equals(Buffer.from(await exportXlsx(input)))).toBe(true);
    for (const hostile of [{ opaque: 5 }, { opaque: { workbook: null } }, { opaqueParts: 'x' }, { opaque: { workbook: { parts: [{ name: 5 }], fragments: [{}], rels: [{}] } } }]) {
      const out = await exportXlsx({ sheets: [sheetOf({ fragments: [{}, null, { element: 'drawing' }] } as never)], ...hostile } as never);
      expect(await validateXlsxPackage(out)).toEqual([]);
    }
  });
});

describe('the sheetId of each sheet of the workbook', () => {
  const sheetIdsOf = async (opaques: Array<{ sheetId?: number } | undefined>): Promise<string[]> => {
    const bytes = await exportXlsx({ sheets: opaques.map((o, i) => sheetOf(o === undefined ? undefined : { fragments: [], ...o }, new Map([['0:0', { value: i }]])) as SpreadsheetSheet).map((s, i) => ({ ...s, name: `S${i + 1}` })) });
    const xml = await (await JSZip.loadAsync(bytes)).file('xl/workbook.xml')!.async('string');
    expect(await validateXlsxPackage(bytes)).toEqual([]);
    return [...xml.matchAll(/<sheet [^>]*sheetId="(\d+)"/g)].map((m) => m[1]);
  };
  it('is the sheet\'s place, or the id the file gave it when every sheet can have the one it asks for', async () => {
    expect(await sheetIdsOf([undefined, undefined, undefined])).toEqual(['1', '2', '3']);
    expect(await sheetIdsOf([{ sheetId: 7 }, undefined, { sheetId: 5 }])).toEqual(['7', '2', '5']);
  });
  it('falls back to the places when the ids repeat (a sheet without one is its place), or are not ids of the file format', async () => {
    expect(await sheetIdsOf([{ sheetId: 2 }, undefined])).toEqual(['1', '2']);
    expect(await sheetIdsOf([{ sheetId: 4 }, { sheetId: 4 }])).toEqual(['1', '2']);
    expect(await sheetIdsOf([{ sheetId: 0 }, { sheetId: 1.5 }, { sheetId: 70000 }, { sheetId: '3' as never }])).toEqual(['1', '2', '3', '4']);
  });
});
