import JSZip from 'jszip';
import { importXlsx } from '../reader';
import { MAIN_NS, REL_NS, relsXml, zipOf } from '../read/test-support';
import { MAX_DROPPED } from './reader';

type Rel = [id: string, kind: string, target: string, mode?: string];

const CT = '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="bin" ContentType="application/octet-stream"/><Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/><Default Extension="png" ContentType="image/png"/></Types>';

interface Book {
  /** Each sheet's elements (after `sheetData`) and relationships. */
  sheets: Array<{ tail?: string; rels?: Rel[]; head?: string; name?: string }>;
  /** The children of `workbook` after `sheets`. */
  workbook?: string;
  workbookRels?: Rel[];
  files?: Record<string, string | Uint8Array>;
  types?: string;
  /** The namespace declarations of each worksheet root (the main namespace and `r`, by default). */
  root?: string;
}

async function book(b: Book): Promise<Uint8Array> {
  const files: Record<string, string | Uint8Array> = {
    '[Content_Types].xml': b.types ?? CT,
    '_rels/.rels': relsXml([['rId1', 'officeDocument', 'xl/workbook.xml']]),
    'xl/workbook.xml': `<workbook ${MAIN_NS} ${REL_NS}><sheets>${b.sheets.map((s, i) => `<sheet name="${s.name ?? `S${i + 1}`}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('')}</sheets>${b.workbook ?? ''}</workbook>`,
    'xl/_rels/workbook.xml.rels': relsXml([...b.sheets.map((_, i): Rel => [`rId${i + 1}`, 'worksheet', `worksheets/sheet${i + 1}.xml`]), ...(b.workbookRels ?? [])]),
    ...b.files,
  };
  b.sheets.forEach((s, i) => {
    files[`xl/worksheets/sheet${i + 1}.xml`] = `<worksheet ${b.root ?? `${MAIN_NS} ${REL_NS}`}>${s.head ?? ''}<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>${s.tail ?? ''}</worksheet>`;
    if (s.rels) files[`xl/worksheets/_rels/sheet${i + 1}.xml.rels`] = relsXml(s.rels);
  });
  return zipOf(files);
}

const read = async (b: Book, limits?: Parameters<typeof importXlsx>[1]) => importXlsx(await book(b), limits);
const names = (r: Awaited<ReturnType<typeof read>>): string[] => (r.opaque?.workbook.parts ?? []).map((p) => p.name).sort();

describe('the elements of a sheet that are kept', () => {
  it('a drawing is kept with its parts, the ids as the file wrote them, and the sheet holds the element as written', async () => {
    const r = await read({
      sheets: [{ tail: '<drawing r:id="rId7"/>', rels: [['rId7', 'drawing', '../drawings/drawing1.xml']] }],
      files: { 'xl/drawings/drawing1.xml': '<d/>', 'xl/drawings/_rels/drawing1.xml.rels': relsXml([['rId1', 'image', '../media/a.png']]), 'xl/media/a.png': new Uint8Array([1, 2, 3]) },
    });
    expect(names(r)).toEqual(['xl/drawings/drawing1.xml', 'xl/media/a.png']);
    expect(r.sheets[0].opaque).toEqual({ fragments: [{ element: 'drawing', xml: '<drawing r:id="rId7"/>', rels: [{ id: 'rId7', type: expect.stringMatching(/\/drawing$/), target: 'xl/drawings/drawing1.xml' }] }], objectsRest: 0 });
    expect(r.opaqueParts?.map((p) => p.bytes.length).sort()).toEqual([3, 4]);
    expect(r.opaqueDropped).toEqual([]);
    expect(r.warnings).toEqual([]);
  });

  it('page setup with its printer settings, the print options, margins of its own, a header and the sheet protection, none of them dropped', async () => {
    const r = await read({
      sheets: [{ head: '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>', tail: '<sheetProtection sheet="1"/><printOptions gridLines="1"/><pageMargins left="1" right="1" top="1" bottom="1" header="0.3" footer="0.3"/><pageSetup orientation="landscape" r:id="rId1"/><headerFooter><oddHeader>x</oddHeader></headerFooter>', rels: [['rId1', 'printerSettings', '../printerSettings/p1.bin']] }],
      files: { 'xl/printerSettings/p1.bin': new Uint8Array([7]) },
    });
    expect(r.sheets[0].opaque?.fragments.map((f) => f.element)).toEqual(['pageSetUpPr', 'sheetProtection', 'printOptions', 'pageMargins', 'pageSetup', 'headerFooter']);
    expect(r.sheets[0].opaque?.fragments.find((f) => f.element === 'pageSetUpPr')?.xml).toBe('<pageSetUpPr fitToPage="1"/>');
    expect(names(r)).toEqual(['xl/printerSettings/p1.bin']);
  });

  it('margins that are Excel\'s own are not kept, and a sheet that keeps nothing has no `opaque`', async () => {
    const r = await read({ sheets: [{ tail: '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>' }] });
    expect(r.sheets[0].opaque).toBeUndefined();
    expect(r.opaque?.workbook).toEqual({ parts: [], fragments: [], rels: [] });
    expect(r.opaqueParts).toEqual([]);
  });

  it('the page breaks and ignored errors are kept in a form of their own, and autoPageBreaks off is kept beside fit to page', async () => {
    const r = await read({
      sheets: [{ head: '<sheetPr><pageSetUpPr autoPageBreaks="0"/></sheetPr>', tail: '<rowBreaks count="1"><brk id="4" max="16383" man="1"/></rowBreaks><colBreaks><brk id="2" man="1"/></colBreaks><ignoredErrors><ignoredError sqref="A1:B2" numberStoredAsText="1"/></ignoredErrors>' }],
    });
    expect(r.sheets[0].opaque).toEqual({
      fragments: [{ element: 'pageSetUpPr', xml: '<pageSetUpPr autoPageBreaks="0"/>' }],
      rowBreaks: [{ id: 4, max: 16383, man: true }],
      colBreaks: [{ id: 2, man: true }],
      ignoredErrors: [{ ranges: [{ startRow: 0, startCol: 0, endRow: 1, endCol: 1 }], flags: ['numberStoredAsText'] }],
    });
  });

  it('a repeated element, or a repeated section of breaks, keeps the first and says so', async () => {
    const r = await read({ sheets: [{ tail: '<pageSetup orientation="landscape"/><pageSetup orientation="portrait"/><rowBreaks><brk id="1"/></rowBreaks><rowBreaks><brk id="2"/></rowBreaks>' }] });
    expect(r.sheets[0].opaque?.fragments).toEqual([{ element: 'pageSetup', xml: '<pageSetup orientation="landscape"/>' }]);
    expect(r.sheets[0].opaque?.rowBreaks).toEqual([{ id: 1 }]);
    expect(r.opaqueDropped?.map((d) => [d.what, d.reason])).toEqual([['pageSetup', 'invalid'], ['rowBreaks', 'invalid']]);
    expect(r.warnings.filter((w) => /repeated/.test(w))).toHaveLength(2);
  });

  it('invalid breaks and ignored errors are told as one report for the sheet', async () => {
    const r = await read({ sheets: [{ tail: '<rowBreaks><brk id="x"/></rowBreaks><ignoredErrors><ignoredError sqref="nonsense"/></ignoredErrors>' }] });
    expect(r.sheets[0].opaque).toBeUndefined();
    expect(r.opaqueDropped).toEqual([expect.objectContaining({ what: 'page breaks and ignored errors', reason: 'invalid', detail: '2 entry(ies) are not valid in the file format' })]);
  });

  it('breaks past the budget are a counted limit', async () => {
    const r = await read({ sheets: [{ tail: '<rowBreaks><brk id="1"/><brk id="2"/><brk id="3"/></rowBreaks>' }] }, { limits: { maxRanges: 1 } });
    expect(r.sheets[0].opaque?.rowBreaks).toEqual([{ id: 1 }]);
    expect(r.limitLoss).toEqual([expect.objectContaining({ label: 'page break(s) and ignored-error range(s) left out', count: 2 })]);
  });

  it('a table, a pivot table (only a relationship) and the extensions with a slicer are kept', async () => {
    const r = await read({
      sheets: [{ tail: '<tableParts count="1"><tablePart r:id="rId2"/></tableParts><extLst><ext uri="{A}"><x14:slicerList xmlns:x14="urn:x14"><x14:slicer r:id="rId3"/></x14:slicerList></ext></extLst>', rels: [['rId1', 'pivotTable', '../pivotTables/pt1.xml'], ['rId2', 'table', '../tables/t1.xml'], ['rId3', 'http://schemas.microsoft.com/office/2007/relationships/slicer', '../slicers/s1.xml'], ['rId4', 'worksheet', 'other.xml']] }],
      files: { 'xl/pivotTables/pt1.xml': '<p/>', 'xl/tables/t1.xml': '<t/>', 'xl/slicers/s1.xml': '<s/>' },
    });
    expect(names(r)).toEqual(['xl/pivotTables/pt1.xml', 'xl/slicers/s1.xml', 'xl/tables/t1.xml']);
    expect(r.sheets[0].opaque?.rels).toEqual([{ id: 'rId1', type: expect.stringMatching(/pivotTable$/), target: 'xl/pivotTables/pt1.xml' }]);
    expect(r.sheets[0].opaque?.fragments.map((f) => f.element)).toEqual(['tableParts', 'extLst']);
  });

  it('an element can name an address outside the package (kept as written, never fetched) unless its scheme is not http, https, mailto or tel', async () => {
    const link = (target: string): Book => ({ sheets: [{ tail: '<oleObjects><oleObject progId="Excel.Sheet.8" r:id="rId1"/></oleObjects>', rels: [['rId1', 'oleObject', target, 'External']] }] });
    for (const target of ['Book3.xls', '..\\Book3.xls', 'https://example.com/Book3.xls']) {
      const ok = await read(link(target));
      expect(ok.sheets[0].opaque?.fragments[0].rels).toEqual([{ id: 'rId1', type: expect.stringMatching(/oleObject$/), target, external: true }]);
    }
    // (the rule of the hyperlinks: file and ftp addresses are not kept either, whatever the case, the blanks or the control characters in front)
    for (const target of ['javascript:alert(1)', 'file:///C:/Users/a/Book3.xls', 'FILE:///etc/passwd', ' \u00a0ftp://h/x', 'ftp://h/x', '\u0001file:///x', '\tjavascript:x']) {
      const bad = await read(link(target));
      expect(bad.sheets[0].opaque).toBeUndefined();
      expect(bad.opaqueDropped).toEqual([expect.objectContaining({ what: 'oleObjects', reason: 'invalid', detail: expect.stringContaining('address that is not kept') })]);
    }
  });

  it('a relationship that no element names and that is not a pivot table is not kept, and the part is told as an orphan', async () => {
    const r = await read({ sheets: [{ rels: [['rId1', 'image', '../media/a.png']] }], files: { 'xl/media/a.png': new Uint8Array([1]) } });
    expect(names(r)).toEqual([]);
    expect(r.opaqueDropped).toEqual([expect.objectContaining({ what: 'part', where: 'xl/media/a.png', reason: 'orphan' })]);
  });

  it('parts of the kinds that are kept that nothing names are orphans (a drawing, a chart, a table, custom XML...); the notes\' drawing, relationship parts and other folders are not', async () => {
    const r = await read({
      sheets: [{}],
      files: { 'xl/charts/chart1.xml': '<c/>', 'xl/tables/t1.xml': '<t/>', 'customXml/item1.xml': '<i/>', 'xl/drawings/vmlDrawing1.vml': '<x/>', 'xl/drawings/_rels/d.xml.rels': '<Relationships/>', 'xl/other/x.xml': '<x/>', 'docProps/custom.xml': '<c/>' },
    });
    expect((r.opaqueDropped ?? []).map((d) => d.where).sort()).toEqual(['customXml/item1.xml', 'xl/charts/chart1.xml', 'xl/tables/t1.xml']);
    expect(r.warnings.filter((w) => /no relationship/.test(w))).toHaveLength(3);
  });

  it('two entries whose names differ only in case are one part (the first, in archive order); the other is told and never read', async () => {
    const r = await read({ sheets: [{ tail: '<drawing r:id="rId1"/>', rels: [['rId1', 'drawing', '../drawings/d.xml']] }], files: { 'xl/drawings/d.xml': '<first/>', 'xl/drawings/D.xml': '<second/>' } });
    expect(r.opaqueParts?.map((p) => new TextDecoder().decode(p.bytes))).toEqual(['<first/>']);
    expect(r.opaqueDropped).toEqual([expect.objectContaining({ what: 'part', where: 'xl/drawings/D.xml', reason: 'invalid' })]);
  });

  it('a part that was looked at when its element failed is not told a second time as an orphan', async () => {
    const r = await read({ sheets: [{ tail: '<drawing r:id="rId1"/>', rels: [['rId1', 'drawing', '../drawings/d.xml']] }], files: { 'xl/drawings/d.xml': '<d>', 'xl/drawings/_rels/d.xml.rels': relsXml([['r', 'image', '../media/a.png']]), 'xl/media/a.png': new Uint8Array([1]) } });
    expect((r.opaqueDropped ?? []).map((d) => [d.what, d.reason])).toEqual([['drawing', 'invalid']]);
  });
});

describe('the sheetId of a sheet', () => {
  /** Three sheets whose ids in the file are 7, 2 and 5 (their places are 1, 2 and 3), the first keeping a drawing when `keeps`. */
  const reordered = async (keeps: boolean) => {
    const bytes = await book({
      sheets: [keeps ? { tail: '<drawing r:id="rId1"/>', rels: [['rId1', 'drawing', '../drawings/d.xml']] } : {}, {}, {}],
      files: keeps ? { 'xl/drawings/d.xml': '<d/>' } : {},
    });
    const zip = await JSZip.loadAsync(bytes);
    zip.file('xl/workbook.xml', (await (zip.file('xl/workbook.xml') as JSZip.JSZipObject).async('string')).replace('sheetId="1"', 'sheetId="7"').replace('sheetId="3"', 'sheetId="5"'));
    return importXlsx(await zip.generateAsync({ type: 'uint8array' }));
  };
  it('is kept on the sheets whose id is not their place when the workbook keeps content, and on no other', async () => {
    const r = await reordered(true);
    expect(r.sheets.map((s) => s.opaque?.sheetId)).toEqual([7, undefined, 5]);
    expect(r.sheets[1].opaque).toBeUndefined();
    expect(r.sheets[2].opaque).toEqual({ sheetId: 5, fragments: [] });
  });
  it('is not kept when nothing is kept: no sheet has to remember an id', async () => {
    expect((await reordered(false)).sheets.map((s) => s.opaque)).toEqual([undefined, undefined, undefined]);
  });
});

describe('what is left out, and told', () => {
  const dropped = (r: Awaited<ReturnType<typeof read>>) => (r.opaqueDropped ?? []).map((d) => [d.what, d.reason, d.where]);

  it('an element that names a relationship its part does not have, or a part that is not there', async () => {
    const r = await read({ sheets: [{ tail: '<drawing r:id="rId9"/><tableParts count="1"><tablePart r:id="rId1"/></tableParts>', rels: [['rId1', 'table', '../tables/gone.xml']] }] });
    expect(dropped(r)).toEqual([['drawing', 'invalid', 'sheet "S1"'], ['tableParts', 'invalid', 'sheet "S1"']]);
    expect(r.opaque?.workbook.parts).toEqual([]);
    expect(r.sheets[0].opaque).toBeUndefined();
  });

  it('a part that is not well-formed XML, with an address that is not safe, or that needs a macro, ActiveX control or connection', async () => {
    const r = await read({
      sheets: [
        { tail: '<drawing r:id="rId1"/>', rels: [['rId1', 'drawing', '../drawings/bad.xml']] },
        { tail: '<drawing r:id="rId1"/>', rels: [['rId1', 'drawing', '../drawings/link.xml']] },
        { tail: '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>', rels: [['rId1', 'table', '../tables/q.xml']] },
        { tail: '<oleObjects><oleObject r:id="rId1"/></oleObjects>', rels: [['rId1', 'control', '../activeX/activeX1.xml']] },
      ],
      files: {
        'xl/drawings/bad.xml': '<d>',
        'xl/drawings/link.xml': '<d/>',
        'xl/drawings/_rels/link.xml.rels': relsXml([['rId1', 'hyperlink', 'javascript:alert(1)', 'External']]),
        'xl/tables/q.xml': '<t/>',
        'xl/tables/_rels/q.xml.rels': relsXml([['rId1', 'queryTable', '../queryTables/qt1.xml']]),
        'xl/queryTables/qt1.xml': '<q/>',
        'xl/activeX/activeX1.xml': '<a/>',
      },
    });
    expect(dropped(r)).toEqual([
      ['drawing', 'invalid', 'sheet "S1"'],
      ['drawing', 'invalid', 'sheet "S2"'],
      ['tableParts', 'never-kept', 'sheet "S3"'],
      ['oleObjects', 'never-kept', 'sheet "S4"'],
    ]);
    expect(r.opaque?.workbook.parts).toEqual([]);
    expect(r.warnings.some((w) => /not well-formed XML/.test(w))).toBe(true);
  });

  it('a part two elements name belongs to the first', async () => {
    const r = await read({
      sheets: [
        { tail: '<drawing r:id="rId1"/>', rels: [['rId1', 'drawing', '../drawings/d.xml']] },
        { tail: '<drawing r:id="rId1"/>', rels: [['rId1', 'drawing', '../drawings/d.xml']] },
      ],
      files: { 'xl/drawings/d.xml': '<d/>' },
    });
    expect(names(r)).toEqual(['xl/drawings/d.xml']);
    expect(r.sheets[0].opaque?.fragments).toHaveLength(1);
    expect(r.sheets[1].opaque).toBeUndefined();
    expect(dropped(r)).toEqual([['drawing', 'invalid', 'sheet "S2"']]);
  });

  it('an element in the strict namespace, or in another one, is not the element', async () => {
    const other = await read({ sheets: [{ tail: '<x:pageSetup xmlns:x="urn:other" orientation="landscape"/>' }] });
    expect(other.sheets[0].opaque).toBeUndefined();
    // (the strict variant's names would not stand inside the writer's own root, so its elements are not kept)
    const strict = await read({ root: 'xmlns="http://purl.oclc.org/ooxml/spreadsheetml/main"', sheets: [{ tail: '<pageSetup orientation="landscape"/>' }] });
    expect(strict.sheets[0].opaque).toBeUndefined();
    expect(strict.sheets[0].cells.size).toBe(1);
  });

  it('an element over the length of one is a limit, and so is the extension budget', async () => {
    const big = `<headerFooter><oddHeader>${'x'.repeat(1024 * 1024)}</oddHeader></headerFooter>`;
    const r = await read({ sheets: [{ tail: big }] });
    expect(r.sheets[0].opaque).toBeUndefined();
    expect(r.limitLoss).toEqual([expect.objectContaining({ label: expect.stringContaining('kept as written that are over a limit'), where: ['S1'] })]);
    const small = await read({ sheets: [{ tail: '<headerFooter><oddHeader>abcdefghij</oddHeader></headerFooter>' }] }, { limits: { maxExtensionChars: 20 } });
    expect(small.sheets[0].opaque).toBeUndefined();
    expect(small.limitLoss?.[0]).toMatchObject({ count: 1 });
  });

  it('a part over the size of one, or all together, over the number of parts: the whole element is left out and counted as a limit', async () => {
    const files = { 'xl/drawings/d.xml': '<d/>', 'xl/drawings/_rels/d.xml.rels': relsXml([['rId1', 'image', '../media/a.png']]), 'xl/media/a.png': new Uint8Array(100) };
    const sheet = { tail: '<drawing r:id="rId1"/>', rels: [['rId1', 'drawing', '../drawings/d.xml'] as Rel] };
    for (const limits of [{ maxOpaquePartBytes: 50 }, { maxOpaqueTotalBytes: 50 }, { maxOpaqueParts: 1 }]) {
      const r = await read({ sheets: [sheet], files }, { limits });
      expect(r.opaque?.workbook.parts).toEqual([]);
      expect(r.sheets[0].opaque).toBeUndefined();
      expect(r.limitLoss).toEqual([expect.objectContaining({ id: 'xlsx.package.sizeLimit', label: expect.stringContaining('kept as written') })]);
      expect(r.opaqueDropped).toEqual([]);
    }
    const ok = await read({ sheets: [sheet], files });
    expect(names(ok)).toHaveLength(2);
  });

  it('notes and a legacy drawing: the notes\' own drawing is not a loss, one that also holds controls is, and so are controls elements', async () => {
    const notesRels: Rel[] = [['rId1', 'comments', '../comments1.xml'], ['rId2', 'vmlDrawing', '../drawings/vmlDrawing1.vml']];
    const comments = '<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>A</author></authors><commentList><comment ref="A1" authorId="0"><text><t>x</t></text></comment></commentList></comments>';
    const plain = await read({ sheets: [{ tail: '<legacyDrawing r:id="rId2"/>', rels: notesRels }], files: { 'xl/comments1.xml': comments, 'xl/drawings/vmlDrawing1.vml': '<xml><x:ClientData ObjectType="Note"/></xml>' } });
    expect(dropped(plain)).toEqual([]);
    expect(names(plain)).toEqual([]);
    const withControls = await read({
      sheets: [{ tail: '<legacyDrawing r:id="rId2"/><controls><control shapeId="1" r:id="rId3"/></controls>', rels: [...notesRels, ['rId3', 'ctrlProp', '../ctrlProps/c1.xml']] }],
      files: { 'xl/comments1.xml': comments, 'xl/drawings/vmlDrawing1.vml': '<xml><x:ClientData ObjectType="Note"/><x:ClientData ObjectType="Button"/></xml>', 'xl/ctrlProps/c1.xml': '<c/>' },
    });
    expect(dropped(withControls)).toEqual([['form controls in the legacy drawing', 'conflict', 'sheet "S1"'], ['controls', 'conflict', 'sheet "S1"']]);
    expect(names(withControls)).toEqual([]);
  });

  it('a legacy drawing of a sheet with notes whose markup cannot be read, or whose drawing is over the size of a part, is taken for the notes\' own', async () => {
    const comments = '<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>A</author></authors><commentList/></comments>';
    const notes: Rel[] = [['rId1', 'comments', '../comments1.xml'], ['rId2', 'vmlDrawing', '../drawings/vmlDrawing1.vml']];
    const files = { 'xl/comments1.xml': comments, 'xl/drawings/vmlDrawing1.vml': '<xml><x:ClientData ObjectType="Button"/></xml>' };
    const odd = await read({ sheets: [{ tail: '<legacyDrawing xmlns:r="urn:other" r:id="rId2"/>', rels: notes }], files });
    expect(dropped(odd)).toEqual([]);
    const big = await read({ sheets: [{ tail: '<legacyDrawing r:id="rId2"/>', rels: notes }], files }, { limits: { maxOpaquePartBytes: 10 } });
    expect(dropped(big)).toEqual([]);
    const external = await read({ sheets: [{ tail: '<legacyDrawing r:id="rId3"/>', rels: [...notes, ['rId3', 'vmlDrawing', 'file:///x.vml', 'External']] }], files });
    expect(dropped(external)).toEqual([]);
  });

  it('controls of a sheet with notes whose part is not in the package are left out too, and the relationship they name is not looked for twice', async () => {
    const comments = '<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>A</author></authors><commentList/></comments>';
    const r = await read({ sheets: [{ tail: '<controls><control r:id="rId3"/></controls>', rels: [['rId1', 'comments', '../comments1.xml'], ['rId3', 'ctrlProp', '../ctrlProps/gone.xml']] }], files: { 'xl/comments1.xml': comments } });
    expect(dropped(r)).toEqual([['controls', 'conflict', 'sheet "S1"']]);
  });

  it('controls and a legacy drawing are kept when the sheet has no notes, an mc:AlternateContent standing for what it wraps', async () => {
    const r = await read({
      sheets: [{
        tail: '<legacyDrawing r:id="rId1"/><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="x14"><controls><control shapeId="1" r:id="rId2"/></controls></mc:Choice></mc:AlternateContent>',
        rels: [['rId1', 'vmlDrawing', '../drawings/vmlDrawing1.vml'], ['rId2', 'ctrlProp', '../ctrlProps/c1.xml']],
      }],
      files: { 'xl/drawings/vmlDrawing1.vml': '<xml><br></xml>', 'xl/ctrlProps/c1.xml': '<c/>' },
    });
    expect(r.sheets[0].opaque?.fragments.map((f) => f.element)).toEqual(['legacyDrawing', 'controls']);
    expect(r.sheets[0].opaque?.fragments[1].xml).toMatch(/^<mc:AlternateContent/);
    expect(names(r)).toEqual(['xl/ctrlProps/c1.xml', 'xl/drawings/vmlDrawing1.vml']);
  });

  it('an mc:AlternateContent that wraps something else, or controls twice, is left out', async () => {
    const mc = (inner: string) => `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="x14">${inner}</mc:Choice></mc:AlternateContent>`;
    const r = await read({ sheets: [{ tail: `${mc('<pageSetup/>')}${mc('<controls/>')}${mc('<controls/>')}` }] });
    expect(r.sheets[0].opaque?.fragments.map((f) => f.element)).toEqual(['controls']);
    expect(dropped(r)).toEqual([['markup-compatibility block', 'invalid', 'sheet "S1"'], ['controls', 'invalid', 'sheet "S1"']]);
  });

  it('an element whose markup cannot be read for its relationships (a prefix that stands for two namespaces)', async () => {
    const r = await read({ sheets: [{ tail: '<extLst><ext xmlns:r="urn:other" r:id="rId1"/></extLst>' }] });
    expect(dropped(r)).toEqual([['extLst', 'invalid', 'sheet "S1"']]);
  });

  it('reports are kept one by one up to a number, then counted in one entry', async () => {
    const sheets = Array.from({ length: MAX_DROPPED + 30 }, () => ({ tail: '<drawing r:id="rId9"/>' }));
    const r = await read({ sheets });
    expect(r.opaqueDropped).toHaveLength(MAX_DROPPED + 1);
    expect(r.opaqueDropped?.[MAX_DROPPED]).toMatchObject({ what: 'more elements', count: 30 });
    // the warnings are capped the same way
    expect(r.warnings.filter((w) => /was not kept/.test(w)).length).toBeLessThan(40);
    expect(r.warnings.some((w) => /more warnings about kept content were left out/.test(w))).toBe(true);
  });
});

describe('the workbook\'s own elements', () => {
  it('keeps external references, pivot caches, protection, the ole size, custom views, extensions and the custom XML the relationships name', async () => {
    const r = await read({
      sheets: [{}],
      workbook: '<workbookProtection lockStructure="1"/><externalReferences><externalReference r:id="rId2"/></externalReferences><oleSize ref="A1:B2"/><customWorkbookViews><customWorkbookView name="v" guid="{1}" windowWidth="1"/></customWorkbookViews><pivotCaches><pivotCache cacheId="1" r:id="rId3"/></pivotCaches><extLst><ext uri="{B}"><x14:slicerCaches xmlns:x14="urn:x14"><x14:slicerCache r:id="rId4"/></x14:slicerCaches></ext></extLst>',
      workbookRels: [['rId2', 'externalLink', 'externalLinks/externalLink1.xml'], ['rId3', 'pivotCacheDefinition', 'pivotCache/pivotCacheDefinition1.xml'], ['rId4', 'http://schemas.microsoft.com/office/2007/relationships/slicerCache', 'slicerCaches/slicerCache1.xml'], ['rId5', 'customXml', '../customXml/item1.xml'], ['rId6', 'theme', 'theme/theme1.xml']],
      files: {
        'xl/externalLinks/externalLink1.xml': '<externalLink/>',
        'xl/externalLinks/_rels/externalLink1.xml.rels': relsXml([['rId1', 'externalLinkPath', 'Book2.xlsx', 'External']]),
        'xl/pivotCache/pivotCacheDefinition1.xml': '<pivotCacheDefinition/>',
        'xl/slicerCaches/slicerCache1.xml': '<s/>',
        'customXml/item1.xml': '<item/>',
        'xl/theme/theme1.xml': '<theme/>',
      },
    });
    const w = r.opaque!.workbook;
    expect(w.fragments.map((f) => f.element)).toEqual(['workbookProtection', 'externalReferences', 'oleSize', 'customWorkbookViews', 'pivotCaches', 'extLst']);
    expect(w.rels).toEqual([{ id: 'rId5', type: expect.stringMatching(/customXml$/), target: 'customXml/item1.xml' }]);
    expect(names(r)).toEqual(['customXml/item1.xml', 'xl/externalLinks/externalLink1.xml', 'xl/pivotCache/pivotCacheDefinition1.xml', 'xl/slicerCaches/slicerCache1.xml']);
    expect(w.parts.find((p) => p.name === 'xl/externalLinks/externalLink1.xml')?.rels).toEqual([{ id: 'rId1', type: expect.stringMatching(/externalLinkPath$/), target: 'Book2.xlsx', external: true }]);
  });

  it('an external link to a workbook by a file: address is left out like any other unsafe scheme (no reason to treat it differently was found)', async () => {
    const r = await read({
      sheets: [{}],
      workbook: '<externalReferences><externalReference r:id="rId2"/></externalReferences>',
      workbookRels: [['rId2', 'externalLink', 'externalLinks/externalLink1.xml']],
      files: { 'xl/externalLinks/externalLink1.xml': '<externalLink/>', 'xl/externalLinks/_rels/externalLink1.xml.rels': relsXml([['rId1', 'externalLinkPath', 'file:///C:/Users/a/Book2.xlsx', 'External']]) },
    });
    expect(r.opaque?.workbook.fragments).toEqual([]);
    expect(names(r)).toEqual([]);
    expect((r.opaqueDropped ?? []).map((d) => [d.what, d.reason])).toEqual([['externalReferences', 'invalid']]);
  });

  it('a repeated element is left out, a markup-compatibility block of the workbook is not kept, and a failing element or custom XML is told', async () => {
    const r = await read({
      sheets: [{}],
      workbook: '<oleSize ref="A1"/><oleSize ref="B2"/><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="x15"><x15ac:absPath xmlns:x15ac="urn:x"/></mc:Choice></mc:AlternateContent><externalReferences><externalReference r:id="rId9"/></externalReferences>',
      workbookRels: [['rId5', 'customXml', '../customXml/gone.xml']],
    });
    expect(r.opaque!.workbook.fragments.map((f) => f.element)).toEqual(['oleSize']);
    expect((r.opaqueDropped ?? []).map((d) => [d.what, d.reason])).toEqual([['oleSize', 'invalid'], ['externalReferences', 'invalid'], ['custom XML', 'invalid']]);
  });

  it('a custom XML relationship that an element names is that element\'s, not a part of its own', async () => {
    const r = await read({ sheets: [{}], workbook: '<extLst><ext uri="{C}"><q:p xmlns:q="urn:q" r:id="rId5"/></ext></extLst>', workbookRels: [['rId5', 'customXml', '../customXml/item1.xml']], files: { 'customXml/item1.xml': '<i/>' } });
    expect(r.opaque!.workbook.rels).toEqual([]);
    expect(r.opaque!.workbook.fragments[0].rels).toHaveLength(1);
  });
});
