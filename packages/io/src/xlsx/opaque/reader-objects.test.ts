import { detectXlsxLoss } from '../loss';
import { importXlsx } from '../reader';
import { MAIN_NS, REL_NS, relsXml, zipOf } from '../read/test-support';
import type { XlsxOpaqueObject } from '@b32nio/spindle-shared/export/xlsx';

// The objects of a sheet's drawing, through the reader: what the sheet's `opaque` says about them, the limits, and what is told.

const XDR = 'xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"';
const CT = '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="emf" ContentType="image/x-emf"/><Default Extension="svg" ContentType="image/svg+xml"/><Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/><Override PartName="/xl/drawings/drawing2.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/><Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/></Types>';
const be32 = (n: number): number[] => [(n >>> 24) & 255, (n >>> 16) & 255, (n >>> 8) & 255, n & 255];
const png = (w: number, h: number): Uint8Array => Uint8Array.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, ...be32(13), 0x49, 0x48, 0x44, 0x52, ...be32(w), ...be32(h), 8, 6, 0, 0, 0, 0, 0, 0, 0]);
const emf = (): Uint8Array => Uint8Array.from([1, 0, 0, 0, ...new Array<number>(36).fill(0), 0x20, 0x45, 0x4d, 0x46, 0, 0, 0, 0]);
const corner = (tag: string, c: number, r: number): string => `<xdr:${tag}><xdr:col>${c}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${r}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;
const pic = (rid: string, n: string): string => `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="${n}" descr="${n} alt"/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="${rid}"/></xdr:blipFill></xdr:pic>`;
const anchor = (c: number, inner: string): string => `<xdr:oneCellAnchor>${corner('from', c, 0)}<xdr:ext cx="100" cy="100"/>${inner}</xdr:oneCellAnchor>`;
const chartAnchor = (rid: string): string => `<xdr:twoCellAnchor>${corner('from', 0, 5)}${corner('to', 4, 12)}<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="3" name="Chart 1"/></xdr:nvGraphicFramePr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="${rid}"/></a:graphicData></a:graphic></xdr:graphicFrame></xdr:twoCellAnchor>`;

interface Drawing {
  anchors: string;
  rels: Array<[string, string, string]>;
}

async function book(drawings: Drawing[], media: Record<string, Uint8Array | string> = {}): Promise<Uint8Array> {
  const files: Record<string, string | Uint8Array> = {
    '[Content_Types].xml': CT,
    '_rels/.rels': relsXml([['rId1', 'officeDocument', 'xl/workbook.xml']]),
    'xl/workbook.xml': `<workbook ${MAIN_NS} ${REL_NS}><sheets>${drawings.map((_, i) => `<sheet name="S${i + 1}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('')}</sheets></workbook>`,
    'xl/_rels/workbook.xml.rels': relsXml(drawings.map((_, i): [string, string, string] => [`rId${i + 1}`, 'worksheet', `worksheets/sheet${i + 1}.xml`])),
    'xl/charts/chart1.xml': '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"/>',
  };
  drawings.forEach((d, i) => {
    files[`xl/worksheets/sheet${i + 1}.xml`] = `<worksheet ${MAIN_NS} ${REL_NS}><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><drawing r:id="rId1"/></worksheet>`;
    files[`xl/worksheets/_rels/sheet${i + 1}.xml.rels`] = relsXml([['rId1', 'drawing', `../drawings/drawing${i + 1}.xml`]]);
    files[`xl/drawings/drawing${i + 1}.xml`] = `<xdr:wsDr ${XDR}>${d.anchors}</xdr:wsDr>`;
    files[`xl/drawings/_rels/drawing${i + 1}.xml.rels`] = relsXml(d.rels);
  });
  return zipOf({ ...files, ...media });
}

const objects = (r: Awaited<ReturnType<typeof importXlsx>>, sheet = 0): XlsxOpaqueObject[] => r.sheets[sheet].opaque?.objects ?? [];

describe('the objects of a sheet’s drawing, through the reader', () => {
  it('reads each object with the verdict on its picture: drawn, a metafile, a missing part; the chart with its part', async () => {
    const r = await importXlsx(
      await book(
        [
          {
            anchors: anchor(0, pic('rId1', 'png')) + anchor(1, pic('rId2', 'emf')) + anchor(2, pic('rId9', 'gone')) + anchor(3, pic('rId3', 'svg')) + chartAnchor('rId4'),
            rels: [['rId1', 'image', '../media/a.png'], ['rId2', 'image', '../media/b.emf'], ['rId3', 'image', '../media/c.svg'], ['rId4', 'chart', '../charts/chart1.xml']],
          },
        ],
        { 'xl/media/a.png': png(10, 20), 'xl/media/b.emf': emf(), 'xl/media/c.svg': '<svg xmlns="http://www.w3.org/2000/svg" width="4" height="4"/>' }
      )
    );
    const list = objects(r);
    expect(list.map((o) => [o.kind, o.name, o.image])).toEqual([
      ['image', 'png', { format: 'png', width: 10, height: 20, shown: true }],
      ['image', 'emf', { format: 'emf', shown: false, why: 'format' }],
      ['image', 'gone', { format: 'unknown', shown: false, why: 'missing' }],
      ['image', 'svg', { format: 'svg', shown: true }],
      ['chart', 'Chart 1', undefined],
    ]);
    expect(list[0].parts).toEqual(['xl/media/a.png']);
    expect(list[4].parts).toEqual(['xl/charts/chart1.xml']);
    expect(r.sheets[0].opaque?.objectsRest).toBe(0);
    expect(r.limitLoss ?? []).toEqual([]);
    expect(r.opaqueDropped).toEqual([]);
  });

  it('tells a picture that a limit stops, once for each cause, and keeps it as a placeholder', async () => {
    const small = { 'xl/media/a.png': png(10, 10), 'xl/media/b.png': png(10_000, 10_000), 'xl/media/c.png': png(0, 4) };
    const rels: Array<[string, string, string]> = [['rId1', 'image', '../media/a.png'], ['rId2', 'image', '../media/b.png'], ['rId3', 'image', '../media/c.png']];
    const anchors = anchor(0, pic('rId1', 'ok')) + anchor(1, pic('rId2', 'bomb')) + anchor(2, pic('rId3', 'flat')) + anchor(3, pic('rId1', 'second'));
    const r = await importXlsx(await book([{ anchors, rels }], small), { limits: { maxImages: 1 } });
    expect(objects(r).map((o) => [o.name, o.image?.shown, o.image?.why])).toEqual([['ok', true, undefined], ['bomb', false, 'size'], ['flat', false, 'size'], ['second', false, 'count']]);
    expect(r.limitLoss).toEqual([expect.objectContaining({ id: 'xlsx.package.sizeLimit', label: expect.stringMatching(/picture/), count: 2, state: 'kept' })]);
    // (the picture of zero pixels is not over a limit: the detector tells it, as a picture that is kept and not drawn)
    expect(r.warnings.filter((w) => /not drawn/.test(w))).toHaveLength(2);
    const bytes = await importXlsx(await book([{ anchors, rels }], small), { limits: { maxImageBytes: 30, maxImageTotalBytes: 10_000 } });
    expect(objects(bytes).map((o) => o.image?.why)).toEqual(['bytes', 'size', 'size', 'bytes']);
  });

  it('names a picture that a limit stops by its image part when the file gives it no name', async () => {
    const unnamed = `<xdr:oneCellAnchor>${corner('from', 0, 0)}<xdr:ext cx="1" cy="1"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2"/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId1"/></xdr:blipFill></xdr:pic></xdr:oneCellAnchor>`;
    const r = await importXlsx(await book([{ anchors: unnamed, rels: [['rId1', 'image', '../media/a.png']] }], { 'xl/media/a.png': png(5, 5) }), { limits: { maxImages: 0 } });
    expect(r.warnings.some((w) => /xl\/media\/a\.png is not drawn/.test(w))).toBe(true);
  });

  it('keeps no more objects than the limit over the workbook (the sheets draw on one budget), and tells the rest', async () => {
    const d: Drawing = { anchors: anchor(0, pic('rId1', 'a')) + anchor(1, pic('rId1', 'b')) + anchor(2, pic('rId1', 'c')), rels: [['rId1', 'image', '../media/a.png']] };
    const r = await importXlsx(await book([d, d], { 'xl/media/a.png': png(1, 1) }), { limits: { maxObjects: 4 } });
    expect(objects(r, 0)).toHaveLength(3);
    expect(objects(r, 1)).toHaveLength(1);
    expect(r.sheets[1].opaque?.objectsRest).toBe(2);
    expect(r.limitLoss).toEqual([expect.objectContaining({ id: 'xlsx.package.sizeLimit', label: 'drawing object(s) not modelled', count: 2, state: 'kept', where: ['sheet "S2"'] })]);
    expect(r.warnings.some((w) => /2 drawing objects were not modelled/.test(w))).toBe(true);
  });

  it('counts the anchors of a drawing that is not UTF-8 as left where they are, and reads none of them', async () => {
    const text = `<xdr:wsDr ${XDR}>${anchor(0, pic('rId1', 'a')) + anchor(1, pic('rId1', 'b'))}</xdr:wsDr>`;
    const wide = new Uint8Array(2 + text.length * 2);
    wide.set([0xff, 0xfe]);
    for (let i = 0; i < text.length; i++) wide[2 + i * 2] = text.charCodeAt(i);
    const zip = await book([{ anchors: '', rels: [['rId1', 'image', '../media/a.png']] }], { 'xl/media/a.png': png(1, 1), 'xl/drawings/drawing1.xml': wide });
    const r = await importXlsx(zip);
    expect(objects(r)).toEqual([]);
    expect(r.sheets[0].opaque?.objectsRest).toBe(2);
    expect(r.sheets[0].opaque?.fragments.map((f) => f.element)).toEqual(['drawing']);
  });

  it('reads a drawing that begins with a byte order mark, with offsets that count it', async () => {
    const text = `${String.fromCharCode(0xfeff)}<xdr:wsDr ${XDR}>${anchor(0, pic('rId1', 'a'))}</xdr:wsDr>`;
    const zip = await book([{ anchors: '', rels: [['rId1', 'image', '../media/a.png']] }], { 'xl/media/a.png': png(1, 1), 'xl/drawings/drawing1.xml': new TextEncoder().encode(text) });
    const r = await importXlsx(zip);
    const span = objects(r)[0].spans.from as { start: number; end: number };
    expect(text.slice(span.start, span.end)).toMatch(/^<xdr:from>.*<\/xdr:from>$/);
  });

  it('keeps no objects for a sheet whose drawing has no anchors, and for a drawing the sheet’s relationship does not reach', async () => {
    const r = await importXlsx(await book([{ anchors: '<xdr:unknown/>', rels: [] }]));
    expect(r.sheets[0].opaque?.objects).toBeUndefined();
    expect(r.sheets[0].opaque?.objectsRest).toBe(0);
  });
});

// A picture is drawn when the reader models it, and the loss detector must say the same: every picture is drawn or told (xlsx.images), never neither. Each case is one picture anchor written
// in a way the reader had to learn to read, or cannot: the reader's objects and the detector's count must add up to the one picture.
describe('every picture is drawn or told, by the reader and the detector alike', () => {
  const offsets = (from: string): string => `<xdr:oneCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>${from}</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>${from}</xdr:rowOff></xdr:from><xdr:ext cx="100" cy="100"/>${pic('rId1', 'p')}</xdr:oneCellAnchor>`;
  const choice = (inner: string, fallback = ''): string => `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="a14">${inner}</mc:Choice>${fallback === '' ? '' : `<mc:Fallback>${fallback}</mc:Fallback>`}</mc:AlternateContent>`;
  const NS = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
  const ctWithout = CT.replace('<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>', '');
  const cases: Array<[string, string, { drawn: number; told: number; rest: number }, Record<string, string> | undefined]> = [
    ['a negative offset into the cell', offsets('-500'), { drawn: 1, told: 0, rest: 0 }, undefined],
    ['a picture in the Choice of markup compatibility', choice(anchor(0, pic('rId1', 'p')), anchor(0, pic('rId1', 'p'))), { drawn: 1, told: 0, rest: 0 }, undefined],
    ['a picture only in the Fallback', `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Fallback>${anchor(0, pic('rId1', 'p'))}</mc:Fallback></mc:AlternateContent>`, { drawn: 1, told: 0, rest: 0 }, undefined],
    ['an absolute anchor at a negative position', `<xdr:absoluteAnchor><xdr:pos x="-9525" y="-9525"/><xdr:ext cx="100" cy="100"/>${pic('rId1', 'p')}</xdr:absoluteAnchor>`, { drawn: 1, told: 0, rest: 0 }, undefined],
    ['a one-cell anchor with no extent', `<xdr:oneCellAnchor>${corner('from', 0, 0)}${pic('rId1', 'p')}</xdr:oneCellAnchor>`, { drawn: 0, told: 1, rest: 1 }, undefined],
    ['a corner that is not a number', `<xdr:oneCellAnchor><xdr:from><xdr:col>x</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="1" cy="1"/>${pic('rId1', 'p')}</xdr:oneCellAnchor>`, { drawn: 0, told: 1, rest: 1 }, undefined],
    ['a drawing whose content type is not the drawing type', anchor(0, pic('rId1', 'p')), { drawn: 1, told: 0, rest: 0 }, { '[Content_Types].xml': ctWithout }],
    ['an anchor of another namespace that has the same local name', `<foo:oneCellAnchor xmlns:foo="urn:x"><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="1" cy="1"/>${pic('rId1', 'p')}</foo:oneCellAnchor>`, { drawn: 0, told: 1, rest: 0 }, undefined],
    ['an anchor in the drawing namespace under another prefix', `<foo:oneCellAnchor xmlns:foo="${NS}"><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="1" cy="1"/>${pic('rId1', 'p')}</foo:oneCellAnchor>`, { drawn: 1, told: 0, rest: 0 }, undefined],
    ['a picture in a group', `<xdr:oneCellAnchor>${corner('from', 0, 0)}<xdr:ext cx="1" cy="1"/><xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="9" name="G"/></xdr:nvGrpSpPr>${pic('rId1', 'p')}</xdr:grpSp></xdr:oneCellAnchor>`, { drawn: 0, told: 1, rest: 0 }, undefined],
  ];
  it.each(cases)('%s', async (_name, anchors, want, extra) => {
    const zip = await book([{ anchors, rels: [['rId1', 'image', '../media/a.png']] }], { 'xl/media/a.png': png(10, 10), ...extra });
    const r = await importXlsx(zip);
    const drawn = objects(r).filter((o) => o.kind === 'image' && o.image?.shown === true).length;
    const detected = (await detectXlsxLoss(zip)).items.find((i) => i.id === 'xlsx.images');
    expect({ drawn, told: detected?.count ?? 0, rest: r.sheets[0].opaque?.objectsRest }).toEqual(want);
  });

  it('a header that gives no pixels is a placeholder that is no limit: the picture of a cut PNG header is not drawn and is not counted under the picture limit, and the detector tells it', async () => {
    const cut = Uint8Array.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 13, 0x49, 0x44, 0x41, 0x54, 0, 0, 0, 2, 0, 0, 0, 2, 8, 6, 0, 0, 0]);
    const zip = await book([{ anchors: anchor(0, pic('rId1', 'cut')), rels: [['rId1', 'image', '../media/cut.png']] }], { 'xl/media/cut.png': cut });
    const r = await importXlsx(zip);
    expect(objects(r)[0].image).toEqual({ format: 'png', shown: false, why: 'size' });
    expect(r.limitLoss ?? []).toEqual([]);
    expect(r.warnings.filter((w) => /not drawn/.test(w))).toEqual([]);
    expect((await detectXlsxLoss(zip)).items.find((i) => i.id === 'xlsx.images')).toMatchObject({ count: 1, state: 'kept' });
  });

  it('a sheet whose drawing relationship is not of the drawing kind and whose part is not of the drawing content type has its drawing kept and no object read from it (nothing to read it as): no throw, no object', async () => {
    const ctNone = CT.replace('<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>', '');
    const zip = await book([{ anchors: anchor(0, pic('rId1', 'p')), rels: [['rId1', 'image', '../media/a.png']] }], { 'xl/media/a.png': png(4, 4), '[Content_Types].xml': ctNone, 'xl/worksheets/_rels/sheet1.xml.rels': relsXml([['rId1', 'chart', '../drawings/drawing1.xml']]) });
    const r = await importXlsx(zip);
    expect(objects(r)).toEqual([]);
  });

  it('tells the pictures of a drawing that is not UTF-8 (none is read, so none is drawn)', async () => {
    const text = `<xdr:wsDr ${XDR}>${anchor(0, pic('rId1', 'a'))}${anchor(1, pic('rId1', 'b'))}</xdr:wsDr>`;
    const wide = new Uint8Array(2 + text.length * 2);
    wide.set([0xff, 0xfe]);
    for (let i = 0; i < text.length; i++) wide[2 + i * 2] = text.charCodeAt(i);
    const zip = await book([{ anchors: '', rels: [['rId1', 'image', '../media/a.png']] }], { 'xl/media/a.png': png(1, 1), 'xl/drawings/drawing1.xml': wide });
    expect(objects(await importXlsx(zip))).toEqual([]);
    expect((await detectXlsxLoss(zip)).items.find((i) => i.id === 'xlsx.images')).toMatchObject({ count: 2, state: 'kept' });
  });
});

describe('what a picture may cost the view that draws it: SVG and the total of all the pictures', () => {
  const distinct = (i: number, w: number, h: number): Uint8Array => {
    const p = png(w, h);
    p[26] = i & 255;
    p[27] = i >> 8;
    return p;
  };
  const NESTED = `<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink" width="4" height="4"><image width="60000" height="60000" xlink:href="data:image/png;base64,${Buffer.from(png(60_000, 60_000)).toString('base64')}"/></svg>`;

  it('an SVG that holds a PNG with a header of 60,000 x 60,000 is a placeholder (not drawn, not a limit), kept as written, and the detector tells it as a picture that is kept and not drawn', async () => {
    const zip = await book([{ anchors: anchor(0, pic('rId1', 'nested')) + anchor(1, pic('rId2', 'plain')), rels: [['rId1', 'image', '../media/n.svg'], ['rId2', 'image', '../media/p.svg']] }], { 'xl/media/n.svg': NESTED, 'xl/media/p.svg': '<svg xmlns="http://www.w3.org/2000/svg" width="4" height="4"/>' });
    const r = await importXlsx(zip);
    expect(objects(r).map((o) => o.image)).toEqual([{ format: 'svg', shown: false, why: 'unsafe' }, { format: 'svg', shown: true }]);
    expect(r.limitLoss ?? []).toEqual([]);
    expect(r.opaqueParts?.some((p) => p.bytes.length === NESTED.length)).toBe(true);
    expect((await detectXlsxLoss(zip)).items.find((i) => i.id === 'xlsx.images')).toMatchObject({ count: 1, state: 'kept', effect: expect.stringMatching(/does not pass the allow-list parse.*filters are refused.*An SVG that passes is drawn/) });
  });

  it('an SVG over 256 KiB is a placeholder too', async () => {
    const big = `<svg xmlns="http://www.w3.org/2000/svg"><rect width="1" height="1"/>${' '.repeat(262_144)}</svg>`;
    const r = await importXlsx(await book([{ anchors: anchor(0, pic('rId1', 'big')), rels: [['rId1', 'image', '../media/big.svg']] }], { 'xl/media/big.svg': big }));
    expect(objects(r)[0].image).toEqual({ format: 'svg', shown: false, why: 'unsafe' });
  });

  it('pictures that each pass the limit of one picture but are over the total (maxImageTotalPixels): the first fit, a part named twice counts once, the rest are placeholders and are told under the picture limit item', async () => {
    const media: Record<string, Uint8Array> = {};
    const rels: Array<[string, string, string]> = [];
    let anchors = '';
    // five distinct pictures of 4,500 x 4,500 (20,250,000 pixels): three fit in 64,000,000, and the first one is named by a second anchor
    for (let i = 0; i < 5; i++) {
      media[`xl/media/p${i}.png`] = distinct(i, 4500, 4500);
      rels.push([`rId${i + 1}`, 'image', `../media/p${i}.png`]);
      anchors += anchor(i, pic(`rId${i + 1}`, `p${i}`));
    }
    anchors += anchor(5, pic('rId1', 'again'));
    const r = await importXlsx(await book([{ anchors, rels }], media));
    expect(objects(r).map((o) => [o.name, o.image?.shown, o.image?.why])).toEqual([['p0', true, undefined], ['p1', true, undefined], ['p2', true, undefined], ['p3', false, 'size'], ['p4', false, 'size'], ['again', true, undefined]]);
    expect(r.limitLoss).toEqual([expect.objectContaining({ id: 'xlsx.package.sizeLimit', label: expect.stringMatching(/picture/), count: 2, state: 'kept', effect: expect.stringMatching(/maxImageTotalPixels \(64000000\)/) })]);
    const lower = await importXlsx(await book([{ anchors, rels }], media), { limits: { maxImageTotalPixels: 20_250_000 } });
    expect(objects(lower).filter((o) => o.image?.shown).length).toBe(2);
  });
});
