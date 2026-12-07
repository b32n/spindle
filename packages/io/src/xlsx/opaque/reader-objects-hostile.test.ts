import JSZip from 'jszip';
import { resolve } from 'node:path';
import { DETECT_PROBE, describeHeavy, importInChild, runChild, SURVIVED, survived } from '../read/hostile/child';
import { MAIN_NS, REL_NS, relsXml } from '../read/test-support';

// Hostile drawings (S16), imported in child processes with a limited heap and a time limit: memory and time are facts a process proves by surviving, not numbers read in this process (they
// differ by Node version and by when the collector ran). What is asserted is what the import gave: counts, the loss items, what was left out.

const XDR = 'xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"';
const CT = '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="svg" ContentType="image/svg+xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="jpg" ContentType="image/jpeg"/><Default Extension="gif" ContentType="image/gif"/><Default Extension="webp" ContentType="image/webp"/><Default Extension="bmp" ContentType="image/bmp"/><Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/><Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/></Types>';
const be32 = (n: number): number[] => [(n >>> 24) & 255, (n >>> 16) & 255, (n >>> 8) & 255, n & 255];
const png = (w: number, h: number): Uint8Array => Uint8Array.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, ...be32(13), 0x49, 0x48, 0x44, 0x52, ...be32(w), ...be32(h), 8, 6, 0, 0, 0, 0, 0, 0, 0]);
const pic = (rid: string): string => `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="p" descr="d"/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="${rid}"/></xdr:blipFill></xdr:pic>`;
const corner = (tag: string, c: number | string, r: number | string): string => `<xdr:${tag}><xdr:col>${c}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${r}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;

async function book(drawing: string, extra: Record<string, string | Uint8Array> = {}, drawingRels = [['rId1', 'image', '../media/a.png']] as Array<[string, string, string]>): Promise<Uint8Array> {
  const zip = new JSZip();
  const files: Record<string, string | Uint8Array> = {
    '[Content_Types].xml': CT,
    '_rels/.rels': relsXml([['rId1', 'officeDocument', 'xl/workbook.xml']]),
    'xl/workbook.xml': `<workbook ${MAIN_NS} ${REL_NS}><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    'xl/_rels/workbook.xml.rels': relsXml([['rId1', 'worksheet', 'worksheets/sheet1.xml']]),
    'xl/worksheets/sheet1.xml': `<worksheet ${MAIN_NS} ${REL_NS}><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><drawing r:id="rId1"/></worksheet>`,
    'xl/worksheets/_rels/sheet1.xml.rels': relsXml([['rId1', 'drawing', '../drawings/drawing1.xml']]),
    'xl/drawings/drawing1.xml': `<xdr:wsDr ${XDR}>${drawing}</xdr:wsDr>`,
    'xl/drawings/_rels/drawing1.xml.rels': relsXml(drawingRels),
    'xl/media/a.png': png(10, 10),
    ...extra,
  };
  for (const [name, content] of Object.entries(files)) zip.file(name, content);
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE', compressionOptions: { level: 9 } });
}

describeHeavy('hostile drawings, in child processes', () => {
  it('30,000 anchors in one drawing under a limit of 10,000 objects: 10,000 are objects, the rest stay as anchors, counted; the child survives in a small heap', async () => {
    const anchor = (i: number): string => `<xdr:oneCellAnchor>${corner('from', i % 100, Math.floor(i / 100))}<xdr:ext cx="10" cy="10"/>${pic('rId1')}</xdr:oneCellAnchor>`;
    const bytes = await book(Array.from({ length: 30_000 }, (_, i) => anchor(i)).join(''));
    expect(bytes.length).toBeLessThan(20 * 1024 * 1024);
    const run = importInChild(bytes, { heapMb: 1024, timeoutMs: 240_000, limits: { maxObjects: 10_000 } });
    expect(survived(run)).toEqual(SURVIVED);
    expect(run.probe.objects).toMatchObject({ count: 10_000, rest: 20_000 });
    expect(run.probe.limitLoss).toEqual(expect.arrayContaining([expect.objectContaining({ id: 'xlsx.package.sizeLimit', label: 'drawing object(s) not modelled', count: 20_000, state: 'kept' })]));
    // (the warnings do not grow with the file)
    expect(run.probe.warnings).toBeLessThan(10);
  });

  it('the image sniffer on a megabyte of comments, and on SVGs of the most bytes that are nothing but comments, elements, nesting, long values, parentheses or white space: each answers at once, in a small heap (the allow-list parse is one forward pass), the ones over the element or depth limits are refused, and an SVG of megabytes is refused by its size before it is read', () => {
    const run = runChild<Record<string, { format: string; refused?: string; ms: number }>>(resolve(__dirname, '../read/hostile/sniff-probe.ts'), [], { heapMb: 128, timeoutMs: 30_000 });
    expect({ status: run.status, signal: run.signal }).toEqual({ status: 0, signal: null });
    expect(run.out.comments).toMatchObject({ format: 'unknown' });
    for (const name of ['svgComments', 'svgOpenComments', 'svgRects', 'svgDeep', 'svgLetters', 'svgParens', 'svgSpaces', 'svgUrls']) expect([name, run.out[name].format]).toEqual([name, 'svg']);
    // (drawn: comments are skipped, a long value of letters, white space and a few thousand elements are plain)
    for (const name of ['svgComments', 'svgLetters', 'svgSpaces']) expect([name, run.out[name].refused]).toEqual([name, undefined]);
    // (not drawn: comments that never end, more elements than the limit, nesting past it, a run of parentheses that is no function, 4,000 references to a gradient that is not there: over the limit of references)
    for (const name of ['svgOpenComments', 'svgRects', 'svgDeep', 'svgParens', 'svgUrls']) expect([name, run.out[name].refused]).toEqual([name, 'active']);
    expect(run.out.svgOver).toEqual({ format: 'svg', refused: 'bytes', ms: expect.any(Number) });
    // (what the child took is generous: a second each; a quadratic scan of 256 KiB takes minutes)
    for (const r of Object.values(run.out)) expect(r.ms).toBeLessThan(1_000);
  });

  it('a limit that is not a number (NaN, which a child gets as null) does not take the cap away: 30,000 anchors under the default of 20,000 objects give 20,000 objects and 10,000 anchors that stay', async () => {
    const anchor = (i: number): string => `<xdr:oneCellAnchor>${corner('from', i % 100, Math.floor(i / 100))}<xdr:ext cx="10" cy="10"/>${pic('rId1')}</xdr:oneCellAnchor>`;
    const bytes = await book(Array.from({ length: 30_000 }, (_, i) => anchor(i)).join(''));
    const run = importInChild(bytes, { heapMb: 1024, timeoutMs: 240_000, limits: { maxObjects: Number.NaN, maxImages: undefined } });
    expect(survived(run)).toEqual(SURVIVED);
    expect(run.probe.objects).toMatchObject({ count: 20_000, rest: 10_000 });
  });

  it('a drawing of over 16 MB that is a few hundred KB of zip (200,000 anchors) is refused by the ratio of the part, before anything of it is read', async () => {
    const anchor = `<xdr:oneCellAnchor>${corner('from', 1, 1)}<xdr:ext cx="10" cy="10"/>${pic('rId1')}</xdr:oneCellAnchor>`;
    const bytes = await book(anchor.repeat(200_000));
    expect(bytes.length).toBeLessThan(2 * 1024 * 1024);
    const run = importInChild(bytes, { heapMb: 512, timeoutMs: 120_000 });
    expect(run.signal).toBeNull();
    expect(run.status).toBe(1);
    expect(run.probe.errorCode).toBeDefined();
    expect(run.probe.error).toMatch(/compression ratio/);
  });

  it('2,000 pictures whose headers say 60,000 by 60,000 pixels (a few bytes each): none is drawn, they are placeholders, and the cut is told', async () => {
    const anchors = Array.from({ length: 2_000 }, (_, i) => `<xdr:oneCellAnchor>${corner('from', 0, i)}<xdr:ext cx="10" cy="10"/>${pic('rId1')}</xdr:oneCellAnchor>`).join('');
    const run = importInChild(await book(anchors, { 'xl/media/a.png': png(60_000, 60_000) }), { heapMb: 512, timeoutMs: 120_000 });
    expect(survived(run)).toEqual(SURVIVED);
    expect(run.probe.objects).toMatchObject({ count: 2_000, shown: 0 });
    expect(run.probe.limitLoss).toEqual([expect.objectContaining({ label: expect.stringMatching(/picture/), count: 2_000, state: 'kept' })]);
  });

  it('200 distinct pictures of 4,500 x 4,500 (a few bytes each, one byte apart): each passes the limit of one picture, the total does not: three are drawn, 197 are placeholders and told, and the child survives', async () => {
    const media: Record<string, Uint8Array> = {};
    const rels: Array<[string, string, string]> = [];
    let anchors = '';
    for (let i = 0; i < 200; i++) {
      const p = png(4500, 4500);
      p[26] = i;
      media[`xl/media/p${i}.png`] = p;
      rels.push([`rId${i + 1}`, 'image', `../media/p${i}.png`]);
      anchors += `<xdr:oneCellAnchor>${corner('from', 0, i)}<xdr:ext cx="10" cy="10"/>${pic(`rId${i + 1}`)}</xdr:oneCellAnchor>`;
    }
    const run = importInChild(await book(anchors, media, rels), { heapMb: 512, timeoutMs: 120_000 });
    expect(survived(run)).toEqual(SURVIVED);
    expect(run.probe.objects).toMatchObject({ count: 200, shown: 3 });
    expect(run.probe.limitLoss).toEqual([expect.objectContaining({ id: 'xlsx.package.sizeLimit', label: expect.stringMatching(/picture/), count: 197, state: 'kept' })]);
  });

  it('an SVG that holds a PNG whose header says 60,000 x 60,000 as a data URL, named by 2,000 anchors: it is a placeholder, told as a picture kept and not drawn, and the child survives', async () => {
    const svg = `<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink"><image width="60000" height="60000" xlink:href="data:image/png;base64,${Buffer.from(png(60_000, 60_000)).toString('base64')}"/></svg>`;
    const anchors = Array.from({ length: 2_000 }, (_, i) => `<xdr:oneCellAnchor>${corner('from', 0, i)}<xdr:ext cx="10" cy="10"/>${pic('rId1')}</xdr:oneCellAnchor>`).join('');
    const run = importInChild(await book(anchors, { 'xl/media/a.svg': svg }, [['rId1', 'image', '../media/a.svg']]), { heapMb: 512, timeoutMs: 120_000 });
    expect(survived(run)).toEqual(SURVIVED);
    expect(run.probe.objects).toMatchObject({ count: 2_000, shown: 0 });
    expect(run.probe.limitLoss ?? []).toEqual([]);
    const told = importInChild(await book(anchors, { 'xl/media/a.svg': svg }, [['rId1', 'image', '../media/a.svg']]), { heapMb: 512, timeoutMs: 120_000, script: DETECT_PROBE });
    expect((told.probe as unknown as { items: Array<[string, number]> }).items).toEqual(expect.arrayContaining([['xlsx.images', 2_000]]));
  });

  it('a picture of 15 MB that is zeros (a few KB of zip), named by 5,000 anchors: it is a placeholder for what it is and for its size, not read more than once', async () => {
    const anchors = Array.from({ length: 5_000 }, (_, i) => `<xdr:oneCellAnchor>${corner('from', 0, i)}<xdr:ext cx="10" cy="10"/>${pic('rId1')}</xdr:oneCellAnchor>`).join('');
    const bomb = new Uint8Array(15 * 1024 * 1024);
    bomb.set(png(2, 2));
    const bytes = await book(anchors, { 'xl/media/a.png': bomb });
    expect(bytes.length).toBeLessThan(200_000);
    const run = importInChild(bytes, { heapMb: 512, timeoutMs: 120_000 });
    expect(survived(run)).toEqual(SURVIVED);
    // (over maxImageBytes: not drawn; kept as the part it is)
    expect(run.probe.objects).toMatchObject({ count: 5_000, shown: 0 });
  });

  it('anchors nested 5,000 deep: the drawing is not well-formed within the depth cap, it is left out whole and told, and nothing runs away', async () => {
    const nested = `${'<xdr:grpSp>'.repeat(5_000)}${'</xdr:grpSp>'.repeat(5_000)}`;
    const run = importInChild(await book(`<xdr:oneCellAnchor>${corner('from', 0, 0)}<xdr:ext cx="1" cy="1"/>${nested}</xdr:oneCellAnchor>`), { heapMb: 512, timeoutMs: 120_000 });
    expect(survived(run)).toEqual(SURVIVED);
    expect(run.probe.objects).toMatchObject({ count: 0, rest: 0 });
    expect(run.probe.opaque.dropped).toBeGreaterThan(0);
  });

  it('relationships that point at the drawing itself, at each other and at the sheet: nothing is followed twice, and the drawing is left out whole and told', async () => {
    const run = importInChild(
      await book(`<xdr:twoCellAnchor>${corner('from', 0, 0)}${corner('to', 1, 1)}${pic('rId1')}</xdr:twoCellAnchor>`, { 'xl/drawings/_rels/drawing1.xml.rels': relsXml([['rId1', 'image', '../media/a.png'], ['rId2', 'package', 'drawing1.xml'], ['rId3', 'worksheet', '../worksheets/sheet1.xml']]) }),
      { heapMb: 512, timeoutMs: 120_000 }
    );
    expect(survived(run)).toEqual(SURVIVED);
    // (the drawing names the sheet and itself: a part belongs to one element, so the whole drawing is left out and told; no part is kept and no object is modelled)
    expect(run.probe.opaque).toEqual({ parts: 0, bytes: 0, dropped: 1, fragments: 0 });
    expect(run.probe.objects).toMatchObject({ count: 0, shown: 0 });
  });

  it('30,000 anchors with corners, offsets and extents that are not valid (negative, NaN, huge, past the sheet): none is an object, all are counted as anchors that stay, and the child survives', async () => {
    const bad = [
      `<xdr:twoCellAnchor>${corner('from', -1, 0)}${corner('to', 1, 1)}${pic('rId1')}</xdr:twoCellAnchor>`,
      `<xdr:twoCellAnchor>${corner('from', 'NaN', 0)}${corner('to', 1, 1)}${pic('rId1')}</xdr:twoCellAnchor>`,
      `<xdr:oneCellAnchor>${corner('from', 99999999, 99999999)}<xdr:ext cx="1" cy="1"/>${pic('rId1')}</xdr:oneCellAnchor>`,
      `<xdr:oneCellAnchor>${corner('from', 0, 0)}<xdr:ext cx="-5" cy="99999999999"/>${pic('rId1')}</xdr:oneCellAnchor>`,
    ];
    const run = importInChild(await book(Array.from({ length: 30_000 }, (_, i) => bad[i % 4]).join('')), { heapMb: 1024, timeoutMs: 240_000 });
    expect(survived(run)).toEqual(SURVIVED);
    expect(run.probe.objects).toMatchObject({ count: 0, rest: 30_000 });
  });

  it('pictures whose header cannot be read, a JPEG padded between its segments with a frame of 16000 x 16000 and a cut header of each raster format: none is drawn, each cut is told, and the child survives', async () => {
    const le16 = (n: number): number[] => [n & 255, (n >>> 8) & 255];
    const le32 = (n: number): number[] => [n & 255, (n >>> 8) & 255, (n >>> 16) & 255, (n >>> 24) & 255];
    const be16 = (n: number): number[] => [(n >>> 8) & 255, n & 255];
    const ascii = (t: string): number[] => [...t].map((c) => c.charCodeAt(0));
    const sof = (w: number, h: number): number[] => [0xff, 0xc0, ...be16(11), 8, ...be16(h), ...be16(w), 3, 0, 0, 0];
    const media: Record<string, Uint8Array> = {
      // (the DQT, then 4F bytes where a marker should be, as in fixtures/xlsx/grid-objects.xlsx, then a frame a decoder reads: 256 million pixels in 30 bytes)
      'xl/media/padded.jpg': Uint8Array.from([0xff, 0xd8, 0xff, 0xdb, ...be16(4), 1, 2, 0x4f, 0x4f, 0x4f, ...sof(16000, 16000)]),
      'xl/media/chunks.png': Uint8Array.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, ...be32(13), ...ascii('IDAT'), ...be32(60000), ...be32(60000), 8, 6, 0, 0, 0]),
      'xl/media/cut.jpg': Uint8Array.from([0xff, 0xd8, 0xff, 0xe0, ...be16(2), 0x4f]),
      'xl/media/cut.gif': Uint8Array.from([...ascii('GIF89a'), ...le16(60000)]),
      'xl/media/cut.webp': Uint8Array.from([...ascii('RIFF'), ...le32(4), ...ascii('WEBPVP8X'), ...le32(10), 0, 0]),
      'xl/media/cut.bmp': Uint8Array.from([...ascii('BM'), ...le32(100), 0, 0, 0, 0, ...le32(26), ...le32(13), 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]),
    };
    const names = Object.keys(media);
    const anchors = names.map((_, i) => `<xdr:oneCellAnchor>${corner('from', 0, i)}<xdr:ext cx="10" cy="10"/>${pic(`rId${i + 1}`)}</xdr:oneCellAnchor>`).join('');
    const rels = names.map((n, i): [string, string, string] => [`rId${i + 1}`, 'image', `../${n.slice(3)}`]);
    const run = importInChild(await book(anchors, media, rels), { heapMb: 512, timeoutMs: 120_000 });
    expect(survived(run)).toEqual(SURVIVED);
    expect(run.probe.objects).toMatchObject({ count: names.length, shown: 0 });
    // (only the padded JPEG, whose frame the sniffer finds, is over the pixel limit: the five cut headers give no pixels and are no limit; the detector tells the five cut headers (xlsx.images) and the reader tells the padded JPEG (sizeLimit))
    expect(run.probe.limitLoss).toEqual([expect.objectContaining({ id: 'xlsx.package.sizeLimit', label: expect.stringMatching(/picture/), count: 1, state: 'kept' })]);
    const told = importInChild(await book(anchors, media, rels), { heapMb: 512, timeoutMs: 120_000, script: DETECT_PROBE });
    expect(survived(told)).toEqual(SURVIVED);
    expect((told.probe as unknown as { items: Array<[string, number]> }).items).toEqual(expect.arrayContaining([['xlsx.images', names.length - 1]]));
  });
});
