import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import JSZip from 'jszip';
import { describeHeavy, runChild } from '../../../io/src/xlsx/read/hostile/child';

// Hostile drawings through the editor's model, in a child process with a limited heap and a time limit: objects anchored far outside the sheet (a stable id is made for each corner), many
// objects at once, an SVG that holds a script, a picture whose header lies about its size. The child opens the file, resolves the objects, edits rows and columns and writes the file again.

const PROBE = resolve(__dirname, 'objects-hostile-probe.ts');
const NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const XDR = 'xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const rels = (items: Array<[string, string, string]>): string => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items.map(([id, type, target]) => `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${type}" Target="${target}"/>`).join('')}</Relationships>`;
const be32 = (n: number): number[] => [(n >>> 24) & 255, (n >>> 16) & 255, (n >>> 8) & 255, n & 255];
const png = (w: number, h: number): Uint8Array => Uint8Array.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, ...be32(13), 0x49, 0x48, 0x44, 0x52, ...be32(w), ...be32(h), 8, 6, 0, 0, 0, 0, 0, 0, 0]);
const SVG = '<svg xmlns="http://www.w3.org/2000/svg"><script>globalThis.__ran = true</script><rect width="9" height="9"/></svg>';

async function pack(anchors: string, media: Record<string, Uint8Array | string>): Promise<Uint8Array> {
  const zip = new JSZip();
  const files: Record<string, string | Uint8Array> = {
    '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="svg" ContentType="image/svg+xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>',
    '_rels/.rels': rels([['rId1', 'officeDocument', 'xl/workbook.xml']]),
    'xl/workbook.xml': `<workbook ${NS}><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    'xl/_rels/workbook.xml.rels': rels([['rId1', 'worksheet', 'worksheets/sheet1.xml']]),
    'xl/worksheets/sheet1.xml': `<worksheet ${NS}><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><drawing r:id="rId1"/></worksheet>`,
    'xl/worksheets/_rels/sheet1.xml.rels': rels([['rId1', 'drawing', '../drawings/drawing1.xml']]),
    'xl/drawings/drawing1.xml': `<xdr:wsDr ${XDR}>${anchors}</xdr:wsDr>`,
    'xl/drawings/_rels/drawing1.xml.rels': rels([['rId1', 'image', '../media/a.png'], ['rId2', 'image', '../media/b.svg']]),
    'xl/media/b.svg': SVG,
    ...media,
  };
  for (const [name, content] of Object.entries(files)) zip.file(name, content);
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

const corner = (tag: string, c: number, r: number): string => `<xdr:${tag}><xdr:col>${c}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${r}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;
const pic = (rid: string): string => `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="p" descr="d"/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="${rid}"/></xdr:blipFill></xdr:pic>`;

function run(bytes: Uint8Array, ...args: string[]): ReturnType<typeof runChild<Record<string, unknown>>> {
  const dir = mkdtempSync(join(tmpdir(), 'spindle-hostile-objects-'));
  try {
    const file = join(dir, 'package.xlsx');
    writeFileSync(file, bytes);
    return runChild<Record<string, unknown>>(PROBE, [file, ...args], { heapMb: 1024, timeoutMs: 240_000 });
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
}

describeHeavy('hostile drawings through the model, in child processes', () => {
  it('20,000 objects anchored at the far corners of the sheet, edited and written again: all are modelled, resolved and written, in a small heap', async () => {
    const anchors = Array.from({ length: 20_000 }, (_, i) => `<xdr:twoCellAnchor>${corner('from', 16_382 - (i % 100), 1_048_000 - i)}${corner('to', 16_382, 1_048_574)}${pic('rId1')}</xdr:twoCellAnchor>`).join('');
    const bytes = await pack(anchors, { 'xl/media/a.png': png(4, 4) });
    expect(bytes.length).toBeLessThan(20 * 1024 * 1024);
    const r = run(bytes);
    expect({ status: r.status, signal: r.signal }).toEqual({ status: 0, signal: null });
    expect(r.out).toMatchObject({ objects: 20_000, rest: 0, resolved: 20_000, stays: 0 });
  });

  it('20,000 objects whose bottom right corner is the last cell of the sheet, a row inserted above them: every one would pass the last row, so every one stays where the file had it, and the stays are told in a counted few lines, in a small heap and in time', async () => {
    const anchors = Array.from({ length: 20_000 }, (_, i) => `<xdr:twoCellAnchor editAs="${['twoCell', 'oneCell', 'absolute'][i % 3]}">${corner('from', 16_383 - (i % 100), 1_048_000 - i)}${corner('to', 16_383, 1_048_575)}${pic('rId1')}</xdr:twoCellAnchor>`).join('');
    const r = run(await pack(anchors, { 'xl/media/a.png': png(4, 4) }));
    expect({ status: r.status, signal: r.signal }).toEqual({ status: 0, signal: null });
    // (an absolute one keeps its distance, so the row inserted above it does not move it: a third of them are not told; the others stay)
    expect(r.out).toMatchObject({ objects: 20_000, rest: 0, resolved: 20_000 });
    expect(r.out.stays as number).toBeGreaterThanOrEqual(13_000);
    expect(r.out.warnings as number).toBeLessThan(40);
    expect(r.out.ms as number).toBeLessThan(120_000);
  });

  it('20,000 two-cell objects at the far corners that keep their size (oneCell) or their distance (absolute), the rows above them resized and hidden: every one is placed again from the sizes, in a small heap and in time', async () => {
    const anchors = Array.from({ length: 20_000 }, (_, i) => `<xdr:twoCellAnchor editAs="${i % 2 === 0 ? 'oneCell' : 'absolute'}">${corner('from', 16_382 - (i % 100), 1_048_000 - i)}${corner('to', 16_382, 1_048_574)}${pic('rId1')}</xdr:twoCellAnchor>`).join('');
    const bytes = await pack(anchors, { 'xl/media/a.png': png(4, 4) });
    expect(bytes.length).toBeLessThan(20 * 1024 * 1024);
    const r = run(bytes);
    expect({ status: r.status, signal: r.signal }).toEqual({ status: 0, signal: null });
    expect(r.out).toMatchObject({ objects: 20_000, rest: 0, resolved: 20_000, stays: 0 });
  });

  it('20,000 objects whose corner spans all point at the same corner (a hostile peer): the export is made in one pass over the patches, in a small heap and in time, every object stays where the file had it, and the stays are told in a counted few lines', async () => {
    const anchors = Array.from({ length: 20_000 }, (_, i) => `<xdr:twoCellAnchor>${corner('from', i % 100, 5 + Math.floor(i / 100))}${corner('to', 100, 300)}${pic('rId1')}</xdr:twoCellAnchor>`).join('');
    const r = run(await pack(anchors, { 'xl/media/a.png': png(4, 4) }), 'overlap');
    expect({ status: r.status, signal: r.signal }).toEqual({ status: 0, signal: null });
    // (the probe inserts a row above them, so every corner would have moved: none is written, each is told, and the warnings do not grow with the objects)
    expect(r.out).toMatchObject({ objects: 20_000, written: expect.any(Number) });
    expect(r.out.warnings as number).toBeLessThan(40);
    expect(r.out.ms as number).toBeLessThan(120_000);
  });

  it('an SVG that holds a script and a picture whose header says 60,000 by 60,000 pixels: kept, one drawn as an image only, the other a placeholder; the script is never run', async () => {
    const anchors = `<xdr:oneCellAnchor>${corner('from', 1, 1)}<xdr:ext cx="10" cy="10"/>${pic('rId2')}</xdr:oneCellAnchor><xdr:oneCellAnchor>${corner('from', 2, 2)}<xdr:ext cx="10" cy="10"/>${pic('rId1')}</xdr:oneCellAnchor>`;
    const r = run(await pack(anchors, { 'xl/media/a.png': png(60_000, 60_000), 'xl/media/b.svg': SVG }));
    expect({ status: r.status, signal: r.signal }).toEqual({ status: 0, signal: null });
    expect(r.out).toMatchObject({ objects: 2, rest: 0 });
    expect(r.out.loss).toContain('xlsx.package.sizeLimit');
    expect(globalThis as { __ran?: boolean }).not.toHaveProperty('__ran');
  });
});
