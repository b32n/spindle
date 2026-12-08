import JSZip from 'jszip';
import { hashBytes } from '@b32nio/spindle-shared/opaque';
import { detectXlsxLoss } from '../../xlsx/loss';
import { admitChartParts, chartOver, chartReadStats, MAX_CHART_READ_BYTES, MAX_CHART_READ_PARTS, readChartMemo } from '../index';

// Run by `draw-hostile.test.ts` in a child process with a small heap: a package of 12 distinct chart parts of 1.3 MB each (the most the reader draws: 64 series of 500 points), each named by a chart of its own, is imported
// twice and its parts then asked for the way the export and the editor ask (by content hash): prints the parses made and the bytes parsed after each, the loss item the import gave, and the parts that fit the budget.
const MAIN = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const XDR = 'xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const CNS = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"';
const PARTS = 12;

const part = (seed: number): string => {
  const pts = Array.from({ length: 500 }, (_, i) => `<c:pt idx="${i}"><c:v>${(i * 7 + seed) % 97}</c:v></c:pt>`).join('');
  const sers = Array.from({ length: 64 }, (_, k) => `<c:ser><c:idx val="${k}"/><c:order val="${k}"/><c:tx><c:v>S${k}-${seed}</c:v></c:tx><c:val><c:numLit><c:ptCount val="500"/>${pts}</c:numLit></c:val></c:ser>`).join('');
  return `<c:chartSpace ${CNS}><c:chart><c:plotArea><c:barChart><c:barDir val="col"/>${sers}</c:barChart></c:plotArea></c:chart></c:chartSpace>`;
};

async function build(): Promise<{ bytes: Uint8Array; parts: Uint8Array[] }> {
  const zip = new JSZip();
  const frames: string[] = [];
  const rels: string[] = [];
  const parts: Uint8Array[] = [];
  for (let i = 0; i < PARTS; i++) {
    const text = part(i);
    parts.push(new TextEncoder().encode(text));
    zip.file(`xl/charts/chart${i}.xml`, text);
    rels.push(`<Relationship Id="rId${i + 1}" Type="${REL}/chart" Target="../charts/chart${i}.xml"/>`);
    frames.push(`<xdr:oneCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${i * 20}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="${480 * 9525}" cy="${320 * 9525}"/><xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="${i + 2}" name="C${i}"/></xdr:nvGraphicFramePr><a:graphic><a:graphicData uri="c"><c:chart r:id="rId${i + 1}"/></a:graphicData></a:graphic></xdr:graphicFrame></xdr:oneCellAnchor>`);
  }
  const types = `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">${Array.from({ length: PARTS }, (_, i) => `<Override PartName="/xl/charts/chart${i}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`).join('')}</Types>`;
  zip.file('[Content_Types].xml', types);
  zip.file('xl/_rels/workbook.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`);
  zip.file('xl/workbook.xml', `<workbook ${MAIN}><sheets><sheet name="D" sheetId="1" r:id="rId1"/></sheets></workbook>`);
  zip.file('xl/worksheets/sheet1.xml', `<worksheet ${MAIN}><sheetData/><drawing r:id="rId1"/></worksheet>`);
  zip.file('xl/worksheets/_rels/sheet1.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/drawing" Target="../drawings/drawing1.xml"/></Relationships>`);
  zip.file('xl/drawings/drawing1.xml', `<xdr:wsDr ${XDR}>${frames.join('')}</xdr:wsDr>`);
  zip.file('xl/drawings/_rels/drawing1.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.join('')}</Relationships>`);
  return { bytes: await zip.generateAsync({ type: 'uint8array' }), parts };
}

(async () => {
  const { bytes, parts } = await build();
  const stats = (): { parses: number; bytes: number } => ({ ...chartReadStats });
  const overBudget = async (): Promise<number> => ((await detectXlsxLoss(bytes)).items.find((i) => i.id === 'xlsx.charts.overBudget')?.count ?? 0);
  const started = Date.now();
  const first = await overBudget();
  const afterImport = stats();
  const second = await overBudget();
  const afterReimport = stats();
  // (the export and the editor ask by content hash, from the parts the workbook holds: the same ones, the same set)
  const hashes = await Promise.all(parts.map((p) => hashBytes(p)));
  const admitted = admitChartParts(parts.map((p, i) => ({ hash: hashes[i], size: p.byteLength })));
  let beyond = 0;
  parts.forEach((p, i) => {
    if (chartOver(hashes[i], p, { cx: 480 * 9525, cy: 320 * 9525 }, admitted)?.reason === 'budget') beyond++;
    else readChartMemo(hashes[i], p);
  });
  const afterOthers = stats();
  console.log(JSON.stringify({ partBytes: parts[0].byteLength, parts: PARTS, importItems: first, reimportItems: second, afterImport, afterReimport, admitted: admitted.size, beyond, afterOthers, limits: { parts: MAX_CHART_READ_PARTS, bytes: MAX_CHART_READ_BYTES }, ms: Date.now() - started }));
})();
