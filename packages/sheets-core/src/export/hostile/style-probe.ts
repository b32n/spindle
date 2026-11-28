import JSZip from 'jszip';
import { WorkbookImpl } from '../../workbook';
import { exportToXlsx, importFromXlsx } from '../xlsx';

// Run by `style-hostile.test.ts` in a child process: a package whose formats have a hostile shape (argv[2]), imported by
// `importFromXlsx` and exported again by `exportToXlsx`; what it cost and gave is one JSON line on stdout. The heap and time limits the
// test puts on the child are the assertions about memory and time.
const shape = process.argv[2];
const MAIN = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const RELS = 'xmlns="http://schemas.openxmlformats.org/package/2006/relationships"';
const OD = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

/** A styles part with `n` distinct solid fills (cell formats 1..n each their own). */
function styles(n: number): string {
  const fills = Array.from({ length: n }, (_, i) => `<fill><patternFill patternType="solid"><fgColor rgb="FF${(i + 1).toString(16).padStart(6, '0')}"/></patternFill></fill>`).join('');
  const xfs = Array.from({ length: n }, (_, i) => `<xf fillId="${i + 2}" applyFill="1"/>`).join('');
  return (
    `<styleSheet ${MAIN}><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>` +
    `<fills count="${n + 2}"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>${fills}</fills>` +
    `<borders count="1"><border/></borders><cellXfs count="${n + 1}"><xf/>${xfs}</cellXfs></styleSheet>`
  );
}

async function build(): Promise<Uint8Array> {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>');
  zip.file('_rels/.rels', `<Relationships ${RELS}><Relationship Id="rId1" Type="${OD}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
  if (shape === 'cells1m') {
    // a million cells over 70,000 distinct formats: more than the pool holds
    zip.file('xl/styles.xml', styles(70_000));
    zip.file('xl/workbook.xml', `<workbook ${MAIN}><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`);
    zip.file('xl/_rels/workbook.xml.rels', `<Relationships ${RELS}><Relationship Id="rId1" Type="${OD}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`);
    const rows = Array.from({ length: 100_000 }, (_, r) => `<row r="${r + 1}">${Array.from({ length: 10 }, (_, c) => `<c r="${String.fromCharCode(65 + c)}${r + 1}" s="${((r * 10 + c) % 70_000) + 1}"><v>${c}</v></c>`).join('')}</row>`).join('');
    zip.file('xl/worksheets/sheet1.xml', `<worksheet ${MAIN}><sheetData>${rows}</sheetData></worksheet>`);
  } else if (shape === 'cols1000') {
    // 250 sheets with 16,384 full-width <col> elements each, every one with its own format of 200
    zip.file('xl/styles.xml', styles(200));
    zip.file('xl/workbook.xml', `<workbook ${MAIN}><sheets>${Array.from({ length: 250 }, (_, i) => `<sheet name="S${i + 1}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('')}</sheets></workbook>`);
    zip.file('xl/_rels/workbook.xml.rels', `<Relationships ${RELS}>${Array.from({ length: 250 }, (_, i) => `<Relationship Id="rId${i + 1}" Type="${OD}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('')}</Relationships>`);
    const variants = Array.from({ length: 7 }, (_, v) => `<worksheet ${MAIN}><cols>${Array.from({ length: 16_384 }, (_, i) => `<col min="1" max="16384" width="${9 + v}" style="${(i % 200) + 1}"/>`).join('')}</cols><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>`);
    for (let i = 1; i <= 250; i++) zip.file(`xl/worksheets/sheet${i}.xml`, variants[i % 7]);
  } else {
    throw new Error(`unknown shape ${shape}`);
  }
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE', compressionOptions: { level: 1 } });
}

async function main(): Promise<void> {
  const bytes = await build();
  const workbook = new WorkbookImpl('wb', 'WB');
  const started = Date.now();
  const { warnings, loss } = await importFromXlsx(bytes, workbook);
  const ms = Date.now() - started;
  const exportStarted = Date.now();
  const exported = await exportToXlsx(workbook);
  const exportMs = Date.now() - exportStarted;
  const data = workbook.getData();
  // the JSON line on stdout is how this child process reports to its parent (style-hostile.test.ts), so console.log is intended here
  console.log(
    JSON.stringify({
      ms,
      exportMs,
      zipBytes: bytes.length,
      exportBytes: exported.length,
      sheets: data.sheets.length,
      cells: data.sheets[0].cells.length,
      styles: Object.keys(data.stylePool).length,
      colFormatSheets: data.sheets.filter((s) => (s.config.colStyles?.length ?? 0) > 0).length,
      warnings: warnings.length,
      loss: loss.items.map((i) => [i.id, i.label, i.count]),
    })
  );
}

main().catch((e: unknown) => {
  console.log(JSON.stringify({ error: String(e) }));
  process.exitCode = 1;
});
