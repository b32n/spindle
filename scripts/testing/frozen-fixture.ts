// The package of e2e/fixtures/generated-frozen.xlsx, written by hand (jszip, no clock): frozen panes + column widths + a bold
// header + a formula with its saved result + 40 rows. LibreOffice's headless conversion drops the frozen-pane view setting, so
// frozen panes and widths live in this file instead. Every part is a fixed string and every entry is dated 1980-01-01 (the
// earliest ZIP date), so the bytes are the same on every run. This module builds the bytes and nothing else (no file is written, so jest runs and measures
// it: `packages/sheets-core/src/export/xlsx-e2e-fixtures.test.ts`); `make-fixtures.mjs` is the glue that writes them to `e2e/fixtures`.
import JSZip from 'jszip';

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

export async function buildFrozenFixture(): Promise<Uint8Array> {
  // the strings, in the order the cells first use them
  const strings: string[] = [];
  const sst = (text: string): number => {
    if (!strings.includes(text)) strings.push(text);
    return strings.indexOf(text);
  };
  const str = (ref: string, text: string, style = 0): string => `<c r="${ref}"${style ? ` s="${style}"` : ''} t="s"><v>${sst(text)}</v></c>`;
  const num = (ref: string, n: number, style = 0): string => `<c r="${ref}"${style ? ` s="${style}"` : ''}><v>${n}</v></c>`;
  const rows = [
    `<row r="1">${str('A1', 'Frozen header', 1)}${str('B1', 'Qty', 1)}${str('C1', 'Amount', 1)}</row>`,
    `<row r="2">${str('A2', 'Second frozen row')}${num('B2', 1)}${num('C2', 2)}</row>`,
  ];
  for (let r = 3; r <= 40; r++) {
    // D3 is a formula whose saved result (4.5) is not B3 + C3: a reader must keep the file's value
    const d = r === 3 ? '<c r="D3"><f>SUM(B3:C3)</f><v>4.5</v></c>' : '';
    rows.push(`<row r="${r}">${str(`A${r}`, `Row ${r}`)}${num(`B${r}`, r)}${num(`C${r}`, r * 1.5, r === 3 ? 2 : 0)}${d}</row>`);
  }
  const sheet =
    `${XML}<worksheet xmlns="${MAIN}"><dimension ref="A1:D40"/><sheetViews><sheetView tabSelected="1" workbookViewId="0">` +
    '<pane xSplit="1" ySplit="2" topLeftCell="B3" activePane="bottomRight" state="frozen"/>' +
    '<selection pane="topRight"/><selection pane="bottomLeft"/><selection pane="bottomRight" activeCell="B3" sqref="B3"/>' +
    '</sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/>' +
    '<cols><col min="1" max="1" width="30" customWidth="1"/><col min="2" max="2" width="12" customWidth="1"/><col min="3" max="3" width="18" customWidth="1"/></cols>' +
    `<sheetData>${rows.join('')}</sheetData>` +
    '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>';

  const parts: Record<string, string> = {
    '[Content_Types].xml':
      `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>` +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
      '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>',
    '_rels/.rels': `${XML}<Relationships xmlns="${PKG_REL}"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    'xl/workbook.xml': `${XML}<workbook xmlns="${MAIN}" xmlns:r="${REL}"><bookViews><workbookView activeTab="0"/></bookViews><sheets><sheet name="Frozen" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    'xl/_rels/workbook.xml.rels':
      `${XML}<Relationships xmlns="${PKG_REL}"><Relationship Id="rId1" Type="${REL}/worksheet" Target="worksheets/sheet1.xml"/>` +
      `<Relationship Id="rId2" Type="${REL}/styles" Target="styles.xml"/><Relationship Id="rId3" Type="${REL}/sharedStrings" Target="sharedStrings.xml"/></Relationships>`,
    'xl/worksheets/sheet1.xml': sheet,
    // cellXfs: 0 plain, 1 the bold header, 2 the number format 0.00 (C3)
    'xl/styles.xml':
      `${XML}<styleSheet xmlns="${MAIN}"><numFmts count="1"><numFmt numFmtId="164" formatCode="0.00"/></numFmts>` +
      '<fonts count="2"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font><font><b/><sz val="11"/><name val="Calibri"/><family val="2"/></font></fonts>' +
      '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
      '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      '<cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs>' +
      '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>',
    'xl/sharedStrings.xml': `${XML}<sst xmlns="${MAIN}" count="${strings.length}" uniqueCount="${strings.length}">${strings.map((s) => `<si><t>${s}</t></si>`).join('')}</sst>`,
  };
  const zip = new JSZip();
  const date = new Date(Date.UTC(1980, 0, 1, 0, 0, 0));
  for (const [name, data] of Object.entries(parts)) zip.file(name, data, { date, createFolders: false });
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE', compressionOptions: { level: 9 }, platform: 'UNIX' });
}
