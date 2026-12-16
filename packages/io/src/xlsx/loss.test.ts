import JSZip from 'jszip';
import { chartPaintWeight, readChartPart } from '../chart/draw';
import * as xml from './xml';
import { detectXlsxLoss, LIMITS, type DetectXlsxLossOptions } from './loss';
import type { ImportLossItem, ImportLossReport } from '@b32nio/spindle-shared';

// ---------------------------------------------------------------------------
// Minimal synthetic workbooks, one construct at a time. Each package is a real zip built here, so the
// detector runs through the same code path as for a file from disk.
// ---------------------------------------------------------------------------

const MAIN = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const X14 = 'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"';
const XDR = 'xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"';

interface SheetSpec {
  name?: string;
  state?: string;
  /** Rows (`<row>...</row>`) placed inside sheetData. */
  rows?: string;
  /** Elements after sheetData (worksheet children), and before it (`head`: sheetPr, sheetViews, cols). */
  tail?: string;
  head?: string;
  /** Relationship elements of this sheet. */
  rels?: string[];
  /** The whole sheet part, replacing the generated one. */
  raw?: string;
  /** `worksheet` (default) or `chartsheet`: the workbook relationship type. */
  kind?: string;
}

interface Spec {
  sheets?: SheetSpec[];
  /** Children of `<workbook>` after `<sheets>`. */
  workbook?: string;
  /** Attributes-bearing elements before `<sheets>` (workbookPr, bookViews). */
  workbookHead?: string;
  styles?: string;
  sharedStrings?: string;
  files?: Record<string, string | Uint8Array>;
}

const STYLES = (inner = '') => `<styleSheet ${MAIN}>${inner}</styleSheet>`;

async function build(spec: Spec = {}): Promise<Uint8Array> {
  const sheets = spec.sheets ?? [{ rows: '<row r="1"><c r="A1"><v>1</v></c></row>' }];
  const zip = new JSZip();
  const wbRels: string[] = [];
  const sheetEls: string[] = [];
  sheets.forEach((s, i) => {
    const n = i + 1;
    const kind = s.kind ?? 'worksheet';
    const part = kind === 'chartsheet' ? `xl/chartsheets/sheet${n}.xml` : `xl/worksheets/sheet${n}.xml`;
    wbRels.push(`<Relationship Id="rId${n}" Type="${REL}/${kind}" Target="${part.slice(3)}"/>`);
    sheetEls.push(`<sheet name="${s.name ?? `Sheet${n}`}" sheetId="${n}"${s.state ? ` state="${s.state}"` : ''} r:id="rId${n}"/>`);
    zip.file(
      part,
      s.raw ?? `<worksheet ${MAIN}>${s.head ?? ''}<sheetData>${s.rows ?? ''}</sheetData>${s.tail ?? ''}</worksheet>`
    );
    if (s.rels) {
      const dir = kind === 'chartsheet' ? 'chartsheets' : 'worksheets';
      zip.file(`xl/${dir}/_rels/sheet${n}.xml.rels`, `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${s.rels.join('')}</Relationships>`);
    }
  });
  const charts = Object.keys(spec.files ?? {}).filter((n) => /^xl\/charts\/[^/]+\.xml$/.test(n));
  zip.file('[Content_Types].xml', `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">${charts.map((n) => `<Override PartName="/${n}" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`).join('')}</Types>`);
  zip.file('xl/_rels/workbook.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${wbRels.join('')}</Relationships>`);
  zip.file('xl/workbook.xml', `<workbook ${MAIN}>${spec.workbookHead ?? ''}<sheets>${sheetEls.join('')}</sheets>${spec.workbook ?? ''}</workbook>`);
  if (spec.styles !== undefined) zip.file('xl/styles.xml', spec.styles);
  if (spec.sharedStrings !== undefined) zip.file('xl/sharedStrings.xml', spec.sharedStrings);
  for (const [name, content] of Object.entries(spec.files ?? {})) zip.file(name, content);
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

const full = (bytes: Uint8Array, options: DetectXlsxLossOptions = {}) => detectXlsxLoss(bytes, { detail: 'full', ...options });
const ids = (r: ImportLossReport) => r.items.map((i) => i.id).sort();
const item = (r: ImportLossReport, id: string): ImportLossItem | undefined => r.items.find((i) => i.id === id);
const cell = (ref: string, inner: string, attrs = '') => `<c r="${ref}"${attrs}>${inner}</c>`;
const f = (text: string, attrs = '', cellAttrs = '') => `<row r="1">${cell('A1', `<f${attrs}>${text.replace(/&/g, '&amp;').replace(/</g, '&lt;')}</f><v>1</v>`, cellAttrs)}</row>`;
const rel = (id: string, type: string, target: string, external = false) =>
  `<Relationship Id="${id}" Type="${REL}/${type}" Target="${target}"${external ? ' TargetMode="External"' : ''}/>`;

const KNOWN = new Set(['SUM', 'IF']);

describe('plain content', () => {
  it('reports nothing for a plain workbook, in either detail', async () => {
    const bytes = await build({ styles: STYLES('<cellXfs><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellXfs>') });
    expect(await detectXlsxLoss(bytes)).toEqual({ format: 'xlsx', items: [] });
    expect(await full(bytes)).toEqual({ format: 'xlsx', items: [] });
  });

  it('defaults to the summary detail', async () => {
    const bytes = await build({ sheets: [{ tail: '<autoFilter ref="A1:A2"><filterColumn colId="0"><top10 val="3"/></filterColumn></autoFilter><pageSetup orientation="landscape"/>' }] });
    expect(ids(await detectXlsxLoss(bytes))).toEqual(['xlsx.autoFilter']);
    expect(ids(await full(bytes))).toEqual(['xlsx.autoFilter', 'xlsx.print.setup']);
  });
});

describe('onSheet (the progress of the scan)', () => {
  it('is told how many of the worksheets and chart sheets are done, after each, and not for a sheet with no part', async () => {
    const bytes = await build({ sheets: [{}, { kind: 'chartsheet' }, {}] });
    const seen: Array<[number, number]> = [];
    const report = await detectXlsxLoss(bytes, { onSheet: (done, total) => seen.push([done, total]) });
    expect(seen).toEqual([[1, 3], [2, 3], [3, 3]]);
    expect(report).toEqual(await detectXlsxLoss(bytes));
  });
});

// ---------------------------------------------------------------------------
// The summary ids (what the dialog shows): semantics of the old detector, counts fixed
// ---------------------------------------------------------------------------

/** A colour scale of four stops: valid for the file format (CT_ColorScale: two or more thresholds), not one the editor applies, so a rule with it is kept as written. */
const FOUR_STOPS = `<colorScale>${'<cfvo type="num" val="1"/>'.repeat(4)}${'<color rgb="FF000000"/>'.repeat(4)}</colorScale>`;

describe('conditional formatting rules with a formula the host cannot keep (S17)', () => {
  it('are counted with the rules kept as written when the host says which formulas it keeps (isCfFormulaUsable), once each, and are not without it', async () => {
    const bytes = await build({
      sheets: [
        {
          name: 'Data',
          tail:
            '<conditionalFormatting sqref="A1:A5">' +
            '<cfRule type="expression" priority="1"><formula>BAD(A1)</formula></cfRule>' +
            '<cfRule type="cellIs" operator="between" priority="2"><formula>BAD(1)</formula><formula>BAD(2)</formula></cfRule>' +
            '<cfRule type="expression" priority="3"><formula>A1&gt;1</formula></cfRule>' +
            '</conditionalFormatting>',
        },
      ],
    });
    const seen: string[] = [];
    const report = await detectXlsxLoss(bytes, {
      isCfFormulaUsable: (f) => {
        seen.push(f);
        return !f.startsWith('BAD');
      },
    });
    expect(item(report, 'xlsx.conditionalFormatting')).toMatchObject({ count: 2, where: ['Data'], state: 'kept' });
    expect(seen).toEqual(['BAD(A1)', 'BAD(1)', 'A1>1']);
    expect(item(await detectXlsxLoss(bytes), 'xlsx.conditionalFormatting')).toBeUndefined();
  });
});

describe('conditional formatting rules with a formula over the length the host keeps', () => {
  it('are counted in xlsx.package.sizeLimit, once each and not as kept rules, when the host gives maxCfFormulaChars, and are not without it', async () => {
    const bytes = await build({
      sheets: [
        {
          name: 'Data',
          tail:
            '<conditionalFormatting sqref="A1:A5">' +
            `<cfRule type="expression" priority="1"><formula>A1&gt;${' '.repeat(25)}1</formula></cfRule>` +
            `<cfRule type="cellIs" operator="between" priority="2"><formula>${'1'.repeat(30)}</formula><formula>${'1'.repeat(31)}</formula></cfRule>` +
            '<cfRule type="expression" priority="3"><formula>A1&gt;1</formula></cfRule>' +
            '</conditionalFormatting>',
        },
      ],
    });
    const report = await detectXlsxLoss(bytes, { maxCfFormulaChars: 25, isCfFormulaUsable: () => false });
    expect(item(report, 'xlsx.package.sizeLimit')).toMatchObject({ count: 2, where: ['Data'], state: 'lost', label: 'conditional format rule(s) past the limits of the editor' });
    expect(item(report, 'xlsx.conditionalFormatting')).toMatchObject({ count: 1 });
    expect(item(await detectXlsxLoss(bytes), 'xlsx.package.sizeLimit')).toBeUndefined();
  });
});

describe('summary ids', () => {
  it('counts conditional formatting, filters, protection, outline and sparklines per sheet, and no validation the editor enforces', async () => {
    const bytes = await build({
      sheets: [
        {
          name: 'Data',
          head: '<cols><col min="1" max="2" width="9" outlineLevel="1"/><col min="3" max="3" outlineLevel="0"/></cols>',
          rows: '<row r="1" outlineLevel="2"><c r="A1"/></row><row r="2" outlineLevel="0"/>',
          tail:
            '<sheetProtection sheet="1"/><autoFilter ref="A1:B2"><filterColumn colId="0"><top10 val="3"/></filterColumn></autoFilter>' +
            `<conditionalFormatting sqref="A1"><cfRule type="colorScale" priority="1">${FOUR_STOPS}</cfRule></conditionalFormatting>` +
            `<conditionalFormatting sqref="B1"><cfRule type="colorScale" priority="2">${FOUR_STOPS}</cfRule></conditionalFormatting>` +
            '<dataValidations count="1"><dataValidation type="list" sqref="C1"><formula1>"x,y"</formula1></dataValidation></dataValidations>' +
            `<extLst><ext uri="u" ${X14}><x14:sparklineGroups><x14:sparklineGroup><x14:sparklines/></x14:sparklineGroup><x14:sparklineGroup/></x14:sparklineGroups></ext></extLst>`,
        },
        { name: 'Other', tail: '<sheetProtection sheet="0"/>' },
      ],
    });
    const report = await detectXlsxLoss(bytes);
    expect(item(report, 'xlsx.conditionalFormatting')).toMatchObject({ count: 2, where: ['Data'] });
    expect(item(report, 'xlsx.dataValidation')).toBeUndefined();
    expect(item(report, 'xlsx.autoFilter')).toMatchObject({ count: 1 });
    expect(item(report, 'xlsx.sheetProtection')).toMatchObject({ count: 1, where: ['Data'] });
    // one column group (the col element) plus one row group; the level-0 ones are not groups
    expect(item(report, 'xlsx.outline')).toMatchObject({ count: 2, where: ['Data'] });
    expect(item(report, 'xlsx.sparklines')).toMatchObject({ count: 2 });
  });

  it('counts the names (not the built-in ones) and workbook protection; hidden and very hidden sheets are kept, so they are not reported', async () => {
    const bytes = await build({
      sheets: [{ name: 'A' }, { name: 'B', state: 'hidden' }, { name: 'C', state: 'veryHidden' }, { name: 'D', state: 'visible' }],
      workbook:
        '<workbookProtection lockStructure="true"/><definedNames><definedName name="Rate">A!$A$1</definedName><definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">A!$A$1</definedName><definedName name="_xlnm.Print_Area" localSheetId="0">A!$A$1</definedName></definedNames>',
    });
    const report = await detectXlsxLoss(bytes);
    expect(item(report, 'xlsx.hiddenSheets')).toBeUndefined();
    expect(item(report, 'xlsx.definedNames')).toMatchObject({ count: 1, where: ['Rate'] });
    expect(item(report, 'xlsx.workbookProtection')).toMatchObject({ count: 1 });
  });

  it('treats lockWindows as workbook protection and an empty element as none', async () => {
    expect(ids(await detectXlsxLoss(await build({ workbook: '<workbookProtection lockWindows="1"/>' })))).toEqual(['xlsx.workbookProtection']);
    expect(ids(await detectXlsxLoss(await build({ workbook: '<workbookProtection/>' })))).toEqual([]);
  });

  it('tolerates sheets and names with missing attributes, and a foreign-namespace conditional format', async () => {
    const zip = await JSZip.loadAsync(await build());
    zip.file(
      'xl/workbook.xml',
      `<workbook ${MAIN}><sheets><sheet/><sheet name="B" sheetId="2"/></sheets><definedNames><definedName>x</definedName><definedName name="K">y</definedName></definedNames></workbook>`
    );
    const report = await detectXlsxLoss(await zip.generateAsync({ type: 'uint8array' }));
    expect(item(report, 'xlsx.definedNames')).toMatchObject({ count: 1, where: ['K'] });
    const foreign = await build({ sheets: [{ tail: `<x14:conditionalFormatting ${X14}><x14:cfRule type="expression"/></x14:conditionalFormatting>` }] });
    // (a rule of the Excel 2010 form that is not a data bar or an icon set is kept as written and not applied)
    expect(ids(await detectXlsxLoss(foreign))).toEqual(['xlsx.conditionalFormatting']);
  });

  it('reports nothing for a hidden sheet whose relationship does not resolve (the sheet is kept as it is when it is read)', async () => {
    const bytes = await build({ sheets: [{ name: 'A' }, { name: 'Lost', state: 'hidden' }] });
    const zip = await JSZip.loadAsync(bytes);
    zip.file('xl/_rels/workbook.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>');
    const report = await detectXlsxLoss(await zip.generateAsync({ type: 'uint8array' }));
    expect(item(report, 'xlsx.hiddenSheets')).toBeUndefined();
  });

  it('counts a chart once, however many parts it has, and a chart sheet through its drawing', async () => {
    const chartFrame = (id: number) =>
      `<xdr:twoCellAnchor><xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="${id}" name="Chart"/></xdr:nvGraphicFramePr><a:graphic><a:graphicData uri="x"><c:chart r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame></xdr:twoCellAnchor>`;
    const bytes = await build({
      sheets: [
        { name: 'S', rels: [rel('rId1', 'drawing', '../drawings/drawing1.xml')] },
        { name: 'Chart', kind: 'chartsheet', raw: `<chartsheet ${MAIN}/>`, rels: [rel('rId1', 'drawing', '../drawings/drawing2.xml')] },
      ],
      files: {
        'xl/drawings/drawing1.xml': `<xdr:wsDr ${XDR}>${chartFrame(2)}${chartFrame(3)}</xdr:wsDr>`,
        'xl/drawings/drawing2.xml': `<xdr:wsDr ${XDR}>${chartFrame(2)}</xdr:wsDr>`,
        'xl/charts/chart1.xml': '<c:chartSpace/>',
        'xl/charts/chart2.xml': '<c:chartSpace/>',
        'xl/charts/chart3.xml': '<c:chartSpace/>',
        'xl/charts/style1.xml': '<cs:chartStyle/>',
        'xl/charts/colors1.xml': '<cs:colorStyle/>',
      },
    });
    expect(item(await detectXlsxLoss(bytes), 'xlsx.charts')).toMatchObject({ count: 3, where: ['S', 'Chart'] });
  });

  it('falls back to the chart parts when no drawing leads to them', async () => {
    const bytes = await build({ files: { 'xl/charts/chart1.xml': '<c:chartSpace/>', 'xl/charts/chart2.xml': '<c:chartSpace/>', 'xl/charts/style1.xml': '<x/>' } });
    expect(item(await detectXlsxLoss(bytes), 'xlsx.charts')).toMatchObject({ count: 2 });
  });

  it('counts pictures (not media files), sheet backgrounds and cell pictures; falls back to media files', async () => {
    const pic = (id: number) => `<xdr:oneCellAnchor><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${id}" name="P"/></xdr:nvPicPr></xdr:pic></xdr:oneCellAnchor>`;
    const bytes = await build({
      sheets: [{ name: 'S', tail: '<picture r:id="rId9"/>', rels: [rel('rId1', 'drawing', '../drawings/drawing1.xml')] }],
      files: {
        'xl/drawings/drawing1.xml': `<xdr:wsDr ${XDR}>${pic(2)}${pic(3)}</xdr:wsDr>`,
        'xl/media/image1.png': 'x',
        'xl/media/image2.png': 'x',
        'xl/media/image3.png': 'x',
        'xl/cellimages.xml': '<etc:cellImages xmlns:etc="e"><etc:cellImage/></etc:cellImages>',
      },
    });
    // two pictures + one background + one cell picture; three media files are not the count
    expect(item(await detectXlsxLoss(bytes), 'xlsx.images')).toMatchObject({ count: 4, where: ['S'] });

    const orphan = await build({ files: { 'xl/media/image1.png': 'x', 'xl/media/image2.png': 'x' } });
    expect(item(await detectXlsxLoss(orphan), 'xlsx.images')).toMatchObject({ count: 2 });
  });

  it('reports no loss for notes and threaded comments as such (they are imported): the id xlsx.comments is gone', async () => {
    const bytes = await build({
      sheets: [{ name: 'A', rels: [rel('rId1', 'comments', '../comments1.xml'), rel('rId2', 'threadedComment', '../threadedComments/threadedComment1.xml')] }],
      files: { 'xl/comments1.xml': '<comments/>', 'xl/threadedComments/threadedComment1.xml': '<ThreadedComments/>' },
    });
    expect(item(await detectXlsxLoss(bytes), 'xlsx.comments')).toBeUndefined();
    expect(item(await full(bytes), 'xlsx.package.unaccountedParts')).toBeUndefined();
    const orphan = await build({ files: { 'xl/comments1.xml': '<comments/>', 'xl/threadedComments/t1.xml': '<x/>' } });
    expect(item(await detectXlsxLoss(orphan), 'xlsx.comments')).toBeUndefined();
  });

  it('reports a notes or threaded comments part that no sheet names (it is never read) like any part the importer does not know', async () => {
    const bytes = await build({
      sheets: [{ name: 'A', rels: [rel('rId1', 'comments', '../comments1.xml')] }, { name: 'B', rels: [] }],
      files: { 'xl/comments1.xml': '<comments/>', 'xl/comments2.xml': '<comments/>', 'xl/threadedComments/t1.xml': '<x/>', 'xl/persons/person.xml': '<x/>' },
    });
    expect(item(await full(bytes), 'xlsx.package.unaccountedParts')).toMatchObject({ count: 2, where: ['xl/comments2.xml', 'xl/threadedComments/t1.xml'] });
  });

  it('counts tables, pivot tables, macros, external links and slicers from their parts', async () => {
    const bytes = await build({
      files: {
        'xl/tables/table1.xml': '<table/>',
        'xl/tables/table2.xml': '<table/>',
        'xl/tables/_rels/table1.xml.rels': '<Relationships/>',
        'xl/pivotTables/pivotTable1.xml': '<pivotTableDefinition/>',
        'xl/pivotTables/_rels/pivotTable1.xml.rels': '<Relationships/>',
        'xl/vbaProject.bin': 'x',
        'xl/externalLinks/externalLink1.xml': '<externalLink/>',
        'xl/externalLinks/_rels/externalLink1.xml.rels': '<Relationships/>',
        // one slicer part holding two slicers, one that cannot be read, and a rels part that is not a slicer
        'xl/slicers/slicer1.xml': '<slicers xmlns="x"><slicer name="a"/><slicer name="b"/></slicers>',
        'xl/slicers/slicer2.xml': 'not xml',
        'xl/slicers/_rels/slicer1.xml.rels': '<Relationships/>',
        'xl/slicerCaches/slicerCache1.xml': '<slicerCacheDefinition/>',
      },
    });
    const report = await detectXlsxLoss(bytes);
    expect(item(report, 'xlsx.tables')?.count).toBe(2);
    expect(item(report, 'xlsx.pivotTables')?.count).toBe(1);
    expect(item(report, 'xlsx.macros')?.count).toBe(1);
    expect(item(report, 'xlsx.externalLinks')?.count).toBe(1);
    expect(item(report, 'xlsx.slicers')?.count).toBe(3);
  });

  it('counts rich text in shared and inline strings, including a first run without formatting', async () => {
    const bytes = await build({
      sharedStrings:
        `<sst ${MAIN}><si><t>plain</t></si><si><r><t>a</t></r><r><rPr><b/></rPr><t>b</t></r></si><si><r><t>a</t></r><r><t>b</t></r></si><si><r><rPr><i/></rPr><t>c</t></r></si></sst>`,
      sheets: [{ rows: '<row r="1"><c r="A1" t="inlineStr"><is><r><rPr><b/></rPr><t>x</t></r></is></c><c r="B1" t="inlineStr"><is><t>plain</t></is></c></row>' }],
    });
    expect(item(await detectXlsxLoss(bytes), 'xlsx.richText')).toMatchObject({ count: 3 });
  });
});

describe('effect text convention', () => {
  it('starts every effect with its state word', async () => {
    const bytes = await kitchenSink();
    const report = await full(bytes, { knownFunctions: KNOWN, isNumberFormatExact: () => false });
    expect(report.items.length).toBeGreaterThan(45);
    for (const i of report.items) {
      expect(i.effect).toMatch(/^(lost|approximated|kept): \S/);
      expect(i.id).toMatch(/^xlsx\.[a-zA-Z]+(\.[a-zA-Z0-9]+)?$/);
      expect(i.count).toBeGreaterThan(0);
      expect(i.where === undefined || (i.where.length > 0 && i.where.length <= 5)).toBe(true);
    }
  });
});

// ---------------------------------------------------------------------------
// New summary ids and option handling
// ---------------------------------------------------------------------------

const SUMMARY_IDS = [
  'xlsx.autoFilter',
  'xlsx.cf.unsupported',
  'xlsx.charts',
  'xlsx.conditionalFormatting',
  'xlsx.definedNames',
  'xlsx.dv.crossSheet',
  'xlsx.dv.messageCut',
  'xlsx.dv.unsupported',
  'xlsx.externalLinks',
  'xlsx.formulas.cachedOnly',
  'xlsx.formulas.structuredRefs',
  'xlsx.formulas.unsupported',
  'xlsx.images',
  'xlsx.macros',
  'xlsx.numberFormats.approximated',
  'xlsx.outline',
  'xlsx.pivotTables',
  'xlsx.richText',
  'xlsx.sheetProtection',
  'xlsx.slicers',
  'xlsx.sparklines',
  'xlsx.tables',
  'xlsx.workbookProtection',
];

async function kitchenSink(): Promise<Uint8Array> {
  const pic = '<xdr:oneCellAnchor><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="P"/></xdr:nvPicPr></xdr:pic></xdr:oneCellAnchor>';
  const frame = '<xdr:twoCellAnchor><xdr:graphicFrame><a:graphic><a:graphicData uri="x"><c:chart/></a:graphicData></a:graphic></xdr:graphicFrame></xdr:twoCellAnchor>';
  const sp = '<xdr:twoCellAnchor><xdr:sp><xdr:nvSpPr><xdr:cNvPr id="5" name="S"/><xdr:cNvSpPr/></xdr:nvSpPr></xdr:sp></xdr:twoCellAnchor>';
  const box = '<xdr:twoCellAnchor><xdr:sp><xdr:nvSpPr><xdr:cNvPr id="6" name="T"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr></xdr:sp></xdr:twoCellAnchor>';
  return build({
    workbookHead: '<workbookPr date1904="1"/>',
    sheets: [
      {
        name: 'Data',
        head:
          '<sheetPr><tabColor rgb="FFFF0000"/><pageSetUpPr fitToPage="1"/></sheetPr><sheetViews><sheetView zoomScale="150" rightToLeft="1" showGridLines="0"/></sheetViews>' +
          '<cols><col min="1" max="1" style="1" outlineLevel="1"/></cols>',
        rows:
          '<row r="1" outlineLevel="1" s="1" customFormat="1">' +
          '<c r="A1" s="1"><f>SUM(Table1[Col])+_xlfn.FANCY(1)+NOW()</f><v>1</v></c>' +
          '<c r="B1"><f t="array" ref="B1:B2">SUM(A:A)</f><v>1</v></c>' +
          '<c r="C1" cm="1"><f t="array" ref="C1:C2">SORT(A1)</f><v>1</v></c>' +
          "<c r=\"D1\"><f>'[1]S'!A1</f><v>1</v></c><c r=\"E1\" s=\"2\"/><c r=\"F1\" s=\"3\"/><c r=\"G1\" s=\"4\"/></row>",
        tail:
          '<sheetProtection sheet="1"/><autoFilter ref="A1:B2"><filterColumn colId="0"><top10 val="3"/></filterColumn></autoFilter>' +
          `<conditionalFormatting sqref="A1"><cfRule type="colorScale" priority="1" stopIfTrue="1">${FOUR_STOPS}</cfRule><cfRule type="futureKind" priority="2"/></conditionalFormatting>` +
          `<dataValidations><dataValidation type="custom" sqref="A1" error="no"><formula1>Other!A1</formula1></dataValidation><dataValidation type="wholeNumber" sqref="A2"/><dataValidation type="none" sqref="A3" error="${'e'.repeat(300)}"/></dataValidations>` +
          '<hyperlinks><hyperlink ref="A1" location="Other!A1"/><hyperlink ref="A2" r:id="rId3"/><hyperlink ref="A3" r:id="rId5"/></hyperlinks>' +
          '<pageSetup orientation="landscape"/><headerFooter><oddHeader>&amp;CHi</oddHeader></headerFooter><rowBreaks count="1"><brk id="3"/></rowBreaks>' +
          '<customSheetViews><customSheetView guid="g"/></customSheetViews>' +
          `<extLst><ext uri="u" ${X14}><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule type="dataBar" id="i"/><x14:cfRule type="iconSet" id="j"/></x14:conditionalFormatting></x14:conditionalFormattings><x14:sparklineGroups><x14:sparklineGroup/></x14:sparklineGroups><x14:dataValidations><x14:dataValidation type="list"/></x14:dataValidations></ext></extLst>`,
        rels: [
          rel('rId1', 'drawing', '../drawings/drawing1.xml'),
          rel('rId2', 'comments', '../comments1.xml'),
          rel('rId3', 'hyperlink', 'javascript:alert(1)', true),
          rel('rId4', 'threadedComment', '../threadedComments/threadedComment1.xml'),
          rel('rId5', 'hyperlink', 'tel:+49 30 123', true),
        ],
      },
      { name: 'Hidden', state: 'veryHidden' },
    ],
    workbook: '<workbookProtection lockStructure="1"/><definedNames><definedName name="N">Data!$A$1</definedName><definedName name="_xlnm.Print_Area" localSheetId="0">Data!$A$1</definedName><definedName name="_xlnm.Print_Titles" localSheetId="0">Data!$1:$1</definedName></definedNames><calcPr calcMode="manual"/>',
    styles: STYLES(
      '<numFmts><numFmt numFmtId="164" formatCode="[$€-407] #,##0.00"/></numFmts>' +
        '<fonts><font/><font><color theme="4"/></font></fonts>' +
        '<fills><fill/><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="lightGray"/></fill><fill><gradientFill><stop position="0"><color rgb="FF000000"/></stop></gradientFill></fill></fills>' +
        '<borders><border/><border><diagonal style="thin"/></border></borders>' +
        '<cellXfs><xf/><xf numFmtId="164" fontId="1" fillId="0" borderId="0" xfId="1"/><xf fillId="2"/><xf fillId="3"/><xf borderId="1"/></cellXfs>' +
        '<cellStyles><cellStyle name="Normal" xfId="0"/><cellStyle name="Good" xfId="1"/></cellStyles>'
    ),
    sharedStrings: `<sst ${MAIN}><si><r><rPr><b/></rPr><t>a</t></r></si></sst>`,
    files: {
      'xl/drawings/drawing1.xml': `<xdr:wsDr ${XDR}>${pic}${frame}${sp}${box}</xdr:wsDr>`,
      'xl/comments1.xml': '<comments><commentList><comment ref="A1"><text><r><rPr><b/></rPr><t>x</t></r></text></comment></commentList></comments>',
      'xl/threadedComments/threadedComment1.xml': '<ThreadedComments><threadedComment ref="A1"/></ThreadedComments>',
      'xl/tables/table1.xml': '<table/>',
      'xl/pivotTables/pivotTable1.xml': '<pivotTableDefinition/>',
      'xl/vbaProject.bin': 'x',
      'xl/externalLinks/externalLink1.xml': '<externalLink/>',
      'xl/slicers/slicer1.xml': '<slicers><slicer/></slicers>',
      'xl/embeddings/oleObject1.bin': 'x',
      'xl/ctrlProps/ctrlProp1.xml': '<formControlPr/>',
      'xl/connections.xml': '<connections><connection id="1"/></connections>',
      'xl/diagrams/data1.xml': '<x/>',
    },
  });
}

describe('summary versus full', () => {
  it('pins the summary id set: the old ids plus the three new ones, and nothing from the full level', async () => {
    const bytes = await kitchenSink();
    const summary = await detectXlsxLoss(bytes, { knownFunctions: KNOWN, isNumberFormatExact: () => false });
    expect(ids(summary)).toEqual(SUMMARY_IDS);
    const everything = await full(bytes, { knownFunctions: KNOWN, isNumberFormatExact: () => false });
    for (const id of SUMMARY_IDS) expect(ids(everything)).toContain(id);
    expect(ids(everything).length).toBeGreaterThan(SUMMARY_IDS.length + 27);
  });

  it('keeps the full-only ids out of the summary and reports identical summary items in both', async () => {
    const bytes = await kitchenSink();
    const options = { knownFunctions: KNOWN, isNumberFormatExact: () => false };
    const summary = await detectXlsxLoss(bytes, options);
    const everything = await full(bytes, options);
    for (const i of summary.items) expect(everything.items).toContainEqual(i);
  });

  it('does not report unsupported functions or approximated number formats without the options', async () => {
    const bytes = await kitchenSink();
    const without = await detectXlsxLoss(bytes);
    expect(ids(without)).not.toContain('xlsx.formulas.unsupported');
    expect(ids(without)).not.toContain('xlsx.numberFormats.approximated');
    expect(ids(without)).toContain('xlsx.formulas.structuredRefs');
  });

  it('survives a number-format or function option that throws, keeping what it found before', async () => {
    const bytes = await kitchenSink();
    const report = await detectXlsxLoss(bytes, {
      isNumberFormatExact: () => {
        throw new Error('boom');
      },
    });
    expect(ids(report)).toContain('xlsx.charts');
    expect(ids(report)).not.toContain('xlsx.numberFormats.approximated');
  });
});

describe('formulas', () => {
  it('reports unsupported functions with the names, prefixes stripped, once per formula', async () => {
    const rows =
      '<row r="1">' +
      cell('A1', '<f>SUM(1)+_xlfn.IFS(1,2)+_xlws.SORT(A1)+STDEV.S(1)+_xlfn.IFS(3)</f><v>1</v>') +
      cell('A2', '<f>SUM(1)+IF(1,2,3)</f><v>1</v>') +
      cell('A3', '<f>_xlfn.LET(_xlpm.x,1,_xlpm.x(2))</f><v>1</v>') +
      cell('A4', '<f t="shared" si="0"/><v>1</v>') +
      '</row>';
    const report = await detectXlsxLoss(await build({ sheets: [{ name: 'F', rows }] }), { knownFunctions: KNOWN });
    expect(item(report, 'xlsx.formulas.unsupported')).toMatchObject({ count: 2, where: ['IFS', 'SORT', 'STDEV.S', 'LET'] });
  });

  it('reports formulas kept as the saved value (xlsx.formulas.cachedOnly) by function, by what the engine can evaluate, and for shared followers', async () => {
    const rows =
      '<row r="1">' +
      cell('A1', '<f>SUM(1)+LET(x,1,x)</f><v>1</v>') + // a function the editor lacks
      cell('A2', '<f>SUM(1)</f><v>1</v>') + // evaluable
      cell('A3', '<f>SUM(1)+++</f><v>1</v>') + // known functions, not evaluable
      cell('A4', '<f t="shared" ref="A4:A6" si="0">SUM(Quarter1)</f><v>1</v>') +
      cell('A5', '<f t="shared" si="0"/><v>1</v>') +
      cell('A6', '<f t="shared" si="0"/><v>1</v>') +
      '</row>';
    const bytes = await build({ sheets: [{ name: 'F', rows }, { name: 'G', rows: f('SUM(1)') }] });
    const evaluable = (text: string) => !text.includes('+++') && !text.includes('Quarter1');
    const both = await detectXlsxLoss(bytes, { knownFunctions: KNOWN, isFormulaEvaluable: evaluable });
    expect(item(both, 'xlsx.formulas.cachedOnly')).toMatchObject({ count: 5, where: ['F'], state: 'kept' });
    expect(item(both, 'xlsx.formulas.cachedOnly')?.effect).toMatch(/out of date/);
    expect(item(both, 'xlsx.formulas.unsupported')).toMatchObject({ count: 1, where: ['LET'] });
    // functions only: a formula the engine cannot parse is not found
    expect(item(await detectXlsxLoss(bytes, { knownFunctions: KNOWN }), 'xlsx.formulas.cachedOnly')?.count).toBe(1);
    // the predicate only: the editor's own verdict decides
    expect(item(await detectXlsxLoss(bytes, { isFormulaEvaluable: evaluable }), 'xlsx.formulas.cachedOnly')?.count).toBe(4);
    // neither option: nothing to say
    expect(item(await detectXlsxLoss(bytes), 'xlsx.formulas.cachedOnly')).toBeUndefined();
  });

  it('counts every cell of a shared formula with the facts of its master', async () => {
    const rows =
      '<row r="1">' +
      cell('A1', '<f t="shared" ref="A1:A3" si="0">SUM(Table1[a])+NOW()+FANCY(1)+SUM(A:A)+[1]S!A1</f><v>1</v>') +
      cell('A2', '<f t="shared" si="0"/><v>1</v>') +
      cell('A3', '<f t="shared" si="0"/><v>1</v>') +
      cell('A4', '<f t="shared" si="9"/><v>1</v>') +
      cell('A5', '<f t="shared"/><v>1</v>') +
      cell('B1', '<f t="shared" ref="B1:B2" si="1">SUM(1)</f><v>1</v>') +
      cell('B2', '<f t="shared" si="1"/><v>1</v>') +
      '</row>';
    const report = await full(await build({ sheets: [{ name: 'S', rows }] }), { knownFunctions: KNOWN });
    for (const id of ['structuredRefs', 'externalRef', 'volatile', 'unsupported']) expect(item(report, `xlsx.formulas.${id}`)?.count).toBe(3);
  });

  it('scans cells written with single-quoted attributes', async () => {
    const rows = "<row r='1'><c r='A1' s='1'><f>SUM(Table1[a])</f></c></row>";
    const saved = LIMITS.chunkBytes;
    LIMITS.chunkBytes = 10;
    try {
      const report = await full(await build({ sheets: [{ rows: rows + "<row r='2' outlineLevel='1'/>" + "<row r='3'><c r='A3' s='3'/></row>" }], styles: STYLES('<cellXfs><xf/><xf/><xf/><xf fontId="1"/></cellXfs><fonts><font/><font><color theme="4"/></font></fonts>') }));
      expect(item(report, 'xlsx.formulas.structuredRefs')?.count).toBe(1);
      expect(item(report, 'xlsx.outline')?.count).toBe(1);
      expect(item(report, 'xlsx.styles.themeColors')).toBeUndefined();
    } finally {
      LIMITS.chunkBytes = saved;
    }
  });

  it('reports nothing when every function is known, and the formula text is not required', async () => {
    const bytes = await build({ sheets: [{ rows: f('SUM(1)+_xlfn.IF(1,2,3)') }] });
    expect(ids(await detectXlsxLoss(bytes, { knownFunctions: KNOWN }))).toEqual([]);
  });

  it('reports structured references (summary) and not the same text in a string or an external reference', async () => {
    const rows =
      '<row r="1">' +
      cell('A1', '<f>SUM(Table1[Amount])</f>') +
      cell('A2', '<f>Table1[[#This Row],[Amount]]*2</f>') +
      cell('A3', '<f>"Table1[x]"</f>') +
      cell('A4', '<f>[1]S!A1</f>') +
      '</row>';
    const report = await detectXlsxLoss(await build({ sheets: [{ name: 'T', rows }] }));
    expect(item(report, 'xlsx.formulas.structuredRefs')).toMatchObject({ count: 2, where: ['T'] });
  });

  it('reports array, dynamic-array, external and volatile formulas at the full level, and no longer reports whole-column references', async () => {
    const rows =
      '<row r="1">' +
      cell('A1', '<f t="array" ref="A1:A2">SUM(B1:B2)</f><v>1</v>') +
      cell('A2', '<f t="array" ref="A2:A3">SEQUENCE(2)</f><v>1</v>', ' cm="1"') +
      cell('A3', "<f>'[1]Sheet 1'!A1+[2]S!B2</f><v>1</v>") +
      cell('A4', '<f>SUM(A:A)+SUM(Sheet2!1:1)</f><v>1</v>') +
      cell('A5', '<f>"A:A"&amp;SUM(A1:B2)</f><v>1</v>') +
      cell('A6', '<f>NOW()+_xlfn.RANDARRAY(2)</f><v>1</v>') +
      cell('A7', '<f>OFFSET(A1,1,1)</f><v>1</v>') +
      cell('A8', '<f>SUM(1)</f><v>1</v>') +
      '</row>';
    const bytes = await build({ sheets: [{ name: 'F', rows }] });
    const report = await full(bytes);
    expect(item(report, 'xlsx.formulas.array')).toMatchObject({ count: 1, where: ['F'] });
    expect(item(report, 'xlsx.formulas.dynamicArray')).toMatchObject({ count: 1 });
    // the writer marks it with cm="1" and xl/metadata.xml: the text must say it is written back as a dynamic array
    expect(item(report, 'xlsx.formulas.dynamicArray')?.effect).toMatch(/saved back as a dynamic array/);
    expect(item(report, 'xlsx.formulas.dynamicArray')?.effect).not.toMatch(/legacy|not written/);
    expect(item(report, 'xlsx.formulas.externalRef')).toMatchObject({ count: 1 });
    // A:A and 1:1 (cells A4) are calculated by the engine now, so they are not a loss and have no id.
    expect(item(report, 'xlsx.formulas.wholeColumn')).toBeUndefined();
    expect(report.items.some((i) => /whole/i.test(i.id))).toBe(false);
    expect(item(report, 'xlsx.formulas.volatile')).toMatchObject({ count: 2 });
    expect(ids(await detectXlsxLoss(bytes))).toEqual([]);
  });

  it('copes with a prefixed worksheet, a missing worksheet root, an empty and a truncated sheetData', async () => {
    const prefixed =
      `<x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:sheetData><x:row r="1"><x:c r="A1"><x:f>SUM(Table1[a])</x:f></x:c></x:row></x:sheetData><x:autoFilter ref="A1"><x:filterColumn colId="0"><x:top10 val="3"/></x:filterColumn></x:autoFilter></x:worksheet>`;
    const report = await detectXlsxLoss(await build({ sheets: [{ name: 'P', raw: prefixed }] }));
    expect(ids(report)).toEqual(['xlsx.autoFilter', 'xlsx.formulas.structuredRefs']);

    const noRoot = await detectXlsxLoss(await build({ sheets: [{ raw: '<sheetData><row r="1"><c r="A1"><f>Table1[a]</f></c></row></sheetData>' }] }));
    expect(ids(noRoot)).toEqual(['xlsx.formulas.structuredRefs']);

    const selfClosing = await build({ sheets: [{ raw: `<worksheet ${MAIN}><sheetData/><autoFilter ref="A1"><filterColumn colId="0"><top10 val="3"/></filterColumn></autoFilter></worksheet>` }] });
    expect(ids(await detectXlsxLoss(selfClosing))).toEqual(['xlsx.autoFilter']);

    const noSheetData = await build({ sheets: [{ raw: `<worksheet ${MAIN}><autoFilter ref="A1"><filterColumn colId="0"><top10 val="3"/></filterColumn></autoFilter></worksheet>` }] });
    expect(ids(await detectXlsxLoss(noSheetData))).toEqual(['xlsx.autoFilter']);

    const truncated = await build({
      sheets: [{ raw: `<worksheet ${MAIN}><sheetData><row r="1"><c r="A1"><f>SUM(Table1[a])</f></c></row><row r="2"><c r="A2"><f>Tab` }],
    });
    expect(ids(await detectXlsxLoss(truncated))).toEqual(['xlsx.formulas.structuredRefs']);
  });

  it('ends the last chunk at the end of the cell data even when markup after it starts with <row', async () => {
    const saved = LIMITS.chunkBytes;
    LIMITS.chunkBytes = 100;
    try {
      const rows = '<row r="1"><c r="A1" s="1"><f>SUM(Table1[a])</f></c></row>'.repeat(3);
      const withBreaks = await build({ sheets: [{ rows, tail: '<rowBreaks count="1"><brk id="3"/></rowBreaks>' }] });
      expect(item(await full(withBreaks), 'xlsx.formulas.structuredRefs')?.count).toBe(3);
      const alone = await build({ sheets: [{ rows }] });
      expect(item(await full(alone), 'xlsx.formulas.structuredRefs')?.count).toBe(3);
    } finally {
      LIMITS.chunkBytes = saved;
    }
  });

  it('skips a chunk of cells that cannot be parsed and keeps the rest', async () => {
    const deep = `<row r="1" s="1">${'<a>'.repeat(300)}</row>`;
    const ok = '<row r="2"><c r="A2" s="1"><f>SUM(Table1[a])</f></c></row>';
    const saved = LIMITS.chunkBytes;
    LIMITS.chunkBytes = 50;
    try {
      const report = await detectXlsxLoss(await build({ sheets: [{ rows: deep + ok }] }));
      expect(item(report, 'xlsx.formulas.structuredRefs')?.count).toBe(1);
    } finally {
      LIMITS.chunkBytes = saved;
    }
  });

  it('scans a large sheet in chunks and reports each formula once', async () => {
    const rows = Array.from({ length: 400 }, (_, i) => `<row r="${i + 1}"><c r="A${i + 1}" s="1"><f>SUM(Table1[a])</f><v>1</v></c></row>`).join('');
    const saved = LIMITS.chunkBytes;
    LIMITS.chunkBytes = 1000;
    try {
      const report = await detectXlsxLoss(await build({ sheets: [{ rows }], styles: STYLES('<cellXfs><xf/><xf/></cellXfs>') }));
      expect(item(report, 'xlsx.formulas.structuredRefs')?.count).toBe(400);
    } finally {
      LIMITS.chunkBytes = saved;
    }
  });

  it('parses the cell data of a big styled sheet in slices of at most 128 KiB and reports what one slice of any size reports', async () => {
    const rows = Array.from({ length: 12_000 }, (_, i) => `<row r="${i + 1}"><c r="A${i + 1}" s="1"><f>SUM(Table1[a])</f><v>1</v></c><c r="B${i + 1}" s="2"><v>${i}</v></c></row>`).join('');
    const bytes = await build({ sheets: [{ rows }], styles: STYLES('<cellXfs><xf/><xf/><xf fontId="1"/></cellXfs><fonts><font/><font><color theme="4"/></font></fonts>') });
    const spy = jest.spyOn(xml, 'parseXml');
    try {
      const report = await full(bytes);
      const slices = spy.mock.calls.map(([text]) => text.length).filter((n) => n > 1_000);
      expect(rows.length).toBeGreaterThan(1_000_000);
      expect(LIMITS.chunkBytes).toBe(128 * 1024);
      expect(slices.length).toBeGreaterThanOrEqual(8);
      expect(Math.max(...slices)).toBeLessThanOrEqual(128 * 1024 + 400);
      const saved = LIMITS.chunkBytes;
      LIMITS.chunkBytes = 64 * 1024 * 1024;
      try {
        expect(await full(bytes)).toEqual(report);
      } finally {
        LIMITS.chunkBytes = saved;
      }
      expect(item(report, 'xlsx.formulas.structuredRefs')?.count).toBe(12_000);
    } finally {
      spy.mockRestore();
    }
  });

  it('skips chunks that hold nothing to report and stops at the cell-data limit, naming the sheet', async () => {
    const plain = Array.from({ length: 300 }, (_, i) => `<row r="${i + 1}"><c r="A${i + 1}"><v>1</v></c></row>`).join('');
    const withFormula = '<row r="301"><c r="A301"><f>SUM(Table1[a])</f></c></row>';
    const bytes = await build({ sheets: [{ name: 'Big', rows: plain + withFormula }] });
    const saved = { ...LIMITS };
    LIMITS.chunkBytes = 500;
    try {
      expect(item(await detectXlsxLoss(bytes), 'xlsx.formulas.structuredRefs')?.count).toBe(1);
      LIMITS.cellBytes = 2000;
      const limited = await full(bytes);
      expect(ids(limited)).toEqual(['xlsx.package.sizeLimit']);
      expect(item(limited, 'xlsx.package.sizeLimit')).toMatchObject({ count: 1, where: ['xl/worksheets/sheet1.xml'] });
      expect(ids(await detectXlsxLoss(bytes))).toEqual([]);
    } finally {
      Object.assign(LIMITS, saved);
    }
  });
});

describe('styles and number formats', () => {
  const styles = STYLES(
    '<numFmts><numFmt numFmtId="164" formatCode="0.00"/><numFmt numFmtId="165" formatCode="[$€-407] #,##0.00"/></numFmts>' +
      '<fonts><font><color theme="1"/></font><font><color theme="4"/></font></fonts>' +
      '<fills><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>' +
      '<fill><patternFill patternType="lightGray"/></fill><fill><gradientFill><stop position="0"><color rgb="FF000000"/></stop></gradientFill></fill></fills>' +
      '<borders><border/><border><diagonal style="thin"/></border></borders>' +
      '<cellStyleXfs><xf/><xf/></cellStyleXfs>' +
      '<cellXfs><xf/><xf fontId="1" xfId="0"/><xf fillId="2" xfId="1"/><xf fillId="3"/><xf borderId="1"/><xf numFmtId="164"/><xf numFmtId="165"/><xf numFmtId="14"/><xf numFmtId="27"/><xf fontId="1"/></cellXfs>' +
      '<cellStyles><cellStyle name="Normal" xfId="0"/><cellStyle name="Good" xfId="1"/></cellStyles>'
  );
  const used = (...ids: number[]) =>
    `<row r="1">${ids.map((s, i) => `<c r="${String.fromCharCode(65 + i)}1" s="${s}"/>`).join('')}</row>`;

  it('reports a cell format that uses gray125 as a pattern fill (drawn flat, so approximated), and the reserved fill 1 only when a cell uses it', async () => {
    const withGray = STYLES('<fills><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><cellXfs><xf/><xf fillId="1"/></cellXfs>');
    expect(item(await full(await build({ styles: withGray, sheets: [{ rows: used(0) }] })), 'xlsx.styles.patternFill')).toBeUndefined();
    expect(item(await full(await build({ styles: withGray, sheets: [{ rows: used(1) }] })), 'xlsx.styles.patternFill')).toMatchObject({ count: 1, state: 'approximated' });
  });

  it('reports colours, fills, diagonal borders and named styles only for formats in use', async () => {
    const bytes = await build({ styles, sheets: [{ rows: used(1, 2, 3, 4) }] });
    const report = await full(bytes);
    expect(item(report, 'xlsx.styles.themeColors')).toBeUndefined(); // the colours are resolved by the reader now (S2b)
    expect(item(report, 'xlsx.styles.patternFill')).toMatchObject({ count: 1, state: 'approximated' });
    expect(item(report, 'xlsx.styles.gradientFill')).toMatchObject({ count: 1, state: 'approximated' });
    expect(item(report, 'xlsx.styles.diagonalBorder')).toMatchObject({ count: 1 });
    expect(item(report, 'xlsx.styles.namedStyles')).toMatchObject({ count: 1, where: ['Good'] });
    const none = await full(await build({ styles, sheets: [{ rows: used(0) }] }));
    expect(ids(none)).toEqual([]);
    expect(ids(await detectXlsxLoss(bytes))).toEqual([]);
  });

  it('reports border line styles drawn approximately and shrink-to-fit, only for formats in use', async () => {
    const approx = STYLES(
      '<fonts><font/></fonts><fills><fill/></fills>' +
        '<borders><border/><border><left style="hair"/><top style="thin"/></border><border><bottom style="slantDashDot"/><right style="hair"/></border><border><left style="dashDot"/></border></borders>' +
        '<cellStyleXfs><xf/></cellStyleXfs>' +
        '<cellXfs><xf/><xf borderId="1"/><xf borderId="2"/><xf borderId="3"/><xf><alignment shrinkToFit="1"/></xf><xf><alignment shrinkToFit="true"/></xf><xf><alignment shrinkToFit="0"/></xf></cellXfs>'
    );
    const report = await full(await build({ styles: approx, sheets: [{ rows: used(1, 2, 3, 4, 5, 6) }] }));
    expect(item(report, 'xlsx.styles.borderStyles')).toMatchObject({ count: 2, where: ['hair', 'slantDashDot'], state: 'approximated' });
    expect(item(report, 'xlsx.styles.shrinkToFit')).toMatchObject({ count: 2, state: 'approximated' });
    const none = await full(await build({ styles: approx, sheets: [{ rows: used(0, 3, 7) }] }));
    expect(item(none, 'xlsx.styles.borderStyles')).toBeUndefined();
    expect(item(none, 'xlsx.styles.shrinkToFit')).toBeUndefined();
  });

  it('counts the formats of rows and columns as in use, and the column and row styles themselves', async () => {
    const bytes = await build({
      styles,
      sheets: [
        {
          name: 'S',
          head: '<cols><col min="1" max="1" style="0"/><col min="2" max="3" style="1"/><col min="4" max="4"/></cols>',
          rows: '<row r="1" s="9" customFormat="1"><c r="A1"/></row><row r="2" s="9"/><row r="3" s="0" customFormat="1"/>',
        },
      ],
    });
    const report = await full(bytes);
    // (column and row default formats are imported since S6: no item, and the formats they name still count as used)
    expect(item(report, 'xlsx.styles.columnRowStyles')).toBeUndefined();
    expect(item(report, 'xlsx.styles.themeColors')).toBeUndefined();
  });

  it('reports number formats the editor cannot show like Excel, by code, through the predicate', async () => {
    const bytes = await build({ styles, sheets: [{ rows: used(5, 6, 7, 8, 5) }] });
    const asked: string[] = [];
    const report = await detectXlsxLoss(bytes, {
      isNumberFormatExact: (code) => {
        asked.push(code);
        return code === '0.00';
      },
    });
    expect(item(report, 'xlsx.numberFormats.approximated')).toMatchObject({
      count: 3,
      where: ['[$€-407] #,##0.00', 'm/d/yyyy', 'built-in format 27'],
    });
    expect(asked.sort()).toEqual(['0.00', '[$€-407] #,##0.00', 'm/d/yyyy']);
    const exact = await detectXlsxLoss(bytes, { isNumberFormatExact: () => true });
    expect(item(exact, 'xlsx.numberFormats.approximated')).toMatchObject({ count: 1, where: ['built-in format 27'] });
  });

  it('is quiet about number formats on a workbook with no styles part', async () => {
    const report = await detectXlsxLoss(await build({ sheets: [{ rows: used(0, 3) }] }), { isNumberFormatExact: () => false });
    expect(ids(report)).toEqual([]);
  });
});

describe('sheet, print and workbook settings', () => {
  it('reports custom views and the right-to-left view (kept, not mirrored); tab colour, zoom, hidden gridlines and hidden sheets are kept (S7), so they are not reported', async () => {
    const bytes = await build({
      sheets: [
        {
          name: 'A',
          head: '<sheetPr><tabColor theme="4"/></sheetPr><sheetViews><sheetView zoomScale="85" rightToLeft="true" showGridLines="false"/></sheetViews>',
          tail: '<customSheetViews><customSheetView guid="a"/><customSheetView guid="b"/></customSheetViews>',
        },
        { name: 'B', head: '<sheetViews><sheetView zoomScale="100" showGridLines="1" rightToLeft="0"/></sheetViews>' },
        { name: 'C', head: '<sheetViews><sheetView/></sheetViews>' },
        { name: 'D', state: 'veryHidden' },
      ],
      workbook: '<customWorkbookViews><customWorkbookView name="v" guid="g"/></customWorkbookViews>',
    });
    const report = await full(bytes);
    expect(ids(report)).toEqual(['xlsx.sheet.customViews', 'xlsx.sheet.rtl']);
    expect(item(report, 'xlsx.sheet.rtl')).toMatchObject({ count: 1, where: ['A'], state: 'approximated' });
    expect(item(report, 'xlsx.sheet.rtl')?.effect).toMatch(/^approximated: .*not mirrored/);
    expect(item(report, 'xlsx.sheet.customViews')).toMatchObject({ count: 3, where: ['A'] });
    expect(ids(await detectXlsxLoss(bytes))).toEqual([]);
  });

  it.each([
    ['landscape', '<pageSetup orientation="landscape"/>', ''],
    ['scale', '<pageSetup scale="50"/>', ''],
    ['paper size', '<pageSetup paperSize="5"/>', ''],
    ['first page number', '<pageSetup useFirstPageNumber="1"/>', ''],
    ['fit to page', '<pageSetup/>', '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>'],
    ['print options', '<printOptions gridLines="1" headings="0"/>', ''],
    ['margins', '<pageMargins left="1" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>', ''],
  ])('reports page setup for %s', async (_name, tail, head) => {
    const report = await full(await build({ sheets: [{ name: 'P', head, tail }] }));
    expect(item(report, 'xlsx.print.setup')).toMatchObject({ count: 1, where: ['P'] });
  });

  it('does not report Excel default page setup', async () => {
    const tail =
      '<printOptions horizontalCentered="0"/><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>' +
      '<pageSetup paperSize="9" orientation="portrait" scale="100" fitToWidth="1" fitToHeight="1"/>';
    expect(ids(await full(await build({ sheets: [{ tail }] })))).toEqual([]);
    expect(ids(await full(await build({ sheets: [{ tail: '<pageSetup paperSize="1"/><pageMargins/>' }] })))).toEqual([]);
  });

  it('reports print areas and titles by sheet, page breaks and header/footer text', async () => {
    const bytes = await build({
      sheets: [
        {
          name: 'P',
          tail:
            '<headerFooter><oddHeader>&amp;CTitle</oddHeader><oddFooter></oddFooter></headerFooter>' +
            '<rowBreaks count="2"><brk id="3"/><brk id="9"/></rowBreaks><colBreaks count="1"><brk id="2"/></colBreaks>',
        },
        { name: 'Q', tail: '<headerFooter><oddHeader>   </oddHeader><extLst><ext/></extLst></headerFooter>' },
      ],
      workbook:
        '<definedNames><definedName name="_xlnm.Print_Area" localSheetId="0">P!$A$1</definedName><definedName name="_xlnm.Print_Area">$A$1</definedName>' +
        '<definedName name="_xlnm.Print_Titles" localSheetId="1">Q!$1:$1</definedName><definedName name="_xlnm.Print_Titles" localSheetId="9">x</definedName></definedNames>',
    });
    const report = await full(bytes);
    expect(item(report, 'xlsx.print.areas')).toMatchObject({ count: 2, where: ['P', '_xlnm.Print_Area'] });
    expect(item(report, 'xlsx.print.titles')).toMatchObject({ count: 2, where: ['Q', '_xlnm.Print_Titles'] });
    expect(item(report, 'xlsx.print.breaks')).toMatchObject({ count: 3, where: ['P'] });
    expect(item(report, 'xlsx.print.headersFooters')).toMatchObject({ count: 1, where: ['P'] });
    expect(ids(await detectXlsxLoss(bytes))).toEqual([]);
  });

  it('reports each non-default calculation setting as approximated (stored, not applied); the 1904 date system is kept and not reported', async () => {
    const report = await full(await build({ workbookHead: '<workbookPr date1904="true"/>', workbook: '<calcPr calcMode="autoNoTable" iterate="1" fullPrecision="0" refMode="R1C1"/>' }));
    expect(item(report, 'xlsx.workbook.date1904')).toBeUndefined();
    expect(item(report, 'xlsx.workbook.calcSettings')).toMatchObject({ count: 4, state: 'approximated' });
    expect(item(report, 'xlsx.workbook.calcSettings')?.effect).toMatch(/^approximated: .*does not apply them/);
    const defaults = await full(await build({ workbookHead: '<workbookPr date1904="0"/>', workbook: '<calcPr calcId="191029" calcMode="auto" iterate="0" fullPrecision="1" refMode="A1"/>' }));
    expect(ids(defaults)).toEqual([]);
    expect(item(await full(await build({ workbook: '<calcPr calcMode="manual"/>' })), 'xlsx.workbook.calcSettings')?.count).toBe(1);
    expect(ids(await full(await build({ workbook: '<calcPr/>' })))).toEqual([]);
  });

  it('reports data connections, query tables and the data model', async () => {
    const connections = await full(await build({ files: { 'xl/connections.xml': '<connections><connection id="1"/><connection id="2"/></connections>' } }));
    expect(item(connections, 'xlsx.workbook.externalData')?.count).toBe(2);
    const tables = await full(await build({ files: { 'xl/queryTables/queryTable1.xml': '<queryTable/>', 'xl/queryTables/queryTable2.xml': '<queryTable/>', 'xl/model/item.data': 'x' } }));
    expect(item(tables, 'xlsx.workbook.externalData')?.count).toBe(3);
  });
});

describe('conditional formatting, validation, comments and links', () => {
  it('reports the Excel 2010 data bar and icon set extensions as approximated, and no longer the formula rules and the stop-if-true flag (the editor applies them)', async () => {
    const bytes = await build({
      sheets: [
        {
          name: 'C',
          tail:
            '<conditionalFormatting sqref="A1"><cfRule type="expression" priority="1" stopIfTrue="1"><formula>A1&gt;1</formula></cfRule><cfRule type="cellIs" priority="2" stopIfTrue="0" operator="equal"><formula>1</formula></cfRule><cfRule type="dataBar" priority="3"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar></cfRule></conditionalFormatting>' +
            `<extLst><ext uri="u" ${X14}><x14:conditionalFormattings>` +
            '<x14:conditionalFormatting><x14:cfRule type="dataBar" id="a"/><x14:cfRule type="iconSet" id="b" stopIfTrue="true"/><x14:cfRule type="expression" id="c"/><x14:cfRule type="cellIs" id="d"/></x14:conditionalFormatting>' +
            '</x14:conditionalFormattings></ext></extLst>',
        },
      ],
    });
    const report = await full(bytes);
    expect(item(report, 'xlsx.cf.formulaRule')).toBeUndefined();
    expect(item(report, 'xlsx.cf.stopIfTrue')).toBeUndefined();
    expect(item(report, 'xlsx.cf.dataBarExt')).toMatchObject({ count: 1, state: 'approximated', effect: expect.stringMatching(/^approximated: the data bar is drawn from its main \(Excel 2007\) rule; the Excel 2010 extension .* is stored unchanged and saved back, but it is not drawn$/) });
    expect(item(report, 'xlsx.cf.iconSetExt')).toMatchObject({ count: 1, state: 'approximated', effect: expect.stringMatching(/^approximated: the icon set is drawn from its main/) });
    // the summary counts what the editor keeps as written and does not apply: the three modelled rules of the main form are none, the rules of the Excel 2010 form that are neither a data bar nor an icon set (an expression and a cell value) are two
    expect(item(await detectXlsxLoss(bytes), 'xlsx.conditionalFormatting')).toMatchObject({ count: 2, where: ['C'], state: 'kept' });
  });

  it('says of a rule kept as written what the reader does with its text: a text the writer could not write back (too deep, CDATA, a processing instruction, an undeclared prefix) is lost, a text over the bound of a kept rule is the import limits\' to report', async () => {
    const deep = (n: number) => '<a>'.repeat(n) + '</a>'.repeat(n);
    const rule = (inner: string, type = 'duplicateValues') => `<cfRule type="${type}" priority="1"><extLst><ext uri="u">${inner}</ext></extLst></cfRule>`;
    const counts = async (rules: string[]) => {
      const report = await detectXlsxLoss(await build({ sheets: [{ name: 'T', tail: `<conditionalFormatting sqref="A1">${rules.join('')}</conditionalFormatting>` }] }));
      return { kept: item(report, 'xlsx.conditionalFormatting')?.count, lost: item(report, 'xlsx.cf.unsupported')?.count };
    };
    // fine: a rule the editor models with an extension of its own is applied, its extension kept
    expect(await counts([rule('<e/>')])).toEqual({ kept: undefined, lost: undefined });
    // too deep, CDATA, a processing instruction, an undeclared prefix: the text is refused, the rule is lost (one the editor models loses its extension)
    for (const inner of [deep(40), '<![CDATA[x]]>', '<?pi x?>', '<q:e/>']) expect(await counts([rule(inner)])).toEqual({ kept: undefined, lost: 1 });
    // a rule that is only its text and is too deep is lost, not kept
    expect(await counts([rule(deep(40), 'futureKind')])).toEqual({ kept: undefined, lost: 1 });
    // over the bound of a kept text (16,384 characters): the reader leaves out a rule that is only that text and counts it in the import limits' item; the report does not say it is kept
    const stops = '<cfvo type="min"/>'.repeat(1000) + '<color rgb="FF000000"/>'.repeat(1000);
    expect(await counts([`<cfRule type="colorScale" priority="1"><colorScale>${stops}</colorScale></cfRule>`])).toEqual({ kept: undefined, lost: undefined });
    // a rule the editor models whose text is over the bound is applied without it
    expect(await counts([`<cfRule type="duplicateValues" priority="1"><extLst><ext uri="u">${'<e/>'.repeat(5000)}</ext></extLst></cfRule>`])).toEqual({ kept: undefined, lost: undefined });
  });

  it('reports as kept (not applied) the rules the editor does not model and the file format allows: a form it does not apply, a pivot block, too many elements; not the rules it does, and as lost (xlsx.cf.unsupported) those the file format does not allow', async () => {
    const dataBar = '<dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar>';
    const stop = (n: number) => `<colorScale>${'<cfvo type="min"/>'.repeat(n)}${'<color rgb="FF000000"/>'.repeat(n)}</colorScale>`;
    const ext = (n: number) => `<extLst>${'<ext uri="u"><e/></ext>'.repeat(n)}</extLst>`;
    const bytes = await build({
      sheets: [
        {
          name: 'K',
          tail:
            // modelled: a comparison, a formula, a top 10, a colour scale of three, a data bar, a text rule whose formula is another one, a time period
            '<conditionalFormatting sqref="A1:A3 C1"><cfRule type="cellIs" priority="1" operator="between"><formula>1</formula><formula>2</formula></cfRule><cfRule type="expression" priority="2"><formula>A1&gt;1</formula></cfRule><cfRule type="top10" priority="3" rank="3"/>' +
            `<cfRule type="colorScale" priority="4">${stop(3)}</cfRule><cfRule type="dataBar" priority="5">${dataBar}</cfRule><cfRule type="beginsWith" priority="6" text="a"><formula>LEFT(A1,1)="a"</formula></cfRule><cfRule type="timePeriod" priority="7" timePeriod="today"/></conditionalFormatting>` +
            // kept as written: a rank of 0, a colour scale of four; not kept (the file format does not allow them): an unknown type, a cellIs with no operator
            `<conditionalFormatting sqref="B1"><cfRule type="futureKind" priority="8"/><cfRule type="top10" priority="9" rank="0"/><cfRule type="colorScale" priority="10">${stop(4)}</cfRule><cfRule type="cellIs" priority="11"><formula>1</formula></cfRule><cfRule type="expression"><formula>1</formula></cfRule></conditionalFormatting>` +
            // a pivot block (every rule is kept as written, when its element is valid), a block with no usable range (its rules are not kept: counted as lost), a block of another namespace (not read), and a rule of another namespace inside a block
            '<conditionalFormatting sqref="D1" pivot="1"><cfRule type="top10" priority="12" rank="1"/></conditionalFormatting>' +
            '<conditionalFormatting sqref="not a range"><cfRule type="futureKind" priority="13"/></conditionalFormatting>' +
            '<conditionalFormatting><cfRule type="futureKind" priority="14"/></conditionalFormatting>' +
            '<z:conditionalFormatting xmlns:z="urn:z" sqref="E1"><z:cfRule type="futureKind" priority="15"/></z:conditionalFormatting>' +
            '<conditionalFormatting sqref="F1"><z:cfRule xmlns:z="urn:z" type="futureKind" priority="16"/></conditionalFormatting>' +
            // more than 64 elements: not read as a rule (31 extensions of two elements are exactly 64, 32 are over)
            `<conditionalFormatting sqref="G1"><cfRule type="duplicateValues" priority="17">${ext(32)}</cfRule><cfRule type="duplicateValues" priority="18">${ext(31)}</cfRule></conditionalFormatting>`,
        },
      ],
    });
    const report = await detectXlsxLoss(bytes);
    expect(item(report, 'xlsx.conditionalFormatting')).toEqual({
      id: 'xlsx.conditionalFormatting',
      label: 'conditional formatting rule(s) kept as written, not applied',
      count: 3 + 1,
      where: ['K'],
      effect: 'kept: a rule the editor does not apply (a form it does not know, such as one with a formula it cannot calculate, or a kind of its own that it does not model) is stored as written and saved back, but it does not format any cell',
      state: 'kept',
    });
    expect(item(report, 'xlsx.cf.unsupported')).toEqual({
      id: 'xlsx.cf.unsupported',
      label: 'conditional formatting rule(s) or block element(s) that cannot be kept',
      // (the unknown type and the cellIs with no operator, the rule of each of the two blocks with no usable range, and the foreign rule inside the block F1)
      count: 2 + 2 + 1,
      where: ['K'],
      effect: 'lost: a rule whose type the file format does not define cannot be kept (nor can a rule whose element is not valid for its type: a value out of its list, an element the schema does not allow there); a rule the editor applies loses only the part of it that is not valid; a block with no range of the sheet loses its rules, and an extension list or a foreign element inside a block is not kept',
      state: 'lost',
    });
  });

  it('reports the extension list of a block as lost (xlsx.cf.unsupported), as the reader does not keep it', async () => {
    const bytes = await build({ sheets: [{ name: 'E', tail: '<conditionalFormatting sqref="A1"><cfRule type="duplicateValues" priority="1"/><extLst><ext uri="u"><e/></ext></extLst></conditionalFormatting>' }] });
    expect(item(await detectXlsxLoss(bytes), 'xlsx.cf.unsupported')).toMatchObject({ count: 1, where: ['E'], state: 'lost' });
  });

  it('reports the validations that cannot be kept, a rule kept as written and not enforced, the messages that are cut and the Excel 2010 form, and nothing for the rules the editor enforces (S18)', async () => {
    const long = (n: number): string => 'x'.repeat(n);
    const bytes = await build({
      sheets: [
        {
          name: 'V',
          tail:
            '<dataValidations count="9">' +
            // enforced: a custom formula and a list from another sheet (main form: the engine reads it), a list typed in, a comparing rule with messages
            '<dataValidation type="custom" sqref="A1"><formula1>A2&gt;0</formula1></dataValidation>' +
            '<dataValidation type="list" sqref="A2" error="bad" errorTitle="T"><formula1>Other!$A$1:$A$3</formula1></dataValidation>' +
            '<dataValidation type="list" sqref="A3" prompt=""><formula1>"a,b"</formula1></dataValidation>' +
            '<dataValidation type="whole" sqref="A4" promptTitle="P"><formula1>1</formula1><formula2>9</formula2></dataValidation>' +
            // kept as written, not enforced: a formula the host cannot calculate
            '<dataValidation type="custom" sqref="A5"><formula1>NOSUCHFUNCTION(A5)</formula1></dataValidation>' +
            // not kept: a type the file format does not define, no range of the sheet, a list with no source
            '<dataValidation type="wholeNumber" sqref="A6"/>' +
            '<dataValidation type="none"/>' +
            '<dataValidation type="list" sqref="A7"/>' +
            // cut: a message over Excel\'s limit
            `<dataValidation type="none" sqref="A8" error="${long(300)}"/>` +
            '</dataValidations>' +
            `<extLst><ext uri="u" ${X14}><x14:dataValidations><x14:dataValidation type="list" error="x"><x14:formula1><xm:f>Other!A1:A2</xm:f></x14:formula1><xm:sqref>B1</xm:sqref></x14:dataValidation><x14:dataValidation type="custom"/></x14:dataValidations></ext></extLst>`,
        },
      ],
    });
    const options = { isCfFormulaUsable: (formula: string) => !formula.includes('NOSUCHFUNCTION') };
    const report = await full(bytes, options);
    expect(item(report, 'xlsx.dataValidation')).toMatchObject({ count: 1, where: ['V'], state: 'kept' });
    expect(item(report, 'xlsx.dv.unsupported')).toMatchObject({ count: 3, where: ['V'], state: 'lost' });
    expect(item(report, 'xlsx.dv.messageCut')).toMatchObject({ count: 1, state: 'approximated' });
    expect(item(report, 'xlsx.dv.crossSheet')).toMatchObject({ count: 2, state: 'kept' });
    expect(item(report, 'xlsx.dv.customFormula')).toBeUndefined();
    expect(item(report, 'xlsx.dv.messages')).toBeUndefined();
    // (the summary level has the one summary id, and not the others; without the host's word on formulas nothing is kept as written)
    expect(item(await detectXlsxLoss(bytes, options), 'xlsx.dataValidation')?.count).toBe(1);
    expect(item(await detectXlsxLoss(bytes, options), 'xlsx.dv.unsupported')).toMatchObject({ count: 3, state: 'lost' });
    expect(item(await detectXlsxLoss(bytes, options), 'xlsx.dv.messageCut')).toMatchObject({ count: 1, state: 'approximated' });
    expect(item(await full(bytes), 'xlsx.dataValidation')).toBeUndefined();
  });

  it('counts a dataValidation of another namespace in the list as an element that cannot be kept, and does not read it as a rule', async () => {
    const bytes = await build({
      sheets: [{ name: 'V', tail: '<dataValidations count="2"><x:dataValidation xmlns:x="urn:other" type="wholeNumber" sqref="A1"/><dataValidation type="none" sqref="A2"/></dataValidations>' }],
    });
    expect(item(await detectXlsxLoss(bytes), 'xlsx.dv.unsupported')).toMatchObject({ count: 1, where: ['V'], state: 'lost' });
  });

  it('counts a validation whose formula is over the host’s bound under xlsx.package.sizeLimit, and a formula over the reader’s own bound too (not kept either way), once for each rule', async () => {
    const bytes = await build({
      sheets: [
        {
          name: 'V',
          tail: `<dataValidations count="2"><dataValidation type="custom" sqref="A1"><formula1>${'1+'.repeat(1100)}1</formula1></dataValidation><dataValidation type="custom" sqref="A2"><formula1>${'1+'.repeat(5000)}1</formula1></dataValidation></dataValidations>`,
        },
      ],
    });
    const none = await detectXlsxLoss(bytes);
    expect(none.items.filter((i) => i.id === 'xlsx.package.sizeLimit' && /data validation/.test(i.label))).toHaveLength(1);
    expect(item(none, 'xlsx.package.sizeLimit')?.count).toBe(1);
    const host = await detectXlsxLoss(bytes, { maxDvFormulaChars: 2048 });
    expect(host.items.find((i) => /data validation/.test(i.label))?.count).toBe(2);
  });

  it('keeps a list typed in with a long text as a list, and a text that is not a plain string as a formula the host must calculate', async () => {
    const bytes = await build({
      sheets: [
        {
          name: 'V',
          tail:
            '<dataValidations count="4">' +
            '<dataValidation type="list" sqref="A1"><formula1>"a,b"</formula1></dataValidation>' +
            '<dataValidation type="list" sqref="A2"><formula1>"a"&amp;"b"</formula1></dataValidation>' +
            `<dataValidation type="list" sqref="A3"><formula1>"${'x'.repeat(256)}"</formula1></dataValidation>` +
            '<dataValidation type="list" sqref="A4"><formula1>"say ""hi"",ok"</formula1></dataValidation>' +
            '</dataValidations>',
        },
      ],
    });
    // (the host says no formula is usable: the typed lists are not formulas, the other two are)
    const report = await detectXlsxLoss(bytes, { isCfFormulaUsable: () => false });
    expect(item(report, 'xlsx.dataValidation')?.count).toBe(2);
  });

  it('does not count an exclamation mark in a rule as a loss: a rule that names another sheet is enforced, and one in the Excel 2010 form is kept (xlsx.dv.crossSheet)', async () => {
    const bytes = await build({
      sheets: [{ tail: '<dataValidations><dataValidation type="custom" sqref="A1"><formula1>A2="Hi!"</formula1></dataValidation><dataValidation type="list" sqref="A2"><formula1>Other!A1:A3</formula1></dataValidation></dataValidations>' }],
    });
    expect(item(await full(bytes, { isCfFormulaUsable: () => true }), 'xlsx.dv.crossSheet')).toBeUndefined();
    expect(item(await full(bytes, { isCfFormulaUsable: () => true }), 'xlsx.dataValidation')).toBeUndefined();
  });

  it('reports threaded comments and formatted comment text per sheet', async () => {
    const bytes = await build({
      sheets: [
        { name: 'N', rels: [rel('rId1', 'comments', '../comments1.xml'), rel('rId2', 'threadedComment', '../threadedComments/t.xml')] },
        { name: 'M', rels: [rel('rId1', 'comments', '../comments-missing.xml')] },
      ],
      files: {
        'xl/comments1.xml':
          '<comments><commentList><comment ref="A1"><text><r><rPr><b/></rPr><t>x</t></r></text></comment><comment ref="A2"><text><t>plain</t></text></comment><comment ref="A3"><text><r><t>y</t></r></text></comment></commentList></comments>',
        'xl/threadedComments/t.xml': '<ThreadedComments><threadedComment id="1"/><threadedComment id="2" parentId="1"/></ThreadedComments>',
      },
    });
    const report = await full(bytes);
    expect(item(report, 'xlsx.comments.threaded')).toMatchObject({ count: 2, where: ['N'] });
    expect(item(report, 'xlsx.comments.richFormatting')).toMatchObject({ count: 1, where: ['N'] });
    expect(item(report, 'xlsx.comments')).toBeUndefined();
  });

  it('reports internal links and script schemes, and not ordinary external links', async () => {
    const bytes = await build({
      sheets: [
        {
          name: 'L',
          tail:
            '<hyperlinks>' +
            '<hyperlink ref="A1" location="Sheet2!A1"/>' +
            '<hyperlink ref="A2" r:id="rId1"/><hyperlink ref="A3" r:id="rId2"/><hyperlink ref="A4" r:id="rId3"/><hyperlink ref="A5" r:id="rId4"/>' +
            '<hyperlink ref="A6" r:id="rId9" location="X!A1"/><hyperlink ref="A7" r:id="rId9"/><hyperlink ref="A8"/>' +
            '<hyperlink ref="A9" r:id="rId5"/><hyperlink ref="A10" r:id="rId6" location="Z!A1"/></hyperlinks>',
          rels: [
            rel('rId1', 'hyperlink', 'https://example.com', true),
            rel('rId2', 'hyperlink', 'JavaScript:alert(1)', true),
            rel('rId3', 'hyperlink', '  vbscript:x', true),
            rel('rId4', 'hyperlink', '&#1;&#9;data:text/html,hi', true),
            rel('rId5', 'hyperlink', 'file:///etc/passwd', true),
            rel('rId6', 'hyperlink', 'javascript:alert(2)', true),
          ],
        },
      ],
    });
    const report = await full(bytes);
    // A1 and A6 have a location and no usable relationship (A6's rId9 is missing): internal; A7/A8 have neither
    expect(item(report, 'xlsx.links.internal')).toMatchObject({ count: 2, where: ['L'] });
    expect(item(report, 'xlsx.links.unsafeScheme')).toMatchObject({ count: 5, where: ['L'] });
    expect(item(report, 'xlsx.links.unsafeScheme')).toMatchObject({ state: 'approximated' });
    expect(item(report, 'xlsx.links.unsafeScheme')?.effect).toMatch(/^approximated: /);
    expect(item(report, 'xlsx.links.internal')).toMatchObject({ state: 'kept' });
  });

  it('checks the target as written, so a script link without TargetMode="External" is still reported', async () => {
    const bytes = await build({
      sheets: [{ tail: '<hyperlinks><hyperlink ref="A1" r:id="rId1"/><hyperlink ref="A2" r:id="rId2"/></hyperlinks>', rels: [rel('rId1', 'hyperlink', 'javascript:x'), rel('rId2', 'hyperlink', 'other.xlsx')] }],
    });
    // (a relative path is no link either: only http, https, mailto and tel addresses are)
    expect(item(await full(bytes), 'xlsx.links.unsafeScheme')?.count).toBe(2);
  });

  it('takes the first relationship of an id, as a search of the list did, and looks each link up (a sheet of thousands of them)', async () => {
    const n = 3_000;
    const links = Array.from({ length: n }, (_, i) => `<hyperlink ref="A${i + 1}" r:id="r${i}"/>`).join('');
    const rels = Array.from({ length: n }, (_, i) => rel(`r${i}`, 'hyperlink', i % 2 ? 'javascript:x' : 'https://example.com', true));
    // a second relationship with the id of the first, whose target is a script: the first (https) is the one a link finds
    rels.push(rel('r0', 'hyperlink', 'javascript:y', true));
    const bytes = await build({ sheets: [{ tail: `<hyperlinks>${links}</hyperlinks>`, rels }] });
    expect(item(await full(bytes), 'xlsx.links.unsafeScheme')?.count).toBe(n / 2);
  });

  it('does not call a note formatted for the author line and plain run properties that every note has', async () => {
    const note = (runs: string) => `<comment ref="A1"><text>${runs}</text></comment>`;
    const author = '<r><rPr><b/><sz val="9"/><rFont val="Tahoma"/></rPr><t>Author:\n</t></r>';
    const body = (extra = '') => `<r><rPr><sz val="9"/>${extra}<rFont val="Tahoma"/></rPr><t>text</t></r>`;
    const bytes = await build({
      sheets: [{ name: 'N', rels: [rel('rId1', 'comments', '../comments1.xml')] }],
      files: {
        'xl/comments1.xml': `<comments><commentList>${[
          note(author + body()), // Excel's shape: not formatted
          note(body()), // LibreOffice's shape: not formatted
          note(author + body('<i/>')), // italic text: formatted
          note(body() + '<r><rPr><sz val="14"/><rFont val="Tahoma"/></rPr><t>big</t></r>'), // two different run formats
          note(body() + body()), // the same format twice: not formatted
          '<comment ref="B1"/>',
        ].join('')}</commentList></comments>`,
      },
    });
    expect(item(await full(bytes), 'xlsx.comments.richFormatting')?.count).toBe(2);
  });
});

describe('drawing objects', () => {
  const anchor = (inner: string) => `<xdr:twoCellAnchor>${inner}</xdr:twoCellAnchor>`;
  const sp = (id: number, nvSpPr = '') => anchor(`<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="${id}" name="S"/>${nvSpPr || '<xdr:cNvSpPr/>'}</xdr:nvSpPr></xdr:sp>`);
  const drawing = (inner: string) => `<xdr:wsDr ${XDR}>${inner}</xdr:wsDr>`;
  const sheetWith = (inner: string, tail = '') => build({
    sheets: [{ name: 'D', tail, rels: [rel('rId1', 'drawing', '../drawings/drawing1.xml')] }],
    files: { 'xl/drawings/drawing1.xml': drawing(inner) },
  });

  it('reports shapes, connectors and text boxes separately, and shapes nested in groups', async () => {
    const bytes = await sheetWith(
      sp(2) +
        sp(3, '<xdr:cNvSpPr txBox="1"/>') +
        sp(4, '<xdr:cNvSpPr txBox="0"/>') +
        anchor('<xdr:cxnSp><xdr:nvCxnSpPr><xdr:cNvPr id="5" name="C"/></xdr:nvCxnSpPr></xdr:cxnSp>') +
        anchor('<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="6" name="G"/></xdr:nvGrpSpPr><xdr:sp><xdr:nvSpPr><xdr:cNvPr id="7" name="in"/><xdr:cNvSpPr/></xdr:nvSpPr></xdr:sp></xdr:grpSp>') +
        anchor('<xdr:graphicFrame><a:graphic><a:graphicData uri="dgm"/></a:graphic></xdr:graphicFrame>') +
        anchor('<xdr:sp><xdr:txBody/></xdr:sp>')
    );
    const report = await full(bytes);
    expect(item(report, 'xlsx.objects.shapes')).toMatchObject({ count: 5, where: ['D'] });
    expect(item(report, 'xlsx.objects.textBoxes')).toMatchObject({ count: 1 });
    expect(ids(report)).not.toContain('xlsx.charts');
  });

  describe('pictures (S16: the ones the editor draws are not reported)', () => {
    const PNG = Uint8Array.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 13, 0x49, 0x48, 0x44, 0x52, 0, 0, 0, 2, 0, 0, 0, 2, 8, 6, 0, 0, 0]);
    const EMF = Uint8Array.from([1, 0, 0, 0, ...new Array<number>(36).fill(0), 0x20, 0x45, 0x4d, 0x46, 0, 0, 0, 0]);
    const SVG = new TextEncoder().encode('<svg xmlns="http://www.w3.org/2000/svg"/>');
    // (an anchor the reader reads: a picture is drawn only where the reader models its anchor)
    const placed = (inner: string) => `<xdr:oneCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="9525" cy="9525"/>${inner}</xdr:oneCellAnchor>`;
    const pic = (embed: string | undefined, id = 2) => placed(`<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${id}" name="P"/></xdr:nvPicPr><xdr:blipFill>${embed === undefined ? '<a:blip/>' : `<a:blip r:embed="${embed}"/>`}</xdr:blipFill></xdr:pic>`);
    const pics = (inner: string, rels: string[], files: Record<string, Uint8Array | string>) =>
      build({ sheets: [{ name: 'D', tail: '', rels: [rel('rId1', 'drawing', '../drawings/drawing1.xml')] }], files: { 'xl/drawings/drawing1.xml': drawing(inner), 'xl/drawings/_rels/drawing1.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.join('')}</Relationships>`, ...files } });

    it('reports only the pictures that are not drawn: a metafile, a picture with no image named, one whose part is missing or outside the package', async () => {
      const bytes = await pics(
        pic('rId1', 2) + pic('rId1', 3) + pic('rId2', 4) + pic('rId3', 5) + pic(undefined, 6) + pic('rId4', 7) + pic('rId5', 8),
        [rel('rId1', 'image', '../media/a.png'), rel('rId2', 'image', '../media/b.emf'), rel('rId3', 'image', '../media/c.svg'), rel('rId4', 'image', '../media/gone.png'), rel('rId5', 'image', 'https://example.com/x.png', true)],
        { 'xl/media/a.png': PNG, 'xl/media/b.emf': EMF, 'xl/media/c.svg': SVG }
      );
      expect(item(await detectXlsxLoss(bytes), 'xlsx.images')).toMatchObject({ count: 4, state: 'kept', where: ['D'] });
    });

    it('tells a picture the file hides as kept, hidden, with the count, quoting the clause of ECMA-376 and saying that Excel is not verified (a hidden picture is not drawn, whatever its image)', async () => {
      const rels = [rel('rId1', 'image', '../media/a.png')];
      const files = { 'xl/media/a.png': PNG };
      const hidden = placed('<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="P" hidden="1"/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId1"/></xdr:blipFill></xdr:pic>');
      const alone = item(await detectXlsxLoss(await pics(hidden, rels, files)), 'xlsx.images');
      expect(alone).toMatchObject({ count: 1, state: 'kept', where: ['D'] });
      expect(alone?.effect).toContain('Hidden in this file: 1 (kept, hidden).');
      expect(alone?.effect).toContain('is kept, hidden: it is not drawn and has no placeholder');
      expect(alone?.effect).toContain('ECMA-376 Part 1, 20.1.2.2.8 cNvPr: "Specifies whether this DrawingML object shall be displayed"');
      expect(alone?.effect).toContain("Excel's behaviour is not verified (D8)");
      expect(alone?.effect).not.toContain('Excel does not show it either');
      // (two hidden, and one that is told for its format: the count is of the hidden ones)
      const two = await detectXlsxLoss(await pics(hidden + hidden.replace('id="2"', 'id="3"') + pic('rId2', 4), [...rels, rel('rId2', 'image', '../media/b.emf')], { ...files, 'xl/media/b.emf': EMF }));
      expect(item(two, 'xlsx.images')).toMatchObject({ count: 3, effect: expect.stringContaining('Hidden in this file: 2 (kept, hidden).') });
      // (none hidden: no count)
      const none = item(await detectXlsxLoss(await pics(pic('rId2', 4), [rel('rId2', 'image', '../media/b.emf')], { 'xl/media/b.emf': EMF })), 'xlsx.images');
      expect(none?.effect).not.toContain('Hidden in this file');
    });

    it('reports a picture inside a group (at any depth) as not drawn, though its format is one the editor draws: the group is kept as one placeholder, and a picture beside it is drawn', async () => {
      const inner = (id: number): string => `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${id}" name="P"/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId1"/></xdr:blipFill></xdr:pic>`;
      const group = (id: number, body: string): string => `<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="${id}" name="G"/></xdr:nvGrpSpPr>${body}</xdr:grpSp>`;
      const rels = [rel('rId1', 'image', '../media/a.png')];
      const files = { 'xl/media/a.png': PNG };
      const bytes = await pics(placed(group(2, inner(3) + group(4, inner(5)))) + pic('rId1', 6), rels, files);
      expect(item(await detectXlsxLoss(bytes), 'xlsx.images')).toMatchObject({ count: 2, state: 'kept', where: ['D'] });
      // the picture beside the group alone is drawn: nothing to report
      expect(ids(await detectXlsxLoss(await pics(pic('rId1', 6), rels, files)))).not.toContain('xlsx.images');
    });

    it('does not throw on a drawing that is not XML (no tree, no anchors): no anchor can be read from it, so its picture is told as an image no drawing holds (its part is not named by anything the detector can read)', async () => {
      const bytes = await pics('', [rel('rId1', 'image', '../media/a.png')], { 'xl/media/a.png': PNG, 'xl/drawings/drawing1.xml': 'this part is not XML at all' });
      const report = await detectXlsxLoss(bytes);
      expect(item(report, 'xlsx.images')).toMatchObject({ count: 1, effect: expect.stringMatching(/^lost: no drawing or sheet holds the image/) });
    });

    it('reports a raster picture whose header gives no pixels as not drawn (the editor does not draw what it cannot bound), and a drawn one beside it as drawn', async () => {
      const cut = Uint8Array.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 13, 0x49, 0x44, 0x41, 0x54, 0, 0, 0, 2, 0, 0, 0, 2, 8, 6, 0, 0, 0]);
      const bytes = await pics(pic('rId1', 2) + pic('rId2', 3), [rel('rId1', 'image', '../media/a.png'), rel('rId2', 'image', '../media/cut.png')], { 'xl/media/a.png': PNG, 'xl/media/cut.png': cut });
      expect(item(await detectXlsxLoss(bytes), 'xlsx.images')).toMatchObject({ count: 1, state: 'kept', where: ['D'] });
    });

    it('tells an SVG over the paint budget at the extent the file gives it once for its part, as xlsx.images.svgOverBudget, kept, and counts it as a picture that is not drawn (a small one, a hidden one and a part used twice are not told twice)', async () => {
      const heavy = new TextEncoder().encode(`<svg xmlns="http://www.w3.org/2000/svg">${'<rect width="9" height="9"/>'.repeat(700)}</svg>`);
      const big = (embed: string, id: number, hidden = ''): string =>
        pic(embed, id).replace('cx="9525" cy="9525"', `cx="${1200 * 9525}" cy="${800 * 9525}"`).replace(`<xdr:cNvPr id="${id}" name="P"/>`, `<xdr:cNvPr id="${id}" name="P"${hidden}/>`);
      const rels = [rel('rId1', 'image', '../media/heavy.svg'), rel('rId2', 'image', '../media/a.png')];
      const files = { 'xl/media/heavy.svg': heavy, 'xl/media/a.png': PNG };
      // (the same part named by two objects at that size: told once; a 1x1 px object of the same part is a small box, a hidden one is told as hidden only)
      const report = await detectXlsxLoss(await pics(big('rId1', 2) + big('rId1', 3) + pic('rId1', 4) + big('rId1', 5, ' hidden="1"') + pic('rId2', 6), rels, files));
      expect(item(report, 'xlsx.images.svgOverBudget')).toMatchObject({ count: 1, state: 'kept', where: ['D'], label: 'SVG image(s) over the paint budget' });
      expect(item(report, 'xlsx.images.svgOverBudget')?.effect).toContain('is not drawn, whatever its size in bytes');
      expect(item(report, 'xlsx.images.svgOverBudget')?.effect).toContain('xlsx.images.svgOverBudget');
      expect(item(report, 'xlsx.images.svgOverBudget')?.effect).toContain('D8: not verified');
      // (the two big pictures and the hidden one are not drawn; the 1x1 px object of the part is, and so is the PNG)
      expect(item(report, 'xlsx.images')).toMatchObject({ count: 3 });
      // (the part is small at its extent: not told, and drawn)
      const small = await detectXlsxLoss(await pics(pic('rId1', 4), rels, files));
      expect(ids(small)).not.toContain('xlsx.images.svgOverBudget');
      expect(ids(small)).not.toContain('xlsx.images');
      // (hidden only: no SVG item, the picture is told as hidden)
      const hiddenOnly = await detectXlsxLoss(await pics(big('rId1', 2, ' hidden="1"'), rels, files));
      expect(ids(hiddenOnly)).not.toContain('xlsx.images.svgOverBudget');
      expect(item(hiddenOnly, 'xlsx.images')?.effect).toContain('Hidden in this file: 1 (kept, hidden).');
    });

    it('tells a chart that the editor would draw read only but whose drawing is over the paint budget at the extent the file gives it, once for its part, as xlsx.charts.overBudget, kept (a small chart, a hidden one, a chart the editor does not draw at all and a part used twice are not told twice)', async () => {
      const CNS = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"';
      const series = (n: number, points: number): string =>
        Array.from({ length: n }, (_, k) => `<c:ser><c:tx><c:v>S${k}</c:v></c:tx><c:val><c:numLit><c:ptCount val="${points}"/>${Array.from({ length: points }, (_, i) => `<c:pt idx="${i}"><c:v>${(i * 7 + k) % 23}</c:v></c:pt>`).join('')}</c:numLit></c:val></c:ser>`).join('');
      const part = (plot: string): string => `<c:chartSpace ${CNS}><c:chart><c:plotArea>${plot}</c:plotArea></c:chart></c:chartSpace>`;
      const heavy = part(`<c:barChart><c:barDir val="col"/>${series(4, 100)}</c:barChart>`);
      const light = part(`<c:barChart><c:barDir val="col"/>${series(1, 4)}</c:barChart>`);
      const scatter = part(`<c:scatterChart>${series(4, 100)}</c:scatterChart>`);
      const frame = (embed: string, id: number, size: [number, number], hidden = ''): string =>
        placed(`<xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="${id}" name="C"${hidden}/></xdr:nvGraphicFramePr><a:graphic><a:graphicData uri="c"><c:chart r:id="${embed}"/></a:graphicData></a:graphic></xdr:graphicFrame>`).replace('cx="9525" cy="9525"', `cx="${size[0] * 9525}" cy="${size[1] * 9525}"`);
      const rels = [rel('rId1', 'chart', '../charts/heavy.xml'), rel('rId2', 'chart', '../charts/light.xml'), rel('rId3', 'chart', '../charts/scatter.xml'), rel('rId4', 'chart', '../charts/gone.xml')];
      const files = { 'xl/charts/heavy.xml': heavy, 'xl/charts/light.xml': light, 'xl/charts/scatter.xml': scatter };
      const report = await detectXlsxLoss(await pics(frame('rId1', 2, [1200, 800]) + frame('rId1', 3, [600, 400]) + frame('rId1', 4, [800, 500], ' hidden="1"') + frame('rId2', 5, [480, 320]) + frame('rId3', 6, [480, 320]) + frame('rId4', 7, [480, 320]), rels, files));
      expect(item(report, 'xlsx.charts.overBudget')).toMatchObject({ count: 1, state: 'kept', where: ['D'], label: 'chart(s) over a drawing budget' });
      expect(item(report, 'xlsx.charts.overBudget')?.effect).toContain('xlsx.charts.overBudget');
      expect(item(report, 'xlsx.charts.overBudget')?.effect).toContain('D8: not verified');
      // (every chart is still told as kept under xlsx.charts: nothing is new lost, and the effect says what is drawn)
      expect(item(report, 'xlsx.charts')).toMatchObject({ state: 'kept' });
      expect(item(report, 'xlsx.charts')?.effect).toContain('drawn read only from them, as saved');
      // (a two-cell anchor gives the object no extent of its own: the part is charged at the largest bitmap the editor paints, and the heavy part is over at that too)
      const corner = (tag: string): string => `<xdr:${tag}><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;
      const twoCell = `<xdr:twoCellAnchor>${corner('from')}${corner('to')}<xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="9" name="C"/></xdr:nvGraphicFramePr><a:graphic><a:graphicData uri="c"><c:chart r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame></xdr:twoCellAnchor>`;
      expect(item(await detectXlsxLoss(await pics(twoCell + twoCell, rels, files)), 'xlsx.charts.overBudget')).toMatchObject({ count: 1, state: 'kept' });
      // (nothing over: the light chart, the scatter chart and the part that is not there are not told as over the budget)
      const fine = await detectXlsxLoss(await pics(frame('rId2', 5, [480, 320]) + frame('rId3', 6, [480, 320]) + frame('rId4', 7, [480, 320]) + frame('rId1', 4, [800, 500], ' hidden="1"'), rels, files));
      expect(ids(fine)).not.toContain('xlsx.charts.overBudget');
    });

    it('decides a chart whose box the file does not give (a two-cell anchor) at the largest bitmap the editor paints, so every chart the editor shows as a placeholder is told: a line chart of paint weight between 150 and 240 is told in a two-cell anchor, and not in a one-cell box of 480 x 320 px that holds it', async () => {
      const CNS = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"';
      const points = 70;
      const series = Array.from({ length: 2 }, (_, k) => `<c:ser><c:tx><c:v>S${k}</c:v></c:tx><c:val><c:numLit><c:ptCount val="${points}"/>${Array.from({ length: points }, (_, i) => `<c:pt idx="${i}"><c:v>${(i * 7 + k) % 23}</c:v></c:pt>`).join('')}</c:numLit></c:val></c:ser>`).join('');
      const part = `<c:chartSpace ${CNS}><c:chart><c:plotArea><c:lineChart>${series}</c:lineChart></c:plotArea></c:chart></c:chartSpace>`;
      const rels = [rel('rId1', 'chart', '../charts/line.xml')];
      const files = { 'xl/charts/line.xml': part };
      const graphic = (id: number): string => `<xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="${id}" name="C"/></xdr:nvGraphicFramePr><a:graphic><a:graphicData uri="c"><c:chart r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame>`;
      const corner = (tag: string): string => `<xdr:${tag}><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;
      const twoCell = `<xdr:twoCellAnchor>${corner('from')}${corner('to')}${graphic(2)}</xdr:twoCellAnchor>`;
      const oneCell = (w: number, h: number): string => `<xdr:oneCellAnchor>${corner('from')}<xdr:ext cx="${w * 9525}" cy="${h * 9525}"/>${graphic(3)}</xdr:oneCellAnchor>`;
      // (its weight is between the two bounds: over at 0.4 MP, under at a quarter of a megapixel)
      const read = readChartPart(new TextEncoder().encode(part));
      const weight = read.ok ? (chartPaintWeight(read.data) as number) : 0;
      expect([weight > 150, weight < 240]).toEqual([true, true]);
      expect(item(await detectXlsxLoss(await pics(twoCell, rels, files)), 'xlsx.charts.overBudget')).toMatchObject({ count: 1, state: 'kept' });
      expect(item(await detectXlsxLoss(await pics(twoCell, rels, files)), 'xlsx.charts.overBudget')?.effect).toContain('a box the file does not give');
      // (a two-cell anchor whose frame states an extent of 480 x 320 px is no box either: the cells give it)
      const withExtent = twoCell.replace('</xdr:nvGraphicFramePr>', '</xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="4572000" cy="3048000"/></xdr:xfrm>');
      expect(item(await detectXlsxLoss(await pics(withExtent, rels, files)), 'xlsx.charts.overBudget')).toMatchObject({ count: 1 });
      expect(ids(await detectXlsxLoss(await pics(oneCell(480, 320), rels, files)))).not.toContain('xlsx.charts.overBudget');
      expect(item(await detectXlsxLoss(await pics(oneCell(1200, 800), rels, files)), 'xlsx.charts.overBudget')).toMatchObject({ count: 1 });
    });

    describe('xlsx.charts.overBudget: one key (the content hash) and every reason', () => {
      const CNS = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"';
      const series = (n: number, points: number, seed = 0): string =>
        Array.from({ length: n }, (_, k) => `<c:ser><c:tx><c:v>S${k}-${seed}</c:v></c:tx><c:val><c:numLit><c:ptCount val="${points}"/>${Array.from({ length: points }, (_, i) => `<c:pt idx="${i}"><c:v>${(i * 7 + k + seed) % 23}</c:v></c:pt>`).join('')}</c:numLit></c:val></c:ser>`).join('');
      const part = (plot: string): string => `<c:chartSpace ${CNS}><c:chart><c:plotArea>${plot}</c:plotArea></c:chart></c:chartSpace>`;
      const frame = (embed: string, id: number): string =>
        placed(`<xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="${id}" name="C"/></xdr:nvGraphicFramePr><a:graphic><a:graphicData uri="c"><c:chart r:id="${embed}"/></a:graphicData></a:graphic></xdr:graphicFrame>`).replace('cx="9525" cy="9525"', `cx="${480 * 9525}" cy="${320 * 9525}"`);

      it('two chart parts with the same bytes are one item (the export tells them once too)', async () => {
        const heavy = part(`<c:barChart><c:barDir val="col"/>${series(4, 100)}</c:barChart>`);
        const rels = [rel('rId1', 'chart', '../charts/a.xml'), rel('rId2', 'chart', '../charts/b.xml')];
        const twin = await detectXlsxLoss(await pics(frame('rId1', 2) + frame('rId2', 3), rels, { 'xl/charts/a.xml': heavy, 'xl/charts/b.xml': heavy }));
        expect(item(twin, 'xlsx.charts.overBudget')).toMatchObject({ count: 1, state: 'kept' });
        // (a different byte makes a different part: two items)
        const apart = await detectXlsxLoss(await pics(frame('rId1', 2) + frame('rId2', 3), rels, { 'xl/charts/a.xml': heavy, 'xl/charts/b.xml': `${heavy}<!-- b -->` }));
        expect(item(apart, 'xlsx.charts.overBudget')).toMatchObject({ count: 2 });
      });

      it('a pie of more slices than a sheet draws (12) is told as over, with the same id (reason: cap), a pie of 12 is not, and a pie of 2,000 points the allow-list refuses is told the same', async () => {
        const pie = (n: number): string => part(`<c:pieChart>${series(1, n)}</c:pieChart>`);
        const told = async (xml: string): Promise<ReturnType<typeof item>> => item(await detectXlsxLoss(await pics(frame('rId1', 2), [rel('rId1', 'chart', '../charts/a.xml')], { 'xl/charts/a.xml': xml })), 'xlsx.charts.overBudget');
        expect(await told(pie(13))).toMatchObject({ count: 1, state: 'kept' });
        expect(await told(pie(2000))).toMatchObject({ count: 1, state: 'kept' });
        expect(await told(pie(12))).toBeUndefined();
      });

      it('more series than the reader draws is told as over, with the same id (reason: cap), and its effect names the caps and the read budget', async () => {
        const report = await detectXlsxLoss(await pics(frame('rId1', 2), [rel('rId1', 'chart', '../charts/a.xml')], { 'xl/charts/a.xml': part(`<c:barChart><c:barDir val="col"/>${series(65, 1)}</c:barChart>`) }));
        expect(item(report, 'xlsx.charts.overBudget')).toMatchObject({ count: 1, state: 'kept' });
        expect(item(report, 'xlsx.charts.overBudget')?.effect).toMatch(/more than 64 series or 2000 points in its cache, or a pie of more than 12 slices \(reason: cap\)/);
        expect(item(report, 'xlsx.charts.overBudget')?.effect).toMatch(/64 distinct parts and 8 MiB.*reason: budget/);
      });

      it('a chart part over 2 MiB takes no share of the read budget and is not told as over: it is the placeholder `xlsx.charts` tells (the part is not held for reading)', async () => {
        const big = `${part(`<c:barChart><c:barDir val="col"/>${series(4, 100)}</c:barChart>`)}<!-- ${' '.repeat(2 * 1024 * 1024 + 10)} -->`;
        const report = await detectXlsxLoss(await pics(frame('rId1', 2), [rel('rId1', 'chart', '../charts/a.xml')], { 'xl/charts/a.xml': big }));
        expect(ids(report)).not.toContain('xlsx.charts.overBudget');
        expect(item(report, 'xlsx.charts')).toMatchObject({ state: 'kept' });
      });

      it('a workbook reads 64 distinct chart parts: the 65th (by content hash) is told as over (reason: budget), and 64 are not', async () => {
        const book = (n: number): Promise<Uint8Array> => {
          const files: Record<string, string> = {};
          const rels: string[] = [];
          let inner = '';
          for (let i = 0; i < n; i++) {
            files[`xl/charts/c${i}.xml`] = part(`<c:barChart><c:barDir val="col"/>${series(1, 3, i)}</c:barChart>`);
            rels.push(rel(`rId${i + 1}`, 'chart', `../charts/c${i}.xml`));
            inner += frame(`rId${i + 1}`, i + 2);
          }
          return pics(inner, rels, files);
        };
        expect(item(await detectXlsxLoss(await book(65)), 'xlsx.charts.overBudget')).toMatchObject({ count: 1, state: 'kept' });
        expect(ids(await detectXlsxLoss(await book(64)))).not.toContain('xlsx.charts.overBudget');
      });
    });

    it('reports nothing for a workbook whose pictures are all drawn (and does not call their parts orphans)', async () => {
      const bytes = await pics(pic('rId1', 2) + pic('rId2', 3), [rel('rId1', 'image', '../media/a.png'), rel('rId2', 'image', '../media/c.svg')], { 'xl/media/a.png': PNG, 'xl/media/c.svg': SVG });
      expect(ids(await detectXlsxLoss(bytes))).not.toContain('xlsx.images');
    });
  });

  it('tells a chart, a shape and a text box the file hides as kept, hidden, with the count (none is drawn and none has a placeholder), and says nothing of it for those that are not hidden', async () => {
    // (anchors the reader reads: an object is modelled, and so told as hidden, only where its anchor has its corners)
    const corner = (tag: string): string => `<xdr:${tag}><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;
    const placed2 = (inner: string): string => `<xdr:twoCellAnchor>${corner('from')}${corner('to')}${inner}</xdr:twoCellAnchor>`;
    const chart = (id: number, hidden: boolean) => placed2(`<xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="${id}" name="C"${hidden ? ' hidden="1"' : ''}/></xdr:nvGraphicFramePr><a:graphic><a:graphicData uri="c"><c:chart r:id="rId9"/></a:graphicData></a:graphic></xdr:graphicFrame>`);
    const shape = (id: number, txBox: boolean, hidden: boolean) =>
      placed2(`<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="${id}" name="S"${hidden ? ' hidden="true"' : ''}/><xdr:cNvSpPr${txBox ? ' txBox="1"' : ''}/></xdr:nvSpPr></xdr:sp>`);
    const bytes = await sheetWith(chart(2, true) + chart(3, true) + chart(4, false) + shape(5, false, true) + shape(6, false, false) + shape(7, true, true) + shape(8, true, false));
    const report = await full(bytes);
    expect(item(report, 'xlsx.charts')?.effect).toContain('Hidden in this file: 2 (kept, hidden).');
    expect(item(report, 'xlsx.objects.shapes')?.effect).toContain('A shape the file hides');
    expect(item(report, 'xlsx.objects.shapes')?.effect).toContain('Hidden in this file: 1 (kept, hidden).');
    expect(item(report, 'xlsx.objects.textBoxes')?.effect).toContain('A text box the file hides');
    expect(item(report, 'xlsx.objects.textBoxes')?.effect).toContain('Hidden in this file: 1 (kept, hidden).');
    const plain = await full(await sheetWith(chart(2, false) + shape(5, false, false) + shape(7, true, false)));
    for (const id of ['xlsx.charts', 'xlsx.objects.shapes', 'xlsx.objects.textBoxes']) {
      expect(item(plain, id)?.effect).toContain('is kept, hidden: it is not drawn and has no placeholder');
      expect(item(plain, id)?.effect).not.toContain('Hidden in this file');
    }
  });

  it('counts a chart once even when its markup is repeated in a compatibility fallback', async () => {
    const chart = '<xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="C"/></xdr:nvGraphicFramePr><a:graphic><a:graphicData uri="c"><c:chart/></a:graphicData></a:graphic></xdr:graphicFrame>';
    const bytes = await sheetWith(`<mc:AlternateContent><mc:Choice Requires="cx">${anchor(chart)}</mc:Choice><mc:Fallback>${anchor(chart)}</mc:Fallback></mc:AlternateContent>`);
    expect(item(await detectXlsxLoss(bytes), 'xlsx.charts')).toMatchObject({ count: 1 });
  });

  it('does not count a control or an embedded object a second time as a shape or picture', async () => {
    const bytes = await build({
      sheets: [
        {
          name: 'D',
          tail:
            '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="x14"><controls>' +
            '<mc:AlternateContent><mc:Choice Requires="x14"><control shapeId="10" r:id="rId2"/></mc:Choice><mc:Fallback><control shapeId="10"/></mc:Fallback></mc:AlternateContent>' +
            '<mc:AlternateContent><mc:Choice Requires="x14"><control r:id="rId3"/></mc:Choice></mc:AlternateContent>' +
            '</controls></mc:Choice></mc:AlternateContent>' +
            '<oleObjects><oleObject progId="Word.Document" shapeId="11" r:id="rId4"/><oleObject progId="x"/></oleObjects>',
          rels: [rel('rId1', 'drawing', '../drawings/drawing1.xml')],
        },
      ],
      files: {
        'xl/drawings/drawing1.xml': drawing(
          sp(10) + anchor('<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="11" name="ole"/></xdr:nvPicPr></xdr:pic>') + sp(12) + anchor('<xdr:pic><xdr:nvPicPr><xdr:cNvPr name="noid"/></xdr:nvPicPr></xdr:pic>')
        ),
      },
    });
    const report = await full(bytes);
    expect(item(report, 'xlsx.objects.formControls')).toMatchObject({ count: 2, where: ['D'] });
    expect(item(report, 'xlsx.objects.embeddedObjects')).toMatchObject({ count: 2, where: ['D'] });
    // what is left of the drawing: one shape and the one picture with no id
    expect(item(report, 'xlsx.objects.shapes')).toMatchObject({ count: 1 });
    expect(item(report, 'xlsx.images')).toMatchObject({ count: 1 });
  });

  it('counts a control that names an ActiveX relationship apart from the form controls, as lost (ActiveX is never kept), and the form controls as kept', async () => {
    const bytes = await build({
      sheets: [{ name: 'D', tail: '<controls><control shapeId="1" r:id="rId1"/><control shapeId="2" r:id="rId2"/><control shapeId="3"/></controls>', rels: [rel('rId1', 'control', '../activeX/activeX1.xml'), rel('rId2', 'ctrlProp', '../ctrlProps/ctrlProp1.xml')] }],
    });
    const report = await full(bytes);
    expect(item(report, 'xlsx.objects.activeX')).toMatchObject({ count: 1, where: ['D'], effect: expect.stringMatching(/^lost: /) });
    expect(item(report, 'xlsx.objects.formControls')).toMatchObject({ count: 2, state: 'kept' });
  });

  it('counts what no sheet or drawing holds by its part, as lost: nothing names the part, so it is not kept', async () => {
    const bytes = await build({ files: { 'xl/charts/chart1.xml': '<c/>', 'xl/media/image1.png': 'x', 'xl/ctrlProps/ctrlProp1.xml': '<c/>', 'xl/embeddings/oleObject1.bin': 'x' } });
    const report = await full(bytes);
    for (const id of ['xlsx.charts', 'xlsx.images', 'xlsx.objects.formControls', 'xlsx.objects.embeddedObjects']) {
      expect(item(report, id)).toMatchObject({ count: 1, effect: expect.stringMatching(/^lost: /) });
      expect(item(report, id)?.state).toBeUndefined();
    }
  });

  it('falls back to the control and embedding parts when the sheet does not list them', async () => {
    const bytes = await build({ files: { 'xl/ctrlProps/ctrlProp1.xml': '<formControlPr/>', 'xl/ctrlProps/ctrlProp2.xml': '<formControlPr/>', 'xl/embeddings/oleObject1.bin': 'x' } });
    const report = await full(bytes);
    expect(item(report, 'xlsx.objects.formControls')?.count).toBe(2);
    expect(item(report, 'xlsx.objects.embeddedObjects')?.count).toBe(1);
  });

  it('reports pictures in cells and other rich values from the rich data parts', async () => {
    const bytes = await build({
      files: {
        'xl/richData/rdrichvaluestructure.xml': '<rvStructures count="2"><s t="_localImage"><k n="x" t="i"/></s><s t="_stock"/></rvStructures>',
        'xl/richData/rdrichvalue.xml': '<rvData><rv s="0"/><rv s="0"/><rv s="1"/><rv s="7"/></rvData>',
      },
    });
    const report = await full(bytes);
    expect(item(report, 'xlsx.objects.cellImages')?.count).toBe(2);
    expect(item(report, 'xlsx.workbook.richData')?.count).toBe(2);
    expect(item(report, 'xlsx.images')?.count).toBe(2);
    const unreadable = await full(await build({ files: { 'xl/richData/other.xml': '<x/>' } }));
    expect(item(unreadable, 'xlsx.workbook.richData')?.count).toBe(1);
    const legacy = await full(await build({ files: { 'xl/cellimages.xml': '<etc:cellImages xmlns:etc="e"><etc:cellImage/><etc:cellImage/></etc:cellImages>' } }));
    expect(item(legacy, 'xlsx.objects.cellImages')?.count).toBe(2);
  });
});

// ---------------------------------------------------------------------------
// Package level
// ---------------------------------------------------------------------------

describe('package level', () => {
  const OLE = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
  const utf16 = (s: string) => [...s].flatMap((c) => [c.charCodeAt(0), 0]);

  it('names the parts nothing reads or reports, once, and not the known ones', async () => {
    const bytes = await build({
      files: {
        'docProps/core.xml': '<x/>',
        'xl/theme/theme1.xml': '<x/>',
        'xl/calcChain.xml': '<x/>',
        'customXml/item1.xml': '<x/>',
        'xl/dialogsheets/sheet1.xml': '<x/>',
        'xl/diagrams/data1.xml': '<x/>',
      },
    });
    const report = await full(bytes);
    // (custom XML is kept as written, so it is not among the parts nothing reads)
    expect(item(report, 'xlsx.package.unaccountedParts')).toMatchObject({
      count: 2,
      where: ['xl/dialogsheets/sheet1.xml', 'xl/diagrams/data1.xml'],
    });
    expect(ids(await detectXlsxLoss(bytes))).toEqual([]);
  });

  it('caps the part names at five but counts them all', async () => {
    const files = Object.fromEntries(Array.from({ length: 8 }, (_, i) => [`extra/p${i}.xml`, '<x/>']));
    const report = await full(await build({ files }));
    expect(item(report, 'xlsx.package.unaccountedParts')?.count).toBe(8);
    expect(item(report, 'xlsx.package.unaccountedParts')?.where).toHaveLength(5);
  });

  it('does not call a zip without a workbook an unaccounted package (it is not a workbook at all)', async () => {
    const zip = new JSZip();
    zip.file('mimetype', 'application/vnd.oasis.opendocument.spreadsheet');
    zip.file('content.xml', '<office:document-content/>');
    zip.file('dir/', '');
    expect(await full(await zip.generateAsync({ type: 'uint8array' }))).toEqual({ format: 'xlsx', items: [] });
  });

  it('recognises an encrypted package and a legacy binary workbook by their OLE container', async () => {
    const encrypted = await full(new Uint8Array([...OLE, 0, 0, ...utf16('EncryptionInfo'), ...utf16('EncryptedPackage')]));
    expect(ids(encrypted)).toEqual(['xlsx.package.encrypted']);
    expect(encrypted.items[0].effect).toMatch(/^lost: /);
    const legacy = await full(new Uint8Array([...OLE, 0, 0, ...utf16('Workbook')]));
    expect(ids(legacy)).toEqual(['xlsx.package.legacyBinary']);
    // summary detail stays quiet: the importer reports these files by failing with a named error
    expect(await detectXlsxLoss(new Uint8Array([...OLE, 0, 0, ...utf16('Workbook')]))).toEqual({ format: 'xlsx', items: [] });
  });

  it('reports a file over the importers\' package size limit without scanning it (the importer refuses it)', async () => {
    const report = await full(new Uint8Array(100 * 1024 * 1024 + 1));
    expect(report.items).toEqual([
      {
        id: 'xlsx.package.sizeLimit',
        label: 'package over the size limit',
        count: 1,
        effect: 'lost: not scanned, and the importer refuses it',
        where: ['the file itself'],
      },
    ]);
    expect(await detectXlsxLoss(new Uint8Array(100 * 1024 * 1024 + 1))).toEqual({ format: 'xlsx', items: [] });
  });

  it('recognises a binary (.xlsb) workbook', async () => {
    const report = await full(await build({ files: { 'xl/workbook.bin': 'x' } }));
    expect(item(report, 'xlsx.package.legacyBinary')).toMatchObject({ count: 1 });
  });

  it('never throws on empty, garbage, truncated or non-workbook input', async () => {
    const empty = { format: 'xlsx', items: [] };
    expect(await detectXlsxLoss(new Uint8Array(0))).toEqual(empty);
    expect(await full(new Uint8Array(0))).toEqual(empty);
    expect(await full(new Uint8Array([1, 2, 3]))).toEqual(empty);
    expect(await full(new TextEncoder().encode('PK\u0003\u0004 not really a zip'))).toEqual(empty);
    expect(await full(new Uint8Array(4096).map((_, i) => (i * 131) & 255))).toEqual(empty);
    const bytes = await build({ sheets: [{ tail: '<autoFilter ref="A1"><filterColumn colId="0"><top10 val="3"/></filterColumn></autoFilter>' }] });
    expect(await full(bytes.slice(0, Math.floor(bytes.length / 2)))).toEqual(empty);
    expect(await detectXlsxLoss(bytes.slice(0, 30))).toEqual(empty);
  });

  it('reports what it can when a part is malformed, a relationship dangles or a stream is corrupt', async () => {
    const bytes = await build({
      sheets: [
        { name: 'Bad', raw: 'this is <not xml', rels: ['<Relationship Id="r1" Type="x/drawing" Target="../drawings/missing.xml"/>'] },
        { name: 'Good', tail: '<autoFilter ref="A1"><filterColumn colId="0"><top10 val="3"/></filterColumn></autoFilter>' },
      ],
      workbook: '<definedNames><definedName name="N">x</definedName></definedNames>',
      styles: '<<<',
      sharedStrings: '</si>',
    });
    const report = await full(bytes);
    expect(ids(report)).toEqual(['xlsx.autoFilter', 'xlsx.definedNames']);

    const zip = new JSZip();
    zip.file('xl/workbook.xml', `<workbook ${MAIN}><sheets><sheet name="A" sheetId="1" r:id="rId1"/></sheets><definedNames><definedName name="N">x</definedName></definedNames></workbook>`);
    zip.file('xl/_rels/workbook.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`);
    zip.file('xl/worksheets/sheet1.xml', `<worksheet ${MAIN}>${'<sheetData/>'.repeat(200)}</worksheet>`);
    const good = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
    // corrupt the compressed stream of the sheet part: flip bytes in the middle of the archive
    const damaged = good.slice();
    const at = good.length >> 1;
    for (let i = 0; i < 16; i++) damaged[at + i] ^= 0xff;
    const out = await full(damaged);
    expect(out.format).toBe('xlsx');
  });

  it('goes on when a part cannot be read from the archive', async () => {
    const bytes = await build({ sheets: [{ name: 'Broken', tail: '<autoFilter ref="A1"><filterColumn colId="0"><top10 val="3"/></filterColumn></autoFilter>' }, { name: 'Fine', tail: '<autoFilter ref="A1"><filterColumn colId="0"><top10 val="3"/></filterColumn></autoFilter>' }] });
    const real = JSZip.loadAsync.bind(JSZip);
    const spy = jest.spyOn(JSZip, 'loadAsync').mockImplementation(async (data: Parameters<typeof JSZip.loadAsync>[0]) => {
      const zip = await real(data);
      const broken = zip.file('xl/worksheets/sheet1.xml') as unknown as { internalStream: () => unknown };
      const failing = { on(event: string, fn: () => void) { if (event === 'error') setTimeout(fn, 0); return failing; }, pause: () => failing, resume: () => failing };
      broken.internalStream = () => failing;
      return zip;
    });
    try {
      const report = await detectXlsxLoss(bytes);
      expect(item(report, 'xlsx.autoFilter')).toMatchObject({ count: 1, where: ['Fine'] });
    } finally {
      spy.mockRestore();
    }
  });

  it('reads a relationship with missing attributes and resolves parent-relative targets', async () => {
    const bytes = await build({
      sheets: [{ name: 'D', rels: ['<Relationship Id="rId1" Type="x/drawing" Target="../drawings/./drawing1.xml"/>', '<Relationship/>', `<Relationship Id="rId5" Type="${REL}/drawing" Target="/xl/drawings/drawing1.xml"/>`] }],
      files: { 'xl/drawings/drawing1.xml': `<xdr:wsDr ${XDR}><xdr:twoCellAnchor><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="P"/></xdr:nvPicPr></xdr:pic></xdr:twoCellAnchor></xdr:wsDr>` },
    });
    // the same drawing is reachable through two relationships: it is counted once per relationship
    expect(item(await detectXlsxLoss(bytes), 'xlsx.images')?.count).toBe(2);
  });

  it('refuses entity expansion and external entities: the markup is read, the entities are not', async () => {
    const doctype =
      '<?xml version="1.0"?><!DOCTYPE worksheet [<!ENTITY lol "lol"><!ENTITY lol2 "&lol;&lol;&lol;&lol;&lol;&lol;&lol;&lol;&lol;&lol;"><!ENTITY ext SYSTEM "file:///etc/passwd">]>';
    const bytes = await build({
      sheets: [{ name: '&lol2;', raw: `${doctype}<worksheet ${MAIN}><sheetData/><sheetProtection sheet="1"/><autoFilter ref="&ext;"><filterColumn colId="0"><top10 val="3"/></filterColumn></autoFilter></worksheet>` }],
      workbook: '<definedNames><definedName name="&lol2;">x</definedName></definedNames>',
    });
    const report = await detectXlsxLoss(bytes);
    expect(ids(report)).toEqual(['xlsx.autoFilter', 'xlsx.definedNames', 'xlsx.sheetProtection']);
    // the name comes back exactly as written, not expanded to 'lollollol...'
    expect(item(report, 'xlsx.definedNames')?.where).toEqual(['&lol2;']);
  });

  it('does not stack-overflow or hang on deeply nested XML', async () => {
    const deep = `<worksheet ${MAIN}>${'<a>'.repeat(5000)}<autoFilter ref="A1"><filterColumn colId="0"><top10 val="3"/></filterColumn></autoFilter>${'</a>'.repeat(5000)}</worksheet>`;
    const report = await detectXlsxLoss(await build({ sheets: [{ raw: deep }], workbook: '<workbookProtection lockStructure="1"/>' }));
    expect(ids(report)).toEqual(['xlsx.workbookProtection']);
  });

  it('counts a very large number of features quickly', async () => {
    const rules = `<conditionalFormatting sqref="A1"><cfRule type="colorScale" priority="1">${FOUR_STOPS}</cfRule></conditionalFormatting>`.repeat(20000);
    const started = Date.now();
    const report = await detectXlsxLoss(await build({ sheets: [{ tail: rules }] }));
    expect(item(report, 'xlsx.conditionalFormatting')?.count).toBe(20000);
    expect(Date.now() - started).toBeLessThan(10000);
  });

  it('skips a part that is over the size limit and names it at the full level', async () => {
    const saved = { ...LIMITS };
    LIMITS.partBytes = 600;
    try {
      const bytes = await build({
        sheets: [{ name: 'Huge', tail: `<autoFilter ref="A1"><filterColumn colId="0"><top10 val="3"/></filterColumn></autoFilter><!-- ${'x'.repeat(2000)} -->` }, { name: 'Small', tail: '<autoFilter ref="A1"><filterColumn colId="0"><top10 val="3"/></filterColumn></autoFilter>' }],
      });
      const summary = await detectXlsxLoss(bytes);
      expect(item(summary, 'xlsx.autoFilter')).toMatchObject({ count: 1, where: ['Small'] });
      expect(ids(summary)).not.toContain('xlsx.package.sizeLimit');
      const report = await full(bytes);
      expect(item(report, 'xlsx.package.sizeLimit')).toMatchObject({ count: 1, where: ['xl/worksheets/sheet1.xml'] });
    } finally {
      Object.assign(LIMITS, saved);
    }
  });

  it('stops reading once the total size budget is spent', async () => {
    const saved = { ...LIMITS };
    const filler = `<!-- ${'x'.repeat(700)} -->`;
    const bytes = await build({
      sheets: ['A', 'B', 'C'].map((name) => ({ name, tail: `<autoFilter ref="A1"><filterColumn colId="0"><top10 val="3"/></filterColumn></autoFilter>${filler}` })),
    });
    LIMITS.totalBytes = 2000;
    try {
      const report = await full(bytes);
      expect(item(report, 'xlsx.autoFilter')).toMatchObject({ count: 1, where: ['A'] });
      expect(item(report, 'xlsx.package.sizeLimit')).toMatchObject({ count: 2, where: ['xl/worksheets/sheet2.xml', 'xl/worksheets/sheet3.xml'] });
    } finally {
      Object.assign(LIMITS, saved);
    }
  });

  it('stops a forged-header bomb: the inflated size is counted as the part comes out', async () => {
    const saved = LIMITS.partBytes;
    LIMITS.partBytes = 100_000;
    try {
      const zip = new JSZip();
      zip.file('xl/workbook.xml', `<workbook ${MAIN}><sheets><sheet name="A" sheetId="1" r:id="rId1"/></sheets></workbook>`);
      zip.file('xl/_rels/workbook.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`);
      zip.file('xl/worksheets/sheet1.xml', `<worksheet ${MAIN}><!--${' '.repeat(8_000_000)}--></worksheet>`);
      const bytes = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
      // forge the uncompressed size (central directory and local header) of the sheet part down to 1000 bytes
      const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
      let forged = 0;
      for (let i = 0; i + 30 < bytes.length; i++) {
        const sig = view.getUint32(i, true);
        if (sig === 0x02014b50 && view.getUint32(i + 24, true) > 1_000_000) { view.setUint32(i + 24, 1000, true); forged++; }
        if (sig === 0x04034b50 && view.getUint32(i + 22, true) > 1_000_000) { view.setUint32(i + 22, 1000, true); forged++; }
      }
      expect(forged).toBeGreaterThan(0);
      const started = Date.now();
      const report = await full(bytes);
      expect(item(report, 'xlsx.package.sizeLimit')).toMatchObject({ count: 1, where: ['xl/worksheets/sheet1.xml'] });
      expect(Date.now() - started).toBeLessThan(5000);
    } finally {
      LIMITS.partBytes = saved;
    }
  });

  it('charges the bytes of parts that hit the limit to the total budget, so forged sizes on many sheets stop the scan', async () => {
    const saved = { ...LIMITS };
    LIMITS.partBytes = 50_000;
    LIMITS.totalBytes = 160_000;
    try {
      const names = Array.from({ length: 12 }, (_, i) => `S${i + 1}`);
      const raw = `<worksheet ${MAIN}><!--${' '.repeat(2_000_000)}--></worksheet>`;
      const bytes = await build({ sheets: names.map((name) => ({ name, raw })) });
      const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
      for (let i = 0; i + 30 < bytes.length; i++) {
        const sig = view.getUint32(i, true);
        if (sig === 0x02014b50 && view.getUint32(i + 24, true) > 1_000_000) view.setUint32(i + 24, 1000, true);
        if (sig === 0x04034b50 && view.getUint32(i + 22, true) > 1_000_000) view.setUint32(i + 22, 1000, true);
      }
      const proto = Object.getPrototypeOf(await JSZip.loadAsync(bytes).then((z) => z.file('xl/workbook.xml')));
      const real = proto.internalStream;
      let inflated = 0;
      proto.internalStream = function (this: unknown, ...args: unknown[]) {
        inflated++;
        return real.apply(this, args);
      };
      let report;
      try {
        report = await full(bytes);
      } finally {
        proto.internalStream = real;
      }
      // the sheets after the budget is spent are refused on their declared size, without being inflated
      expect(inflated).toBeLessThan(8);
      // without the charge every one of the 12 sheets inflates up to the part limit; with it the later ones are refused
      // as soon as the budget is spent, and every skipped sheet is named
      expect(item(report, 'xlsx.package.sizeLimit')?.count).toBe(12);
    } finally {
      Object.assign(LIMITS, saved);
    }
  });

  it('reads and counts a part shared by several sheets once', async () => {
    const saved = LIMITS.totalBytes;
    const pic = '<xdr:oneCellAnchor><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="P"/></xdr:nvPicPr></xdr:pic></xdr:oneCellAnchor>';
    const drawing = `<xdr:wsDr ${XDR}>${pic}<!-- ${'x'.repeat(2000)} --></xdr:wsDr>`;
    const bytes = await build({
      sheets: ['A', 'B', 'C', 'D'].map((name) => ({ name, rels: [rel('rId1', 'drawing', '../drawings/drawing1.xml')] })),
      files: { 'xl/drawings/drawing1.xml': drawing },
    });
    LIMITS.totalBytes = 8000; // the workbook parts and one copy of the drawing fit; four copies would not
    try {
      const report = await full(bytes);
      expect(item(report, 'xlsx.images')?.count).toBe(4);
      expect(item(report, 'xlsx.package.sizeLimit')).toBeUndefined();
    } finally {
      LIMITS.totalBytes = saved;
    }
  });

  it('inflates nothing from a zip bomb: the declared size is checked before the part is read', async () => {
    const zip = new JSZip();
    zip.file('xl/workbook.xml', `<workbook ${MAIN}><sheets><sheet name="A" sheetId="1" r:id="rId1"/></sheets></workbook>`);
    zip.file('xl/_rels/workbook.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`);
    zip.file('xl/worksheets/sheet1.xml', `<worksheet ${MAIN}><!--${' '.repeat(LIMITS.partBytes + 1024)}--></worksheet>`);
    const bytes = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
    expect(bytes.length).toBeLessThan(200_000);
    const started = Date.now();
    const report = await full(bytes);
    expect(item(report, 'xlsx.package.sizeLimit')).toMatchObject({ count: 1, where: ['xl/worksheets/sheet1.xml'] });
    expect(Date.now() - started).toBeLessThan(5000);
  });

  it('checks the size after reading when the archive gives no declared size up front', async () => {
    const saved = LIMITS.partBytes;
    const real = JSZip.loadAsync.bind(JSZip);
    const spy = jest.spyOn(JSZip, 'loadAsync').mockImplementation(async (data: Parameters<typeof JSZip.loadAsync>[0]) => {
      const zip = await real(data);
      for (const file of Object.values(zip.files)) {
        const record = (file as unknown as { _data?: { uncompressedSize?: number } })._data;
        if (!record) continue;
        // the first look (the detector's) finds nothing; JSZip's own consistency check afterwards sees the real size
        const real = record.uncompressedSize;
        let looks = 0;
        Object.defineProperty(record, 'uncompressedSize', { get: () => (looks++ === 0 ? undefined : real) });
      }
      return zip;
    });
    try {
      const bytes = await build({
        sheets: [{ name: 'Huge', tail: `<autoFilter ref="A1"><filterColumn colId="0"><top10 val="3"/></filterColumn></autoFilter><!-- ${'x'.repeat(4000)} -->` }, { name: 'Small', tail: '<autoFilter ref="A1"><filterColumn colId="0"><top10 val="3"/></filterColumn></autoFilter>' }],
      });
      LIMITS.partBytes = 1500;
      const report = await full(bytes);
      expect(item(report, 'xlsx.autoFilter')).toMatchObject({ count: 1, where: ['Small'] });
      expect(item(report, 'xlsx.package.sizeLimit')).toMatchObject({ count: 1, where: ['xl/worksheets/sheet1.xml'] });
    } finally {
      LIMITS.partBytes = saved;
      spy.mockRestore();
    }
  });
});

// ---------------------------------------------------------------------------
// Each full-level id has a test above; this table keeps the list of ids honest.
// ---------------------------------------------------------------------------

describe('full id coverage', () => {
  const FULL_IDS = [
    'xlsx.formulas.array', 'xlsx.formulas.dynamicArray', 'xlsx.formulas.externalRef', 'xlsx.formulas.volatile',
    'xlsx.styles.patternFill', 'xlsx.styles.gradientFill', 'xlsx.styles.diagonalBorder', 'xlsx.styles.namedStyles',
    'xlsx.sheet.rtl', 'xlsx.sheet.customViews',
    'xlsx.print.setup', 'xlsx.print.areas', 'xlsx.print.titles', 'xlsx.print.breaks', 'xlsx.print.headersFooters',
    'xlsx.cf.dataBarExt', 'xlsx.cf.iconSetExt',
    'xlsx.comments.threaded', 'xlsx.comments.richFormatting', 'xlsx.links.internal', 'xlsx.links.unsafeScheme',
    'xlsx.links.addressEncoded', 'xlsx.objects.shapes', 'xlsx.objects.textBoxes', 'xlsx.objects.formControls', 'xlsx.objects.embeddedObjects',
    'xlsx.workbook.calcSettings', 'xlsx.workbook.externalData',
    'xlsx.package.unaccountedParts',
  ];

  it('the kitchen-sink workbook reports every full id that a plain zip can show', async () => {
    const report = await full(await kitchenSink(), { knownFunctions: KNOWN, isNumberFormatExact: () => false });
    for (const id of FULL_IDS) expect(ids(report)).toContain(id);
  });
});

// ---------------------------------------------------------------------------
// Defined names (S8): with a host that keeps names, only what it leaves out or keeps as text is reported
// ---------------------------------------------------------------------------

describe('defined names with isDefinedNameSupported', () => {
  const names = (...els: string[]) => `<definedNames>${els.join('')}</definedNames>`;
  const dn = (name: string, ref: string, attrs = '') => `<definedName name="${name}"${attrs}>${ref}</definedName>`;
  const book = (inner: string, rows = '<row r="1"><c r="A1"><v>1</v></c></row>') => build({ sheets: [{ name: 'Data', rows }, { name: 'Two' }], workbook: inner });
  const keeps = (text: string[] = []) => (n: { ref: string }): boolean | string[] => (text.includes(n.ref) ? false : true);

  it('without the option every name, print area and print titles are reported as lost, as before', async () => {
    const bytes = await book(names(dn('Total', 'Data!$A$1'), dn('_xlnm.Print_Area', 'Data!$A$1', ' localSheetId="0"'), dn('_xlnm.Print_Titles', 'Data!$1:$1', ' localSheetId="0"')));
    const report = await full(bytes);
    expect(item(report, 'xlsx.definedNames')).toMatchObject({ count: 1, where: ['Total'] });
    expect(item(report, 'xlsx.print.areas')?.count).toBe(1);
    expect(item(report, 'xlsx.print.titles')?.count).toBe(1);
  });

  it('reports nothing for names the host keeps, and no print area or titles item', async () => {
    const bytes = await book(names(dn('Total', 'Data!$A$1'), dn('_xlnm.Print_Area', 'Data!$A$1', ' localSheetId="0"'), dn('_xlnm.Print_Titles', 'Data!$1:$1', ' localSheetId="1"'), dn('_xlnm._FilterDatabase', 'Data!$A$1:$B$2', ' localSheetId="0" hidden="1"')));
    const report = await full(bytes, { isDefinedNameSupported: keeps() });
    expect(ids(report)).toEqual([]);
  });

  it('reports the names kept as text (approximated) and the names left out (lost), counts them, and names the first few', async () => {
    const bytes = await book(
      names(
        dn('Fine', 'Data!$A$1'),
        dn('Text', 'SUM(T[c])'),
        dn('A1', 'Data!$A$1'), // a cell address
        dn('has space', '1'),
        dn('fine', 'Data!$A$2'), // a repeat in another case
        dn('Local', '1', ' localSheetId="1"'),
        dn('Local', '2', ' localSheetId="1"'), // a repeat in its scope
        dn('Local', '3', ' localSheetId="0"'), // the same name in another scope: fine
        dn('_xlnm.Print_Area', 'Data!$A$1'), // a built-in of no sheet
        dn('_xlnm.Print_Titles', 'Data!$1:$1', ' localSheetId="9"'), // a built-in of a sheet that is not there
        dn('Empty', ''),
        dn('Long', `1${'+1'.repeat(5000)}`)
      )
    );
    const r = item(await full(bytes, { isDefinedNameSupported: keeps(['SUM(T[c])']) }), 'xlsx.definedNames');
    expect(r).toMatchObject({ count: 9, state: 'lost' });
    expect(r?.effect).toMatch(/^lost: 1 kept as text.*8 left out/);
    expect(r?.where).toHaveLength(5);
    expect(r?.where?.slice(0, 2)).toEqual(['A1', 'has space']);
    // only text names: approximated
    const soft = item(await full(await book(names(dn('Text', 'SUM(T[c])'))), { isDefinedNameSupported: keeps(['SUM(T[c])']) }), 'xlsx.definedNames');
    expect(soft).toMatchObject({ count: 1, state: 'approximated', where: ['Text'] });
    expect(soft?.effect).toMatch(/^approximated: 1 kept as text/);
  });

  it('names with a relative reference are kept as text (approximated) with the reason, and so are the names that use them', async () => {
    const support = (n: { ref: string }): 'relative' | string[] | boolean => (n.ref === 'Data!A1' ? 'relative' : n.ref === 'Rel*2' ? ['REL'] : true);
    const bytes = await book(names(dn('Rel', 'Data!A1'), dn('Dep', 'Rel*2'), dn('Fine', 'Data!$A$1'), dn('_xlnm.Print_Area', 'Data!A1', ' localSheetId="0"')));
    const r = item(await full(bytes, { isDefinedNameSupported: support }), 'xlsx.definedNames');
    expect(r).toMatchObject({ count: 3, state: 'approximated' });
    expect(r?.where).toEqual(['_xlnm.Print_Area', 'Rel', 'Dep']);
    expect(r?.effect).toContain('3 kept as text and written back');
    expect(r?.effect).toContain('2 of those with a relative reference');
  });

  it('a nameless entry is not a name, and a print area the host keeps as text counts as text', async () => {
    const bytes = await book(names(dn('', '1'), dn('_xlnm.Print_Area', 'Data!$A$1+', ' localSheetId="0"')));
    const r = item(await full(bytes, { isDefinedNameSupported: keeps(['Data!$A$1+']) }), 'xlsx.definedNames');
    expect(r).toMatchObject({ count: 1, state: 'approximated', where: ['_xlnm.Print_Area'] });
  });

  it('a name local to a chart sheet is left out', async () => {
    const bytes = await build({ sheets: [{ name: 'Data' }, { name: 'Chart', kind: 'chartsheet', raw: '<chartsheet/>' }], workbook: names(dn('Local', '1', ' localSheetId="1"')) });
    expect(item(await full(bytes, { isDefinedNameSupported: keeps() }), 'xlsx.definedNames')).toMatchObject({ count: 1, state: 'lost' });
  });

  it('keeps at most MAX_DEFINED_NAMES names; the rest are left out', async () => {
    const many = Array.from({ length: 20_005 }, (_, i) => dn(`n_${i}`, '1'));
    const r = item(await full(await book(names(...many)), { isDefinedNameSupported: keeps() }), 'xlsx.definedNames');
    expect(r?.count).toBe(5);
  });

  it('a formula is evaluated only when every name it uses is usable (the host\'s answer, and the names that name uses, transitively)', async () => {
    const rows = '<row r="1">' + cell('A1', '<f>Base+1</f><v>1</v>') + cell('A2', '<f>Chain</f><v>1</v>') + cell('A3', '<f>Broken+1</f><v>1</v>') + cell('A4', '<f>Missing</f><v>1</v>') + cell('A5', '<f>BASE*2</f><v>1</v>') + '</row>';
    const bytes = await book(names(dn('Base', 'Data!$A$1'), dn('Chain', 'Base*2'), dn('Broken', 'Text+1'), dn('Text', 'SUM(T[c])')), rows);
    const seen: string[][] = [];
    const report = await full(bytes, {
      isDefinedNameSupported: ({ ref }) => (ref === 'SUM(T[c])' ? false : /^[A-Za-z]+(?=[*+])/.exec(ref) ? [/^[A-Za-z]+/.exec(ref)![0].toUpperCase()] : true),
      isFormulaEvaluable: (_text, usable) => {
        seen.push([...usable].sort());
        return !/Missing|Broken/.test(_text) || (/Broken/.test(_text) ? usable.has('BROKEN') : usable.has('MISSING'));
      },
    });
    expect(seen[0]).toEqual(['BASE', 'CHAIN']);
    expect(item(report, 'xlsx.formulas.cachedOnly')?.count).toBe(2);
    expect(item(report, 'xlsx.definedNames')).toMatchObject({ count: 2, state: 'approximated' });
  });
});
