import { CONSTRUCTS, findConstruct } from '../../../../scripts/xlsx-fidelity/constructs';
import type { OoxmlParts } from '../../../../scripts/fidelity-core/ooxml-package';

type Xml = Record<string, string>;
const mk = (xml: Xml = {}, extra: Partial<OoxmlParts> = {}): OoxmlParts => ({
  kind: 'zip',
  raw: new Uint8Array(),
  names: Object.keys(xml),
  xml,
  sizes: {},
  oversized: [],
  ...extra,
});
const sheet = (body: string): Xml => ({
  'xl/worksheets/sheet1.xml': `<worksheet>${body}</worksheet>`,
});
const cells = (c: string) => sheet(`<sheetData><row r="1">${c}</row></sheetData>`);
const wb = (body: string): Xml => ({ 'xl/workbook.xml': `<workbook>${body}</workbook>` });
const styles = (body: string): Xml => ({ 'xl/styles.xml': `<styleSheet>${body}</styleSheet>` });
const f = (formula: string, cell = 'A1', cellAttrs = '', attrs = ''): Xml =>
  cells(`<c r="${cell}"${cellAttrs}><f${attrs}>${formula}</f><v>1</v></c>`);
const names = (...n: string[]): OoxmlParts => mk({}, { names: n });
const ole = (name: string) =>
  mk({}, { kind: 'ole', raw: new Uint8Array(Buffer.from(`HEADER${name}`, 'utf16le')) });
const rels = (name: string, ...items: string[]): Xml => ({
  [name]: `<Relationships>${items.join('')}</Relationships>`,
});
const draw = (inner: string): Xml => ({
  'xl/drawings/drawing1.xml': `<xdr:wsDr>${inner}</xdr:wsDr>`,
});
const chartPart = (inner: string): Xml => ({
  'xl/charts/chart1.xml': `<c:chartSpace>${inner}</c:chartSpace>`,
});
const cf = (type: string) =>
  sheet(
    `<conditionalFormatting sqref="A1"><cfRule type="${type}" priority="1"/></conditionalFormatting>`
  );
const dv = (type: string) =>
  sheet(`<dataValidations count="1"><dataValidation type="${type}" sqref="A1"/></dataValidations>`);

/** One minimal package per construct, with the count the probe must return. */
const POSITIVE: Array<[string, OoxmlParts, number]> = [
  [
    'cells.numbers',
    mk(
      cells(
        '<c r="A1"><v>1</v></c><c r="B1" t="s"><v>0</v></c><c r="C1"><f>1</f><v>1</v></c><c r="D1" t="n"><v>2</v></c>'
      )
    ),
    1,
  ],
  ['cells.sharedStrings', mk(cells('<c r="A1" t="s"><v>0</v></c>')), 1],
  ['cells.inlineStrings', mk(cells('<c r="A1" t="inlineStr"><is><t>x</t></is></c>')), 1],
  ['cells.booleans', mk(cells('<c r="A1" t="b"><v>1</v></c>')), 1],
  ['cells.errors', mk(cells('<c r="A1" t="e"><v>#N/A</v></c>')), 1],
  [
    'cells.dates',
    mk({
      ...cells(
        '<c r="A1" s="1"><v>1</v></c><c r="B1" s="2"><v>1</v></c><c r="C1" s="3"><v>1</v></c><c r="D1" s="4"><v>1</v></c><c r="E1" s="5"><v>1</v></c><c r="F1" s="6"><v>1</v></c><c r="G1"><v>1</v></c>'
      ),
      ...styles(
        '<numFmts count="4"><numFmt numFmtId="164" formatCode="yyyy-mm-dd"/><numFmt numFmtId="165" formatCode="&quot;Total: &quot;0"/><numFmt numFmtId="166" formatCode="[Red]0.0;[Blue]\\d0"/><numFmt numFmtId="167" formatCode="&quot;Date: &quot;dd"/></numFmts><cellXfs count="7"><xf numFmtId="0"/><xf numFmtId="14"/><xf numFmtId="164"/><xf numFmtId="165"/><xf numFmtId="166"/><xf numFmtId="167"/><xf numFmtId="0"/></cellXfs>'
      ),
    }),
    3,
  ],
  ['cells.unicode', mk({ 'xl/sharedStrings.xml': '<sst><si><t>café</t></si></sst>' }), 1],
  ['cells.rtl', mk({ 'xl/sharedStrings.xml': '<sst><si><t>שלום</t></si></sst>' }), 4],
  [
    'cells.richText',
    mk({
      'xl/sharedStrings.xml': '<sst><si><r><t>a</t></r></si><si><t>b</t></si></sst>',
      ...cells('<c r="A1" t="inlineStr"><is><r><t>x</t></r></is></c>'),
    }),
    2,
  ],
  ['workbook.date1904', mk(wb('<workbookPr date1904="1"/>')), 1],
  ['workbook.calcSettings', mk(wb('<calcPr calcId="1"/>')), 1],
  [
    'workbook.externalLinks',
    names('xl/externalLinks/externalLink1.xml', 'xl/externalLinks/_rels/externalLink1.xml.rels'),
    1,
  ],
  ['styles.basic', mk(styles('<cellXfs count="3"><xf/><xf/><xf/></cellXfs>')), 2],
  ['styles.alignment', mk(styles('<cellXfs><xf><alignment wrapText="1"/></xf></cellXfs>')), 1],
  [
    'styles.customNumFmts',
    mk(styles('<numFmts><numFmt numFmtId="164" formatCode="0.0"/></numFmts>')),
    1,
  ],
  [
    'styles.themeColors',
    mk(
      styles(
        '<fonts><font><color theme="1"/></font></fonts><fills><fill><patternFill><fgColor theme="4"/></patternFill></fill></fills>'
      )
    ),
    2,
  ],
  ['styles.indexedColors', mk(styles('<fonts><font><color indexed="10"/></font></fonts>')), 1],
  ['styles.tint', mk(styles('<fonts><font><color theme="1" tint="0.5"/></font></fonts>')), 1],
  [
    'styles.namedStyles',
    mk(styles('<cellStyles><cellStyle name="Normal"/><cellStyle name="Good"/></cellStyles>')),
    1,
  ],
  [
    'styles.patternFill',
    mk(
      styles(
        '<fills><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="solid"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="darkGrid"/></fill></fills>'
      )
    ),
    1,
  ],
  ['styles.gradientFill', mk(styles('<fills><fill><gradientFill degree="90"/></fill></fills>')), 1],
  [
    'styles.borderStyles',
    mk(
      styles(
        '<borders><border><left style="thin"/><right style="thin"/><top style="thick"/><bottom/><diagonal style="dashed"/></border></borders>'
      )
    ),
    3,
  ],
  [
    'styles.diagonalBorder',
    mk(styles('<borders><border><diagonal style="thin"/></border></borders>')),
    1,
  ],
  ['formulas.basic', mk(f('A2+1')), 1],
  [
    'formulas.cachedValues',
    mk(
      cells(
        '<c r="A1"><f>1+1</f><v>2</v></c><c r="B1"><f t="shared" si="0"/><v>2</v></c><c r="C1"><f>3</f></c>'
      )
    ),
    2,
  ],
  [
    'formulas.shared',
    mk(
      cells(
        '<c r="A1"><f t="shared" ref="A1:A2" si="0">B1</f></c><c r="A2"><f t="shared" si="0"/></c>'
      )
    ),
    2,
  ],
  ['formulas.array', mk(f('SUM(B1:B2)', 'A1', '', ' t="array" ref="A1"')), 1],
  [
    'formulas.dynamicArray',
    mk(f('_xlfn.SEQUENCE(3)', 'A1', ' cm="1"', ' t="array" ref="A1:A3"')),
    1,
  ],
  ['formulas.xlfn', mk(f('_xlfn.IFS(1,2)')), 1],
  ['formulas.lambda', mk(f('_xlfn.LET(_xlpm.x,1,_xlpm.x)')), 1],
  ['formulas.wholeColumn', mk(f('SUM(B:B)+SUM($C:$D)+SUM(Data!E:E)')), 1],
  ['formulas.wholeRow', mk(f('SUM(2:2)+SUM($3:$4)')), 1],
  ['formulas.crossSheet', mk(f('Other!A1')), 1],
  ['formulas.threeD', mk(f("SUM(Sheet1:Sheet3!A1)+SUM('A b:C d'!A1)")), 1],
  ['formulas.structuredRef', mk(f('SUM(Sales[Q1])')), 1],
  ['formulas.externalRef', mk(f('[1]Remote!$A$1')), 1],
  [
    'formulas.circular',
    mk({
      ...f('A1+1', 'A1'),
      'xl/worksheets/sheet2.xml':
        '<worksheet><sheetData><row><c r="B2"><f>$B$2*2</f></c><c r="C3"><f>C30+B1</f></c></row></sheetData></worksheet>',
    }),
    2,
  ],
  [
    'names.defined',
    mk(wb('<definedNames><definedName name="A">B!$A$1</definedName></definedNames>')),
    1,
  ],
  [
    'names.sheetScoped',
    mk(
      wb(
        '<definedName name="A" localSheetId="0">B!$A$1</definedName><definedName name="B">B!$A$1</definedName>'
      )
    ),
    1,
  ],
  ['names.printArea', mk(wb('<definedName name="_xlnm.Print_Area">B!$A$1</definedName>')), 1],
  ['names.printTitles', mk(wb('<definedName name="_xlnm.Print_Titles">B!$1:$1</definedName>')), 1],
  [
    'names.constants',
    mk(
      wb(
        '<definedName name="N">0.2</definedName><definedName name="S">&quot;Hi&quot;</definedName><definedName name="Q">"x"</definedName><definedName name="L">{1,2}</definedName><definedName name="R">B!$A$1</definedName>'
      )
    ),
    4,
  ],
  [
    'names.formula',
    mk(
      wb(
        '<definedName name="F">SUM(Data!$A$1:$A$3)</definedName><definedName name="G">N*(1+R)</definedName><definedName name="H">-1</definedName><definedName name="P">Data!$A$1</definedName><definedName name="Q">Data!$A$1:$B$2</definedName>'
      )
    ),
    2,
  ],
  [
    'names.hidden',
    mk(wb('<definedName name="A" hidden="1">B!$A$1</definedName><definedName name="B" hidden="0">B!$A$1</definedName>')),
    1,
  ],
  [
    'names.threeD',
    mk(wb("<definedName name=\"A\">Data:Extra!$B$2</definedName><definedName name=\"B\">'My Sheet:Other'!$A$1</definedName><definedName name=\"C\">Data!$B$2</definedName>")),
    2,
  ],
  [
    'names.unsupported',
    mk(wb('<definedName name="A">SUM(Table1[Col])</definedName><definedName name="B">Data!$A$1</definedName>')),
    1,
  ],
  [
    'names.invalid',
    mk(wb('<definedName name="A1">B!$A$1</definedName><definedName name="XFD9">B!$A$1</definedName><definedName name="Good">B!$A$1</definedName><definedName name="ABCD1">B!$A$1</definedName>')),
    2,
  ],
  [
    'layout.colWidths',
    mk(
      sheet(
        '<cols><col min="1" max="1" width="9" customWidth="1"/><col min="2" max="2" width="9"/></cols>'
      )
    ),
    1,
  ],
  [
    'layout.rowHeights',
    mk(sheet('<sheetData><row r="1" ht="30" customHeight="1"/></sheetData>')),
    1,
  ],
  ['layout.defaultSizes', mk(sheet('<sheetFormatPr defaultRowHeight="18"/>')), 1],
  [
    'layout.hidden',
    mk(
      sheet(
        '<cols><col min="1" max="1" hidden="1"/></cols><sheetData><row r="2" hidden="1"/></sheetData>'
      )
    ),
    2,
  ],
  [
    'layout.outline',
    mk(
      sheet(
        '<cols><col min="1" max="1" outlineLevel="1"/></cols><sheetData><row r="2" outlineLevel="2"/><row r="3" outlineLevel="0"/></sheetData>'
      )
    ),
    2,
  ],
  [
    'layout.columnStyles',
    mk(sheet('<cols><col min="1" max="1" style="3"/><col min="2" max="2" style="0"/></cols>')),
    1,
  ],
  [
    'layout.frozenPanes',
    mk(sheet('<sheetViews><sheetView><pane ySplit="1" state="frozen"/></sheetView></sheetViews>')),
    1,
  ],
  ['layout.merges', mk(sheet('<mergeCells count="1"><mergeCell ref="A1:B1"/></mergeCells>')), 1],
  [
    'layout.zoom',
    mk(sheet('<sheetViews><sheetView zoomScale="130"/><sheetView zoomScale="100"/></sheetViews>')),
    1,
  ],
  ['layout.noGridlines', mk(sheet('<sheetViews><sheetView showGridLines="0"/></sheetViews>')), 1],
  ['layout.rtl', mk(sheet('<sheetViews><sheetView rightToLeft="1"/></sheetViews>')), 1],
  ['sheets.multiple', mk(wb('<sheets><sheet name="A"/><sheet name="B"/></sheets>')), 2],
  ['sheets.hidden', mk(wb('<sheets><sheet name="A" state="hidden"/></sheets>')), 1],
  ['sheets.veryHidden', mk(wb('<sheets><sheet name="A" state="veryHidden"/></sheets>')), 1],
  ['sheets.tabColor', mk(sheet('<sheetPr><tabColor rgb="FF0000"/></sheetPr>')), 1],
  ['sheets.activeTab', mk(wb('<bookViews><workbookView activeTab="2"/></bookViews>')), 1],
  ['cf.cellIs', mk(cf('cellIs')), 1],
  ['cf.expression', mk(cf('expression')), 1],
  ['cf.top10', mk(cf('top10')), 1],
  ['cf.aboveAverage', mk(cf('aboveAverage')), 1],
  ['cf.duplicates', mk(cf('uniqueValues')), 1],
  ['cf.text', mk(cf('beginsWith')), 1],
  ['cf.dates', mk(cf('timePeriod')), 1],
  ['cf.colorScale', mk(cf('colorScale')), 1],
  ['cf.dataBar', mk(cf('dataBar')), 1],
  ['cf.iconSet', mk(cf('iconSet')), 1],
  ['cf.stopIfTrue', mk(sheet('<cfRule type="expression" stopIfTrue="1"/>')), 1],
  ['cf.x14', mk(sheet('<x14:conditionalFormatting><x14:cfRule/></x14:conditionalFormatting>')), 1],
  ['dv.list', mk(dv('list')), 1],
  ['dv.whole', mk(dv('whole')), 1],
  ['dv.decimal', mk(dv('decimal')), 1],
  ['dv.date', mk(dv('date')), 1],
  ['dv.time', mk(dv('time')), 1],
  ['dv.textLength', mk(dv('textLength')), 1],
  ['dv.custom', mk(dv('custom')), 1],
  [
    'dv.messages',
    mk(sheet('<dataValidation type="list" promptTitle="t"/><dataValidation type="list"/>')),
    1,
  ],
  [
    'dv.errorStyle',
    mk(sheet('<dataValidation type="list" errorStyle="warning"/><dataValidation errorStyle="information"/><dataValidation errorStyle="stop"/><dataValidation type="list"/>')),
    2,
  ],
  [
    'dv.hideDropDown',
    mk(sheet('<dataValidation type="list" showDropDown="1"/><dataValidation type="list" showDropDown="0"/><dataValidation type="list"/>')),
    1,
  ],
  [
    'dv.multiRange',
    mk(sheet('<dataValidation type="list" sqref="A1:A5 C1"/><dataValidation type="list" sqref="A1:A5"/><dataValidation type="list" sqref="B2"/>')),
    1,
  ],
  ['dv.x14', mk(sheet('<x14:dataValidation type="list"/><dataValidation type="list"/>')), 1],
  [
    'comments.notes',
    mk({
      'xl/comments1.xml': '<comments><comment ref="A1"/></comments>',
      'xl/comments/comment2.xml': '<comments><comment ref="A1"/></comments>',
    }),
    2,
  ],
  [
    'comments.threaded',
    mk({
      'xl/threadedComments/threadedComment1.xml':
        '<ThreadedComments><threadedComment ref="A1"/></ThreadedComments>',
    }),
    1,
  ],
  [
    'links.external',
    mk(
      rels(
        'xl/worksheets/_rels/sheet1.xml.rels',
        '<Relationship Id="r1" Type="hyperlink" Target="https://e.com" TargetMode="External"/>',
        '<Relationship Id="r2" TargetMode="External" Target="http://e.com" Type="hyperlink"/>',
        '<Relationship Id="r3" Target="https://e.com"/>'
      )
    ),
    2,
  ],
  [
    'links.mailto',
    mk(
      rels(
        'xl/worksheets/_rels/sheet1.xml.rels',
        '<Relationship Id="r1" Target="mailto:a@b.c" TargetMode="External"/>'
      )
    ),
    1,
  ],
  [
    'links.internal',
    mk(sheet('<hyperlinks><hyperlink ref="A1" location="Sheet1!A1"/></hyperlinks>')),
    1,
  ],
  [
    'links.unsafeScheme',
    mk(
      rels(
        'xl/worksheets/_rels/sheet1.xml.rels',
        '<Relationship Id="r1" Target="JavaScript:alert(1)" TargetMode="External"/>',
        '<Relationship Id="r2" Target="file:///etc/passwd" TargetMode="External"/>'
      )
    ),
    2,
  ],
  ['images.png', names('xl/media/image1.png', 'xl/media/image2.PNG'), 2],
  ['images.jpeg', names('xl/media/image1.jpg', 'xl/media/image2.jpeg'), 2],
  ['images.gif', names('xl/media/image1.gif'), 1],
  ['images.svg', names('xl/media/image1.svg'), 1],
  ['images.emf', names('xl/media/image1.emf'), 1],
  [
    'images.oneCell',
    mk(
      draw(
        '<xdr:oneCellAnchor><xdr:from/><xdr:pic><xdr:x/></xdr:pic></xdr:oneCellAnchor><xdr:oneCellAnchor><xdr:sp/></xdr:oneCellAnchor>'
      )
    ),
    1,
  ],
  ['images.twoCell', mk(draw('<xdr:twoCellAnchor><xdr:pic/></xdr:twoCellAnchor>')), 1],
  ['images.absolute', mk(draw('<xdr:absoluteAnchor><xdr:pic/></xdr:absoluteAnchor>')), 1],
  ['images.crop', mk(draw('<a:srcRect l="1000"/><a:srcRect l="0"/>')), 1],
  ['charts.bar', mk(chartPart('<c:barChart/><barChart/>')), 2],
  ['charts.line', mk(chartPart('<c:lineChart/>')), 1],
  ['charts.pie', mk(chartPart('<c:pieChart/>')), 1],
  ['charts.scatter', mk(chartPart('<c:scatterChart/>')), 1],
  [
    'charts.combo',
    mk({
      ...chartPart('<c:barChart/><c:lineChart/>'),
      'xl/charts/chart2.xml': '<c:chartSpace><c:barChart/><c:barChart/></c:chartSpace>',
    }),
    1,
  ],
  ['tables.listObjects', names('xl/tables/table1.xml', 'xl/tables/table2.xml'), 2],
  [
    'tables.totals',
    mk({
      'xl/tables/table1.xml': '<table totalsRowCount="1"/>',
      'xl/tables/table2.xml': '<table totalsRowShown="0"/>',
    }),
    1,
  ],
  ['filters.autoFilter', mk(sheet('<autoFilter ref="A1:B2"/>')), 1],
  ['filters.criteria', mk(sheet('<autoFilter><filterColumn colId="0"/></autoFilter>')), 1],
  [
    'filters.sort',
    mk({
      ...sheet('<sortState ref="A1"/>'),
      'xl/tables/table1.xml': '<table><sortState ref="A1"/></table>',
    }),
    2,
  ],
  ['pivots.tables', names('xl/pivotTables/pivotTable1.xml'), 1],
  ['pivots.slicers', names('xl/slicers/slicer1.xml'), 1],
  ['sparklines', mk(sheet('<x14:sparkline><xm:f>A1</xm:f></x14:sparkline>')), 1],
  ['protection.sheet', mk(sheet('<sheetProtection sheet="1"/>')), 1],
  [
    'protection.password',
    mk(
      sheet(
        '<sheetProtection password="CBEB" sheet="1"/><sheetProtection hashValue="x"/><sheetProtection sheet="1"/>'
      )
    ),
    2,
  ],
  [
    'protection.noPassword',
    mk(sheet('<sheetProtection password="CBEB"/><sheetProtection sheet="1"/>')),
    1,
  ],
  ['protection.workbook', mk(wb('<workbookProtection lockStructure="1"/>')), 1],
  ['print.pageSetup', mk(sheet('<pageSetup orientation="landscape"/><pageSetup r:id="rId1"/>')), 1],
  ['print.fitToPage', mk(sheet('<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>')), 1],
  ['print.headerFooter', mk(sheet('<headerFooter/>')), 1],
  ['print.breaks', mk(sheet('<rowBreaks count="1"/><colBreaks count="1"/>')), 2],
  ['objects.customXml', names('customXml/item1.xml', 'customXml/itemProps1.xml'), 1],
  ['objects.formControls', names('xl/ctrlProps/ctrlProp1.xml'), 1],
  ['objects.embedded', names('xl/embeddings/oleObject1.bin'), 1],
  // (a shape is an `xdr:sp` that is not a text box: two shapes and a text box are two shapes, and the text box is counted once)
  ['objects.shapes', mk(draw('<xdr:sp><xdr:cNvSpPr/></xdr:sp><xdr:sp><xdr:cNvSpPr/></xdr:sp><xdr:sp><xdr:cNvSpPr txBox="1"/></xdr:sp>')), 2],
  ['objects.textBoxes', mk(draw('<xdr:sp><xdr:cNvSpPr/></xdr:sp><xdr:sp><xdr:cNvSpPr txBox="1"/></xdr:sp>')), 1],
  ['sheet.ignoredErrors', mk(sheet('<ignoredErrors><ignoredError sqref="A1" formula="1"/></ignoredErrors>')), 1],
  ['sheet.customViews', mk(sheet('<customSheetViews><customSheetView guid="{1}"/></customSheetViews>')), 1],
  [
    'edge.keptContent',
    mk({ 'xl/drawings/_rels/drawing1.xml.rels': '<Relationships><Relationship Id="rId1" Type="x/hyperlink" Target="javascript:alert(1)" TargetMode="External"/></Relationships>' }),
    1,
  ],
  ['macros.vba', names('xl/vbaProject.bin'), 1],
  [
    'edge.truncatedZip',
    mk({}, { kind: 'unreadable', raw: new Uint8Array([0x50, 0x4b, 0x03, 0x04, 1, 2]) }),
    1,
  ],
  ['edge.encrypted', ole('EncryptionInfo'), 1],
  ['edge.legacyBinary', ole('Workbook'), 1],
  ['edge.noWorkbook', mk({ '[Content_Types].xml': '<Types/>' }), 1],
  [
    'edge.brokenRels',
    mk({
      ...rels(
        'xl/_rels/workbook.xml.rels',
        '<Relationship Id="rId1" Target="worksheets/missing.xml"/>',
        '<Relationship Id="rId2" Target="https://e.com" TargetMode="External"/>'
      ),
      ...wb('<sheets><sheet name="A" r:id="rId9"/><sheet name="B" r:id="rId2"/></sheets>'),
      'readme.txt': 'x',
    }),
    2,
  ],
  ['edge.invalidXml', mk({ 'xl/a.xml': '<a><b></a>', 'xl/b.xml': '<a/>' }), 1],
  ['edge.xmlEntities', mk({ 'xl/a.xml': '<!DOCTYPE a [<!ENTITY e "v"><!ENTITY f "w">]><a/>' }), 2],
  [
    'edge.duplicateSheetNames',
    mk(wb('<sheets><sheet name="Data"/><sheet name="data"/><sheet name="Other"/></sheets>')),
    1,
  ],
  [
    'edge.indexOutOfRange',
    mk({
      ...cells(
        '<c r="A1" t="s"><v>5</v></c><c r="B1" t="s"><v>0</v></c><c r="C1" s="3"><f>1</f><v>1</v></c><c r="D1" t="s"/><c r="E1" t="s"><f>1</f></c>'
      ),
      'xl/sharedStrings.xml': '<sst><si/></sst>',
      ...styles('<cellXfs><xf/></cellXfs>'),
    }),
    2,
  ],
  ['edge.emptyWorkbook', mk(sheet('<sheetData/>')), 1],
  ['edge.hugeDimension', mk(sheet('<dimension ref="A1:XFD1048576"/>')), 1],
  [
    'edge.zipBomb',
    mk(
      {},
      {
        sizes: {
          'a.xml': { compressed: 1000, uncompressed: 300_000_000 },
          'b.xml': { compressed: 0, uncompressed: 2_000_000 },
          'c.xml': { compressed: 10, uncompressed: 500 },
          'd.xml': { compressed: 100_000, uncompressed: 1_500_000 },
        },
      }
    ),
    2,
  ],
  ['perf.largeSheet', mk(sheet('<dimension ref="A1:J100000"/>')), 1],
];

describe('XLSX construct probes', () => {
  it('has one positive sample per registry entry and unique ids and labels', () => {
    expect(POSITIVE.map(([id]) => id).sort()).toEqual(CONSTRUCTS.map((c) => c.id).sort());
    expect(new Set(CONSTRUCTS.map((c) => c.id)).size).toBe(CONSTRUCTS.length);
    expect(new Set(CONSTRUCTS.map((c) => c.label)).size).toBe(CONSTRUCTS.length);
    for (const c of CONSTRUCTS) expect(c.id).toMatch(/^[a-z]+(?:\.[A-Za-z0-9]+)*$/);
  });

  it.each(POSITIVE)('%s counts its construct', (id, parts, expected) => {
    expect(findConstruct(id)?.count(parts)).toBe(expected);
  });

  it('counts the shapes and the text boxes of a drawing whatever prefix the file gives its namespace, and `true` as the boolean of a text box', () => {
    const drawing = mk(draw('<s:sp><s:cNvSpPr/></s:sp><s:sp><s:cNvSpPr txBox="true"/></s:sp><s:sp><s:cNvSpPr/></s:sp><s:spPr/><sp><cNvSpPr txBox="1"/></sp>'));
    expect(findConstruct('objects.shapes')?.count(drawing)).toBe(2);
    expect(findConstruct('objects.textBoxes')?.count(drawing)).toBe(2);
    // (a text box that says txBox="0" is a shape)
    expect(findConstruct('objects.textBoxes')?.count(mk(draw('<s:sp><s:cNvSpPr txBox="0"/></s:sp>')))).toBe(0);
  });

  it.each(CONSTRUCTS.map((c) => [c.id, c] as const))(
    '%s counts nothing in an empty package',
    (_id, c) => {
      expect(c.count(mk())).toBe(0);
      expect(c.count(mk({}, { kind: 'unreadable' }))).toBe(0);
      expect(c.count(mk({}, { kind: 'ole' }))).toBe(0);
    }
  );

  it('does not mistake look-alikes for constructs', () => {
    const none = (id: string, p: OoxmlParts) =>
      expect({ id, n: findConstruct(id)?.count(p) }).toEqual({ id, n: 0 });
    none('formulas.wholeColumn', mk(f('SUM(A1:B2)+SUM(Data!A1:B2)+LOG10(2)+A1:A9')));
    none('formulas.wholeRow', mk(f('ROW(A1)+LOG10(2)')));
    none('formulas.threeD', mk(f('SUM(A1:B2)+Other!A1')));
    none('formulas.structuredRef', mk(f('SUM(A1:B2)')));
    none('formulas.externalRef', mk(f('SUM(A1)')));
    none('formulas.circular', mk(f('B1+A10+XA1+$A$11', 'A1')));
    none('formulas.dynamicArray', mk(f('1', 'A1', ' cm="1"')));
    none('formulas.dynamicArray', mk(f('1', 'A1', '', ' t="array"')));
    none('names.constants', mk(wb('<definedName name="R">Data!$A$1</definedName>')));
    none('names.formula', mk(wb('<definedName name="R">Data!$A$1:$B$2</definedName><definedName name="S">Data!$1:$1</definedName>')));
    none('names.threeD', mk(wb('<definedName name="R">Data!$A$1:$B$2</definedName>')));
    none('cells.numbers', mk(cells('<c r="A1" t="str"><v>x</v></c>')));
    none(
      'styles.namedStyles',
      mk(styles('<cellStyles><cellStyle name="Normal" xfId="0"/></cellStyles>'))
    );
    none('sheets.multiple', mk(wb('<sheets><sheet name="A"/></sheets>')));
    none(
      'edge.noWorkbook',
      mk({ 'xl/workbook.xml': '<workbook/>', '[Content_Types].xml': '<Types/>' })
    );
    none('edge.noWorkbook', mk({ 'xl/styles.xml': '<styleSheet/>' }));
    none('edge.noWorkbook', mk({ '[Content_Types].xml': '<Types/>' }, { kind: 'ole' }));
    none(
      'edge.truncatedZip',
      mk({}, { kind: 'unreadable', raw: new Uint8Array([0x50, 0x4b, 0x01, 0x02]) })
    );
    none(
      'edge.truncatedZip',
      mk({}, { kind: 'zip', raw: new Uint8Array([0x50, 0x4b, 0x03, 0x04]) })
    );
    none(
      'edge.encrypted',
      mk({}, { kind: 'zip', raw: new Uint8Array(Buffer.from('EncryptionInfo', 'utf16le')) })
    );
    none('edge.legacyBinary', ole('Other'));
    none(
      'edge.emptyWorkbook',
      mk({
        ...sheet('<sheetData/>'),
        'xl/worksheets/sheet2.xml': '<worksheet><sheetData><row/></sheetData></worksheet>',
      })
    );
    none('edge.emptyWorkbook', mk(sheet('<dimension ref="A1"/>')));
    none('edge.hugeDimension', mk(sheet('<dimension ref="A1:Z100"/>')));
    none('edge.hugeDimension', mk(sheet('<sheetData/>')));
    none('perf.largeSheet', mk(sheet('<dimension ref="A1:B99999"/>')));
    none(
      'edge.indexOutOfRange',
      mk({
        ...cells('<c r="A1" t="s"><v>0</v></c><c r="B1" s="0"/>'),
        'xl/sharedStrings.xml': '<sst><si/></sst>',
        ...styles('<cellXfs><xf/></cellXfs>'),
      })
    );
    none(
      'edge.zipBomb',
      mk({}, { sizes: { 'a.xml': { compressed: 5_001, uncompressed: 1_000_000 } } })
    );
  });

  it('reads single-cell dimensions and cell dimensions without a range', () => {
    const p = mk(sheet('<dimension ref="XFD1048576"/>'));
    expect(findConstruct('edge.hugeDimension')?.count(p)).toBe(0);
    expect(
      findConstruct('perf.largeSheet')?.count(mk(sheet('<dimension ref="A1:A100000"/>')))
    ).toBe(1);
    expect(
      findConstruct('edge.hugeDimension')?.count(
        mk({
          ...sheet('<dimension ref="A1:B2"/>'),
          'xl/worksheets/sheet2.xml': '<worksheet><dimension ref="A1:XFD1048576"/></worksheet>',
        })
      )
    ).toBe(1);
  });

  it('counts a self-reference through a range, column or row, but not other sheets or literals', () => {
    const circular = (formula: string, cell: string) =>
      findConstruct('formulas.circular')?.count(mk(f(formula, cell)));
    expect(circular('SUM(A1:A5)', 'A3')).toBe(1);
    expect(circular('SUM(A5:A1)', 'A3')).toBe(1);
    expect(circular('SUM($A$1:B2)', 'B2')).toBe(1);
    expect(circular('SUM(B:B)', 'B8')).toBe(1);
    expect(circular('SUM(D:A)', 'B8')).toBe(1);
    expect(circular('SUM(2:2)', 'F2')).toBe(1);
    expect(circular('SUM($1:$9)', 'F2')).toBe(1);
    expect(circular('A1+1', 'A1')).toBe(1);
    expect(circular('SUM(A1:A5)', 'B3')).toBe(0);
    expect(circular('SUM(A4:A5)', 'A3')).toBe(0);
    expect(circular('SUM(B:C)', 'A8')).toBe(0);
    expect(circular('SUM(3:4)', 'F2')).toBe(0);
    expect(circular("SUM(Other!A1:A5)+Other!B:B+'My Sheet'!3:3+Other!A3", 'A3')).toBe(0);
    expect(circular('IF(A1="A3","A3","")+LOG10(A2)+XA3+A30+A3A', 'A3')).toBe(0);
    expect(circular('A1', 'not-a-cell')).toBe(0);
    expect(findConstruct('formulas.circular')?.count(mk(cells('<c><f>A1</f></c>')))).toBe(0);
  });

  it('counts self-closing formulas (shared-formula followers)', () => {
    expect(
      findConstruct('formulas.basic')?.count(mk(cells('<c r="A2"><f t="shared" si="0"/></c>')))
    ).toBe(1);
  });

  it('decodes escaped formula text before matching', () => {
    expect(
      findConstruct('formulas.wholeColumn')?.count(mk(f('SUM(A:A)&amp;&quot;x&quot;&lt;&gt;1')))
    ).toBe(1);
  });

  it('recognises x14-prefixed rules, quoted 3D references, other indexed colours and any attribute order', () => {
    const count = (id: string, p: OoxmlParts) => findConstruct(id)?.count(p);
    expect(count('cf.dataBar', mk(sheet('<x14:cfRule type="dataBar" id="{1}"/>')))).toBe(1);
    expect(count('dv.list', mk(sheet('<x14:dataValidation type="list"/>')))).toBe(1);
    expect(
      count('cf.stopIfTrue', mk(sheet('<x14:cfRule type="expression" stopIfTrue="1"/>')))
    ).toBe(1);
    expect(count('formulas.threeD', mk(f("SUM('Sheet 1:Sheet 3'!A1)")))).toBe(1);
    expect(
      count(
        'styles.indexedColors',
        mk(styles('<fills><fill><patternFill><bgColor indexed="64"/></patternFill></fill></fills>'))
      )
    ).toBe(0);
    expect(
      count('styles.indexedColors', mk(styles('<fonts><font><color indexed="10"/></font></fonts>')))
    ).toBe(1);
    const reversed = {
      ...cells('<c r="A1" s="1"><v>1</v></c><c r="B1" s="2"><v>1</v></c>'),
      ...styles(
        '<numFmts><numFmt formatCode="yyyy" numFmtId="164"/><numFmt formatCode="0.0"/></numFmts><cellXfs><xf fontId="0"/><xf fontId="0" numFmtId="164"/><xf numFmtId="14"/></cellXfs>'
      ),
    };
    expect(count('cells.dates', mk(reversed))).toBe(2);
  });

  it('decodes entities in the right order and ignores string literals', () => {
    const whole = (formula: string) => findConstruct('formulas.wholeColumn')?.count(mk(f(formula)));
    expect(whole('IF(A1=&quot;B:B&quot;,1,2)')).toBe(0);
    expect(whole('IF(A1=&quot;a&quot;&quot;B:B&quot;,1,2)')).toBe(0);
    expect(whole('IF(A1=&amp;quot;B:B&amp;quot;,1,2)')).toBe(1);
    expect(whole('IF(A1=&apos;x&apos;,SUM(B:B),2)')).toBe(1);
  });

  it('finds constructs by id', () => {
    expect(findConstruct('cells.numbers')?.label).toBe('Numeric cells');
    expect(findConstruct('nope')).toBeUndefined();
  });
});
