import { readFileSync, readdirSync } from 'node:fs';
import path from 'node:path';
import type { OoxmlParts } from '../../../../scripts/fidelity-core/ooxml-package';
import type { LossItem } from '../../../../scripts/fidelity-core/types';
import { codeIds, sourceFiles } from '../../../../scripts/launch/loss-ids';
import { XLSX_FIXTURES_DIR, loadXlsxManifest } from '../../../../scripts/xlsx-fidelity';
import { CLAIMED_IDS, IMPORT_CLAIMS, LOSS_CLAIMS, LOSS_TESTS, SIZE_LIMITS, citedTests, hasTest, lossCheck, stateOf, type LossClaim } from '../../../../scripts/xlsx-fidelity/loss-claims';
import { readRepositoryFile } from '../../../../scripts/xlsx-fidelity/report';
import { LIMITS } from '../../../io/src/xlsx/loss';
import { MAX_CF_FORMULA_CHARS } from '../conditional-format';
import { MAX_DV_FORMULA_CHARS } from '../data-validation';
import { DEFAULT_IMPORT_LIMITS } from '@b32nio/spindle-io/xlsx';
import { readParts } from '../../../../scripts/fidelity-core/ooxml-package';
import { getAllFunctionDocs } from '../formula-parser/functions/catalog';
import type { LossEnv } from '../../../../scripts/xlsx-fidelity/source-facts';

const parts = (xml: Record<string, string> = {}, names: string[] = [], over: Partial<OoxmlParts> = {}): OoxmlParts => ({
  kind: 'zip',
  raw: new Uint8Array(),
  names: [...names, ...Object.keys(xml)],
  xml,
  sizes: {},
  oversized: [],
  ...over,
});
const item = (id: string, effect = 'kept: x'): LossItem => ({ id, label: id, count: 1, effect });
/** The editor's function names, from its catalogue of functions. */
const ENV: LossEnv = { functions: new Set(getAllFunctionDocs().map((d) => d.name)) };
const claimOf = (id: string): LossClaim => LOSS_CLAIMS.find((c) => c.ids[0] === id) as LossClaim;

const SHEET = 'xl/worksheets/sheet1.xml';
const WORKBOOK = 'xl/workbook.xml';
const ole = (marker: boolean): OoxmlParts =>
  parts({}, [], { kind: 'ole', raw: Buffer.from(`\u0000\u0001${marker ? 'E\0n\0c\0r\0y\0p\0t\0e\0d\0P\0a\0c\0k\0a\0g\0e\0' : 'W\0o\0r\0k\0b\0o\0o\0k\0'}`, 'latin1') });

/** One formula cell (`cm` is the cell metadata of a dynamic array). */
const formula = (text: string, f = '', c = ''): OoxmlParts => parts({ [SHEET]: `<sheetData><row r="1"><c r="A1"${c}><f${f}>${text}</f><v>1</v></c></row></sheetData>` });
const HYPERLINK = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink';
/** A sheet with one hyperlink whose relationship has the given target. */
const link = (target: string): OoxmlParts =>
  parts({
    [SHEET]: '<hyperlinks><hyperlink ref="A1" r:id="rId1"/></hyperlinks>',
    'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships><Relationship Id="rId1" Type="${HYPERLINK}" Target="${target}" TargetMode="External"/></Relationships>`,
  });
const shape = (inner: string, name = 'xl/drawings/drawing1.xml', extra: Record<string, string> = {}): OoxmlParts => parts({ [name]: `<xdr:wsDr>${inner}</xdr:wsDr>`, ...extra });
const SP = (id: string, nv = '<xdr:cNvSpPr/>'): string => `<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="${id}" name="S"/>${nv}</xdr:nvSpPr></xdr:sp>`;
const rule = (type: string, body = ''): OoxmlParts => parts({ [SHEET]: `<conditionalFormatting sqref="A1"><cfRule type="${type}" priority="1">${body}</cfRule></conditionalFormatting>` });
const dv = (attrs: string, body = ''): OoxmlParts => parts({ [SHEET]: `<dataValidations count="1"><dataValidation ${attrs}>${body}</dataValidation></dataValidations>` });
const names = (xml: string): OoxmlParts => parts({ [WORKBOOK]: `<workbook><sheets><sheet name="S" sheetId="1"/></sheets><definedNames>${xml}</definedNames></workbook>` });
/** A package whose one cell uses format 1 of the given styles. */
const styled = (fills: string, borders: string, xf: string, named = '<cellStyle name="Normal" xfId="0"/>', sheet = '<sheetData><row r="1"><c r="A1" s="1"/></row></sheetData>'): OoxmlParts =>
  parts({
    [SHEET]: sheet,
    'xl/styles.xml': `<styleSheet><fills><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>${fills}</fills><borders><border><diagonal/></border>${borders}</borders><cellXfs><xf fillId="0" borderId="0" xfId="0"/>${xf}</cellXfs><cellStyles>${named}</cellStyles></styleSheet>`,
  });
const GRID = '<fill><patternFill patternType="darkGrid"/></fill>';
const USES_FILL = '<xf fillId="2" xfId="0"/>';
const LONG = 'A1+'.repeat(683);
const HUGE = { length: 100 * 1024 * 1024 + 1 } as Uint8Array;

/** The construct of each claim as a package that holds it, and near misses that do not (the found count must be 0 for every one). */
const CASES: Array<{ id: string; yes: OoxmlParts[]; no: OoxmlParts[] }> = [
  { id: 'xlsx.package.encrypted', yes: [ole(true)], no: [ole(false), parts()] },
  { id: 'xlsx.package.legacyBinary', yes: [ole(false)], no: [ole(true), parts()] },
  { id: 'xlsx.macros', yes: [parts({}, ['xl/vbaProject.bin'])], no: [parts({}, ['xl/vbaProjectSignature.bin', 'xl/vbaProject.bin.rels'])] },
  { id: 'xlsx.externalLinks', yes: [parts({}, ['xl/externalLinks/externalLink1.xml', 'xl/externalLinks/externalLink12.xml'])], no: [parts({}, ['xl/externalLinks/_rels/externalLink1.xml.rels', 'xl/externalLinks/externalLink1.bin'])] },
  { id: 'xlsx.pivotTables', yes: [parts({}, ['xl/pivotTables/pivotTable1.xml'])], no: [parts({}, ['xl/pivotCache/pivotCacheDefinition1.xml', 'xl/pivotTables/_rels/pivotTable1.xml.rels'])] },
  { id: 'xlsx.tables', yes: [parts({}, ['xl/tables/table1.xml'])], no: [parts({}, ['xl/tables/_rels/table1.xml.rels'])] },
  { id: 'xlsx.slicers', yes: [parts({}, ['xl/slicers/slicer1.xml'])], no: [parts({}, ['xl/slicerCaches/slicerCache1.xml'])] },
  { id: 'xlsx.charts', yes: [parts({}, ['xl/charts/chart1.xml'])], no: [parts({}, ['xl/charts/style1.xml', 'xl/charts/colors1.xml'])] },
  { id: 'xlsx.images', yes: [parts({}, ['xl/media/a.emf']), parts({}, ['xl/media/a.WMF']), parts({}, ['xl/media/a.tif']), parts({}, ['xl/media/a.TIFF'])], no: [parts({}, ['xl/media/a.png', 'xl/media/a.emf.png', 'xl/other/a.emf'])] },
  { id: 'xlsx.objects.embeddedObjects', yes: [parts({}, ['xl/embeddings/oleObject1.bin'])], no: [parts({}, ['xl/embedded/oleObject1.bin'])] },
  { id: 'xlsx.objects.formControls', yes: [parts({}, ['xl/ctrlProps/ctrlProp1.xml'])], no: [parts({}, ['xl/ctrlProp/ctrlProp1.xml'])] },
  { id: 'xlsx.objects.activeX', yes: [parts({}, ['xl/activeX/activeX1.xml'])], no: [parts({}, ['xl/activeX/activeX1.bin', 'xl/activeX/_rels/activeX1.xml.rels'])] },
  { id: 'xlsx.comments.threaded', yes: [parts({}, ['xl/threadedComments/threadedComment1.xml'])], no: [parts({}, ['xl/comments1.xml', 'xl/threadedComments/x.bin'])] },
  { id: 'xlsx.workbook.externalData', yes: [parts({}, ['xl/connections.xml']), parts({}, ['xl/queryTables/queryTable1.xml'])], no: [parts({}, ['xl/connections.xml.bak', 'xl/connection.xml'])] },
  { id: 'xlsx.sheetProtection', yes: [parts({ [SHEET]: '<sheetProtection sheet="1" objects="1"/>' }), parts({ [SHEET]: "<sheetProtection password='x' sheet='true'/>" })], no: [parts({ [SHEET]: '<sheetProtection/>' }), parts({ [SHEET]: '<sheetProtection sheet="0"/>' }), parts({ [WORKBOOK]: '<sheetProtection sheet="1"/>' })] },
  { id: 'xlsx.workbookProtection', yes: [parts({ [WORKBOOK]: '<workbookProtection lockStructure="1"/>' }), parts({ [WORKBOOK]: '<workbookProtection lockWindows="true"/>' })], no: [parts({ [WORKBOOK]: '<workbookProtection/>' }), parts({ [WORKBOOK]: '<workbookProtection lockStructure="0" lockWindows="false"/>' }), parts({ [SHEET]: '<workbookProtection lockStructure="1"/>' })] },
  { id: 'xlsx.sparklines', yes: [parts({ [SHEET]: '<x14:sparklineGroups><x14:sparklineGroup type="line"/></x14:sparklineGroups>' }), parts({ [SHEET]: '<sparklineGroup/>' })], no: [parts({ [SHEET]: '<x14:sparklineGroups/><x14:sparklines/>' }), parts({ [WORKBOOK]: '<x14:sparklineGroup/>' })] },
  { id: 'xlsx.outline', yes: [parts({ [SHEET]: '<row r="2" outlineLevel="1"/>' }), parts({ [SHEET]: '<cols><col min="1" max="1" outlineLevel="12"/></cols>' })], no: [parts({ [SHEET]: '<row r="2" outlineLevel="0"/><col outlineLevel="0"/><row r="3"/>' }), parts({ [SHEET]: '<sheetFormatPr outlineLevelRow="1"/>' })] },
  { id: 'xlsx.sheet.rtl', yes: [parts({ [SHEET]: '<sheetViews><sheetView rightToLeft="1" workbookViewId="0"/></sheetViews>' }), parts({ [SHEET]: '<sheetView rightToLeft="true"/>' })], no: [parts({ [SHEET]: '<sheetView rightToLeft="0"/>' }), parts({ [SHEET]: '<sheetView workbookViewId="0"/>' })] },
  { id: 'xlsx.sheet.customViews', yes: [parts({ [SHEET]: '<customSheetViews><customSheetView guid="{A}"/></customSheetViews>' }), parts({ [WORKBOOK]: '<customWorkbookViews><customWorkbookView name="v"/></customWorkbookViews>' })], no: [parts({ [SHEET]: '<customSheetViews/>' }), parts({ [WORKBOOK]: '<customWorkbookViews/>' })] },
  { id: 'xlsx.print.breaks', yes: [parts({ [SHEET]: '<rowBreaks count="1"><brk id="3" max="16383" man="1"/></rowBreaks>' })], no: [parts({ [SHEET]: '<rowBreaks count="0"/><colBreaks count="0"/>' })] },
  { id: 'xlsx.print.headersFooters', yes: [parts({ [SHEET]: '<headerFooter><oddHeader>&amp;CReport</oddHeader></headerFooter>' }), parts({ [SHEET]: '<headerFooter><firstFooter>p. &amp;P</firstFooter></headerFooter>' })], no: [parts({ [SHEET]: '<headerFooter><oddHeader></oddHeader><oddFooter>   </oddFooter></headerFooter>' }), parts({ [SHEET]: '<headerFooter differentFirst="1"/>' })] },
  { id: 'xlsx.print.setup', yes: [parts({ [SHEET]: '<pageSetup orientation="landscape" paperSize="9"/>' }), parts({ [SHEET]: '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>' })], no: [parts({ [SHEET]: '<pageSetup orientation="portrait" scale="100"/>' }), parts({ [SHEET]: '<pageSetUpPr fitToPage="0"/>' })] },
  { id: 'xlsx.dv.crossSheet', yes: [parts({ [SHEET]: '<extLst><ext><x14:dataValidations><x14:dataValidation type="list"/></x14:dataValidations></ext></extLst>' })], no: [parts({ [SHEET]: '<dataValidations><dataValidation type="list"/></dataValidations>' }), parts({ [SHEET]: '<x14:dataValidations/>' })] },
  { id: 'xlsx.cf.dataBarExt', yes: [parts({ [SHEET]: '<x14:cfRule type="dataBar"><x14:dataBar minLength="0"/></x14:cfRule>' })], no: [parts({ [SHEET]: '<cfRule type="dataBar"><dataBar/></cfRule>' })] },
  { id: 'xlsx.cf.iconSetExt', yes: [parts({ [SHEET]: '<x14:cfRule type="iconSet"><x14:iconSet iconSet="3Arrows"/></x14:cfRule>' })], no: [parts({ [SHEET]: '<cfRule type="iconSet"><iconSet iconSet="3Arrows"/></cfRule>' })] },
  { id: 'xlsx.cf.unsupported', yes: [parts({ [SHEET]: '<conditionalFormatting sqref="A1"><cfRule type="bogus" priority="1"/></conditionalFormatting>' })], no: [parts({ [SHEET]: '<cfRule type="cellIs"/><cfRule type="top10"/><cfRule/>' }), parts({ [SHEET]: '<x14:cfRule type="dataBar"/>' }), parts({ [WORKBOOK]: '<cfRule type="bogus"/>' })] },
  { id: 'xlsx.dv.unsupported', yes: [parts({ [SHEET]: '<dataValidations><dataValidation type="bogus" sqref="A1"/></dataValidations>' })], no: [parts({ [SHEET]: '<dataValidation type="list"/><dataValidation type="textLength"/><dataValidation/>' }), parts({ [SHEET]: '<x14:dataValidation type="bogus"/>' })] },
  { id: 'xlsx.links.internal', yes: [parts({ [SHEET]: '<hyperlinks><hyperlink ref="A1" location="Sheet2!A1"/></hyperlinks>' })], no: [parts({ [SHEET]: '<hyperlink ref="A1" r:id="rId1"/>' }), parts({ [SHEET]: '<hyperlink ref="A1" location="B2" r:id="rId1"/>' }), parts({ [SHEET]: '<hyperlink ref="A1"/>' })] },
  { id: 'xlsx.autoFilter', yes: [parts({ [SHEET]: '<autoFilter ref="A1:B2"><filterColumn colId="0"><colorFilter dxfId="1"/></filterColumn></autoFilter>' }), parts({ [SHEET]: '<iconFilter iconSet="3Arrows"/>' }), parts({ [SHEET]: '<top10 val="10"/>' }), parts({ [SHEET]: '<dynamicFilter type="today"/>' })], no: [parts({ [SHEET]: '<autoFilter ref="A1:B2"><filterColumn colId="0"><filters><filter val="a"/></filters></filterColumn></autoFilter><customFilters/>' })] },
  { id: 'xlsx.objects.textBoxes', yes: [parts({ 'xl/drawings/drawing1.xml': '<xdr:sp><xdr:nvSpPr><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr></xdr:sp>' }), parts({ 'xl/drawings/drawing2.xml': '<sp><nvSpPr><cNvSpPr txBox="true"/></nvSpPr></sp>' })], no: [parts({ 'xl/drawings/drawing1.xml': '<xdr:cNvSpPr txBox="0"/><xdr:cNvSpPr/>' }), parts({ [SHEET]: '<xdr:cNvSpPr txBox="1"/>' })] },
  { id: 'xlsx.workbook.calcSettings', yes: [parts({ [WORKBOOK]: '<calcPr calcMode="manual"/>' }), parts({ [WORKBOOK]: '<calcPr iterate="1"/>' }), parts({ [WORKBOOK]: '<calcPr fullPrecision="0"/>' }), parts({ [WORKBOOK]: '<calcPr refMode="R1C1"/>' })], no: [parts({ [WORKBOOK]: '<calcPr calcId="191029" fullCalcOnLoad="1" calcMode="auto" iterate="0" fullPrecision="1" refMode="A1"/>' }), parts({ [SHEET]: '<calcPr calcMode="manual"/>' })] },
  { id: 'xlsx.formulas.array', yes: [formula('SUM(B1:B2)', ' t="array" ref="A1:A2"')], no: [formula('SEQUENCE(2)', ' t="array" ref="A1:A2"', ' cm="1"'), formula('SUM(B1)'), parts({ [WORKBOOK]: '<c><f t="array">1</f></c>' })] },
  { id: 'xlsx.formulas.dynamicArray', yes: [formula('SEQUENCE(2)', ' t="array" ref="A1:A2"', ' cm="1"')], no: [formula('SUM(B1:B2)', ' t="array" ref="A1:A2"'), formula('SEQUENCE(2)', '', ' cm="1"')] },
  { id: 'xlsx.formulas.externalRef', yes: [formula('[1]Sheet1!A1+1'), formula("'[2]Data'!B2")], no: [formula('Sales[2024]'), formula('"[1]Sheet1!A1"'), formula('A1+B1')] },
  { id: 'xlsx.formulas.structuredRefs', yes: [formula('SUM(Table1[Col])'), formula('[@Col]*2'), formula('Table1[[#This Row],[Col]]')], no: [formula('A1+B1'), formula('"Table1[Col]"'), formula("'Sheet[1]'!A1")] },
  { id: 'xlsx.formulas.volatile', yes: [formula('NOW()'), formula('_xlfn.RANDARRAY(2)'), formula('OFFSET(A1,1,1)+1')], no: [formula('SUM(A1)'), formula('"NOW()"'), formula('NOWHERE(1)')] },
  { id: 'xlsx.formulas.unsupported', yes: [formula('SPINDLE_NO_SUCH(1)'), formula('_xlfn.FUTURE.FN(1)')], no: [formula('SUM(1)+IF(1,2,3)'), formula('_xlpm.x(1)'), formula('"SPINDLE_NO_SUCH(1)"')] },
  { id: 'xlsx.formulas.cachedOnly', yes: [formula('SPINDLE_NO_SUCH(1)'), formula('Table1[Col]'), formula('[1]Sheet1!A1')], no: [formula('SUM(A1)'), parts({ [SHEET]: '<sheetData><row><c r="A1"><v>1</v></c></row></sheetData>' })] },
  {
    id: 'xlsx.richText',
    yes: [
      parts({ 'xl/sharedStrings.xml': '<sst><si><t>a</t></si><si><r><rPr><b/></rPr><t>b</t></r><r><t>c</t></r></si></sst>' }),
      parts({ [SHEET]: '<sheetData><row><c r="A1" t="inlineStr"><is><r><rPr><i/></rPr><t>x</t></r></is></c></row></sheetData>' }),
    ],
    no: [
      parts({ 'xl/sharedStrings.xml': '<sst><si><t>plain</t></si><si><r><t>a</t></r></si><si><rPh sb="0" eb="1"><t>x</t></rPh></si><si/></sst>' }),
      parts({ [SHEET]: '<sheetData><row><c r="A1" t="inlineStr"><is><t>x</t></is></c><c r="B1" t="inlineStr"><is><r><t>y</t></r></is></c></row></sheetData>' }),
      parts({ [WORKBOOK]: '<is><r><rPr/></r></is>' }),
    ],
  },
  { id: 'xlsx.links.unsafeScheme', yes: [link('javascript:alert(1)'), link('file:///c/x'), link('docs/a.pdf'), link('https://a b'), link('https://'), link(''), link('java\tscript:x')], no: [link('https://example.com'), link('tel:+1 555'), parts({ [SHEET]: '<hyperlink ref="A1" location="B2"/>' })] },
  { id: 'xlsx.links.addressEncoded', yes: [link('tel:+1 555 1234'), link('mailto:a b@c.d')], no: [link('https://example.com'), link('mailto: a@b.c'), link('tel:+15551234')] },
  {
    id: 'xlsx.objects.shapes',
    yes: [shape(SP('2')), shape(SP('6'), 'xl/drawings/drawing1.xml', { [SHEET]: '<control/><oleObject shapeId="7"/>' }), shape('<xdr:cxnSp><xdr:nvCxnSpPr><xdr:cNvPr id="3" name="C"/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr></xdr:cxnSp>'), shape('<xdr:sp><xdr:nvSpPr><xdr:cNvSpPr txBox="0"/></xdr:nvSpPr></xdr:sp>'), shape(SP('2', '<xdr:cNvSpPr txBox="1"/>') + SP('3'))],
    no: [
      shape(SP('2', '<xdr:cNvSpPr txBox="1"/>')),
      shape('<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="P"/></xdr:nvPicPr></xdr:pic><xdr:graphicFrame/>'),
      shape(SP('4'), 'xl/drawings/drawing1.xml', { [SHEET]: '<control shapeId="4"/><oleObject shapeId="5"/>' }),
      shape(SP('5'), 'xl/drawings/drawing1.xml', { [SHEET]: '<oleObjects><x:oleObject shapeId="5"/></oleObjects>' }),
      shape(SP('2'), 'xl/other/drawing1.xml'),
    ],
  },
  {
    id: 'xlsx.conditionalFormatting',
    yes: [
      parts({ [SHEET]: '<extLst><x14:conditionalFormatting><x14:cfRule type="cellIs" id="{1}"/></x14:conditionalFormatting></extLst>' }),
      parts({ [SHEET]: '<x14:cfRule id="{1}"/>' }),
      parts({ [SHEET]: '<conditionalFormatting pivot="1" sqref="A1"><cfRule type="top10" priority="1" rank="2"/></conditionalFormatting>' }),
      rule('colorScale', '<colorScale><cfvo type="min"/><cfvo type="percentile" val="33"/><cfvo type="percentile" val="67"/><cfvo type="max"/></colorScale>'),
      rule('expression', '<formula>SPINDLE_NO_SUCH(A1)&gt;1</formula>'),
      rule('cellIs', '<formula>[1]Sheet1!A1</formula><formula>2</formula>'),
    ],
    no: [
      parts({ [SHEET]: '<x14:cfRule type="dataBar"/><x14:cfRule type="iconSet"/>' }),
      rule('cellIs', '<formula>7</formula>'),
      rule('bogus', '<formula>SPINDLE_NO_SUCH(A1)</formula>'),
      rule('expression', `<formula>SPINDLE_NO_SUCH(${LONG})</formula>`),
      rule('colorScale', '<colorScale><cfvo type="min"/><cfvo type="percentile"/><cfvo type="max"/></colorScale>'),
      parts({ [SHEET]: '<conditionalFormatting sqref="A1"><cfRule/></conditionalFormatting><conditionalFormatting sqref="A2"><cfRule type="expression"><formula>SUM(A1)</formula></cfRule></conditionalFormatting>' }),
    ],
  },
  {
    id: 'xlsx.dataValidation',
    yes: [dv('type="list" sqref="A1"', '<formula1>SPINDLE_NO_SUCH(1)</formula1>'), dv('type="custom" sqref="A1"', '<formula1>Table1[Col]&gt;1</formula1>'), dv('type="whole" sqref="A1:A2"', '<formula1>1</formula1><formula2>[1]Sheet1!A1</formula2>')],
    no: [
      dv('type="list" sqref="A1"', '<formula1>"a,b,c"</formula1>'),
      dv('type="list" sqref="A1"', '<formula1>SUM(1)</formula1>'),
      dv('type="bogus" sqref="A1"', '<formula1>SPINDLE_NO_SUCH(1)</formula1>'),
      dv('type="list"', '<formula1>SPINDLE_NO_SUCH(1)</formula1>'),
      dv('type="list" sqref="A1"', `<formula1>SPINDLE_NO_SUCH(${LONG})</formula1>`),
      parts({ [SHEET]: '<x14:dataValidation type="list"><x14:formula1><xm:f>SPINDLE_NO_SUCH(1)</xm:f></x14:formula1></x14:dataValidation>' }),
    ],
  },
  {
    id: 'xlsx.dv.messageCut',
    yes: [dv(`type="list" sqref="A1" errorTitle="${'t'.repeat(33)}"`), dv(`sqref="A1" promptTitle="${'t'.repeat(33)}"`), dv(`type="list" sqref="A1" error="${'e'.repeat(256)}"`), dv(`type="list" sqref="A1" prompt="${'p'.repeat(256)}"`)],
    no: [dv(`type="list" sqref="A1" errorTitle="${'t'.repeat(32)}" promptTitle="x" error="${'e'.repeat(255)}" prompt="${'p'.repeat(255)}"`), dv(`type="bogus" sqref="A1" errorTitle="${'t'.repeat(40)}"`), dv(`type="list" errorTitle="${'t'.repeat(40)}"`), dv('type="list" sqref="A1"')],
  },
  {
    id: 'xlsx.definedNames',
    yes: [
      names('<definedName name="A1">S!$B$3</definedName>'),
      names('<definedName name="Total">1</definedName><definedName name="TOTAL">2</definedName>'),
      names('<definedName name="Empty"/>'),
      names('<definedName name="Away" localSheetId="3">1</definedName>'),
      names('<definedName name="Odd">SUM(Table1[Col])</definedName>'),
      names('<definedName name="New">SPINDLE_NO_SUCH(1)</definedName>'),
    ],
    no: [names('<definedName name="Rate">0.2</definedName><definedName name="Rate" localSheetId="0">S!$A$1</definedName>'), names('<definedName name="_xlnm.Print_Area" localSheetId="0">S!$A$1:$B$2</definedName><definedName name="_xlnm.Bad"/>'), parts()],
  },
  {
    id: 'xlsx.styles.patternFill',
    yes: [
      styled(GRID, '', USES_FILL),
      styled('', '', '<xf fillId="1" xfId="0"/>'),
      styled(GRID, '', USES_FILL, undefined, '<cols><col min="1" max="1" style="1"/></cols>'),
      styled(GRID, '', USES_FILL, undefined, '<sheetData><row r="1" s="1" customFormat="1"/></sheetData>'),
    ],
    no: [
      styled('<fill><patternFill patternType="solid"/></fill>', '', USES_FILL),
      styled(GRID, '', USES_FILL, undefined, '<sheetData><row r="1"><c r="A1" s="0"/><c r="B1" s="9"/></row></sheetData>'),
      styled(GRID, '', USES_FILL, undefined, '<sheetData><row r="1" s="1"/></sheetData>'),
    ],
  },
  { id: 'xlsx.styles.gradientFill', yes: [styled('<fill><gradientFill degree="90"><stop position="0"/></gradientFill></fill>', '', '<xf fillId="2" xfId="0"/>')], no: [styled('<fill><patternFill patternType="solid"/></fill>', '', '<xf fillId="2" xfId="0"/>')] },
  { id: 'xlsx.styles.diagonalBorder', yes: [styled('', '<border><diagonal style="thin"/></border>', '<xf borderId="1" xfId="0"/>')], no: [styled('', '<border><diagonal style="none"/></border>', '<xf borderId="1" xfId="0"/>'), styled('', '<border><left style="thin"/></border>', '<xf borderId="1" xfId="0"/>')] },
  { id: 'xlsx.styles.borderStyles', yes: [styled('', '<border><left style="hair"/></border>', '<xf borderId="1" xfId="0"/>'), styled('', '<border><bottom style="slantDashDot"/></border>', '<xf borderId="1" xfId="0"/>')], no: [styled('', '<border><left style="thin"/><diagonal style="hair"/></border>', '<xf borderId="1" xfId="0"/>')] },
  { id: 'xlsx.styles.shrinkToFit', yes: [styled('', '', '<xf xfId="0"><alignment shrinkToFit="1"/></xf>'), styled('', '', '<xf xfId="0"><alignment shrinkToFit="true"/></xf>')], no: [styled('', '', '<xf xfId="0"><alignment shrinkToFit="0"/></xf>'), styled('', '', '<xf xfId="0"/>')] },
  {
    id: 'xlsx.styles.namedStyles',
    yes: [styled('', '', '<xf xfId="1"/>', '<cellStyle name="Normal" xfId="0"/><cellStyle name="Good" xfId="1"/>')],
    no: [styled('', '', '<xf xfId="0"/>', '<cellStyle name="Normal" xfId="0"/><cellStyle name="Good" xfId="1"/>'), styled('', '', '<xf xfId="1"/>', '<cellStyle name="Normal" xfId="1"/>')],
  },
  {
    id: 'xlsx.package.sizeLimit',
    yes: [dv('type="custom" sqref="A1"', `<formula1>${LONG}</formula1>`), parts({ [SHEET]: `<conditionalFormatting sqref="A1"><cfRule type="expression"><formula>${LONG}</formula></cfRule></conditionalFormatting>` }), parts({}, [], { oversized: ['xl/worksheets/sheet1.xml'] }), parts({}, [], { raw: HUGE })],
    no: [dv('type="custom" sqref="A1"', `<formula1>${LONG.slice(0, 2048)}</formula1>`), parts(), parts({}, [], { kind: 'ole', raw: HUGE })],
  },
];

describe('the claims find the constructs of a source package', () => {
  it('has a case for every claim and no claim twice', () => {
    expect(CASES.map((c) => c.id)).toEqual(LOSS_CLAIMS.filter((c) => c.necessaryOnly !== true).map((c) => c.ids[0]));
  });

  describe.each(CASES)('$id', ({ id, yes, no }) => {
    const claim = claimOf(id);
    it.each(yes.map((p, i) => [i, p] as const))('finds the construct (case %i)', (_i, p) => {
      expect(claim.found(p, ENV)).toBeGreaterThan(0);
    });
    it.each(no.map((p, i) => [i, p] as const))('does not find it in a near miss (case %i)', (_i, p) => {
      expect(claim.found(p, ENV)).toBe(0);
    });
  });

  it('counts how many of a construct there are', () => {
    expect(claimOf('xlsx.print.breaks').found(parts({ [SHEET]: '<brk id="1"/><brk id="2"/>', 'xl/worksheets/sheet2.xml': '<brk id="3"/>' }), ENV)).toBe(3);
    expect(claimOf('xlsx.charts').found(parts({}, ['xl/charts/chart1.xml', 'xl/charts/chart2.xml']), ENV)).toBe(2);
  });

  it('names a loss id the code knows for every claim, and a state the catalogue uses', () => {
    const known = codeIds(sourceFiles(path.resolve(__dirname, '../../../io/src/xlsx')).map((f) => readFileSync(f, 'utf8')));
    for (const c of LOSS_CLAIMS) {
      for (const id of c.ids) expect({ id, known: known.has(id) }).toEqual({ id, known: true });
      expect(c.states.length).toBeGreaterThan(0);
    }
  });
});

describe('every claim against a loss report', () => {
  const OTHER = (c: LossClaim): string => (['lost', 'kept', 'approximated'] as const).find((s) => !c.states.includes(s)) as string;

  describe.each(CASES)('$id', ({ id, yes, no }) => {
    const c = claimOf(id);
    it('counts the construct as reported when the report has the item with a state the catalogue gives', () => {
      for (const state of c.states) expect(lossCheck(yes[0], [item(id, `${state}: x`)], ENV, [c])).toEqual({ checked: 1, reported: 1, candidateOnly: [], findings: [] });
    });

    it('finds the construct missing from a report without the item, and another state in an item that has one', () => {
      expect(lossCheck(yes[0], [], ENV, [c]).findings.map((f) => f.problem)).toEqual(['absent']);
      expect(lossCheck(yes[0], [item('xlsx.other', 'kept: x')], ENV, [c]).findings.map((f) => f.problem)).toEqual(['absent']);
      expect(lossCheck(yes[0], [item(id, `${OTHER(c)}: x`)], ENV, [c]).findings).toEqual([expect.objectContaining({ id, problem: 'state' })]);
      expect(lossCheck(yes[0], [item(id, 'x')], ENV, [c]).findings).toEqual([expect.objectContaining({ id, problem: 'state', detail: expect.stringContaining('no state word') })]);
    });

    it('reads an item with nothing behind it as a phantom for a claim that is exact, and as none for one that is not', () => {
      const phantom = lossCheck(no[0], [item(id, `${c.states[0]}: x`)], ENV, [c]).findings.map((f) => f.problem);
      // a claim that is not exact has a narrower reading of the item (`reportable`), or none: the empty package has none of it
      const empty = lossCheck(parts(), [item(id, `${c.states[0]}: x`)], ENV, [c]).findings.map((f) => f.problem);
      if (c.exact) expect([phantom, empty]).toEqual([['phantom'], ['phantom']]);
      else expect(empty).toEqual(c.reportable === undefined ? [] : ['phantom']);
      expect(lossCheck(no[0], [], ENV, [c])).toEqual({ checked: 0, reported: 0, candidateOnly: [], findings: [] });
    });
  });
});

describe('the ids the package cannot decide', () => {
  const svg = claimOf('xlsx.images.svgOverBudget');
  const chart = claimOf('xlsx.charts.overBudget');
  const withSvg = parts({}, ['xl/media/a.svg', 'xl/media/B.SVG']);
  const withChart = parts({}, ['xl/charts/chart1.xml']);

  it('read a candidate and never the construct: nothing is found, and a candidate with no item is no finding', () => {
    for (const [c, p] of [[svg, withSvg], [chart, withChart]] as const) {
      expect(c.necessaryOnly).toBe(true);
      expect(c.found(p, ENV)).toBe(0);
      expect(lossCheck(p, [], ENV, [c])).toEqual({ checked: 0, reported: 0, candidateOnly: [], findings: [] });
      expect(lossCheck(p, [item(c.ids[0], 'kept: x')], ENV, [c])).toEqual({ checked: 0, reported: 0, candidateOnly: [c.ids[0]], findings: [] });
    }
    expect([svg.reportable?.(withSvg, ENV), chart.reportable?.(withChart, ENV)]).toEqual([2, 1]);
  });

  it('tell an item that has no candidate behind it as a phantom', () => {
    expect(lossCheck(parts({}, ['xl/media/a.png']), [item('xlsx.images.svgOverBudget', 'kept: x')], ENV, [svg]).findings.map((f) => f.problem)).toEqual(['phantom']);
    expect(lossCheck(parts({}, ['xl/charts/style1.xml']), [item('xlsx.charts.overBudget', 'kept: x')], ENV, [chart]).findings.map((f) => f.problem)).toEqual(['phantom']);
  });
});

describe('the evidence of the loss ids', () => {
  const known = (): Set<string> => codeIds(sourceFiles(path.resolve(__dirname, '../../../io/src/xlsx')).map((f) => readFileSync(f, 'utf8')));
  const repo = path.resolve(__dirname, '../../../..');
  const read = (file: string): string | undefined => {
    try {
      return readFileSync(path.join(repo, file), 'utf8');
    } catch {
      return undefined;
    }
  };

  it('is a claim for each id that reads its construct, a cited test for the others, and never twice', () => {
    expect(CLAIMED_IDS).toEqual([...new Set([...LOSS_CLAIMS, ...IMPORT_CLAIMS].filter((c) => c.necessaryOnly !== true).map((c) => c.ids[0]))]);
    expect(new Set(CLAIMED_IDS).size).toBe(CLAIMED_IDS.length);
    expect(LOSS_TESTS.map((t) => t.id)).toEqual(['xlsx.images.svgOverBudget', 'xlsx.charts.overBudget']);
    expect(LOSS_TESTS.filter((t) => CLAIMED_IDS.includes(t.id))).toEqual([]);
    for (const t of LOSS_TESTS) expect(known().has(t.id)).toBe(true);
  });

  it('cites tests that are in the repository', () => {
    expect(citedTests(read).filter((t) => !t.found)).toEqual([]);
  });

  describe('finds a test by its exact title', () => {
    const src = ["  it('tells an SVG over the budget, once', async () => {", '  test("a double-quoted one", () => {', '  it(`a template one`, () => {', "  describe('a described one', () => {", "  it('a (title) with [marks] and a.dot', () => {", "  it(\n    'a title on its own line', () => {", "  it('it\\'s escaped', () => {"].join('\n');

    it('with any quote, any marks in the title and a break before it', () => {
      for (const t of ['tells an SVG over the budget, once', 'a double-quoted one', 'a template one', 'a (title) with [marks] and a.dot', 'a title on its own line', "it\\'s escaped"]) expect(hasTest(src, t)).toBe(true);
    });

    it('and not a title that only starts with the one cited, one that ends with it, or one with other marks', () => {
      for (const t of ['tells an SVG over the budget', 'tells an SVG over the budget, once, twice', 'over the budget, once', 'a title with marks', 'budget', '']) expect(hasTest(src, t)).toBe(false);
    });

    it('and no call but `it` and `test`: not it.skip, it.todo, xit, a describe, a method of another name', () => {
      const other = ["it.skip('a', () => {})", "it.todo('b')", "xit('c', () => {})", "describe('d', () => {})", "obj.it('e', () => {})", "split('f')", "it('g' + 'h')", 'it(variable)', "it('i"].join('\n');
      for (const t of ['a', 'b', 'c', 'd', 'e', 'f', 'i']) expect(hasTest(other, t)).toBe(false);
      // a literal that is not closed is no title, a title followed by more text in the literal is no title
      expect(hasTest("it('i", 'i')).toBe(false);
      expect(hasTest("it('g' + 'h')", 'g')).toBe(true);
    });

    it('and not a test that is commented out, by a line comment or a block comment, at the start of a line or after code', () => {
      const commented = ["// it('line commented', () => {", "  // it('indented line commented', () => {", "foo(); // it('after code', () => {", "/* it('block commented', () => {", "   it('inside a block', () => {}) */", "/** it('doc commented', () => {}) */", "it('the live one', () => {});"].join('\n');
      for (const t of ['line commented', 'indented line commented', 'after code', 'block commented', 'inside a block', 'doc commented']) expect(hasTest(commented, t)).toBe(false);
      expect(hasTest(commented, 'the live one')).toBe(true);
      // a comment that is not closed runs to the end of the text, and a line comment on the last line has no newline
      expect(hasTest("/* it('open', () => {})", 'open')).toBe(false);
      expect(hasTest("it('a', 1); // it('last', 2)", 'last')).toBe(false);
      // a comment that is closed ends there
      expect(hasTest("/* x */ it('after the block', () => {})", 'after the block')).toBe(true);
    });

    it('and not a title that is only inside a string, a template or the body text of another test', () => {
      const text = [
        "it('the first', () => {",
        "  const a = \"it('in a double-quoted string', 1)\";",
        "  const b = 'it(\\'in a quoted string\\', 1)';",
        "  const c = `it('in a template', 1) ${`it('in a nested template', 1)`} ${{ a: 1 }.a} it('after the code', 1)`;",
        "  const d = '// it(\\'a comment in a string\\')';",
        "  const e = '/* it(\\'a block in a string\\') */';",
        "});",
        "it('the second', () => {});",
      ].join('\n');
      for (const t of ['in a double-quoted string', 'in a quoted string', 'in a template', 'in a nested template', 'after the code', 'a comment in a string', 'a block in a string']) expect(hasTest(text, t)).toBe(false);
      for (const t of ['the first', 'the second']) expect(hasTest(text, t)).toBe(true);
      // a template whose code is not closed ends the text
      expect(hasTest('const s = `a ${ b', 'a')).toBe(false);
      // a `}` of a block in the code of a template does not close it
      expect(hasTest("`${ { a: 1 } } it('x', 1)` it('y', 2)", 'y')).toBe(true);
      expect(hasTest("`${ { a: 1 } } it('x', 1)` it('y', 2)", 'x')).toBe(false);
    });

    it('and not a test inside a wrapper that does not run it: describe.skip, todo, skipIf, runIf, xdescribe, if (false), if (0), an if that cannot be decided, an else', () => {
      const wrapped = (open: string, close = '});') => `${open}\n  it('wrapped', () => {});\n${close}\nit('live', () => {});`;
      for (const open of ["describe.skip('d', () => {", "describe.todo('d', () => {", "describe.skipIf(win)('d', () => {", "describe.runIf(win)('d', () => {", "describe.skip.each([1])('d', () => {", "xdescribe('d', () => {", "xcontext('d', function () {", 'if (false) {', 'if (0) {', 'if (flag) {', 'if (a) {\n} else {']) {
        expect([open, hasTest(wrapped(open), 'wrapped'), hasTest(wrapped(open), 'live')]).toEqual([open, false, true]);
      }
      // a wrapper that runs is no wrapper, and the code inside a wrapper that is nested keeps it off
      for (const open of ["describe('d', () => {", 'if (true) {', 'if ( 1 ) {']) expect(hasTest(wrapped(open), 'wrapped')).toBe(true);
      expect(hasTest("describe.skip('d', () => {\n  describe('e', () => {\n    it('deep', () => {});\n  });\n  it('after', () => {});\n});", 'deep')).toBe(false);
      expect(hasTest("describe.skip('d', () => {\n  describe('e', () => {});\n  it('after', () => {});\n});", 'after')).toBe(false);
      // a call that has no braces of its own, and a statement before it that ended
      expect(hasTest("if (false) it('bare', () => {});", 'bare')).toBe(false);
      // an unbraced `if` over a wrapper, whatever the callback form, on one line and across lines
      for (const cb of ["() => {", "function () {", "async () => {", "async function () {", "(done) => {"]) {
        for (const gap of [' ', '\n  ']) {
          const src = `if (false)${gap}describe('a', ${cb}${gap}it('cited', () => {});\n});\nit('live', () => {});`;
          expect([cb, gap, hasTest(src, 'cited'), hasTest(src, 'live')]).toEqual([cb, gap, false, true]);
          expect(hasTest(src.replace('if (false)', 'if (true)'), 'cited')).toBe(true);
        }
      }
      expect(hasTest("describe.skip('d', () => it('arrow', () => {}));", 'arrow')).toBe(false);
      expect(hasTest("describe.skip('d', () => {});\nit('next', () => {});", 'next')).toBe(true);
      expect(hasTest("describe.skip('d', () => { const a = 1; });\nit('next', () => {});", 'next')).toBe(true);
      expect(hasTest("const o = { run: describe.skip }\nit('after object', () => {})", 'after object')).toBe(true);
      expect(hasTest("const a = 1;\nit('next', () => {});", 'next')).toBe(true);
      // a brace in a string or a comment does not open a wrapper, and an unbalanced `}` is no wrapper
      expect(hasTest("describe.skip('{', () => {});\nit('next', () => {});", 'next')).toBe(true);
      expect(hasTest("} it('stray', () => {});", 'stray')).toBe(true);
      // limit: a wrapper named by another variable is not seen
      expect(hasTest("const d = describe.skip;\nd('d', () => {\n  it('aliased', () => {});\n});", 'aliased')).toBe(true);
    });

    it('as written in the repository: the two tests the scoreboard cites are found, and the same file with either one commented out is not', () => {
      const file = readFileSync(path.join(__dirname, '../../../../', LOSS_TESTS[0].file), 'utf8');
      for (const t of LOSS_TESTS) {
        expect(hasTest(file, t.test)).toBe(true);
        expect(hasTest(file.replace(`it('${t.test}'`, `// it('${t.test}'`), t.test)).toBe(false);
        expect(hasTest(file.replace(`it('${t.test}'`, `it.skip('${t.test}'`), t.test)).toBe(false);
        expect(hasTest(file.replace(`it('${t.test}'`, `it('${t.test} (changed)'`), t.test)).toBe(false);
      }
    });
  });

  it('marks a cited test that is gone, or whose file is gone, as not found', () => {
    const tests = [{ id: 'a.b', file: 'x/one.test.ts', test: 'does this' }, { id: 'a.c', file: 'x/gone.test.ts', test: 'does that' }, { id: 'a.d', file: 'x/one.test.ts', test: 'does the other' }];
    const files: Record<string, string> = { 'x/one.test.ts': "it('does this', () => {})\n// it('does the other', () => {})" };
    expect(citedTests((f) => files[f], tests).map((t) => [t.id, t.found])).toEqual([['a.b', true], ['a.c', false], ['a.d', false]]);
  });

  it('has the limits of the catalogue that the editor and the importer apply', () => {
    expect(SIZE_LIMITS).toEqual({ ruleFormulaChars: MAX_DV_FORMULA_CHARS, partBytes: LIMITS.partBytes, cellDataBytes: LIMITS.cellBytes, packageBytes: DEFAULT_IMPORT_LIMITS.maxPackageBytes });
    expect(MAX_CF_FORMULA_CHARS).toBe(MAX_DV_FORMULA_CHARS);
  });

  it('counts what is over a limit, and what is exactly at it is no item: the package, the cell data of a sheet, the formula of a rule', () => {
    const size = claimOf('xlsx.package.sizeLimit');
    const pack = (bytes: number): OoxmlParts => parts({}, [], { raw: { length: bytes } as Uint8Array });
    expect([size.found(pack(SIZE_LIMITS.packageBytes - 1), ENV), size.found(pack(SIZE_LIMITS.packageBytes), ENV), size.found(pack(SIZE_LIMITS.packageBytes + 1), ENV)]).toEqual([0, 0, 1]);
    // the cell data of a sheet is read by the report only as what may be told (the sheet is not scanned past it), and the same at the limit
    const sheet = (bytes: number): OoxmlParts => parts({ [SHEET]: '<worksheet/>' }, [], { sizes: { [SHEET]: { compressed: 1, uncompressed: bytes } } });
    const may = (p: OoxmlParts): number => size.reportable?.(p, ENV) as number;
    expect([may(sheet(SIZE_LIMITS.cellDataBytes - 1)), may(sheet(SIZE_LIMITS.cellDataBytes)), may(sheet(SIZE_LIMITS.cellDataBytes + 1))]).toEqual([0, 0, 1]);
    expect(lossCheck(sheet(SIZE_LIMITS.cellDataBytes), [item('xlsx.package.sizeLimit', 'lost: x')], ENV, [size]).findings.map((f) => f.problem)).toEqual(['phantom']);
    expect(lossCheck(sheet(SIZE_LIMITS.cellDataBytes + 1), [item('xlsx.package.sizeLimit', 'lost: x')], ENV, [size]).findings).toEqual([]);
    // a rule formula of exactly the limit is kept, one over is not
    const rule = (n: number): OoxmlParts => dv('type="custom" sqref="A1"', `<formula1>${'1'.repeat(n)}</formula1>`);
    expect([size.found(rule(SIZE_LIMITS.ruleFormulaChars), ENV), size.found(rule(SIZE_LIMITS.ruleFormulaChars + 1), ENV)]).toEqual([0, 1]);
  });

  it('reads a file of the repository for the scoreboard, and nothing for one that is not there', () => {
    expect(readRepositoryFile('package.json')).toContain('"name"');
    expect(readRepositoryFile('no/such/file.test.ts')).toBeUndefined();
  });

  it('covers every loss id that occurs in the loss reports of the corpus', () => {
    const goldens = path.join(XLSX_FIXTURES_DIR, 'goldens');
    const ids = new Set<string>();
    for (const file of readdirSync(goldens).filter((f) => f.endsWith('.loss.json')))
      for (const i of (JSON.parse(readFileSync(path.join(goldens, file), 'utf8')) as { items: LossItem[] }).items) ids.add(i.id);
    const covered = new Set([...CLAIMED_IDS, ...LOSS_TESTS.map((t) => t.id)]);
    expect([...ids].filter((id) => !covered.has(id))).toEqual([]);
  });
});

describe('stateOf', () => {
  it.each([
    ['lost: not imported', 'lost'],
    ['kept: stored', 'kept'],
    ['approximated: flat', 'approximated'],
    ['kept', 'kept'],
    ['Kept: x', undefined],
    ['keptish: x', undefined],
    ['the item is lost', undefined],
    ['', undefined],
  ])('%j starts with %s', (effect, state) => {
    expect(stateOf(item('x', effect))).toBe(state);
  });
});

describe('lossCheck', () => {
  const pivots = parts({}, ['xl/pivotTables/pivotTable1.xml']);
  const claims = [claimOf('xlsx.pivotTables'), claimOf('xlsx.charts'), claimOf('xlsx.images'), claimOf('xlsx.print.setup')];

  it('counts a construct found and reported with its state word as reported', () => {
    expect(lossCheck(pivots, [item('xlsx.pivotTables', 'kept: stored')], ENV, claims)).toEqual({ checked: 1, reported: 1, candidateOnly: [], findings: [] });
  });

  it('accepts any of the states the catalogue gives an item', () => {
    const chart = parts({}, ['xl/charts/chart1.xml']);
    for (const state of ['kept', 'lost']) expect(lossCheck(chart, [item('xlsx.charts', `${state}: x`)], ENV, claims)).toMatchObject({ checked: 1, reported: 1, candidateOnly: [], findings: [] });
    expect(lossCheck(chart, [item('xlsx.charts', 'approximated: x')], ENV, claims).findings).toHaveLength(1);
  });

  it('reports a construct that the loss report does not name as absent', () => {
    expect(lossCheck(pivots, [], ENV, claims)).toEqual({
      checked: 1,
      reported: 0,
      candidateOnly: [],
      findings: [{ construct: 'a pivot table part', id: 'xlsx.pivotTables', problem: 'absent', detail: 'kept' }],
    });
    // another id in the report is no help
    expect(lossCheck(pivots, [item('xlsx.tables')], ENV, claims).findings.map((f) => f.problem)).toEqual(['absent']);
  });

  it('reports an item whose state word is another one, or none, as a state finding', () => {
    const wrong = lossCheck(pivots, [item('xlsx.pivotTables', 'lost: dropped')], ENV, claims);
    expect(wrong).toMatchObject({ checked: 1, reported: 0 });
    expect(wrong.findings).toEqual([{ construct: 'a pivot table part', id: 'xlsx.pivotTables', problem: 'state', detail: 'lost (expected kept)' }]);
    expect(lossCheck(pivots, [item('xlsx.pivotTables', 'stored somewhere')], ENV, claims).findings[0].detail).toBe('no state word (expected kept)');
  });

  it('reports an item of an exact claim whose construct is not in the package as a phantom, and one of a claim with no exactness as none', () => {
    expect(lossCheck(parts(), [item('xlsx.pivotTables')], ENV, claims)).toEqual({
      checked: 0,
      reported: 0,
      candidateOnly: [],
      findings: [{ construct: 'a pivot table part', id: 'xlsx.pivotTables', problem: 'phantom', detail: 'the package has no such construct' }],
    });
    // print setup is told for settings the rule does not look at (margins, paper size): not exact, so it is read against the elements that hold them
    expect(lossCheck(parts({ [SHEET]: '<pageMargins left="1"/>' }), [item('xlsx.print.setup')], ENV, claims)).toEqual({ checked: 0, reported: 0, candidateOnly: ['xlsx.print.setup'], findings: [] });
    expect(lossCheck(parts(), [item('xlsx.print.setup')], ENV, claims).findings.map((f) => f.problem)).toEqual(['phantom']);
  });

  it('reads a picture the editor draws as no loss, and an item for pictures with no image part as a phantom', () => {
    const png = parts({}, ['xl/media/a.png']);
    expect(lossCheck(png, [], ENV, claims)).toEqual({ checked: 0, reported: 0, candidateOnly: [], findings: [] });
    expect(lossCheck(png, [item('xlsx.images')], ENV, claims).findings).toEqual([]);
    expect(lossCheck(parts(), [item('xlsx.images')], ENV, claims).findings.map((f) => f.problem)).toEqual(['phantom']);
    expect(lossCheck(parts({}, ['xl/media/a.emf']), [], ENV, claims).findings.map((f) => f.problem)).toEqual(['absent']);
  });

  it('names an item read against a candidate and not the construct, and no other', () => {
    const png = parts({}, ['xl/media/a.png']);
    expect(lossCheck(png, [item('xlsx.images')], ENV, claims).candidateOnly).toEqual(['xlsx.images']);
    expect(lossCheck(parts({}, ['xl/media/a.emf']), [item('xlsx.images')], ENV, claims).candidateOnly).toEqual([]);
    expect(lossCheck(parts(), [item('xlsx.print.setup')], ENV, claims).candidateOnly).toEqual([]);
    expect(lossCheck(parts({ [SHEET]: '<pageSetup paperSize="9"/>' }), [item('xlsx.print.setup')], ENV, claims).candidateOnly).toEqual(['xlsx.print.setup']);
    expect(lossCheck(pivots, [item('xlsx.pivotTables')], ENV, claims).candidateOnly).toEqual([]);
    expect(lossCheck(png, [], ENV, claims).candidateOnly).toEqual([]);
  });

  it('finds nothing in a package with none of the constructs and no items, and does not read other ids', () => {
    expect(lossCheck(parts(), [item('xlsx.formulas.volatile', 'approximated: x')], ENV, claims)).toEqual({ checked: 0, reported: 0, candidateOnly: [], findings: [] });
  });

  it('reads the first present id of a claim with several, and looks no further', () => {
    const two: LossClaim = { ids: ['a.one', 'a.two'], construct: 'c', states: ['kept'], exact: true, found: () => 1 };
    expect(lossCheck(parts(), [item('a.two', 'kept: x')], ENV, [two]).reported).toBe(1);
    expect(lossCheck(parts(), [], ENV, [two]).findings[0].id).toBe('a.one');
    expect(lossCheck(parts(), [item('a.two', 'lost: x')], ENV, [two]).findings[0].id).toBe('a.two');
  });

  it('is run with every claim by default', () => {
    expect(lossCheck(ole(true), [item('xlsx.package.encrypted', 'lost: cannot be opened')], ENV)).toEqual({ checked: 1, reported: 1, candidateOnly: [], findings: [] });
    expect(lossCheck(ole(true), [], ENV).findings.map((f) => f.id)).toEqual(['xlsx.package.encrypted']);
  });
});

describe('the committed corpus', () => {
  const entries = loadXlsxManifest().fixtures.filter((f) => !f.generatedAtRuntime);

  it('has every construct of the claims in its loss report with its state, and no item without its construct', async () => {
    const hit = new Map<string, string[]>();
    const findings: unknown[] = [];
    let checked = 0;
    for (const f of entries) {
      const p = await readParts(new Uint8Array(readFileSync(path.join(XLSX_FIXTURES_DIR, f.filename))));
      const golden = JSON.parse(readFileSync(path.join(XLSX_FIXTURES_DIR, 'goldens', `${f.id}.loss.json`), 'utf8')) as { items: LossItem[] };
      const r = lossCheck(p, golden.items, ENV);
      checked += r.checked;
      findings.push(...r.findings.map((x) => ({ file: f.id, ...x })));
      for (const c of LOSS_CLAIMS) if (c.found(p, ENV) > 0) hit.set(c.ids[0], [...(hit.get(c.ids[0]) ?? []), f.id]);
    }
    expect(findings).toEqual([]);
    expect(checked).toBeGreaterThanOrEqual(80);
    // every claim is tested by a file of the corpus, but the calculation settings (no file sets a non-default one: the unit cases above hold it)
    expect(LOSS_CLAIMS.filter((c) => c.necessaryOnly !== true).map((c) => c.ids[0]).filter((id) => !hit.has(id))).toEqual(['xlsx.workbook.calcSettings']);
  });

  it('has a golden loss report for every committed file', () => {
    const goldens = new Set(readdirSync(path.join(XLSX_FIXTURES_DIR, 'goldens')));
    for (const f of entries) expect(goldens.has(`${f.id}.loss.json`)).toBe(true);
  });
});
