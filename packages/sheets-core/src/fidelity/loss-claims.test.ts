import { readFileSync, readdirSync } from 'node:fs';
import path from 'node:path';
import type { OoxmlParts } from '../../../../scripts/fidelity-core/ooxml-package';
import type { LossItem } from '../../../../scripts/fidelity-core/types';
import { codeIds, sourceFiles } from '../../../../scripts/launch/loss-ids';
import { XLSX_FIXTURES_DIR, loadXlsxManifest } from '../../../../scripts/xlsx-fidelity';
import { LOSS_CLAIMS, lossCheck, stateOf, type LossClaim } from '../../../../scripts/xlsx-fidelity/loss-claims';
import { readParts } from '../../../../scripts/fidelity-core/ooxml-package';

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
const claimOf = (id: string): LossClaim => LOSS_CLAIMS.find((c) => c.ids[0] === id) as LossClaim;

const SHEET = 'xl/worksheets/sheet1.xml';
const WORKBOOK = 'xl/workbook.xml';
const ole = (marker: boolean): OoxmlParts =>
  parts({}, [], { kind: 'ole', raw: Buffer.from(`\u0000\u0001${marker ? 'E\0n\0c\0r\0y\0p\0t\0e\0d\0P\0a\0c\0k\0a\0g\0e\0' : 'W\0o\0r\0k\0b\0o\0o\0k\0'}`, 'latin1') });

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
];

describe('the claims find the constructs of a source package', () => {
  it('has a case for every claim and no claim twice', () => {
    expect(CASES.map((c) => c.id)).toEqual(LOSS_CLAIMS.map((c) => c.ids[0]));
  });

  describe.each(CASES)('$id', ({ id, yes, no }) => {
    const claim = claimOf(id);
    it.each(yes.map((p, i) => [i, p] as const))('finds the construct (case %i)', (_i, p) => {
      expect(claim.found(p)).toBeGreaterThan(0);
    });
    it.each(no.map((p, i) => [i, p] as const))('does not find it in a near miss (case %i)', (_i, p) => {
      expect(claim.found(p)).toBe(0);
    });
  });

  it('counts how many of a construct there are', () => {
    expect(claimOf('xlsx.print.breaks').found(parts({ [SHEET]: '<brk id="1"/><brk id="2"/>', 'xl/worksheets/sheet2.xml': '<brk id="3"/>' }))).toBe(3);
    expect(claimOf('xlsx.charts').found(parts({}, ['xl/charts/chart1.xml', 'xl/charts/chart2.xml']))).toBe(2);
  });

  it('names a loss id the code knows for every claim, and a state the catalogue uses', () => {
    const known = codeIds(sourceFiles(path.resolve(__dirname, '../../../io/src/xlsx')).map((f) => readFileSync(f, 'utf8')));
    for (const c of LOSS_CLAIMS) {
      for (const id of c.ids) expect({ id, known: known.has(id) }).toEqual({ id, known: true });
      expect(c.states.length).toBeGreaterThan(0);
    }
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
    expect(lossCheck(pivots, [item('xlsx.pivotTables', 'kept: stored')], claims)).toEqual({ checked: 1, reported: 1, findings: [] });
  });

  it('accepts any of the states the catalogue gives an item', () => {
    const chart = parts({}, ['xl/charts/chart1.xml']);
    for (const state of ['kept', 'lost']) expect(lossCheck(chart, [item('xlsx.charts', `${state}: x`)], claims)).toMatchObject({ checked: 1, reported: 1, findings: [] });
    expect(lossCheck(chart, [item('xlsx.charts', 'approximated: x')], claims).findings).toHaveLength(1);
  });

  it('reports a construct that the loss report does not name as absent', () => {
    expect(lossCheck(pivots, [], claims)).toEqual({
      checked: 1,
      reported: 0,
      findings: [{ construct: 'a pivot table part', id: 'xlsx.pivotTables', problem: 'absent', detail: 'kept' }],
    });
    // another id in the report is no help
    expect(lossCheck(pivots, [item('xlsx.tables')], claims).findings.map((f) => f.problem)).toEqual(['absent']);
  });

  it('reports an item whose state word is another one, or none, as a state finding', () => {
    const wrong = lossCheck(pivots, [item('xlsx.pivotTables', 'lost: dropped')], claims);
    expect(wrong).toMatchObject({ checked: 1, reported: 0 });
    expect(wrong.findings).toEqual([{ construct: 'a pivot table part', id: 'xlsx.pivotTables', problem: 'state', detail: 'lost (expected kept)' }]);
    expect(lossCheck(pivots, [item('xlsx.pivotTables', 'stored somewhere')], claims).findings[0].detail).toBe('no state word (expected kept)');
  });

  it('reports an item of an exact claim whose construct is not in the package as a phantom, and one of a claim with no exactness as none', () => {
    expect(lossCheck(parts(), [item('xlsx.pivotTables')], claims)).toEqual({
      checked: 0,
      reported: 0,
      findings: [{ construct: 'a pivot table part', id: 'xlsx.pivotTables', problem: 'phantom', detail: 'the package has no such construct' }],
    });
    // print setup is told for settings the rule does not look at (margins, paper size): not exact, so no finding
    expect(lossCheck(parts(), [item('xlsx.print.setup')], claims)).toEqual({ checked: 0, reported: 0, findings: [] });
  });

  it('reads a picture the editor draws as no loss, and an item for pictures with no image part as a phantom', () => {
    const png = parts({}, ['xl/media/a.png']);
    expect(lossCheck(png, [], claims)).toEqual({ checked: 0, reported: 0, findings: [] });
    expect(lossCheck(png, [item('xlsx.images')], claims).findings).toEqual([]);
    expect(lossCheck(parts(), [item('xlsx.images')], claims).findings.map((f) => f.problem)).toEqual(['phantom']);
    expect(lossCheck(parts({}, ['xl/media/a.emf']), [], claims).findings.map((f) => f.problem)).toEqual(['absent']);
  });

  it('finds nothing in a package with none of the constructs and no items, and does not read other ids', () => {
    expect(lossCheck(parts(), [item('xlsx.formulas.volatile', 'approximated: x')], claims)).toEqual({ checked: 0, reported: 0, findings: [] });
  });

  it('reads the first present id of a claim with several, and looks no further', () => {
    const two: LossClaim = { ids: ['a.one', 'a.two'], construct: 'c', states: ['kept'], exact: true, found: () => 1 };
    expect(lossCheck(parts(), [item('a.two', 'kept: x')], [two]).reported).toBe(1);
    expect(lossCheck(parts(), [], [two]).findings[0].id).toBe('a.one');
    expect(lossCheck(parts(), [item('a.two', 'lost: x')], [two]).findings[0].id).toBe('a.two');
  });

  it('is run with every claim by default', () => {
    expect(lossCheck(ole(true), [item('xlsx.package.encrypted', 'lost: cannot be opened')])).toEqual({ checked: 1, reported: 1, findings: [] });
    expect(lossCheck(ole(true), []).findings.map((f) => f.id)).toEqual(['xlsx.package.encrypted']);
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
      const r = lossCheck(p, golden.items);
      checked += r.checked;
      findings.push(...r.findings.map((x) => ({ file: f.id, ...x })));
      for (const c of LOSS_CLAIMS) if (c.found(p) > 0) hit.set(c.ids[0], [...(hit.get(c.ids[0]) ?? []), f.id]);
    }
    expect(findings).toEqual([]);
    expect(checked).toBeGreaterThanOrEqual(45);
    // every claim is tested by a file of the corpus, but the calculation settings (no file sets a non-default one: the unit cases above hold it)
    expect(LOSS_CLAIMS.map((c) => c.ids[0]).filter((id) => !hit.has(id))).toEqual(['xlsx.workbook.calcSettings']);
  });

  it('has a golden loss report for every committed file', () => {
    const goldens = new Set(readdirSync(path.join(XLSX_FIXTURES_DIR, 'goldens')));
    for (const f of entries) expect(goldens.has(`${f.id}.loss.json`)).toBe(true);
  });
});
