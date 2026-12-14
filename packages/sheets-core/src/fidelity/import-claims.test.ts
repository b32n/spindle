import type { OoxmlParts } from '../../../../scripts/fidelity-core/ooxml-package';
import type { LossItem } from '../../../../scripts/fidelity-core/types';
import { IMPORT_CHECKED, IMPORT_CLAIMED_IDS, IMPORT_CLAIMS, LOSS_CLAIMS, lossCheck, lossChecks, type LossClaim } from '../../../../scripts/xlsx-fidelity/loss-claims';
import { MAX_FORMULA_CHARS, controlAnchors, invalidCandidates, invalidParts, keptContent, longFormulas, noVisibleWorksheet, type LossEnv } from '../../../../scripts/xlsx-fidelity/source-facts';

/** Claims for the loss ids the import report tells, tested on small packages built here: the construct present and reported, present and missing, with another state, and a phantom item. */
const parts = (xml: Record<string, string> = {}, names: string[] = []): OoxmlParts => ({ kind: 'zip', raw: new Uint8Array(), names: [...names, ...Object.keys(xml)], xml, sizes: {}, oversized: [] });
const item = (id: string, effect: string): LossItem => ({ id, label: id, count: 1, effect });
const ENV: LossEnv = { functions: new Set(['SUM']) };
const claimOf = (id: string): LossClaim => IMPORT_CLAIMS.find((c) => c.ids[0] === id) as LossClaim;

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
/** The relationships part of `from` (`xl/worksheets/sheet1.xml` has `xl/worksheets/_rels/sheet1.xml.rels`): `[id, type, target, external?]`. */
const rels = (from: string, list: Array<[string, string, string, boolean?]>): Record<string, string> => ({
  [from.replace(/([^/]*)$/, '_rels/$1.rels')]: `<Relationships>${list.map(([id, type, target, external]) => `<Relationship Id="${id}" Type="${REL}${type}" Target="${target}"${external ? ' TargetMode="External"' : ''}/>`).join('')}</Relationships>`,
});
const SHEET = 'xl/worksheets/sheet1.xml';
const WB = 'xl/workbook.xml';
const book = (sheets: string, list: Array<[string, string, string]>): OoxmlParts =>
  parts({ [WB]: `<workbook xmlns:r="r"><sheets>${sheets}</sheets></workbook>`, ...rels(WB, list) });
const sheetTag = (id: string, attrs = ''): string => `<sheet name="S${id}" sheetId="1" ${attrs} r:id="${id}"/>`;

const CASES: Array<{ id: string; yes: OoxmlParts[]; no: OoxmlParts[]; states: string[] }> = [
  {
    id: 'xlsx.hiddenSheets',
    states: ['approximated'],
    yes: [
      book(sheetTag('rId1', 'state="hidden"'), [['rId1', 'worksheet', 'worksheets/sheet1.xml']]),
      book(sheetTag('rId1', 'state="veryHidden"') + sheetTag('rId2', 'state="hidden"'), [['rId1', 'worksheet', 'worksheets/sheet1.xml'], ['rId2', 'worksheet', 'worksheets/sheet2.xml']]),
      // only a chart sheet is visible
      book(sheetTag('rId1', 'state="hidden"') + sheetTag('rId2'), [['rId1', 'worksheet', 'worksheets/sheet1.xml'], ['rId2', 'chartsheet', 'chartsheets/sheet1.xml']]),
    ],
    no: [
      book(sheetTag('rId1'), [['rId1', 'worksheet', 'worksheets/sheet1.xml']]),
      book(sheetTag('rId1', 'state="hidden"') + sheetTag('rId2', 'state="visible"'), [['rId1', 'worksheet', 'worksheets/sheet1.xml'], ['rId2', 'worksheet', 'worksheets/sheet2.xml']]),
      // no worksheet at all, a sheet whose relationship is not there, no workbook
      book(sheetTag('rId1', 'state="hidden"'), [['rId1', 'chartsheet', 'chartsheets/sheet1.xml']]),
      book(sheetTag('rId9', 'state="hidden"'), []),
      parts(),
    ],
  },
  {
    id: 'xlsx.package.invalidParts',
    states: ['lost'],
    yes: [
      // a chart no relationship names
      parts({}, ['xl/charts/chart9.xml']),
      // a relationship to a drawing the package lacks
      parts({ ...rels(SHEET, [['rId1', 'drawing', '../drawings/drawing1.xml']]) }),
      // a drawing two sheets claim
      parts({ ...rels(SHEET, [['rId1', 'drawing', '../drawings/shared.xml']]), ...rels('xl/worksheets/sheet2.xml', [['rId1', 'drawing', '../drawings/shared.xml']]), 'xl/drawings/shared.xml': '<xdr:wsDr/>' }),
      // a pivot cache that is not well-formed
      parts({ ...rels(WB, [['rId1', 'pivotCacheDefinition', 'pivotCache/pivotCacheDefinition1.xml']]), 'xl/pivotCache/pivotCacheDefinition1.xml': '<pivotCacheDefinition' }),
      // an address in a drawing that is a script
      parts({ ...rels(SHEET, [['rId1', 'drawing', '../drawings/drawing1.xml']]), ...rels('xl/drawings/drawing1.xml', [['rId1', 'hyperlink', 'javascript:alert(1)', true]]), 'xl/drawings/drawing1.xml': '<xdr:wsDr/>' }),
      // a table with a query table
      parts({ ...rels('xl/tables/table1.xml', [['rId1', 'queryTable', '../queryTables/queryTable1.xml']]), ...rels(SHEET, [['rId1', 'table', '../tables/table1.xml']]), 'xl/tables/table1.xml': '<table/>', 'xl/queryTables/queryTable1.xml': '<queryTable/>' }),
      // a control that is an ActiveX part
      parts({ ...rels(SHEET, [['rId1', 'control', '../activeX/activeX1.xml']]), 'xl/activeX/activeX1.xml': '<ocx/>' }),
    ],
    no: [
      parts(),
      // a drawing a sheet names, once, with an absolute target, and an address that is safe
      parts({ ...rels(SHEET, [['rId1', 'drawing', '/xl/drawings/drawing1.xml']]), ...rels('xl/drawings/drawing1.xml', [['rId1', 'hyperlink', 'https://example.com/', true]]), 'xl/drawings/drawing1.xml': '<xdr:wsDr/>' }),
      // a chart a drawing names, a picture a drawing names, parts that are not of a kept kind and need no relationship, a part in the package root
      parts({ ...rels(SHEET, [['rId1', 'drawing', '../drawings/drawing1.xml']]), ...rels('xl/drawings/drawing1.xml', [['rId1', 'chart', '../charts/chart1.xml'], ['rId2', 'image', '../media/a.png']]), 'xl/drawings/drawing1.xml': '<d/>', 'xl/charts/chart1.xml': '<c/>' }, ['xl/media/a.png', 'xl/styles.xml', 'docProps/core.xml']),
      // a relationship that is not of a kept kind to a part that is not there, an external relationship, and one that climbs out of the package
      parts({ ...rels(SHEET, [['rId1', 'comments', '../comments1.xml'], ['rId2', 'drawing', 'https://x/', true], ['rId3', 'drawing', '../../../x.xml']]) }),
      // a table without a query table, a well-formed part
      parts({ ...rels(SHEET, [['rId1', 'table', '../tables/table1.xml']]), 'xl/tables/table1.xml': '<table><tableColumns/></table>' }),
      // a relationship part for a package-level relationship
      parts({ '_rels/.rels': `<Relationships><Relationship Id="rId1" Type="${REL}officeDocument" Target="xl/workbook.xml"/></Relationships>`, [WB]: '<workbook/>' }),
    ],
  },
  {
    id: 'xlsx.package.keptAnchor',
    states: ['kept'],
    yes: [
      parts({ [SHEET]: '<worksheet><controls><control shapeId="1" r:id="rId2" name="Box"/></controls></worksheet>', ...rels(SHEET, [['rId2', 'ctrlProp', '../ctrlProps/ctrlProp1.xml']]) }),
      parts({ [SHEET]: '<worksheet><oleObjects><oleObject progId="Package" shapeId="2" r:id="rId2"/></oleObjects></worksheet>', ...rels(SHEET, [['rId2', 'oleObject', '../embeddings/oleObject1.bin']]) }),
    ],
    no: [
      parts(),
      // an ActiveX control has no anchor that is kept, a control with no relationship, with another id, an object that is a link
      parts({ [SHEET]: '<worksheet><controls><control shapeId="1" r:id="rId2"/></controls></worksheet>', ...rels(SHEET, [['rId2', 'control', '../activeX/activeX1.xml']]) }),
      parts({ [SHEET]: '<worksheet><controls><control shapeId="1"/><control shapeId="2" r:id="rId9"/></controls></worksheet>', ...rels(SHEET, [['rId2', 'ctrlProp', '../ctrlProps/ctrlProp1.xml']]) }),
      parts({ [SHEET]: '<worksheet><oleObjects><oleObject r:id="rId2"/></oleObjects></worksheet>', ...rels(SHEET, [['rId2', 'oleObject', 'file:///x.xls', true]]) }),
    ],
  },
  {
    id: 'xlsx.package.sizeLimit',
    states: ['lost', 'approximated'],
    yes: [
      parts({ [SHEET]: `<worksheet><sheetData><row r="1"><c r="A1"><f>${'1+'.repeat(MAX_FORMULA_CHARS / 2)}1</f></c></row></sheetData></worksheet>` }),
      parts({ [SHEET]: `<conditionalFormatting sqref="A1"><cfRule type="expression"><formula>${'A1+'.repeat(683)}</formula></cfRule></conditionalFormatting>` }),
    ],
    no: [
      parts(),
      parts({ [SHEET]: `<worksheet><sheetData><row r="1"><c r="A1"><f>${'1'.repeat(MAX_FORMULA_CHARS)}</f></c></row></sheetData></worksheet>` }),
    ],
  },
];

describe('the claims for the ids only the import report tells', () => {
  it('are the four ids, each with a case here, and none is one of the claims of the inspect report but the size limit', () => {
    expect(CASES.map((c) => c.id)).toEqual(IMPORT_CLAIMS.map((c) => c.ids[0]));
    expect(IMPORT_CLAIMED_IDS).toEqual(['xlsx.hiddenSheets', 'xlsx.package.invalidParts', 'xlsx.package.keptAnchor', 'xlsx.package.sizeLimit']);
    expect(IMPORT_CLAIMS.filter((c) => LOSS_CLAIMS.some((l) => l.ids[0] === c.ids[0])).map((c) => c.ids[0])).toEqual(['xlsx.package.sizeLimit']);
    // the claims read against the import report are those of the inspect report but for the one the import replaces, and the import ones
    expect(IMPORT_CHECKED.map((c) => c.ids[0])).toEqual([...LOSS_CLAIMS.map((c) => c.ids[0]).filter((id) => id !== 'xlsx.package.sizeLimit'), ...IMPORT_CLAIMED_IDS]);
  });

  describe.each(CASES)('$id', ({ id, yes, no, states }) => {
    const c = claimOf(id);
    it.each(yes.map((p, i) => [i, p] as const))('finds the construct (case %i) and reads it in a report that has the item', (_i, p) => {
      expect(c.found(p, ENV)).toBeGreaterThan(0);
      for (const state of states) expect(lossCheck(p, [item(id, `${state}: x`)], ENV, [c])).toEqual({ checked: 1, reported: 1, candidateOnly: [], findings: [] });
    });

    it.each(no.map((p, i) => [i, p] as const))('does not find it in a near miss (case %i)', (_i, p) => {
      expect(c.found(p, ENV)).toBe(0);
      expect(lossCheck(p, [], ENV, [c])).toEqual({ checked: 0, reported: 0, candidateOnly: [], findings: [] });
    });

    it('finds the construct missing from the report, and in it with another state or none', () => {
      expect(lossCheck(yes[0], [], ENV, [c]).findings).toEqual([expect.objectContaining({ id, problem: 'absent', detail: states.join(' or ') })]);
      expect(lossCheck(yes[0], [item('xlsx.other', 'kept: x')], ENV, [c]).findings.map((f) => f.problem)).toEqual(['absent']);
      const other = (['lost', 'kept', 'approximated'] as const).find((s) => !states.includes(s));
      expect(lossCheck(yes[0], [item(id, `${other}: x`)], ENV, [c]).findings).toEqual([expect.objectContaining({ id, problem: 'state' })]);
      expect(lossCheck(yes[0], [item(id, 'x')], ENV, [c]).findings).toEqual([expect.objectContaining({ id, problem: 'state', detail: expect.stringContaining('no state word') })]);
    });

    it('finds an item with nothing behind it as a phantom: no construct and no candidate in an empty package', () => {
      expect(lossCheck(parts(), [item(id, `${states[0]}: x`)], ENV, [c]).findings).toEqual([expect.objectContaining({ id, problem: 'phantom' })]);
    });
  });

  it('read an item that the package has a candidate for, without the construct, as no finding, and tell that it was read against a candidate', () => {
    // a drawing part, a table, a pivot table, a sparkline, a custom view or a protected range may be what a kept range or an anchor is told for
    const withTable = parts({ 'xl/tables/table1.xml': '<table/>' });
    expect(lossCheck(withTable, [item('xlsx.package.keptAnchor', 'kept: x')], ENV, [claimOf('xlsx.package.keptAnchor')])).toEqual({ checked: 0, reported: 0, candidateOnly: ['xlsx.package.keptAnchor'], findings: [] });
    // a part of a kept kind that something names may be what an invalid part is told for
    const withDrawing = parts({ ...rels(SHEET, [['rId1', 'drawing', '../drawings/drawing1.xml']]), 'xl/drawings/drawing1.xml': '<d/>' });
    expect(lossCheck(withDrawing, [item('xlsx.package.invalidParts', 'lost: x')], ENV, [claimOf('xlsx.package.invalidParts')]).candidateOnly).toEqual(['xlsx.package.invalidParts']);
    // a sheet that is as big as the cell data limit is no formula over a limit, but may be what the report tells
    const big = { ...parts({ [SHEET]: '<worksheet/>' }), sizes: { [SHEET]: { compressed: 1, uncompressed: 48 * 1024 * 1024 + 1 } } };
    expect(lossCheck(big, [item('xlsx.package.sizeLimit', 'lost: x')], ENV, [claimOf('xlsx.package.sizeLimit')]).candidateOnly).toEqual(['xlsx.package.sizeLimit']);
  });
});

describe('the readers of the claims for the import report', () => {
  it('counts a formula over the limit, and none at the limit', () => {
    const formula = (n: number): OoxmlParts => parts({ [SHEET]: `<sheetData><row r="1"><c r="A1"><f>${'1'.repeat(n)}</f></c></row></sheetData>` });
    expect([longFormulas(formula(MAX_FORMULA_CHARS)), longFormulas(formula(MAX_FORMULA_CHARS + 1)), longFormulas(parts())]).toEqual([0, 1, 0]);
  });

  it('counts each construct that makes a kept part invalid, and each once', () => {
    expect(invalidParts(parts({}, ['xl/charts/chart1.xml', 'xl/media/a.png', 'xl/tables/table1.xml']))).toBe(3);
    expect(invalidParts(parts({ 'xl/drawings/drawing1.xml': '<a><b></a>' }, []))).toBe(2);
    expect(invalidCandidates(parts({}, ['xl/activeX/activeX1.xml', 'xl/queryTables/queryTable1.xml', 'xl/styles.xml']))).toBe(2);
  });

  it('counts the controls and objects of the sheets with a relationship of their kind, and the content a range may be told for', () => {
    const sheet = '<worksheet><controls><control shapeId="1" r:id="rId1"/></controls><sparklineGroup/><customSheetView/><protectedRange/></worksheet>';
    const p = parts({ [SHEET]: sheet, ...rels(SHEET, [['rId1', 'ctrlProp', '../ctrlProps/ctrlProp1.xml']]), 'xl/drawings/drawing1.xml': '<d/>' }, ['xl/media/a.png', 'xl/externalLinks/externalLink1.xml']);
    expect(controlAnchors(p)).toBe(1);
    // the control, the drawing, the three marks of the sheet; a picture and an external link are not ranges
    expect(keptContent(p)).toBe(1 + 1 + 3);
    expect(noVisibleWorksheet(p)).toBe(false);
  });
});

describe('the readers on packages with attributes missing', () => {
  it('read a relationship with no id, type or target, an external one with no type, and a control that is external, as nothing invalid', () => {
    const odd = parts({ ...{ 'xl/worksheets/_rels/sheet1.xml.rels': '<Relationships><Relationship/><Relationship TargetMode="External"/><Relationship Type="x/control" Target="http://x/" TargetMode="External"/></Relationships>' } });
    expect(invalidParts(odd)).toBe(0);
    expect(invalidCandidates(odd)).toBe(0);
  });

  it('read a sheet with no relationship id as no worksheet, and a sheet with no mark of kept content as none', () => {
    expect(noVisibleWorksheet(parts({ [WB]: '<workbook><sheets><sheet name="A" state="hidden"/></sheets></workbook>' }))).toBe(false);
    expect(keptContent(parts({ [SHEET]: '<worksheet/>' }))).toBe(0);
    expect(controlAnchors(parts({ [SHEET]: '<worksheet><controls><control/></controls></worksheet>' }))).toBe(0);
  });
});

describe('the two reports of one file', () => {
  const hidden = CASES[0].yes[0];
  /** A pivot table a sheet names (a valid part). */
  const pivots = parts({ ...rels(SHEET, [['rId1', 'pivotTable', '../pivotTables/pivotTable1.xml']]) }, ['xl/pivotTables/pivotTable1.xml']);

  it('reads the inspect report with every claim both ways, and the import report both ways for its own claims only', () => {
    // a package with a pivot table and a hidden workbook: the inspect report has no item for the pivot table (a finding), the import report is not asked for it
    const p = parts({ ...hidden.xml, ...pivots.xml }, pivots.names);
    const told = [item('xlsx.hiddenSheets', 'approximated: x')];
    const r = lossChecks(p, [], told, ENV);
    expect(r.inspect.findings.map((f) => f.id)).toEqual(['xlsx.pivotTables']);
    expect(r.import).toEqual({ checked: 1, reported: 1, candidateOnly: [], findings: [] });
    // the same item missing from the import report is a finding of it, and from the inspect report is none (the inspect report is not asked for it)
    expect(lossChecks(p, [], [], ENV).import.findings.map((f) => f.id)).toEqual(['xlsx.hiddenSheets']);
    expect(lossChecks(p, [item('xlsx.pivotTables', 'kept: x')], told, ENV).inspect.findings).toEqual([]);
  });

  it('reads an item of the import report for a construct of the inspect claims (state, phantom), and asks for none of the constructs that the import report does not carry', () => {
    expect(lossCheck(pivots, [], ENV, IMPORT_CHECKED, IMPORT_CLAIMS).findings).toEqual([]);
    expect(lossCheck(pivots, [item('xlsx.pivotTables', 'lost: x')], ENV, IMPORT_CHECKED, IMPORT_CLAIMS).findings.map((f) => f.problem)).toEqual(['state']);
    expect(lossCheck(parts(), [item('xlsx.pivotTables', 'kept: x')], ENV, IMPORT_CHECKED, IMPORT_CLAIMS).findings.map((f) => f.problem)).toEqual(['phantom']);
    expect(lossCheck(pivots, [item('xlsx.pivotTables', 'kept: x')], ENV, IMPORT_CHECKED, IMPORT_CLAIMS)).toEqual({ checked: 1, reported: 1, candidateOnly: [], findings: [] });
  });

  it('reads the size limit item of the import report that the inspect report does not know (a formula the importer keeps as its value)', () => {
    const long = CASES[3].yes[0];
    expect(lossCheck(long, [item('xlsx.package.sizeLimit', 'approximated: the value is kept')], ENV, IMPORT_CHECKED, IMPORT_CLAIMS)).toEqual({ checked: 1, reported: 1, candidateOnly: [], findings: [] });
    expect(lossCheck(long, [item('xlsx.package.sizeLimit', 'approximated: the value is kept')], ENV).findings.map((f) => f.problem)).toEqual(['phantom']);
  });
});
