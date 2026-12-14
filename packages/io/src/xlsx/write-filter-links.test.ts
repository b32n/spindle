import JSZip from 'jszip';
import type { SpreadsheetAutoFilter, SpreadsheetCell, SpreadsheetCommentThread, SpreadsheetFilterCriteria, SpreadsheetSheet, SpreadsheetSortState } from '@b32nio/spindle-shared/export/xlsx';
import { importXlsx } from './reader';
import { validateXlsxPackage } from './validate-package';
import { filterLinkWarnings, filtersAndLinks, filterXml, linksOf, MAX_LINKS } from './write-filter-links';
import { Relationships } from './write/package';
import { emptySheetReport, writeSheet, type WorksheetChild } from './write/sheet';
import { SharedStrings } from './write/strings';
import { StyleTable } from './write/styles';
import { exportXlsx as exportRaw } from './writer';

// What the writer puts in a sheet part for the filter, the sort and the links (S10): exact snippets, the checks of the package validator,
// what is left out and counted.

const range = (startRow: number, startCol: number, endRow: number, endCol: number) => ({ startRow, startCol, endRow, endCol });
const A1D5 = range(0, 0, 4, 3);
const filter = (columns: unknown[], r: unknown = A1D5): SpreadsheetAutoFilter => ({ range: r, columns }) as SpreadsheetAutoFilter;
const values = (...v: string[]): SpreadsheetFilterCriteria => ({ kind: 'values', values: v });
const sheetOf = (extra: Partial<SpreadsheetSheet> = {}, cells: Array<[string, SpreadsheetCell]> = [['0:0', { value: 'h' }]]): SpreadsheetSheet => ({ name: 'S', cells: new Map(cells), ...extra });

interface Written {
  xml: string;
  rels: string;
  warnings: string[];
  zip: JSZip;
  bytes: Uint8Array;
}

/** Writes one sheet (or several), checks the package, and gives the first sheet's part. */
async function write(sheet: SpreadsheetSheet | SpreadsheetSheet[]): Promise<Written> {
  const warnings: string[] = [];
  const bytes = await exportRaw({ sheets: Array.isArray(sheet) ? sheet : [sheet], onWarning: (m) => warnings.push(m) });
  expect(await validateXlsxPackage(bytes)).toEqual([]);
  const zip = await JSZip.loadAsync(bytes);
  const rels = zip.file('xl/worksheets/_rels/sheet1.xml.rels');
  return { xml: await (zip.file('xl/worksheets/sheet1.xml') as JSZip.JSZipObject).async('string'), rels: rels === null ? '' : await rels.async('string'), warnings, zip, bytes };
}
const filterOf = (xml: string): string => /<autoFilter[\s\S]*?<\/autoFilter>/.exec(xml)?.[0] ?? '';
const column = (c: unknown, extra: Record<string, unknown> = {}) => ({ column: 0, criteria: c, ...extra });
const filtered = async (columns: unknown[], r: unknown = A1D5) => write(sheetOf({ autoFilter: filter(columns, r) }));
const COLUMNS_WARNING = (n: number) => `${n} filter column(s) or sort condition(s) were not written (a sort across columns, or a setting the file format cannot hold).`;
const LINKS_WARNING = (n: number) => `${n} hyperlink(s) were not written: an address other than http, https, mailto or tel, a location that is not valid, or more than ${MAX_LINKS} on a sheet.`;

describe('exportXlsx: autoFilter criteria', () => {
  it('writes values and blank', async () => {
    const w = await filtered([column(values('a', 'b'), { column: 1 }), column({ kind: 'values', values: [], blank: true }, { column: 3 })]);
    expect(filterOf(w.xml)).toBe('<autoFilter ref="A1:D5"><filterColumn colId="1"><filters><filter val="a"/><filter val="b"/></filters></filterColumn><filterColumn colId="3"><filters blank="1"></filters></filterColumn></autoFilter>');
    expect(w.warnings).toEqual([]);
  });

  it('writes date groups for every grouping', async () => {
    const dateGroups = [
      { year: 2024, grouping: 'year' },
      { year: 2024, month: 2, grouping: 'month' },
      { year: 2024, month: 2, day: 29, grouping: 'day' },
      { year: 2024, month: 2, day: 29, hour: 23, grouping: 'hour' },
      { year: 2024, month: 2, day: 29, hour: 23, minute: 59, grouping: 'minute' },
      { year: 2024, month: 2, day: 29, hour: 23, minute: 59, second: 1, grouping: 'second' },
    ];
    const w = await filtered([column({ kind: 'values', values: ['x'], dateGroups })]);
    expect(filterOf(w.xml)).toBe(
      '<autoFilter ref="A1:D5"><filterColumn colId="0"><filters><filter val="x"/>' +
        '<dateGroupItem year="2024" dateTimeGrouping="year"/>' +
        '<dateGroupItem year="2024" month="2" dateTimeGrouping="month"/>' +
        '<dateGroupItem year="2024" month="2" day="29" dateTimeGrouping="day"/>' +
        '<dateGroupItem year="2024" month="2" day="29" hour="23" dateTimeGrouping="hour"/>' +
        '<dateGroupItem year="2024" month="2" day="29" hour="23" minute="59" dateTimeGrouping="minute"/>' +
        '<dateGroupItem year="2024" month="2" day="29" hour="23" minute="59" second="1" dateTimeGrouping="second"/>' +
        '</filters></filterColumn></autoFilter>'
    );
  });

  it.each([
    ['unknown grouping', { year: 2024, grouping: 'week' }],
    ['year 0', { year: 0, grouping: 'year' }],
    ['year 10000', { year: 10000, grouping: 'year' }],
    ['year 1.5', { year: 1.5, grouping: 'year' }],
    ['month missing', { year: 2024, grouping: 'month' }],
    ['month 13', { year: 2024, month: 13, grouping: 'month' }],
    ['day 0', { year: 2024, month: 1, day: 0, grouping: 'day' }],
    ['hour 24', { year: 2024, month: 1, day: 1, hour: 24, grouping: 'hour' }],
    ['minute 60', { year: 2024, month: 1, day: 1, hour: 1, minute: 60, grouping: 'minute' }],
    ['second NaN', { year: 2024, month: 1, day: 1, hour: 1, minute: 1, second: NaN, grouping: 'second' }],
    ['null', null],
    ['a string', 'x'],
    ['__proto__ grouping', { year: 2024, grouping: '__proto__' }],
  ])('drops the column for a date group with %s and counts it', async (_why, group) => {
    const w = await filtered([column({ kind: 'values', values: [], dateGroups: [group] })]);
    expect(filterOf(w.xml)).toBe('<autoFilter ref="A1:D5"></autoFilter>');
    expect(w.warnings).toEqual([COLUMNS_WARNING(1)]);
  });

  it('writes custom filters: the default operator is not written, and is with and', async () => {
    const w = await filtered([
      column({ kind: 'custom', items: [{ operator: 'equal', value: 'x*' }] }),
      column({ kind: 'custom', and: true, items: [{ operator: 'greaterThanOrEqual', value: '1' }, { operator: 'lessThanOrEqual', value: '9' }] }, { column: 1 }),
      column({ kind: 'custom', items: [{ operator: 'notEqual', value: 'a' }, { operator: 'lessThan', value: 'b' }] }, { column: 2 }),
      column({ kind: 'custom', items: [{ operator: 'greaterThan', value: '' }] }, { column: 3 }),
    ]);
    expect(filterOf(w.xml)).toBe(
      '<autoFilter ref="A1:D5">' +
        '<filterColumn colId="0"><customFilters><customFilter val="x*"/></customFilters></filterColumn>' +
        '<filterColumn colId="1"><customFilters and="1"><customFilter operator="greaterThanOrEqual" val="1"/><customFilter operator="lessThanOrEqual" val="9"/></customFilters></filterColumn>' +
        '<filterColumn colId="2"><customFilters><customFilter operator="notEqual" val="a"/><customFilter operator="lessThan" val="b"/></customFilters></filterColumn>' +
        '<filterColumn colId="3"><customFilters><customFilter operator="greaterThan" val=""/></customFilters></filterColumn>' +
        '</autoFilter>'
    );
  });

  it.each([
    ['no items', { kind: 'custom', items: [] }],
    ['three items', { kind: 'custom', items: [1, 2, 3].map((i) => ({ operator: 'equal', value: String(i) })) }],
    ['items not a list', { kind: 'custom', items: 'x' }],
    ['an operator not in the list', { kind: 'custom', items: [{ operator: 'between', value: '1' }] }],
    ['__proto__ as operator', { kind: 'custom', items: [{ operator: '__proto__', value: '1' }] }],
    ['constructor as operator', { kind: 'custom', items: [{ operator: 'constructor', value: '1' }] }],
    ['a number as value', { kind: 'custom', items: [{ operator: 'equal', value: 5 }] }],
    ['a null item', { kind: 'custom', items: [null] }],
  ])('drops the column for custom filters with %s', async (_why, criteria) => {
    const w = await filtered([column(criteria)]);
    expect(filterOf(w.xml)).toBe('<autoFilter ref="A1:D5"></autoFilter>');
    expect(w.warnings).toEqual([COLUMNS_WARNING(1)]);
  });

  it('writes top10 with its flags, and drops it for a value that is not positive and finite', async () => {
    const w = await filtered([column({ kind: 'top10', top: true, percent: false, value: 10 }), column({ kind: 'top10', top: false, percent: true, value: 2.5 }, { column: 1 })]);
    expect(filterOf(w.xml)).toBe('<autoFilter ref="A1:D5"><filterColumn colId="0"><top10 val="10"/></filterColumn><filterColumn colId="1"><top10 top="0" percent="1" val="2.5"/></filterColumn></autoFilter>');
    for (const value of [0, -1, NaN, Infinity, '3', undefined]) {
      const bad = await filtered([column({ kind: 'top10', top: true, percent: false, value })]);
      expect(filterOf(bad.xml)).toBe('<autoFilter ref="A1:D5"></autoFilter>');
      expect(bad.warnings).toEqual([COLUMNS_WARNING(1)]);
    }
  });

  it('writes every dynamic type with its numbers, and drops an unknown type and numbers that are not finite', async () => {
    const types = ['null', 'aboveAverage', 'belowAverage', 'tomorrow', 'today', 'yesterday', 'nextWeek', 'thisWeek', 'lastWeek', 'nextMonth', 'thisMonth', 'lastMonth', 'nextQuarter', 'thisQuarter', 'lastQuarter', 'nextYear', 'thisYear', 'lastYear', 'yearToDate', 'Q1', 'Q4', 'M1', 'M9', 'M10', 'M12'];
    for (const type of types) expect(filterOf((await filtered([column({ kind: 'dynamic', type })])).xml)).toBe(`<autoFilter ref="A1:D5"><filterColumn colId="0"><dynamicFilter type="${type}"/></filterColumn></autoFilter>`);
    const w = await filtered([column({ kind: 'dynamic', type: 'aboveAverage', value: 3.5, maxValue: 9 })]);
    expect(filterOf(w.xml)).toContain('<dynamicFilter type="aboveAverage" val="3.5" maxVal="9"/>');
    for (const bad of [{ type: 'M13' }, { type: 'Q5' }, { type: 'q1' }, { type: '__proto__' }, { type: 'toString' }, { type: 5 }, { type: 'today', value: NaN }, { type: 'today', maxValue: Infinity }, { type: 'today', value: '1' }]) {
      const out = await filtered([column({ kind: 'dynamic', ...bad })]);
      expect(filterOf(out.xml)).toBe('<autoFilter ref="A1:D5"></autoFilter>');
      expect(out.warnings).toEqual([COLUMNS_WARNING(1)]);
    }
  });

  it('writes icon filters, and drops an unknown set or an id the set does not have (0 to the number in its name less one)', async () => {
    const w = await filtered([column({ kind: 'icon', iconSet: '3Arrows', iconId: 0 }), column({ kind: 'icon', iconSet: '5Quarters', iconId: 4 }, { column: 1 })]);
    expect(filterOf(w.xml)).toBe('<autoFilter ref="A1:D5"><filterColumn colId="0"><iconFilter iconSet="3Arrows" iconId="0"/></filterColumn><filterColumn colId="1"><iconFilter iconSet="5Quarters" iconId="4"/></filterColumn></autoFilter>');
    for (const bad of [{ iconSet: '9Hats', iconId: 0 }, { iconSet: 'NoIcons', iconId: 1 }, { iconSet: 'NoIcons', iconId: -1 }, { iconSet: 'noicons', iconId: 0 }, { iconSet: '3Stars', iconId: 3 }, { iconSet: '3Stars', iconId: 5 }, { iconSet: '3Arrows', iconId: 3 }, { iconSet: '4Rating', iconId: 4 }, { iconSet: '5Boxes', iconId: 5 }, { iconSet: '3Triangles', iconId: 4294967295 }, { iconSet: '5Boxes', iconId: -1 }, { iconSet: '3Triangles', iconId: 1.5 }, { iconSet: '3Arrows', iconId: 5 }, { iconSet: '3Arrows', iconId: -1 }, { iconSet: '3Arrows', iconId: 1.5 }, { iconSet: '__proto__', iconId: 0 }, { iconSet: 3, iconId: 0 }]) {
      const out = await filtered([column({ kind: 'icon', ...bad })]);
      expect(filterOf(out.xml)).toBe('<autoFilter ref="A1:D5"></autoFilter>');
      expect(out.warnings).toEqual([COLUMNS_WARNING(1)]);
    }
  });

  // [MS-XLSX] 2.2.4: a filter by an Excel 2010 icon set is an mc:AlternateContent in the filterColumn (Choice Requires x14 with the x14 iconFilter, Fallback customFilters),
  // and never a value outside ST_IconSetType in the base iconFilter
  const AC = (set: string, id: number) =>
    `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><mc:Choice Requires="x14"><x14:iconFilter iconSet="${set}" iconId="${id}"/></mc:Choice>${set === 'NoIcons' ? '' : '<mc:Fallback><customFilters><customFilter operator="notEqual" val=""/></customFilters></mc:Fallback>'}</mc:AlternateContent>`;
  it('writes a filter by 3Stars, 3Triangles or 5Boxes in the x14 form of MS-XLSX, with no warning, and the base iconFilter stays within the 17 sets', async () => {
    const w = await filtered([column({ kind: 'icon', iconSet: '3Stars', iconId: 2 }), column({ kind: 'icon', iconSet: '3Triangles', iconId: 0 }, { column: 1 }), column({ kind: 'icon', iconSet: '5Boxes', iconId: 4, }, { column: 2, hiddenButton: true }), column({ kind: 'icon', iconSet: '3Arrows', iconId: 1 }, { column: 3 })]);
    expect(filterOf(w.xml)).toBe(
      `<autoFilter ref="A1:D5"><filterColumn colId="0">${AC('3Stars', 2)}</filterColumn><filterColumn colId="1">${AC('3Triangles', 0)}</filterColumn><filterColumn colId="2" hiddenButton="1">${AC('5Boxes', 4)}</filterColumn><filterColumn colId="3"><iconFilter iconSet="3Arrows" iconId="1"/></filterColumn></autoFilter>`
    );
    expect(w.warnings).toEqual([]);
    // no base iconFilter anywhere holds one of the three
    expect(/<iconFilter[^>]*iconSet="(?:3Stars|3Triangles|5Boxes)"/.test(w.xml)).toBe(false);
  });

  it('writes the ids an n-icon set has, 0 to n-1, and no others', async () => {
    const ids = { '3Arrows': 3, '3Flags': 3, '4Arrows': 4, '4TrafficLights': 4, '5Quarters': 5, '3Stars': 3, '3Triangles': 3, '5Boxes': 5 };
    for (const [iconSet, n] of Object.entries(ids)) {
      for (let iconId = 0; iconId < n; iconId++) expect((await filtered([column({ kind: 'icon', iconSet, iconId })])).warnings).toEqual([]);
      expect((await filtered([column({ kind: 'icon', iconSet, iconId: n })])).warnings).toEqual([COLUMNS_WARNING(1)]);
    }
  });

  // [MS-XLSX] ST_IconSetType (x14) lists NoIcons, "No icon set" (CT_IconFilter: "If iconSet is 'NoIcons', this value MUST be 0 and this record does not specify a filter and MUST be ignored"), so 0 is the one id written
  it('writes a filter by NoIcons in the x14 form with iconId 0, never in the base iconFilter, and reads it back', async () => {
    const columns = [column({ kind: 'icon', iconSet: 'NoIcons', iconId: 0 }, { column: 1 }), column({ kind: 'icon', iconSet: '3Arrows', iconId: 1 }, { column: 2 })];
    const w = await filtered(columns);
    expect(filterOf(w.xml)).toBe(`<autoFilter ref="A1:D5"><filterColumn colId="1">${AC('NoIcons', 0)}</filterColumn><filterColumn colId="2"><iconFilter iconSet="3Arrows" iconId="1"/></filterColumn></autoFilter>`);
    expect(w.warnings).toEqual([]);
    expect(/<iconFilter[^>]*iconSet="NoIcons"/.test(w.xml)).toBe(false);
    // no Fallback for NoIcons (a reader that does not know x14 applies no invented filter); the base 3Arrows column has no AlternateContent
    expect(filterOf(w.xml).match(/<mc:Fallback>/g)).toBeNull();
    expect(filterOf(w.xml)).toContain('<mc:Choice Requires="x14"><x14:iconFilter iconSet="NoIcons" iconId="0"/></mc:Choice></mc:AlternateContent>');
    const back = await importXlsx(w.bytes);
    expect(back.sheets[0].autoFilter).toEqual({ range: A1D5, columns });
  });

  it('an id the set lacks, read from a file (any unsigned int is read), is not written back: the column is counted as left out', async () => {
    const w = await filtered([column({ kind: 'icon', iconSet: '3Stars', iconId: 7 })]);
    expect(filterOf(w.xml)).toBe('<autoFilter ref="A1:D5"></autoFilter>');
    expect(w.warnings).toEqual([COLUMNS_WARNING(1)]);
  });

  it('reads the x14 form back as the same model (round trip), beside a base icon filter', async () => {
    const columns = [column({ kind: 'icon', iconSet: '3Stars', iconId: 2 }), column({ kind: 'icon', iconSet: '5Boxes', iconId: 4 }, { column: 1, hiddenButton: true }), column({ kind: 'icon', iconSet: '3Triangles', iconId: 0 }, { column: 2 }), column({ kind: 'icon', iconSet: '5Quarters', iconId: 3 }, { column: 3 })];
    const w = await filtered(columns);
    const back = await importXlsx(w.bytes);
    expect(back.sheets[0].autoFilter).toEqual({ range: A1D5, columns });
    expect(back.sheets[0].autoFilter?.incomplete).toBeUndefined();
  });

  const dxfsOf = async (w: Written): Promise<string> => /<dxfs[\s\S]*?<\/dxfs>/.exec(await (w.zip.file('xl/styles.xml') as JSZip.JSZipObject).async('string'))?.[0] ?? '';

  it('writes a colour filter on the fill of a cell as a colorFilter with the dxfId of a differential format of that fill, and reads the colour back', async () => {
    const w = await filtered([column({ kind: 'color', cellColor: true, color: '#ff0000' }), column(values('a'), { column: 2 })]);
    expect(filterOf(w.xml)).toBe('<autoFilter ref="A1:D5"><filterColumn colId="0"><colorFilter dxfId="0"/></filterColumn><filterColumn colId="2"><filters><filter val="a"/></filters></filterColumn></autoFilter>');
    expect(await dxfsOf(w)).toBe('<dxfs count="1"><dxf><fill><patternFill patternType="solid"><fgColor rgb="FFFF0000"/><bgColor rgb="FFFF0000"/></patternFill></fill></dxf></dxfs>');
    expect(w.warnings).toEqual([]);
    expect((await importXlsx(w.bytes)).sheets[0].autoFilter?.columns[0]).toEqual({ column: 0, criteria: { kind: 'color', cellColor: true, color: '#ff0000' } });
  });

  it('writes a colour filter on the font colour with cellColor="0" and a differential format of the font, shared by equal colours', async () => {
    const w = await filtered([column({ kind: 'color', cellColor: false, color: '#00AA11' }), column({ kind: 'color', cellColor: false, color: '#00AA11' }, { column: 1 }), column({ kind: 'color', cellColor: true, color: '#00AA11' }, { column: 2 })]);
    expect(filterOf(w.xml)).toBe(
      '<autoFilter ref="A1:D5"><filterColumn colId="0"><colorFilter dxfId="0" cellColor="0"/></filterColumn><filterColumn colId="1"><colorFilter dxfId="0" cellColor="0"/></filterColumn><filterColumn colId="2"><colorFilter dxfId="1"/></filterColumn></autoFilter>'
    );
    expect(await dxfsOf(w)).toMatch(/^<dxfs count="2"><dxf><font><color rgb="FF00AA11"\/><\/font><\/dxf><dxf><fill>/);
    const back = (await importXlsx(w.bytes)).sheets[0].autoFilter?.columns.map((c) => c.criteria);
    expect(back).toEqual([
      { kind: 'color', cellColor: false, color: '#00aa11' },
      { kind: 'color', cellColor: false, color: '#00aa11' },
      { kind: 'color', cellColor: true, color: '#00aa11' },
    ]);
  });

  it('writes a colour filter whose file named no colour without a dxfId (the attribute is optional: no style is made up), and writes no differential format', async () => {
    const w = await filtered([column({ kind: 'color', cellColor: true }), column({ kind: 'color', cellColor: false }, { column: 1 })]);
    expect(filterOf(w.xml)).toBe('<autoFilter ref="A1:D5"><filterColumn colId="0"><colorFilter/></filterColumn><filterColumn colId="1"><colorFilter cellColor="0"/></filterColumn></autoFilter>');
    expect(await dxfsOf(w)).toBe('<dxfs count="0"></dxfs>');
    expect(w.warnings).toEqual([]);
    expect((await importXlsx(w.bytes)).sheets[0].autoFilter?.columns.map((c) => c.criteria)).toEqual([{ kind: 'color', cellColor: true }, { kind: 'color', cellColor: false }]);
  });

  it.each([['not a colour', 'red'], ['a number', 12], ['a short hex', '#fff'], ['a hex too long', '#ff0000ff'], ['a hex after text', 'x#ff0000'], ['a colour with a bracket', '#ff00zz'], ['null', null]])('does not write a colour filter whose colour is %s, counts it, and still writes the other columns', async (_why, color) => {
    const w = await filtered([column({ kind: 'color', cellColor: true, color }), column(values('a'), { column: 2 })]);
    expect(filterOf(w.xml)).toBe('<autoFilter ref="A1:D5"><filterColumn colId="2"><filters><filter val="a"/></filters></filterColumn></autoFilter>');
    expect(w.warnings).toEqual([COLUMNS_WARNING(1)]);
  });

  it('does not write a colour filter when the workbook holds the most differential formats there are (64,000), and counts it', () => {
    const styles = new StyleTable();
    for (let i = 0; i < 64_000; i++) styles.addDxf({ style: { backgroundColor: `#${i.toString(16).padStart(6, '0')}` } });
    const report = { links: 0, filters: 0 };
    const out = filterXml(sheetOf({ autoFilter: filter([column({ kind: 'color', cellColor: true, color: '#ffffff' }), column({ kind: 'color', cellColor: true, color: '#000001' }, { column: 1 })]) }), report, styles);
    // (a colour the table has already is shared and written; a new one has no place)
    expect(out.autoFilter).toBe('<autoFilter ref="A1:D5"><filterColumn colId="1"><colorFilter dxfId="1"/></filterColumn></autoFilter>');
    expect(report.filters).toBe(1);
  });

  it('writes hiddenButton', async () => {
    const w = await filtered([column(values('a'), { hiddenButton: true }), column(values('b'), { column: 1, hiddenButton: false })]);
    expect(filterOf(w.xml)).toBe('<autoFilter ref="A1:D5"><filterColumn colId="0" hiddenButton="1"><filters><filter val="a"/></filters></filterColumn><filterColumn colId="1"><filters><filter val="b"/></filters></filterColumn></autoFilter>');
  });

  it('writes a filter with no columns as the buttons only', async () => {
    expect(filterOf((await filtered([])).xml)).toBe('<autoFilter ref="A1:D5"></autoFilter>');
  });

  it('an unknown criteria kind, a missing criteria and a null column are dropped and counted', async () => {
    const w = await filtered([column({ kind: 'mystery' }), column(undefined, { column: 1 }), null, column(null, { column: 2 }), column(values('ok'), { column: 3 })]);
    expect(filterOf(w.xml)).toBe('<autoFilter ref="A1:D5"><filterColumn colId="3"><filters><filter val="ok"/></filters></filterColumn></autoFilter>');
    expect(w.warnings).toEqual([COLUMNS_WARNING(4)]);
  });
});

describe('exportXlsx: autoFilter text, columns and ranges', () => {
  it('escapes &, <, >, quotes, tab, newline and carriage return in values and comparisons', async () => {
    const w = await filtered([column(values('a & b < c > "d"', 'x\ty\nz\rw')), column({ kind: 'custom', items: [{ operator: 'equal', value: '<&"' }] }, { column: 1 })]);
    const xml = filterOf(w.xml);
    expect(xml).toContain('<filter val="a &amp; b &lt; c &gt; &quot;d&quot;"/>');
    expect(xml).toContain('<filter val="x&#9;y&#10;z&#13;w"/>');
    expect(xml).toContain('<customFilter val="&lt;&amp;&quot;"/>');
    // and what the reader makes of it is what was written
    const back = (await importXlsx(w.bytes)).sheets[0].autoFilter?.columns[0].criteria;
    expect(back).toEqual({ kind: 'values', values: ['a & b < c > "d"', 'x\ty\nz\rw'] });
  });

  it('writes values of 255 characters, drops the column for 256, and for a character XML cannot hold', async () => {
    const ok = await filtered([column(values('a'.repeat(255)))]);
    expect(filterOf(ok.xml)).toContain(`val="${'a'.repeat(255)}"`);
    for (const bad of ['a'.repeat(256), 'a\u0001b', 'a\u0000b', 'a\ud800b', 'a\ufffeb']) {
      const w = await filtered([column(values('fine', bad)), column(values('other'), { column: 1 })]);
      expect(filterOf(w.xml)).toBe('<autoFilter ref="A1:D5"><filterColumn colId="1"><filters><filter val="other"/></filters></filterColumn></autoFilter>');
      expect(w.warnings).toEqual([COLUMNS_WARNING(1)]);
    }
    const custom = await filtered([column({ kind: 'custom', items: [{ operator: 'equal', value: 'z'.repeat(256) }] })]);
    expect(filterOf(custom.xml)).toBe('<autoFilter ref="A1:D5"></autoFilter>');
    expect(custom.warnings).toEqual([COLUMNS_WARNING(1)]);
  });

  it('a values list that is not a list is dropped', async () => {
    expect(filterOf((await filtered([column({ kind: 'values', values: 'abc' })])).xml)).toBe('<autoFilter ref="A1:D5"></autoFilter>');
    expect(filterOf((await filtered([column({ kind: 'values', values: [1] })])).xml)).toBe('<autoFilter ref="A1:D5"></autoFilter>');
  });

  it('colId is the column minus the first column of the range', async () => {
    const w = await filtered([column(values('a'), { column: 2 }), column(values('b'), { column: 4 })], range(1, 2, 9, 5));
    expect(filterOf(w.xml)).toBe('<autoFilter ref="C2:F10"><filterColumn colId="0"><filters><filter val="a"/></filters></filterColumn><filterColumn colId="2"><filters><filter val="b"/></filters></filterColumn></autoFilter>');
  });

  it('drops columns outside the range (before it, after it, not whole numbers) and counts them', async () => {
    const w = await filtered([column(values('a'), { column: 1 }), column(values('b'), { column: 6 }), column(values('c'), { column: 3 }), column(values('d'), { column: -1 }), column(values('e'), { column: 3.5 }), column(values('f'), { column: '3' })], range(0, 2, 4, 5));
    expect(filterOf(w.xml)).toBe('<autoFilter ref="C1:F5"><filterColumn colId="1"><filters><filter val="c"/></filters></filterColumn></autoFilter>');
    expect(w.warnings).toEqual([COLUMNS_WARNING(5)]);
  });

  it('writes the first of two columns with one number and counts the second; the columns are in column order', async () => {
    const w = await filtered([column(values('last'), { column: 3 }), column(values('first'), { column: 1 }), column(values('again'), { column: 1 })]);
    expect(filterOf(w.xml)).toBe('<autoFilter ref="A1:D5"><filterColumn colId="1"><filters><filter val="first"/></filters></filterColumn><filterColumn colId="3"><filters><filter val="last"/></filters></filterColumn></autoFilter>');
    expect(w.warnings).toEqual([COLUMNS_WARNING(1)]);
  });

  it.each([
    ['a negative row', range(-1, 0, 4, 3)],
    ['start after end (rows)', range(5, 0, 4, 3)],
    ['start after end (columns)', range(0, 4, 4, 3)],
    ['past the last row', range(0, 0, 1_048_576, 3)],
    ['past the last column', range(0, 0, 4, 16_384)],
    ['NaN', range(0, 0, NaN, 3)],
    ['Infinity', range(0, 0, Infinity, 3)],
    ['a fraction', range(0, 0, 4.5, 3)],
    ['strings', { startRow: '0', startCol: '0', endRow: '4', endCol: '3' }],
    ['an empty object', {}],
    ['null', null],
    ['a number', 5],
    ['an array', [0, 0, 4, 3]],
  ])('drops a filter whose range is %s, counts it, and writes the rest', async (_why, bad) => {
    const w = await write(sheetOf({ autoFilter: filter([column(values('a'))], bad) }));
    expect(w.xml).not.toContain('<autoFilter');
    expect(w.warnings).toEqual([COLUMNS_WARNING(1)]);
  });

  it('writes a filter at the last cell of the sheet', async () => {
    const w = await filtered([column(values('a'), { column: 16_383 })], range(1_048_574, 16_383, 1_048_575, 16_383));
    expect(filterOf(w.xml)).toContain('<autoFilter ref="XFD1048575:XFD1048576"><filterColumn colId="0">');
  });

  it('drops a filter whose columns are not a list, and one that is not an object (a hostile value from a peer)', async () => {
    for (const bad of [{ range: A1D5, columns: 'x' }, { range: A1D5 }, null, [], 5, 'text']) {
      const w = await write(sheetOf({ autoFilter: bad as unknown as SpreadsheetAutoFilter }));
      expect(w.xml).not.toContain('<autoFilter');
      expect(w.warnings).toEqual([COLUMNS_WARNING(1)]);
    }
  });

  it('keys named __proto__, constructor and toString are not read as a filter or a column', async () => {
    const hostile = JSON.parse('{"__proto__":{"range":{"startRow":0,"startCol":0,"endRow":1,"endCol":1},"columns":[]},"constructor":{"x":1},"toString":"x"}');
    const w = await write(sheetOf({ autoFilter: hostile as SpreadsheetAutoFilter }));
    expect(w.xml).not.toContain('<autoFilter');
    expect(w.warnings).toEqual([COLUMNS_WARNING(1)]);
    const column2 = JSON.parse('{"column":0,"criteria":{"kind":"values","values":["__proto__"]},"__proto__":{"column":3}}');
    expect(filterOf((await filtered([column2])).xml)).toContain('<filter val="__proto__"/>');
    expect(Object.keys(Object.prototype)).toEqual([]);
  });

  it('a sheet with no filter has no autoFilter element, and writes nothing to count', async () => {
    const w = await write(sheetOf());
    expect(w.xml).not.toContain('autoFilter');
    expect(w.xml).not.toContain('sortState');
    expect(w.warnings).toEqual([]);
  });

  it('the reader reads back what is written for every kind that can be written', async () => {
    const columns = [
      column(values('a', 'b'), { column: 0 }),
      column({ kind: 'custom', and: true, items: [{ operator: 'greaterThanOrEqual', value: '1' }, { operator: 'lessThanOrEqual', value: '5' }] }, { column: 1 }),
      column({ kind: 'top10', top: false, percent: true, value: 10 }, { column: 2 }),
      column({ kind: 'dynamic', type: 'Q2' }, { column: 3, hiddenButton: true }),
    ];
    const w = await filtered(columns);
    expect((await importXlsx(w.bytes)).sheets[0].autoFilter).toEqual({ range: A1D5, columns: JSON.parse(JSON.stringify(columns)) });
  });
});

describe('exportXlsx: sortState', () => {
  const sort = (conditions: unknown[], r: unknown = A1D5, extra: Record<string, unknown> = {}): SpreadsheetSortState => ({ range: r, conditions, ...extra }) as SpreadsheetSortState;
  const sortOf = (xml: string): string => /<sortState[\s\S]*?<\/sortState>/.exec(xml)?.[0] ?? '';

  it('puts the sort inside the autoFilter when the ranges are the same', async () => {
    const w = await write(sheetOf({ autoFilter: filter([column(values('a'))]), sortState: sort([{ column: 1, descending: true }, { column: 2 }], A1D5, { caseSensitive: true }) }));
    expect(filterOf(w.xml)).toBe(
      '<autoFilter ref="A1:D5"><filterColumn colId="0"><filters><filter val="a"/></filters></filterColumn><sortState caseSensitive="1" ref="A1:D5"><sortCondition descending="1" ref="B1:B5"/><sortCondition ref="C1:C5"/></sortState></autoFilter>'
    );
    expect(w.xml.match(/<sortState/g)).toHaveLength(1);
    const back = (await importXlsx(w.bytes)).sheets[0].sortState;
    expect(back).toEqual({ range: A1D5, caseSensitive: true, conditions: [{ column: 1, descending: true }, { column: 2 }] });
  });

  it('puts a sort of the filter\'s data rows (the header row left out, as Excel writes it) inside the autoFilter, and reads it back', async () => {
    const w = await write(sheetOf({ autoFilter: filter([]), sortState: sort([{ column: 1 }], range(1, 0, 4, 3)) }));
    expect(w.xml).toContain('<autoFilter ref="A1:D5"><sortState ref="A2:D5"><sortCondition ref="B2:B5"/></sortState></autoFilter>');
    expect(w.xml.match(/<sortState/g)).toHaveLength(1);
    expect((await importXlsx(w.bytes)).sheets[0].sortState?.range).toEqual(range(1, 0, 4, 3));
  });

  it('puts the sort after the autoFilter when the ranges differ, and when there is no filter', async () => {
    const other = range(1, 0, 9, 3);
    const w = await write(sheetOf({ autoFilter: filter([]), sortState: sort([{ column: 0 }], other) }));
    expect(w.xml).toContain('<autoFilter ref="A1:D5"></autoFilter><sortState ref="A2:D10"><sortCondition ref="A2:A10"/></sortState>');
    const alone = await write(sheetOf({ sortState: sort([{ column: 3 }], other) }));
    expect(alone.xml).not.toContain('<autoFilter');
    expect(sortOf(alone.xml)).toBe('<sortState ref="A2:D10"><sortCondition ref="D2:D10"/></sortState>');
  });

  it('puts the sort at the sheet when the filter was not written', async () => {
    const w = await write(sheetOf({ autoFilter: filter([], null), sortState: sort([{ column: 0 }]) }));
    expect(w.xml).toContain('<sortState ref="A1:D5"><sortCondition ref="A1:A5"/></sortState>');
    expect(w.xml).not.toContain('<autoFilter');
  });

  it('writes the conditions by cell colour and font colour with the dxfId of a differential format of that colour, and reads them back', async () => {
    const conditions = [{ column: 0, sortBy: 'cellColor', color: '#ff0000' }, { column: 1, sortBy: 'fontColor', color: '#0000ff', descending: true }, { column: 2, sortBy: 'cellColor', color: '#ff0000' }];
    const w = await write(sheetOf({ sortState: sort(conditions) }));
    expect(sortOf(w.xml)).toBe(
      '<sortState ref="A1:D5"><sortCondition ref="A1:A5" sortBy="cellColor" dxfId="0"/><sortCondition descending="1" ref="B1:B5" sortBy="fontColor" dxfId="1"/><sortCondition ref="C1:C5" sortBy="cellColor" dxfId="0"/></sortState>'
    );
    const styles = await (w.zip.file('xl/styles.xml') as JSZip.JSZipObject).async('string');
    expect(styles).toContain('<dxfs count="2"><dxf><fill>');
    expect(w.warnings).toEqual([]);
    expect((await importXlsx(w.bytes)).sheets[0].sortState).toEqual({ range: A1D5, conditions: [{ column: 0, sortBy: 'cellColor', color: '#ff0000' }, { column: 1, descending: true, sortBy: 'fontColor', color: '#0000ff' }, { column: 2, sortBy: 'cellColor', color: '#ff0000' }] });
  });

  it('writes a sort by colour whose file named no colour without a dxfId', async () => {
    const w = await write(sheetOf({ sortState: sort([{ column: 0, sortBy: 'cellColor' }, { column: 1, sortBy: 'fontColor' }]) }));
    expect(sortOf(w.xml)).toBe('<sortState ref="A1:D5"><sortCondition ref="A1:A5" sortBy="cellColor"/><sortCondition ref="B1:B5" sortBy="fontColor"/></sortState>');
    expect((await importXlsx(w.bytes)).sheets[0].sortState?.conditions).toEqual([{ column: 0, sortBy: 'cellColor' }, { column: 1, sortBy: 'fontColor' }]);
  });

  it('writes a sort by an icon with its set and id, and one by a custom list with its text, and reads them back', async () => {
    const conditions = [{ column: 0, sortBy: 'icon', iconSet: '3Arrows', iconId: 2 }, { column: 1, sortBy: 'icon' }, { column: 2, customList: 'Low,"Medium",High & <more>' }, { column: 3, descending: true, customList: 'a,b' }];
    const w = await write(sheetOf({ sortState: sort(conditions) }));
    expect(sortOf(w.xml)).toBe(
      '<sortState ref="A1:D5"><sortCondition ref="A1:A5" sortBy="icon" iconSet="3Arrows" iconId="2"/><sortCondition ref="B1:B5" sortBy="icon"/><sortCondition ref="C1:C5" customList="Low,&quot;Medium&quot;,High &amp; &lt;more&gt;"/><sortCondition descending="1" ref="D1:D5" customList="a,b"/></sortState>'
    );
    expect(w.warnings).toEqual([]);
    expect((await importXlsx(w.bytes)).sheets[0].sortState?.conditions).toEqual([
      { column: 0, sortBy: 'icon', iconSet: '3Arrows', iconId: 2 },
      { column: 1, sortBy: 'icon' },
      { column: 2, customList: 'Low,"Medium",High & <more>' },
      { column: 3, descending: true, customList: 'a,b' },
    ]);
  });

  it.each([
    ['a sortBy that is not a kind', { column: 0, sortBy: 'shape' }],
    ['a colour that is not one', { column: 0, sortBy: 'cellColor', color: 'blue' }],
    ['an icon set the base attribute has no value for (3Stars)', { column: 0, sortBy: 'icon', iconSet: '3Stars', iconId: 1 }],
    ['an icon id past its set', { column: 0, sortBy: 'icon', iconSet: '3Arrows', iconId: 3 }],
    ['an icon id below 0', { column: 0, sortBy: 'icon', iconSet: '3Arrows', iconId: -1 }],
    ['an icon id that is not a whole number', { column: 0, sortBy: 'icon', iconSet: '3Arrows', iconId: 0.5 }],
    ['an icon set that is not one', { column: 0, sortBy: 'icon', iconSet: 7, iconId: 0 }],
    ['an empty custom list', { column: 0, customList: '' }],
    ['a custom list over 255 characters', { column: 0, customList: 'x'.repeat(256) }],
    ['a custom list that is not text', { column: 0, customList: true }],
    ['a custom list with a character XML cannot hold', { column: 0, customList: 'a\u0001b' }],
  ])('does not write a condition with %s, counts it, and writes the others', async (_why, bad) => {
    const w = await write(sheetOf({ sortState: sort([bad, { column: 1, descending: true }]) }));
    expect(sortOf(w.xml)).toBe('<sortState ref="A1:D5"><sortCondition descending="1" ref="B1:B5"/></sortState>');
    expect(w.warnings).toEqual([COLUMNS_WARNING(1)]);
  });

  it('does not write a columnSort, and one with no condition left writes no element', async () => {
    const across = await write(sheetOf({ sortState: sort([{ column: 0 }], A1D5, { columnSort: true }) }));
    expect(across.xml).not.toContain('sortState');
    expect(across.warnings).toEqual([COLUMNS_WARNING(1)]);
    const none = await write(sheetOf({ sortState: sort([{ column: 0, sortBy: 'icon', iconSet: '3Stars', iconId: 0 }]) }));
    expect(none.xml).not.toContain('sortState');
    expect(none.warnings).toEqual([COLUMNS_WARNING(1)]);
    const empty = await write(sheetOf({ sortState: sort([]) }));
    expect(empty.xml).not.toContain('sortState');
    expect(empty.warnings).toEqual([]);
  });

  it('does not write a sort by colour when the workbook holds the most differential formats there are, and counts it', () => {
    const styles = new StyleTable();
    for (let i = 0; i < 64_000; i++) styles.addDxf({ style: { backgroundColor: `#${i.toString(16).padStart(6, '0')}` } });
    const report = { links: 0, filters: 0 };
    const out = filterXml(sheetOf({ sortState: sort([{ column: 0, sortBy: 'cellColor', color: '#ffffff' }]) }), report, styles);
    expect(out.sortState).toBeUndefined();
    expect(report.filters).toBe(1);
  });

  it('drops a condition whose column is outside the sort range, or is not a whole number', async () => {
    const w = await write(sheetOf({ sortState: sort([{ column: 9 }, { column: -1 }, { column: 0.5 }, { column: '1' }, null, { column: 2 }]) }));
    expect(sortOf(w.xml)).toBe('<sortState ref="A1:D5"><sortCondition ref="C1:C5"/></sortState>');
    expect(w.warnings).toEqual([COLUMNS_WARNING(5)]);
  });

  it('writes at most 64 conditions, and counts the others', async () => {
    const conditions = Array.from({ length: 70 }, (_, i) => ({ column: i % 4 }));
    const w = await write(sheetOf({ sortState: sort(conditions) }));
    expect(sortOf(w.xml).match(/<sortCondition/g)).toHaveLength(64);
  });

  it.each([
    ['a bad range', sort([{ column: 0 }], range(0, 0, -1, 3))],
    ['a range that is null', sort([{ column: 0 }], null)],
    ['conditions that are not a list', sort('x' as unknown as unknown[])],
    ['null', null],
    ['a string', 'x'],
    ['an array', []],
  ])('does not write a sortState with %s', async (_why, bad) => {
    const w = await write(sheetOf({ sortState: bad as unknown as SpreadsheetSortState }));
    expect(w.xml).not.toContain('sortState');
  });

  it('keys named __proto__ and constructor in a sort are not a sort', async () => {
    const hostile = JSON.parse('{"__proto__":{"range":{"startRow":0,"startCol":0,"endRow":1,"endCol":1},"conditions":[{"column":0}]}}');
    const w = await write(sheetOf({ sortState: hostile }));
    expect(w.xml).not.toContain('sortState');
  });
});

describe('exportXlsx: hyperlinks', () => {
  const link = (hyperlink: unknown, value: SpreadsheetCell['value'] = 'text'): SpreadsheetCell => ({ value, hyperlink: hyperlink as SpreadsheetCell['hyperlink'] });

  it('writes an external relationship for each distinct address, r:id on the link, and keeps the text of the cell', async () => {
    const w = await write(sheetOf({}, [['0:0', link('https://a.example/')], ['1:0', link('https://a.example/')], ['2:0', link('https://b.example/?x=1&y=2')], ['3:0', link({ url: 'mailto:me@example.com', tooltip: 'Mail "me" <now>' })]]));
    expect(w.xml).toContain(
      '<hyperlinks><hyperlink ref="A1" r:id="rId1"/><hyperlink ref="A2" r:id="rId1"/><hyperlink ref="A3" r:id="rId2"/><hyperlink ref="A4" r:id="rId3" tooltip="Mail &quot;me&quot; &lt;now&gt;"/></hyperlinks>'
    );
    expect(w.rels.match(/<Relationship /g)).toHaveLength(3);
    expect(w.rels).toContain('<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://a.example/" TargetMode="External"/>');
    expect(w.rels).toContain('Target="https://b.example/?x=1&amp;y=2" TargetMode="External"');
    expect(w.warnings).toEqual([]);
    const back = (await importXlsx(w.bytes)).sheets[0];
    expect(back.cells.get('0:0')).toMatchObject({ value: 'text', hyperlink: 'https://a.example/' });
    expect(back.cells.get('2:0')?.hyperlink).toBe('https://b.example/?x=1&y=2');
    expect(back.cells.get('3:0')?.hyperlink).toEqual({ url: 'mailto:me@example.com', tooltip: 'Mail "me" <now>' });
  });

  it('writes an internal location with no relationship, with an escaped tooltip', async () => {
    const w = await write(sheetOf({}, [['0:0', link({ location: "'My Sheet'!A1:B2", tooltip: 'go\tthere\nmore' })], ['0:1', link({ location: 'Name' })]]));
    expect(w.xml).toContain(`<hyperlinks><hyperlink ref="A1" location="'My Sheet'!A1:B2" tooltip="go&#9;there&#10;more"/><hyperlink ref="B1" location="Name"/></hyperlinks>`);
    expect(w.rels).not.toContain('hyperlink');
    expect(w.xml).not.toContain('r:id="rId');
    expect((await importXlsx(w.bytes)).sheets[0].cells.get('0:0')?.hyperlink).toEqual({ location: "'My Sheet'!A1:B2", tooltip: 'go\tthere\nmore' });
  });

  it('a link with a url wins over a location of the same object (the url is the link), and tel and https are written', async () => {
    const w = await write(sheetOf({}, [['0:0', link({ url: 'tel:+49123', location: 'X!A1' })], ['0:1', link('  HTTP://x.example  ')]]));
    expect(w.xml).toContain('<hyperlink ref="A1" r:id="rId1"/><hyperlink ref="B1" r:id="rId2"/>');
    expect(w.rels).toContain('Target="tel:+49123"');
    expect(w.rels).toContain('Target="HTTP://x.example"');
  });

  it('writes a plain space of a mailto or tel address as %20 (the same address as import keeps), re-imports it unchanged, and never writes a space of an http address', async () => {
    const w = await write(sheetOf({}, [['0:0', link('tel:+1 555 1234')], ['0:1', link({ url: 'mailto:a b@example.com?subject=hi there', tooltip: 't' })], ['0:2', link('https://a b')], ['0:3', link('tel:+1\t555')]]));
    expect(w.rels).toContain('Target="tel:+1%20555%201234"');
    expect(w.rels).toContain('Target="mailto:a%20b@example.com?subject=hi%20there"');
    expect(w.rels).not.toMatch(/Target="[^"]* /);
    expect(w.xml).toContain('<hyperlink ref="A1" r:id="rId1"/><hyperlink ref="B1" r:id="rId2" tooltip="t"/>');
    expect(w.xml).not.toContain('ref="C1"');
    expect(w.xml).not.toContain('ref="D1"');
    const back = (await importXlsx(w.bytes)).sheets[0];
    expect(back.cells.get('0:0')?.hyperlink).toBe('tel:+1%20555%201234');
    expect(back.cells.get('0:1')?.hyperlink).toEqual({ url: 'mailto:a%20b@example.com?subject=hi%20there', tooltip: 't' });
    expect(back.cells.get('0:2')?.hyperlink).toBeUndefined();
    // (import -> export -> import is a fixed point)
    const again = await write(back);
    expect((await importXlsx(again.bytes)).sheets[0].cells.get('0:0')?.hyperlink).toBe('tel:+1%20555%201234');
    expect(again.rels).toContain('Target="tel:+1%20555%201234"');
  });

  it('keeps the formula of a cell that has a link', async () => {
    const w = await write(sheetOf({}, [['0:0', { value: 3, formula: '1+2', hyperlink: 'https://a.example/' }]]));
    expect(w.xml).toContain('<c r="A1"><f>1+2</f><v>3</v></c>');
    expect(w.xml).toContain('<hyperlink ref="A1" r:id="rId1"/>');
    expect((await importXlsx(w.bytes)).sheets[0].cells.get('0:0')).toMatchObject({ value: 3, formula: '1+2', hyperlink: 'https://a.example/' });
  });

  it('shows the address as the text of a cell that has a link and no value', async () => {
    const w = await write(sheetOf({}, [['0:0', { value: null, hyperlink: 'https://a.example/' }], ['0:1', { value: null, hyperlink: { location: 'Sheet2!A1' } }]]));
    const back = (await importXlsx(w.bytes)).sheets[0];
    expect(back.cells.get('0:0')).toMatchObject({ value: 'https://a.example/', hyperlink: 'https://a.example/' });
    expect(w.xml).toContain('<hyperlink ref="A1" r:id="rId1"/><hyperlink ref="B1" location="Sheet2!A1"/>');
  });

  it('writes the link of the anchor of a merged range', async () => {
    const w = await write(sheetOf({ mergedRanges: [range(0, 0, 1, 1)] }, [['0:0', link('https://a.example/')]]));
    expect(w.xml).toContain('<mergeCells count="1"><mergeCell ref="A1:B2"/></mergeCells><hyperlinks><hyperlink ref="A1" r:id="rId1"/></hyperlinks>');
    expect((await importXlsx(w.bytes)).sheets[0].cells.get('0:0')?.hyperlink).toBe('https://a.example/');
  });

  it.each([
    ['javascript', 'javascript:alert(1)'],
    ['mixed case javascript', 'JaVaScRiPt:alert(1)'],
    ['file', 'file:///etc/passwd'],
    ['data', 'data:text/html,x'],
    ['relative', '../a.xlsx'],
    ['empty', ''],
    ['blank', '   '],
    ['a scheme only', 'https:'],
    ['a tab in the scheme', 'java\tscript:x'],
    ['a space inside an http address', 'https://a b'],
    ['an ideographic space inside', 'https://a\u3000b'],
    ['over 2083 characters', `https://e.com/${'a'.repeat(2100)}`],
    ['an object with a script url', { url: 'javascript:alert(1)' }],
    ['an object with a relative url', { url: 'a/b' }],
    ['an object with nothing', {}],
    ['an object with a bad location', { location: 'a\u0001b' }],
    ['an object with a location over 255', { location: 'x'.repeat(256) }],
    ['a number', 5],
    ['true', true],
    ['an array', ['https://a.example/']],
    ['__proto__', '__proto__'],
    ['an object keyed __proto__', JSON.parse('{"__proto__":{"url":"https://a.example/"}}')],
    ['an object with a url that is not text', { url: { toString: () => 'https://a.example/' } }],
  ])('does not write %s, counts it, and keeps the cell text', async (_why, bad) => {
    const w = await write(sheetOf({}, [['0:0', link(bad)], ['0:1', link('https://ok.example/')]]));
    expect(w.xml).toContain('<hyperlinks><hyperlink ref="B1" r:id="rId1"/></hyperlinks>');
    expect(w.rels.match(/<Relationship /g)).toHaveLength(1);
    expect(w.warnings).toEqual([LINKS_WARNING(1)]);
    expect((await importXlsx(w.bytes)).sheets[0].cells.get('0:0')?.value).toBe('text');
  });

  it('writes no hyperlinks element and no relationship when none is valid', async () => {
    const w = await write(sheetOf({}, [['0:0', link('javascript:x')]]));
    expect(w.xml).not.toContain('<hyperlinks');
    expect(w.rels).not.toContain('hyperlink');
    expect(w.warnings).toEqual([LINKS_WARNING(1)]);
  });

  it('cuts the links of a sheet at MAX_LINKS (65,530) in row order, and counts the rest', async () => {
    expect(MAX_LINKS).toBe(65_530);
    const cells: Array<[string, SpreadsheetCell]> = [];
    for (let i = 0; i < MAX_LINKS + 7; i++) cells.push([`${i}:0`, { value: i, hyperlink: `https://example.com/${i % 3}` }]);
    const w = await write(sheetOf({}, cells.reverse()));
    expect(w.xml.match(/<hyperlink /g)).toHaveLength(MAX_LINKS);
    expect(w.xml).toContain(`<hyperlink ref="A${MAX_LINKS}" r:id=`);
    expect(w.xml).not.toContain(`<hyperlink ref="A${MAX_LINKS + 1}"`);
    expect(w.rels.match(/<Relationship /g)).toHaveLength(3);
    expect(w.warnings).toEqual([LINKS_WARNING(7)]);
  }, 180_000);

  it('counts a link on a cell at a place the sheet cannot have', () => {
    const report = { links: 0, filters: 0 };
    const cells = new Map<string, SpreadsheetCell>([['1048576:0', { value: null, hyperlink: 'https://a.example/' }], ['0:16384', { value: null, hyperlink: 'https://a.example/' }], ['x:y', { value: null, hyperlink: 'https://a.example/' }], ['1:1', { value: null, hyperlink: 'https://a.example/' }], ['0:0', { value: 1 }]]);
    expect(linksOf(cells, report)).toEqual([{ ref: 'B2', url: 'https://a.example/' }]);
    expect(report.links).toBe(3);
  });

  it('hostile text in an address cannot break out of the attribute', async () => {
    const w = await write(sheetOf({}, [['0:0', link('https://a.example/"><script>alert(1)</script>&x=<')]]));
    expect(w.rels).toContain('Target="https://a.example/&quot;&gt;&lt;script&gt;alert(1)&lt;/script&gt;&amp;x=&lt;"');
    expect(w.rels).not.toContain('<script>');
  });
});

describe('exportXlsx: the order of the elements', () => {
  it('puts autoFilter and sortState after sheetData and before mergeCells, and hyperlinks after mergeCells and before pageMargins', async () => {
    const w = await write(
      sheetOf(
        { mergedRanges: [range(5, 0, 5, 1)], autoFilter: filter([column(values('a'))]), sortState: sortOver(range(1, 0, 9, 3)) },
        [['0:0', { value: 'h', hyperlink: 'https://a.example/' }]]
      )
    );
    const order = ['</sheetData>', '<autoFilter', '<sortState', '<mergeCells', '<hyperlinks', '<pageMargins'].map((m) => w.xml.indexOf(m));
    expect(order.every((n) => n >= 0)).toBe(true);
    expect([...order].sort((a, b) => a - b)).toEqual(order);
  });

  function sortOver(r: ReturnType<typeof range>): SpreadsheetSortState {
    return { range: r, conditions: [{ column: 0 }] };
  }

  it('puts the three children where CT_Worksheet has them among every later sibling, each before the first of its successors', () => {
    const sheet = sheetOf({ autoFilter: filter([column(values('a'))]), sortState: { range: range(1, 0, 9, 3), conditions: [{ column: 0 }] } }, [['0:0', { value: null, hyperlink: 'https://a.example/' }]]);
    const rels = new Relationships();
    const found = filtersAndLinks(sheet, rels, { links: 0, filters: 0 }, new StyleTable());
    // the sheet writer is given every sibling the schema has after sheetData, and puts the three where they belong
    const siblings: Partial<Record<WorksheetChild, string>> = {
      sheetProtection: '<sheetProtection sheet="1"/>', dataConsolidate: '<dataConsolidate/>', customSheetViews: '<customSheetViews/>', phoneticPr: '<phoneticPr/>',
      conditionalFormatting: '<conditionalFormatting sqref="A1"/>', dataValidations: '<dataValidations count="0"/>', printOptions: '<printOptions/>', pageSetup: '<pageSetup/>',
      headerFooter: '<headerFooter/>', rowBreaks: '<rowBreaks/>', colBreaks: '<colBreaks/>', drawing: '<drawing r:id="d"/>', legacyDrawing: '<legacyDrawing r:id="l"/>', tableParts: '<tableParts count="0"/>', extLst: '<extLst/>',
    };
    const written = writeSheet(sheet, { sheetName: 'S', styles: new StyleTable(), strings: new SharedStrings(), report: emptySheetReport(), selected: true, children: { ...siblings, ...found }, usesRelationships: true });
    const xml = new TextDecoder().decode(written.bytes);
    const names = [...xml.matchAll(/<([A-Za-z]+)[\s/>]/g)].map((m) => m[1]);
    // (sortState is inside the autoFilter here: its range is the data rows of the filter's)
    expect(names.filter((n) => n !== 'row' && n !== 'c' && n !== 'v')).toEqual([
      'worksheet', 'dimension', 'sheetViews', 'sheetView', 'sheetFormatPr', 'sheetData', 'sheetProtection', 'autoFilter', 'filterColumn', 'filters', 'filter', 'sortState', 'sortCondition', 'dataConsolidate',
      'customSheetViews', 'phoneticPr', 'conditionalFormatting', 'dataValidations', 'hyperlinks', 'hyperlink', 'printOptions', 'pageMargins', 'pageSetup', 'headerFooter', 'rowBreaks', 'colBreaks', 'drawing',
      'legacyDrawing', 'tableParts', 'extLst',
    ]);
    // the namespace of r is declared once
    expect(xml.match(/xmlns:r=/g)).toHaveLength(1);
    expect(rels.xml()).toContain('Id="rId1"');
  });

  it('names a link by the next relationship id of the sheet, after the relationships it has', () => {
    const rels = new Relationships();
    rels.add('http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments', '../comments1.xml');
    const found = filtersAndLinks(sheetOf({}, [['0:0', { value: null, hyperlink: 'https://a.example/' }]]), rels, { links: 0, filters: 0 }, new StyleTable());
    expect(found).toEqual({ hyperlinks: '<hyperlinks><hyperlink ref="A1" r:id="rId2"/></hyperlinks>' });
    expect(rels.xml()).toMatch(/<Relationship Id="rId1"[^>]*\/><Relationship Id="rId2"[^>]*Target="https:\/\/a.example\/" TargetMode="External"\/>/);
  });

  it('a sheet with nothing to write gives nothing and adds no relationship', () => {
    const rels = new Relationships();
    const report = { links: 0, filters: 0 };
    expect(filtersAndLinks(sheetOf(), rels, report, new StyleTable())).toEqual({});
    expect(rels.list).toEqual([]);
    expect(report).toEqual({ links: 0, filters: 0 });
  });

  it('filterXml puts the sort inside only when the sort range is the filter range', () => {
    const report = { links: 0, filters: 0 };
    const out = filterXml(sheetOf({ autoFilter: filter([]), sortState: { range: A1D5, conditions: [{ column: 0 }] } }), report, new StyleTable());
    expect(out.sortState).toBeUndefined();
    expect(out.autoFilter).toContain('<sortState ref="A1:D5">');
    expect(report).toEqual({ links: 0, filters: 0 });
  });

  it('filterLinkWarnings says nothing for an empty report', () => {
    expect(filterLinkWarnings({ links: 0, filters: 0 })).toEqual([]);
    expect(filterLinkWarnings({ links: 2, filters: 3 })).toEqual([LINKS_WARNING(2), COLUMNS_WARNING(3)]);
  });
});

describe('exportXlsx: notes and links in one sheet', () => {
  const thread = (row: number, col: number): SpreadsheetCommentThread => ({ row, col, kind: 'note', comments: [{ author: 'Ann', text: 'a note' }] });

  it('writes hyperlinks before legacyDrawing, with unique relationship ids, and the package is valid', async () => {
    const w = await write(
      sheetOf(
        { threads: [thread(2, 2)], autoFilter: filter([column(values('a'))]), mergedRanges: [range(5, 0, 5, 1)] },
        [['0:0', { value: 'x', hyperlink: 'https://a.example/' }], ['1:0', { value: 'y', hyperlink: 'https://b.example/' }], ['2:2', { value: 'z' }]]
      )
    );
    const order = ['</sheetData>', '<autoFilter', '<mergeCells', '<hyperlinks>', '<pageMargins', '<legacyDrawing'].map((m) => w.xml.indexOf(m));
    expect(order.every((n) => n >= 0)).toBe(true);
    expect([...order].sort((a, b) => a - b)).toEqual(order);
    const ids = [...w.rels.matchAll(/Id="([^"]+)"/g)].map((m) => m[1]);
    expect(new Set(ids).size).toBe(ids.length);
    expect(ids).toEqual(['rId1', 'rId2', 'rId3', 'rId4']);
    expect(w.xml.match(/xmlns:r=/g)).toHaveLength(1);
    const back = (await importXlsx(w.bytes)).sheets[0];
    expect(back.threads).toHaveLength(1);
    expect(back.cells.get('0:0')?.hyperlink).toBe('https://a.example/');
    expect(back.autoFilter?.columns).toHaveLength(1);
  });

  it('writes a second sheet with links and a first without, each with its own relationships', async () => {
    const w = await write([sheetOf({}, [['0:0', { value: 1 }]]), { ...sheetOf({}, [['0:0', { value: 'l', hyperlink: 'https://a.example/' }]]), name: 'T' }]);
    expect(w.rels).toBe('');
    const second = await (w.zip.file('xl/worksheets/_rels/sheet2.xml.rels') as JSZip.JSZipObject).async('string');
    expect(second).toContain('rId1');
    expect((await importXlsx(w.bytes)).sheets[1].cells.get('0:0')?.hyperlink).toBe('https://a.example/');
  });
});
