import JSZip from 'jszip';
import type { ImportLossItem, ImportLossReport } from '@b32nio/spindle-shared';
import { detectXlsxLoss } from './loss';

// What the loss detector says about filters, sorts and links (S10): scanFilters, columnSupported and scanLinks, through detectXlsxLoss.
// The packages are real zips, one construct at a time (the `build` helper of loss.test.ts, reduced to what is needed here).

const MAIN = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

async function build(sheets: Array<{ name?: string; tail?: string; rels?: string[] }>): Promise<Uint8Array> {
  const zip = new JSZip();
  const wbRels: string[] = [];
  const sheetEls: string[] = [];
  sheets.forEach((s, i) => {
    const n = i + 1;
    wbRels.push(`<Relationship Id="rId${n}" Type="${REL}/worksheet" Target="worksheets/sheet${n}.xml"/>`);
    sheetEls.push(`<sheet name="${s.name ?? `Sheet${n}`}" sheetId="${n}" r:id="rId${n}"/>`);
    zip.file(`xl/worksheets/sheet${n}.xml`, `<worksheet ${MAIN}><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>${s.tail ?? ''}</worksheet>`);
    if (s.rels) zip.file(`xl/worksheets/_rels/sheet${n}.xml.rels`, `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${s.rels.join('')}</Relationships>`);
  });
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>');
  zip.file('xl/_rels/workbook.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${wbRels.join('')}</Relationships>`);
  zip.file('xl/workbook.xml', `<workbook ${MAIN}><sheets>${sheetEls.join('')}</sheets></workbook>`);
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

const full = (bytes: Uint8Array) => detectXlsxLoss(bytes, { detail: 'full' });
const summary = (bytes: Uint8Array) => detectXlsxLoss(bytes, { detail: 'summary' });
const ids = (r: ImportLossReport) => r.items.map((i) => i.id).sort();
const item = (r: ImportLossReport, id: string): ImportLossItem | undefined => r.items.find((i) => i.id === id);
const rel = (id: string, target: string) => `<Relationship Id="${id}" Type="${REL}/hyperlink" Target="${target}" TargetMode="External"/>`;
const af = (...cols: string[]) => `<autoFilter ref="A1:H9">${cols.map((c, i) => `<filterColumn colId="${i}">${c}</filterColumn>`).join('')}</autoFilter>`;
const custom = (items: Array<[operator: string, value: string]>, and = false) =>
  `<customFilters${and ? ' and="1"' : ''}>${items.map(([o, v]) => `<customFilter operator="${o}" val="${v}"/>`).join('')}</customFilters>`;
const sheetWith = (tail: string, name = 'F') => build([{ name, tail }]);

describe('filters the editor can evaluate report nothing', () => {
  it.each([
    ['a list of values', '<filters blank="1"><filter val="a"/><filter val="b"/></filters>'],
    ['an empty list', '<filters/>'],
    ['equal to a text', custom([['equal', 'abc']])],
    ['the default operator', '<customFilters><customFilter val="abc"/></customFilters>'],
    ['contains (a wildcard at both ends)', custom([['equal', '*abc*']])],
    ['begins with', custom([['equal', 'abc*']])],
    ['ends with', custom([['equal', '*abc']])],
    ['an escaped wildcard', custom([['equal', 'a~*b']])],
    ['not equal to a text', custom([['notEqual', 'abc']])],
    ['not containing a text', custom([['notEqual', '*abc*']])],
    ['a number comparison', custom([['greaterThan', '5']])],
    ['less than or equal to a decimal', custom([['lessThanOrEqual', '-1.5e2']])],
    ['between (greater or equal and less or equal, joined by and)', custom([['greaterThanOrEqual', '1'], ['lessThanOrEqual', '9']], true)],
    ['between, written the other way round', custom([['lessThanOrEqual', '9'], ['greaterThanOrEqual', '1']], true)],
    ['a column with no criteria', ''],
    // [MS-XLSX] CT_IconFilter: NoIcons "does not specify a filter and MUST be ignored": the editor keeps the record as inert data and writes it back, so nothing is lost
    ['the x14 NoIcons record (the Choice alone, as the writer writes it)', `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><mc:Choice Requires="x14"><x14:iconFilter iconSet="NoIcons" iconId="0"/></mc:Choice></mc:AlternateContent>`],
    ['the x14 NoIcons record with a Fallback, and an extLst beside it', `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><mc:Choice Requires="x14"><x14:iconFilter iconSet="NoIcons" iconId="0"/></mc:Choice><mc:Fallback>${custom([['notEqual', '']])}</mc:Fallback></mc:AlternateContent><extLst/>`],
    ['an x14 NoIcons record under another prefix that resolves to the x14 namespace (as the reader reads it)', `<m:AlternateContent xmlns:m="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:z="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><m:Choice Requires="z"><z:iconFilter iconSet="NoIcons" iconId="0"/></m:Choice></m:AlternateContent>`],
    ['an x14 NoIcons record whose prefix is declared on the Choice, two prefixes for x14 required', `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><mc:Choice Requires="x14 y" xmlns:y="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:iconFilter iconSet="NoIcons" iconId="0"/></mc:Choice></mc:AlternateContent>`],
  ])('%s', async (_why, criteria) => {
    const bytes = await sheetWith(af(criteria));
    expect(ids(await full(bytes))).toEqual([]);
    expect(ids(await summary(bytes))).toEqual([]);
  });

  it('a filter with no columns, and a sort by value, report nothing', async () => {
    const bytes = await sheetWith('<autoFilter ref="A1:B2"><sortState ref="A1:B9"><sortCondition ref="A1:A9" descending="1"/><sortCondition ref="B1:B9" sortBy="value"/></sortState></autoFilter><sortState ref="A1:B9"><sortCondition ref="A1:A9"/></sortState>');
    expect(ids(await full(bytes))).toEqual([]);
  });
});

describe('filters the editor cannot evaluate: xlsx.autoFilter, approximated', () => {
  it.each([
    ['top 10', '<top10 val="3"/>'],
    ['a dynamic filter', '<dynamicFilter type="aboveAverage"/>'],
    ['a colour filter', '<colorFilter dxfId="0"/>'],
    ['an icon filter', '<iconFilter iconSet="3Arrows" iconId="0"/>'],
    ['an x14 icon filter in an mc:AlternateContent ([MS-XLSX] 2.2.4)', `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><mc:Choice Requires="x14"><x14:iconFilter iconSet="3Stars" iconId="1"/></mc:Choice><mc:Fallback>${custom([['notEqual', '']])}</mc:Fallback></mc:AlternateContent>`],
    ['an x14 NoIcons record that is not the only content of its column', `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><mc:Choice Requires="x14"><x14:iconFilter iconSet="NoIcons" iconId="0"/></mc:Choice></mc:AlternateContent><top10 val="3"/>`],
    ['an x14 NoIcons record that Requires something else', `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><mc:Choice Requires="x15"><x14:iconFilter iconSet="NoIcons" iconId="0"/></mc:Choice></mc:AlternateContent>`],
    ['an x14 NoIcons record next to another x14 element', `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><mc:Choice Requires="x14"><x14:iconFilter iconSet="NoIcons" iconId="0"/><x14:customFilters/></mc:Choice></mc:AlternateContent>`],
    ['an x14 NoIcons record in the base namespace (a base iconFilter)', `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><mc:Choice Requires="x14"><iconFilter iconSet="NoIcons" iconId="0"/></mc:Choice></mc:AlternateContent>`],
    ['an x14 NoIcons record whose Requires prefix does not resolve', `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><mc:Choice Requires="q"><x14:iconFilter iconSet="NoIcons" iconId="0"/></mc:Choice></mc:AlternateContent>`],
    ['an x14 NoIcons record whose Requires prefix stands for the x15 namespace', `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:q="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"><mc:Choice Requires="q"><x14:iconFilter iconSet="NoIcons" iconId="0"/></mc:Choice></mc:AlternateContent>`],
    ['an x14 NoIcons record whose Requires prefix stands for the base namespace', `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:q="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><mc:Choice Requires="q"><x14:iconFilter iconSet="NoIcons" iconId="0"/></mc:Choice></mc:AlternateContent>`],
    ['an x14 NoIcons record that Requires one prefix that resolves and one that does not', `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><mc:Choice Requires="x14 q"><x14:iconFilter iconSet="NoIcons" iconId="0"/></mc:Choice></mc:AlternateContent>`],
    ['an x14 NoIcons record with an empty Requires', `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><mc:Choice Requires=""><x14:iconFilter iconSet="NoIcons" iconId="0"/></mc:Choice></mc:AlternateContent>`],
    ['an x14 NoIcons record whose AlternateContent and Choice are not in the markup-compatibility namespace', `<o:AlternateContent xmlns:o="urn:example:other" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><o:Choice Requires="x14"><x14:iconFilter iconSet="NoIcons" iconId="0"/></o:Choice></o:AlternateContent>`],
    ['an x14 NoIcons record whose Choice is not in the markup-compatibility namespace', `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:o="urn:example:other"><o:Choice Requires="x14"><x14:iconFilter iconSet="NoIcons" iconId="0"/></o:Choice></mc:AlternateContent>`],
    ['an AlternateContent with no Choice', `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"/>`],
    ['an x14 icon filter of another set, alone', `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><mc:Choice Requires="x14"><x14:iconFilter iconSet="3Stars" iconId="0"/></mc:Choice></mc:AlternateContent>`],
    ['an x14 customFilters in an mc:AlternateContent', '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><mc:Choice Requires="x14"><x14:customFilters/></mc:Choice></mc:AlternateContent>'],
    ['date groups', '<filters><dateGroupItem year="2024" dateTimeGrouping="year"/></filters>'],
    ['date groups with values', '<filters><filter val="a"/><dateGroupItem year="2024" month="1" dateTimeGrouping="month"/></filters>'],
    ['a ? wildcard', custom([['equal', 'a?b']])],
    ['a wildcard inside the text', custom([['equal', 'a*b']])],
    ['a lone *', custom([['equal', '*']])],
    ['an or of two comparisons', custom([['equal', 'a'], ['equal', 'b']])],
    ['two comparisons joined by and that are not between', custom([['greaterThan', '1'], ['lessThan', '9']], true)],
    ['between with a text', custom([['greaterThanOrEqual', 'a'], ['lessThanOrEqual', 'z']], true)],
    ['three comparisons', custom([['equal', 'a'], ['equal', 'b'], ['equal', 'c']])],
    ['no comparison', '<customFilters/>'],
    ['not equal to a text with a trailing wildcard', custom([['notEqual', 'abc*']])],
    ['not equal to a text with a leading wildcard', custom([['notEqual', '*abc']])],
    ['an ordered comparison against a text', custom([['lessThan', 'abc']])],
    ['an ordered comparison against nothing', '<customFilters><customFilter operator="greaterThan"/></customFilters>'],
  ])('%s', async (_why, criteria) => {
    const report = await summary(await sheetWith(af(criteria)));
    expect(ids(report)).toEqual(['xlsx.autoFilter']);
    expect(item(report, 'xlsx.autoFilter')).toMatchObject({ count: 1, where: ['F'], state: 'approximated' });
    expect(item(report, 'xlsx.autoFilter')?.effect).toMatch(/^approximated: /);
  });

  it('counts one for each column, among columns that are supported', async () => {
    const bytes = await sheetWith(
      af('<filters><filter val="a"/></filters>', '<top10 val="3"/>', '<dynamicFilter type="today"/>', '<colorFilter/>', '<iconFilter iconSet="3Arrows" iconId="0"/>', custom([['equal', 'a?']]), custom([['equal', 'ok*']]))
    );
    expect(item(await summary(bytes), 'xlsx.autoFilter')).toMatchObject({ count: 5 });
  });

  it('counts a column of two criteria elements once', async () => {
    expect(item(await summary(await sheetWith(af('<top10 val="3"/><colorFilter/>'))), 'xlsx.autoFilter')).toMatchObject({ count: 1 });
  });

  it('counts the columns of each sheet and names the sheets', async () => {
    const bytes = await build([{ name: 'One', tail: af('<top10 val="3"/>') }, { name: 'Two', tail: af('<top10 val="3"/>', '<top10 val="4"/>') }, { name: 'Three', tail: af('<filters/>') }]);
    expect(item(await summary(bytes), 'xlsx.autoFilter')).toMatchObject({ count: 3, where: ['One', 'Two'] });
  });

  it('reads the first autoFilter of the sheet only', async () => {
    const bytes = await sheetWith(af('<filters/>') + af('<top10 val="3"/>'));
    expect(ids(await full(bytes))).toEqual([]);
  });
});

describe('sorts the editor does not keep are counted in xlsx.autoFilter', () => {
  it.each([
    ['by cell colour', '<sortState ref="A1:B9"><sortCondition ref="A1:A9" sortBy="cellColor" dxfId="0"/></sortState>'],
    ['by font colour', '<sortState ref="A1:B9"><sortCondition ref="A1:A9" sortBy="fontColor"/></sortState>'],
    ['by icon', '<sortState ref="A1:B9"><sortCondition ref="A1:A9" sortBy="icon"/></sortState>'],
    ['by a custom list', '<sortState ref="A1:B9"><sortCondition ref="A1:A9" customList="a,b,c"/></sortState>'],
    ['across columns', '<sortState ref="A1:B9" columnSort="1"><sortCondition ref="A1:B1"/></sortState>'],
    ['by value and by colour', '<sortState ref="A1:B9"><sortCondition ref="A1:A9"/><sortCondition ref="B1:B9" sortBy="cellColor"/></sortState>'],
  ])('a sheet-level sort %s', async (_why, sort) => {
    const report = await summary(await sheetWith(sort));
    expect(item(report, 'xlsx.autoFilter')).toMatchObject({ count: 1, state: 'approximated' });
  });

  it('a sort inside the autoFilter is looked at, and wins over the one of the sheet', async () => {
    const inner = '<autoFilter ref="A1:B9"><sortState ref="A1:B9"><sortCondition ref="A1:A9" sortBy="icon"/></sortState></autoFilter>';
    const plain = '<sortState ref="A1:B9"><sortCondition ref="A1:A9"/></sortState>';
    expect(item(await summary(await sheetWith(inner + plain)), 'xlsx.autoFilter')).toMatchObject({ count: 1 });
    const innerPlain = '<autoFilter ref="A1:B9"><sortState ref="A1:B9"><sortCondition ref="A1:A9"/></sortState></autoFilter>';
    const outerColor = '<sortState ref="A1:B9"><sortCondition ref="A1:A9" sortBy="icon"/></sortState>';
    expect(ids(await summary(await sheetWith(innerPlain + outerColor)))).toEqual([]);
  });

  it('an empty customList is no custom list; columnSort="0" is not a column sort', async () => {
    expect(ids(await summary(await sheetWith('<sortState ref="A1:B9" columnSort="0"><sortCondition ref="A1:A9" customList=""/></sortState>')))).toEqual([]);
  });

  it('adds the sort to the columns of the filter, once for the sort', async () => {
    const bytes = await sheetWith(`<autoFilter ref="A1:B9">${'<filterColumn colId="0"><top10 val="1"/></filterColumn>'}<sortState ref="A1:B9"><sortCondition ref="A1:A9" sortBy="cellColor"/><sortCondition ref="B1:B9" sortBy="icon"/></sortState></autoFilter>`);
    expect(item(await summary(bytes), 'xlsx.autoFilter')).toMatchObject({ count: 2 });
  });
});

describe('links', () => {
  const ok = [rel('ok', 'https://example.com/')];

  it('keeps internal links (state kept) and reports them in the full detail only', async () => {
    const bytes = await build([{ name: 'L', tail: '<hyperlinks><hyperlink ref="A1" location="Sheet2!A1"/><hyperlink ref="B1" location="Name"/></hyperlinks>' }]);
    const report = await full(bytes);
    expect(ids(report)).toEqual(['xlsx.links.internal']);
    expect(item(report, 'xlsx.links.internal')).toMatchObject({ count: 2, where: ['L'], state: 'kept' });
    expect(item(report, 'xlsx.links.internal')?.effect).toMatch(/^kept: /);
    expect(ids(await summary(bytes))).toEqual([]);
  });

  it('does not count a location that is not valid', async () => {
    const bytes = await build([{ tail: '<hyperlinks><hyperlink ref="A1" location="a&#1;b"/><hyperlink ref="B1" location="   "/><hyperlink ref="C1" location=""/></hyperlinks>' }]);
    expect(ids(await full(bytes))).toEqual([]);
  });

  it.each([
    ['a script', 'javascript:alert(1)'],
    ['mixed case', 'JaVaScRiPt:alert(1)'],
    ['a leading space', '  javascript:alert(1)'],
    ['a relative path', '../other.xlsx'],
    ['a file name', 'other.xlsx'],
    ['a file address', 'file:///etc/passwd'],
    ['data', 'data:text/html,hi'],
    ['a tab inside the scheme', 'java&#9;script:alert(1)'],
    ['a newline inside the scheme', 'java&#10;script:alert(1)'],
    ['a percent-encoded scheme', '%6Aavascript:alert(1)'],
    ['an empty address', ''],
    ['a scheme only', 'https:'],
    ['an address over 2,083 characters', `https://example.com/${'a'.repeat(2100)}`],
    ['a control character', 'https://example.com/&#1;'],
    ['a space inside an http address', 'https://a b'],
    ['an ideographic space inside', 'https://a&#x3000;b'],
  ])('counts %s as xlsx.links.unsafeScheme, state approximated', async (_why, target) => {
    const bytes = await build([{ name: 'L', tail: '<hyperlinks><hyperlink ref="A1" r:id="x"/></hyperlinks>', rels: [rel('x', target)] }]);
    const report = await full(bytes);
    expect(ids(report)).toEqual(['xlsx.links.unsafeScheme']);
    expect(item(report, 'xlsx.links.unsafeScheme')).toMatchObject({ count: 1, where: ['L'], state: 'approximated' });
    expect(item(report, 'xlsx.links.unsafeScheme')?.effect).toMatch(/^approximated: /);
  });

  it.each([
    ['https', 'https://example.com/'],
    ['http in capitals', 'HTTP://EXAMPLE.COM/'],
    ['mailto', 'mailto:me@example.com'],
    ['tel', 'tel:+4912345'],
    ['blanks around the address', '  https://example.com/  '],
  ])('does not count %s', async (_why, target) => {
    const bytes = await build([{ tail: '<hyperlinks><hyperlink ref="A1" r:id="x"/></hyperlinks>', rels: [rel('x', target)] }]);
    expect(ids(await full(bytes))).toEqual([]);
  });

  it('counts a plain space in a mailto or tel address as xlsx.links.addressEncoded, state approximated (and not as unsafe); a space in http stays unsafe', async () => {
    const bytes = await build([
      {
        name: 'L',
        tail: '<hyperlinks><hyperlink ref="A1" r:id="a"/><hyperlink ref="A2" r:id="b"/><hyperlink ref="A3" r:id="c"/><hyperlink ref="A4" r:id="d"/></hyperlinks>',
        rels: [rel('a', 'tel:+1 555 1234'), rel('b', 'mailto:a b@example.com'), rel('c', 'tel:+1&#9;555'), rel('d', 'https://a b')],
      },
    ]);
    const report = await full(bytes);
    expect(ids(report)).toEqual(['xlsx.links.addressEncoded', 'xlsx.links.unsafeScheme']);
    expect(item(report, 'xlsx.links.addressEncoded')).toMatchObject({ count: 2, where: ['L'], state: 'approximated' });
    expect(item(report, 'xlsx.links.addressEncoded')?.effect).toMatch(/^approximated: .*%20/);
    expect(item(report, 'xlsx.links.unsafeScheme')).toMatchObject({ count: 2 });
  });

  it('counts the refused ones among allowed ones and internal ones, and a link by its relationship, not its location', async () => {
    const bytes = await build([
      {
        name: 'L',
        tail: '<hyperlinks><hyperlink ref="A1" r:id="a"/><hyperlink ref="A2" r:id="b"/><hyperlink ref="A3" r:id="c"/><hyperlink ref="A4" location="X!A1"/><hyperlink ref="A5" r:id="b" location="X!A1"/><hyperlink ref="A6" r:id="missing" location="X!A1"/></hyperlinks>',
        rels: [rel('a', 'https://example.com'), rel('b', 'javascript:x'), rel('c', 'relative.xlsx')],
      },
    ]);
    const report = await full(bytes);
    expect(item(report, 'xlsx.links.unsafeScheme')).toMatchObject({ count: 3 });
    expect(item(report, 'xlsx.links.internal')).toMatchObject({ count: 2 });
  });

  it('does not report the links ids in the summary detail, whatever the links', async () => {
    const bytes = await build([{ tail: '<hyperlinks><hyperlink ref="A1" r:id="x"/><hyperlink ref="A2" location="S!A1"/></hyperlinks>', rels: [rel('x', 'javascript:x')] }]);
    expect(ids(await summary(bytes))).toEqual([]);
    expect(ids(await full(bytes))).toEqual(['xlsx.links.internal', 'xlsx.links.unsafeScheme']);
  });

  it('allowed links in the same package as filters leave the filter item alone', async () => {
    const bytes = await build([{ tail: af('<top10 val="3"/>') + '<hyperlinks><hyperlink ref="A1" r:id="ok"/></hyperlinks>', rels: ok }]);
    expect(ids(await full(bytes))).toEqual(['xlsx.autoFilter']);
  });

  it('hostile names as relationship ids and locations are not found as behaviour', async () => {
    const bytes = await build([{ tail: '<hyperlinks><hyperlink ref="A1" r:id="__proto__"/><hyperlink ref="A2" r:id="constructor"/><hyperlink ref="A3" r:id="toString" location="constructor"/></hyperlinks>', rels: [rel('r1', 'https://example.com/')] }]);
    const report = await full(bytes);
    // (no relationship is named so: A3 is internal through its location, the others are neither)
    expect(ids(report)).toEqual(['xlsx.links.internal']);
    expect(item(report, 'xlsx.links.internal')).toMatchObject({ count: 1 });
    expect(Object.keys(Object.prototype)).toEqual([]);
  });

  it('a relationship with the id __proto__ is looked up like any other', async () => {
    const bytes = await build([{ tail: '<hyperlinks><hyperlink ref="A1" r:id="__proto__"/></hyperlinks>', rels: [rel('__proto__', 'javascript:x')] }]);
    expect(item(await full(bytes), 'xlsx.links.unsafeScheme')).toMatchObject({ count: 1 });
  });
});
