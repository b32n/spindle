import JSZip from 'jszip';
import type { SpreadsheetSheet } from '@b32nio/spindle-shared/export/xlsx';
import { MAIN_NS, REL_NS } from './read/test-support';
import { checkFiltersAndLinks, type SheetRelationship } from './validate-filter-links';
import { validateXlsxPackage } from './validate-package';
import { MAX_LINKS } from './write-filter-links';
import { exportXlsx } from './writer';
import { parseXml } from './xml';

// The structural check of the filter, the sort and the links (validate-filter-links.ts): each rule, passing and failing, called on hand-made
// sheet XML (`check`) and, for a few, on a package the writer wrote and the test then damaged (`changed`).

const HYPERLINK = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink';
const ext = (id: string, target: string, over: Partial<SheetRelationship> = {}): SheetRelationship => ({ id, type: HYPERLINK, target, external: true, ...over });
const RELS = [ext('r1', 'https://example.com/')];

function check(body: string, rels: readonly SheetRelationship[] = RELS): string[] {
  const root = parseXml(`<worksheet ${MAIN_NS} ${REL_NS}><sheetData/>${body}</worksheet>`);
  const problems: string[] = [];
  checkFiltersAndLinks('P', root as NonNullable<typeof root>, rels, problems);
  return problems;
}
const af = (inner: string, ref = 'A1:D5') => `<autoFilter ref="${ref}">${inner}</autoFilter>`;
const col = (id: string | number, inner: string) => `<filterColumn colId="${id}">${inner}</filterColumn>`;
const sort = (inner: string, ref = 'A1:D5') => `<sortState ref="${ref}">${inner}</sortState>`;
const cond = (ref: string, attrs = '') => `<sortCondition ref="${ref}"${attrs}/>`;
const one = (criteria: string) => check(af(col(0, criteria)));
const links = (inner: string) => `<hyperlinks>${inner}</hyperlinks>`;

describe('checkFiltersAndLinks: a valid sheet', () => {
  it('accepts a sheet with none of it', () => {
    expect(check('')).toEqual([]);
  });

  it('accepts every criteria kind, a sort inside the filter, and links', () => {
    const body =
      af(
        col(0, '<filters blank="1"><filter val="a"/><dateGroupItem year="2024" month="2" day="3" hour="4" minute="5" second="6" dateTimeGrouping="second"/></filters>') +
          col(1, '<customFilters and="1"><customFilter operator="greaterThan" val="1"/><customFilter val="2"/></customFilters>') +
          col(2, '<top10 top="0" val="3"/>') +
          col(3, '<dynamicFilter type="M12"/>') +
          sort(cond('A1:A5') + cond('D1:D5', ' sortBy="cellColor" descending="1"'))
      ) + links('<hyperlink ref="A1" r:id="r1" tooltip="t"/><hyperlink ref="B1" location="S!A1"/>');
    expect(check(body)).toEqual([]);
    expect(check(af(col(0, '<iconFilter iconSet="5Quarters" iconId="4"/>') + col(1, '<colorFilter cellColor="0"/>')))).toEqual([]);
  });

  it('reports a colorFilter whose dxfId is not a number or whose cellColor is not a boolean, and accepts one with neither or both right', () => {
    expect(check(af(col(0, '<colorFilter/>') + col(1, '<colorFilter dxfId="4" cellColor="false"/>')))).toEqual([]);
    expect(check(af(col(0, '<colorFilter dxfId="-1"/>')))).toEqual(['P: colorFilter dxfId="-1" is not a number']);
    expect(check(af(col(0, '<colorFilter cellColor="yes"/>')))).toEqual(['P: colorFilter cellColor="yes" is not a boolean']);
  });

  it('accepts a filter with no columns, extLst in the filter and in a column, and a sheet-level sort', () => {
    expect(check('<autoFilter ref="A1"/>')).toEqual([]);
    expect(check(af('<extLst/>' + col(0, '<filters/><extLst/>')))).toEqual([]);
    expect(check(sort(cond('B1:B5')))).toEqual([]);
  });

  it('accepts a link with both r:id and location, and a range as the ref', () => {
    expect(check(links('<hyperlink ref="A1:B2" r:id="r1" location="x"/>'))).toEqual([]);
  });
});

describe('checkFiltersAndLinks: autoFilter', () => {
  it('reports more than one autoFilter and more than one sortState', () => {
    expect(check(af('') + af(''))).toEqual(['P: more than one <autoFilter>']);
    expect(check(sort(cond('A1:A5')) + sort(cond('A1:A5')))).toEqual(['P: more than one <sortState>']);
  });

  it('reports a ref that is not a range (and does not check the columns against it)', () => {
    expect(check(af(col(9, '<filters/>'), 'nonsense'))).toEqual(['P: <autoFilter ref="nonsense"> is not a range']);
    expect(check('<autoFilter/>')).toEqual(['P: <autoFilter ref=""> is not a range']);
  });

  it('reports a filterColumn after the sortState, two sortStates inside, and a child that is not allowed', () => {
    expect(check(af(sort(cond('A1:A5')) + col(0, '<filters/>')))).toEqual(['P: autoFilter has a filterColumn after its sortState']);
    expect(check(af(sort(cond('A1:A5')) + sort(cond('A1:A5'))))).toEqual(['P: autoFilter has two sortStates']);
    expect(check(af('<mystery/>'))).toEqual(['P: <mystery> in autoFilter']);
  });

  it('reports a sortState in the autoFilter and one of the sheet', () => {
    expect(check(af(sort(cond('A1:A5'))) + sort(cond('A1:A5')))).toEqual(['P: a sortState in the autoFilter and one of the sheet']);
    expect(check(af('') + sort(cond('A1:A5')))).toEqual([]);
  });

  it.each([
    ['x'], ['-1'], [''], ['4'], ['1.5'], ['1e1'], ['9999999999'],
  ])('reports colId="%s" as not a column of a four-column filter', (id) => {
    expect(check(af(col(id, '<filters/>')))).toEqual([`P: filterColumn colId="${id}" is not a column of the filter (4 wide)`]);
  });

  it('accepts the last column, and checks colId against the width of the range', () => {
    expect(check(af(col(3, '<filters/>')))).toEqual([]);
    expect(check(af(col(1, '<filters/>'), 'C1:D5'))).toEqual([]);
    expect(check(af(col(2, '<filters/>'), 'C1:D5'))).toEqual(['P: filterColumn colId="2" is not a column of the filter (2 wide)']);
  });

  it('reports a second column with one colId', () => {
    expect(check(af(col(1, '<filters/>') + col(1, '<top10 val="1"/>')))).toEqual(['P: two filterColumns for colId 1']);
  });

  it('reports a column with no criteria, two, or one that is not a criteria', () => {
    expect(check(af(col(0, '')))).toEqual(['P: filterColumn 0 has not exactly one criteria element ()']);
    expect(check(af(col(0, '<filters/><top10 val="1"/>')))).toEqual(['P: filterColumn 0 has not exactly one criteria element (filters, top10)']);
    expect(check(af(col(0, '<mystery/>')))).toEqual(['P: filterColumn 0 has not exactly one criteria element (mystery)']);
  });
});

describe('checkFiltersAndLinks: criteria', () => {
  it('filters: a val is needed and at most 255 characters', () => {
    expect(one(`<filters><filter val="${'a'.repeat(255)}"/></filters>`)).toEqual([]);
    expect(one(`<filters><filter val="${'a'.repeat(256)}"/></filters>`)).toEqual(['P: a filter val is missing or over 255 characters']);
    expect(one('<filters><filter/></filters>')).toEqual(['P: a filter val is missing or over 255 characters']);
  });

  it('filters: a child that is neither a filter nor a dateGroupItem', () => {
    expect(one('<filters><mystery/></filters>')).toEqual(['P: <mystery> in filters']);
  });

  it('dateGroupItem: the grouping and the fields down to it, each in its range', () => {
    expect(one('<filters><dateGroupItem year="2024" dateTimeGrouping="week"/></filters>')).toEqual(['P: dateTimeGrouping="week" is not a grouping']);
    expect(one('<filters><dateGroupItem year="2024"/></filters>')).toEqual(['P: dateTimeGrouping="" is not a grouping']);
    const bad = (attrs: string): string[] => one(`<filters><dateGroupItem ${attrs}/></filters>`);
    expect(bad('year="0" dateTimeGrouping="year"')).toEqual(['P: dateGroupItem year="0" is out of range']);
    expect(bad('year="10000" dateTimeGrouping="year"')).toEqual(['P: dateGroupItem year="10000" is out of range']);
    expect(bad('year="2024" dateTimeGrouping="month"')).toEqual(['P: dateGroupItem month="" is out of range']);
    expect(bad('year="2024" month="13" dateTimeGrouping="month"')).toEqual(['P: dateGroupItem month="13" is out of range']);
    expect(bad('year="2024" month="1" day="0" dateTimeGrouping="day"')).toEqual(['P: dateGroupItem day="0" is out of range']);
    expect(bad('year="2024" month="1" day="1" hour="24" dateTimeGrouping="hour"')).toEqual(['P: dateGroupItem hour="24" is out of range']);
    expect(bad('year="2024" month="1" day="1" hour="1" minute="60" dateTimeGrouping="minute"')).toEqual(['P: dateGroupItem minute="60" is out of range']);
    expect(bad('year="2024" month="1" day="1" hour="1" minute="1" second="60" dateTimeGrouping="second"')).toEqual(['P: dateGroupItem second="60" is out of range']);
    expect(bad('year="x" dateTimeGrouping="year"')).toEqual(['P: dateGroupItem year="x" is out of range']);
    expect(bad('year="2024" month="1.5" dateTimeGrouping="month"')).toEqual(['P: dateGroupItem month="1.5" is out of range']);
  });

  it('dateGroupItem: the fields past the grouping are not looked at', () => {
    expect(one('<filters><dateGroupItem year="2024" month="99" dateTimeGrouping="year"/></filters>')).toEqual([]);
  });

  it('customFilters: one or two customFilter elements, a known operator, a val of at most 255 characters', () => {
    expect(one('<customFilters/>')).toEqual(['P: customFilters has 0 children (one or two customFilter)']);
    expect(one('<customFilters><customFilter/><customFilter/><customFilter/></customFilters>')).toEqual(['P: customFilters has 3 children (one or two customFilter)']);
    expect(one('<customFilters><mystery/></customFilters>')).toEqual(['P: customFilters has 1 children (one or two customFilter)']);
    for (const operator of ['equal', 'lessThan', 'lessThanOrEqual', 'notEqual', 'greaterThanOrEqual', 'greaterThan']) expect(one(`<customFilters><customFilter operator="${operator}" val="1"/></customFilters>`)).toEqual([]);
    expect(one('<customFilters><customFilter operator="between" val="1"/></customFilters>')).toEqual(['P: operator="between" is not a filter operator']);
    expect(one('<customFilters><customFilter operator="__proto__" val="1"/></customFilters>')).toEqual(['P: operator="__proto__" is not a filter operator']);
    expect(one(`<customFilters><customFilter val="${'a'.repeat(256)}"/></customFilters>`)).toEqual(['P: a customFilter val is over 255 characters']);
    expect(one(`<customFilters><customFilter val="${'a'.repeat(255)}"/></customFilters>`)).toEqual([]);
  });

  it('top10: val a positive number', () => {
    expect(one('<top10 val="0.5"/>')).toEqual([]);
    for (const val of ['0', '-3', 'abc', '']) expect(one(`<top10 val="${val}"/>`)).toEqual([`P: top10 val="${val}" is not a positive number`]);
    expect(one('<top10/>')).toEqual(['P: top10 val="" is not a positive number']);
  });

  it('dynamicFilter: a type of the enumeration', () => {
    for (const type of ['null', 'aboveAverage', 'belowAverage', 'tomorrow', 'today', 'yesterday', 'nextWeek', 'thisMonth', 'lastQuarter', 'nextYear', 'yearToDate', 'Q1', 'Q4', 'M1', 'M9', 'M10', 'M12']) expect(one(`<dynamicFilter type="${type}"/>`)).toEqual([]);
    for (const type of ['M0', 'M13', 'Q5', 'q1', 'thisDecade', '', 'M01']) expect(one(`<dynamicFilter type="${type}"/>`)).toEqual([`P: dynamicFilter type="${type}" is not a dynamic filter type`]);
  });

  describe('an icon filter by an Excel 2010 set ([MS-XLSX] 2.2.4: AlternateContent, Choice with the x14 iconFilter, Fallback with customFilters)', () => {
    const X14 = 'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"';
    const MC = 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"';
    const FALLBACK = '<mc:Fallback><customFilters><customFilter operator="notEqual" val=""/></customFilters></mc:Fallback>';
    const ac = (choice: string, fallback = FALLBACK, attrs = 'Requires="x14"') => `<mc:AlternateContent ${MC} ${X14}><mc:Choice ${attrs}>${choice}</mc:Choice>${fallback}</mc:AlternateContent>`;
    const icon = (set: string, id = '1') => `<x14:iconFilter iconSet="${set}" iconId="${id}"/>`;

    it('accepts the three sets, NoIcons (id 0) and any of the 17 in the x14 iconFilter', () => {
      for (const set of ['3Stars', '3Triangles', '5Boxes', '3Arrows', '5Quarters']) expect(one(ac(icon(set)))).toEqual([]);
    });

    // NoIcons is a record the specification says to ignore ([MS-XLSX] CT_IconFilter), so its Choice stands alone: a Fallback would be a filter for a reader that does not know x14
    it('NoIcons: the Choice alone with id 0; a Fallback, a wrong id, no Requires or an empty AlternateContent is refused, and the other sets still need their Fallback', () => {
      expect(one(ac(icon('NoIcons', '0'), ''))).toEqual([]);
      expect(one(ac(icon('NoIcons', '0')))).toEqual(['P: the AlternateContent of filterColumn 0 must hold one Choice alone (NoIcons is not a filter) (Choice, Fallback)']);
      expect(one(ac(icon('NoIcons', '1'), ''))).toEqual(['P: x14 iconFilter iconSet="NoIcons" iconId="1" is not an icon']);
      expect(one(ac(icon('NoIcons', '0'), '', ''))).toEqual(['P: the Choice of filterColumn 0 has no Requires']);
      expect(one(ac(icon('3Stars', '1'), ''))).toEqual(['P: the AlternateContent of filterColumn 0 must hold one Choice and then one Fallback (Choice)']);
      expect(one(`<mc:AlternateContent ${MC}/>`)).toEqual(['P: the AlternateContent of filterColumn 0 must hold one Choice and then one Fallback ()']);
    });

    it('refuses what is not the form: a set or id that is not an icon, a Choice without Requires or with another child, a missing or wrong Fallback, a wrong order', () => {
      expect(one(ac(icon('9Hats')))).toEqual(['P: x14 iconFilter iconSet="9Hats" iconId="1" is not an icon']);
      expect(one(ac(icon('3Stars', '5')))).toEqual(['P: x14 iconFilter iconSet="3Stars" iconId="5" is not an icon']);
      // (an id the set has not: 3Stars has 0 to 2, 5Boxes 0 to 4; the form of the number is the schema's unsigned int, without leading zeros as written)
      expect(one(ac(icon('3Stars', '3')))).toEqual(['P: x14 iconFilter iconSet="3Stars" iconId="3" is not an icon']);
      expect(one(ac(icon('5Boxes', '4')))).toEqual([]);
      expect(one(ac(icon('5Boxes', '04')))).toEqual(['P: x14 iconFilter iconSet="5Boxes" iconId="04" is not an icon']);
      expect(one(ac(icon('5Boxes', '-1')))).toEqual(['P: x14 iconFilter iconSet="5Boxes" iconId="-1" is not an icon']);
      expect(one(ac(icon('3Stars'), FALLBACK, ''))).toEqual(['P: the Choice of filterColumn 0 has no Requires']);
      expect(one(ac('<iconFilter iconSet="3Arrows" iconId="1"/>'))).toEqual(['P: the Choice of filterColumn 0 must hold one x14 iconFilter']);
      expect(one(ac(icon('3Stars') + icon('3Stars')))).toEqual(['P: the Choice of filterColumn 0 must hold one x14 iconFilter']);
      expect(one(ac(icon('3Stars'), '<mc:Fallback><filters/></mc:Fallback>'))).toEqual(['P: the Fallback of filterColumn 0 must hold one customFilters']);
      expect(one(ac(icon('3Stars'), '<mc:Fallback><customFilters/></mc:Fallback>'))).toEqual(['P: customFilters has 0 children (one or two customFilter)']);
      expect(one(`<mc:AlternateContent ${MC} ${X14}><mc:Choice Requires="x14">${icon('3Stars')}</mc:Choice></mc:AlternateContent>`)).toEqual(['P: the AlternateContent of filterColumn 0 must hold one Choice and then one Fallback (Choice)']);
      expect(one(`<mc:AlternateContent ${MC} ${X14}>${FALLBACK}<mc:Choice Requires="x14">${icon('3Stars')}</mc:Choice></mc:AlternateContent>`)).toEqual(['P: the AlternateContent of filterColumn 0 must hold one Choice and then one Fallback (Fallback, Choice)']);
      expect(one(`<mc:AlternateContent ${MC} ${X14}><x14:iconFilter iconSet="3Stars" iconId="1"/></mc:AlternateContent>`)).toEqual(['P: the AlternateContent of filterColumn 0 must hold one Choice and then one Fallback (x14:iconFilter)']);
    });

    it('does not take the three sets in the base iconFilter, and takes only one criteria in a column', () => {
      expect(one(ac(icon('3Stars')) + '<iconFilter iconSet="3Arrows" iconId="1"/>')).toEqual(['P: filterColumn 0 has not exactly one criteria element (AlternateContent, iconFilter)']);
    });
  });

  it('iconFilter: an icon set of the enumeration and an id the set has', () => {
    for (const set of ['3Arrows', '3ArrowsGray', '3Flags', '3TrafficLights1', '3TrafficLights2', '3Signs', '3Symbols', '3Symbols2', '4Arrows', '4ArrowsGray', '4RedToBlack', '4Rating', '4TrafficLights', '5Arrows', '5ArrowsGray', '5Rating', '5Quarters']) {
      expect(one(`<iconFilter iconSet="${set}" iconId="2"/>`)).toEqual([]);
    }
    for (const set of ['3Stars', '3Triangles', '5Boxes', 'NoIcons']) expect(one(`<iconFilter iconSet="${set}" iconId="${set === 'NoIcons' ? 0 : 2}"/>`)).toEqual([`P: iconFilter iconSet="${set}" iconId="${set === 'NoIcons' ? 0 : 2}" is not an icon`]);
    expect(one('<iconFilter iconSet="3Arrows" iconId="3"/>')).toEqual(['P: iconFilter iconSet="3Arrows" iconId="3" is not an icon']);
    expect(one('<iconFilter iconSet="5Quarters" iconId="4"/>')).toEqual([]);
    expect(one('<iconFilter iconSet="9Hats" iconId="0"/>')).toEqual(['P: iconFilter iconSet="9Hats" iconId="0" is not an icon']);
    expect(one('<iconFilter iconSet="3Arrows" iconId="5"/>')).toEqual(['P: iconFilter iconSet="3Arrows" iconId="5" is not an icon']);
    expect(one('<iconFilter iconSet="3Arrows" iconId="-1"/>')).toEqual(['P: iconFilter iconSet="3Arrows" iconId="-1" is not an icon']);
    expect(one('<iconFilter iconSet="3Arrows"/>')).toEqual(['P: iconFilter iconSet="3Arrows" iconId="" is not an icon']);
    expect(one('<iconFilter iconSet="constructor" iconId="0"/>')).toEqual(['P: iconFilter iconSet="constructor" iconId="0" is not an icon']);
  });
});

describe('checkFiltersAndLinks: sortState', () => {
  const s = (inner: string, ref = 'B1:D9') => check(sort(inner, ref));

  it('reports a ref that is not a range', () => {
    expect(s(cond('B1:B9'), 'bad')).toEqual(['P: <sortState ref="bad"> is not a range']);
  });

  it('reports a child that is not a sortCondition, and 0 or more than 64 conditions', () => {
    expect(s('<mystery/>' + cond('B1:B9'))).toEqual(['P: <sortState> has a child that is not a sortCondition']);
    expect(s('')).toEqual(['P: <sortState> has 0 conditions (1 to 64)']);
    expect(s(Array.from({ length: 64 }, () => cond('B1:B9')).join(''))).toEqual([]);
    expect(s(Array.from({ length: 65 }, () => cond('B1:B9')).join(''))).toEqual(['P: <sortState> has 65 conditions (1 to 64)']);
  });

  it('reports a condition that is not one column of the sort range', () => {
    for (const ref of ['B1:C9', 'A1:A9', 'E1:E9', 'zzz', '']) expect(s(cond(ref))).toEqual([`P: sortCondition ref="${ref}" is not one column of the sort range`]);
    expect(s(cond('B1:B9') + cond('D1:D9'))).toEqual([]);
  });

  it('reports a dxfId, an icon or a custom list of a sort condition that the format does not have', () => {
    expect(s(cond('B1:B9', ' sortBy="cellColor" dxfId="3"') + cond('C1:C9', ' sortBy="icon" iconSet="3Arrows" iconId="2"') + cond('D1:D9', ' customList="a,b"'))).toEqual([]);
    expect(s(cond('B1:B9', ' sortBy="cellColor" dxfId="x"'))).toEqual(['P: sortCondition dxfId="x" is not a number']);
    expect(s(cond('B1:B9', ' sortBy="icon" iconSet="3Arrows" iconId="3"'))).toEqual(['P: sortCondition iconSet="3Arrows" iconId="3" is not an icon']);
    expect(s(cond('B1:B9', ' sortBy="icon" iconSet="3Stars" iconId="0"'))).toEqual(['P: sortCondition iconSet="3Stars" iconId="0" is not an icon']);
    expect(s(cond('B1:B9', ' sortBy="icon" iconId="0"'))).toEqual(['P: sortCondition iconSet="" iconId="0" is not an icon']);
    expect(s(cond('B1:B9', ` customList="${'x'.repeat(256)}"`))).toEqual(['P: a sortCondition customList is over 255 characters']);
  });

  it('reports a sortBy that is not a sort kind', () => {
    for (const by of ['value', 'cellColor', 'fontColor', 'icon']) expect(s(cond('B1:B9', ` sortBy="${by}"`))).toEqual([]);
    expect(s(cond('B1:B9', ' sortBy="smell"'))).toEqual(['P: sortBy="smell" is not a sort kind']);
    expect(s(cond('B1:B9', ' sortBy="__proto__"'))).toEqual(['P: sortBy="__proto__" is not a sort kind']);
  });

  it('checks the sort inside the autoFilter the same way', () => {
    expect(check(af(sort(cond('A1:B9'))))).toEqual(['P: sortCondition ref="A1:B9" is not one column of the sort range']);
  });
});

describe('checkFiltersAndLinks: hyperlinks', () => {
  it('reports more than one hyperlinks element, none in it, and more than MAX_LINKS', () => {
    expect(check(links('<hyperlink ref="A1" location="x"/>') + links('<hyperlink ref="A2" location="x"/>'))).toEqual(['P: more than one <hyperlinks>']);
    expect(check(links(''))).toEqual([`P: <hyperlinks> has 0 links (1 to ${MAX_LINKS})`]);
    const many = (n: number) => links(Array.from({ length: n }, (_, i) => `<hyperlink ref="A${i + 1}" location="x"/>`).join(''));
    expect(check(many(MAX_LINKS))).toEqual([]);
    expect(check(many(MAX_LINKS + 1))).toEqual([`P: <hyperlinks> has ${MAX_LINKS + 1} links (1 to ${MAX_LINKS})`]);
  });

  it('reports a child that is not a hyperlink', () => {
    expect(check(links('<mystery/><hyperlink ref="A1" location="x"/>'))).toEqual(['P: <mystery> in hyperlinks']);
  });

  it('reports a ref that is not a range, and two links on one ref', () => {
    expect(check(links('<hyperlink ref="zzz" location="x"/>'))).toEqual(['P: hyperlink ref="zzz" is not a range']);
    expect(check(links('<hyperlink location="x"/>'))).toEqual(['P: hyperlink ref="" is not a range']);
    expect(check(links('<hyperlink ref="A1" location="x"/><hyperlink ref="A1" location="y"/>'))).toEqual(['P: two hyperlinks on A1']);
    expect(check(links('<hyperlink ref="A1" location="x"/><hyperlink ref="A2" location="y"/>'))).toEqual([]);
  });

  it('reports a link with neither r:id nor location', () => {
    expect(check(links('<hyperlink ref="A1"/>'))).toEqual(['P: hyperlink A1 has neither r:id nor location']);
    expect(check(links('<hyperlink ref="A1" display="d" tooltip="t"/>'))).toEqual(['P: hyperlink A1 has neither r:id nor location']);
  });

  it('reports an r:id that is not an external hyperlink relationship of the sheet', () => {
    const bad = (id: string) => `P: hyperlink A1 names ${id}, which is not an external hyperlink relationship of the sheet`;
    expect(check(links('<hyperlink ref="A1" r:id="missing"/>'))).toEqual([bad('missing')]);
    expect(check(links('<hyperlink ref="A1" r:id="r1"/>'), [ext('r1', 'https://a.example/', { type: 'http://x/image' })])).toEqual([bad('r1')]);
    expect(check(links('<hyperlink ref="A1" r:id="r1"/>'), [ext('r1', 'https://a.example/', { external: false })])).toEqual([bad('r1')]);
    expect(check(links('<hyperlink ref="A1" r:id="r1"/>'), [])).toEqual([bad('r1')]);
    // the plain id attribute (no namespace) is not the r:id
    expect(check(links('<hyperlink ref="A1" id="r1"/>'))).toEqual(['P: hyperlink A1 has neither r:id nor location']);
  });

  it('reports a relationship whose address is not http, https, mailto or tel', () => {
    for (const target of ['javascript:alert(1)', 'file:///x', 'relative/path', '', 'https:', 'java\tscript:x', 'https://a b', 'tel:+1\t555', `https://e.com/${'a'.repeat(2100)}`]) {
      expect(check(links('<hyperlink ref="A1" r:id="r1"/>'), [ext('r1', target)])).toEqual(['P: hyperlink A1 points at an address that is not http, https, mailto or tel']);
    }
    for (const target of ['https://a.example/', 'HTTP://A.EXAMPLE/', 'mailto:a@b.c', 'tel:+1']) expect(check(links('<hyperlink ref="A1" r:id="r1"/>'), [ext('r1', target)])).toEqual([]);
  });

  it('reports a blank inside a mailto or tel address (the writer writes it as %20, so a file with a blank was not written by it)', () => {
    for (const target of ['tel:+1 555', 'mailto:a b@c.d']) {
      expect(check(links('<hyperlink ref="A1" r:id="r1"/>'), [ext('r1', target)])).toEqual(['P: hyperlink A1 has a blank in its mailto or tel address (the writer writes it as %20)']);
    }
    expect(check(links('<hyperlink ref="A1" r:id="r1"/>'), [ext('r1', 'tel:+1%20555')])).toEqual([]);
  });

  it('reports a location that is not valid, and a tooltip over 255 characters', () => {
    expect(check(links('<hyperlink ref="A1" location="a&#1;b"/>'))).toEqual(['P: hyperlink A1 has a location that is not valid']);
    expect(check(links(`<hyperlink ref="A1" location="${'x'.repeat(256)}"/>`))).toEqual(['P: hyperlink A1 has a location that is not valid']);
    expect(check(links('<hyperlink ref="A1" location="  "/>'))).toEqual(['P: hyperlink A1 has a location that is not valid']);
    expect(check(links(`<hyperlink ref="A1" location="x" tooltip="${'t'.repeat(256)}"/>`))).toEqual(['P: hyperlink A1 has a tooltip over 255 characters']);
    expect(check(links(`<hyperlink ref="A1" location="${'x'.repeat(255)}" tooltip="${'t'.repeat(255)}"/>`))).toEqual([]);
  });

  it('reports every problem of a link, and of the other links', () => {
    expect(check(links('<hyperlink ref="A1" r:id="nope" location="a&#1;" tooltip="' + 't'.repeat(300) + '"/><hyperlink ref="A1"/>'))).toEqual([
      'P: hyperlink A1 names nope, which is not an external hyperlink relationship of the sheet',
      'P: hyperlink A1 has a location that is not valid',
      'P: hyperlink A1 has a tooltip over 255 characters',
      'P: two hyperlinks on A1',
      'P: hyperlink A1 has neither r:id nor location',
    ]);
  });

  it('is not fooled by hostile names: relationship ids, refs and attributes called __proto__ or constructor', () => {
    expect(check(links('<hyperlink ref="A1" r:id="__proto__"/>'), [ext('__proto__', 'https://a.example/')])).toEqual([]);
    expect(check(links('<hyperlink ref="A1" r:id="constructor"/>'), [ext('r1', 'https://a.example/')])).toEqual(['P: hyperlink A1 names constructor, which is not an external hyperlink relationship of the sheet']);
    expect(check(links('<hyperlink ref="A1" location="x" __proto__="y" constructor="z"/>'))).toEqual([]);
    expect(Object.keys(Object.prototype)).toEqual([]);
  });
});

describe('validateXlsxPackage on a written package that is then damaged', () => {
  const sheet: SpreadsheetSheet = {
    name: 'S',
    cells: new Map([
      ['0:0', { value: 'a', hyperlink: 'https://a.example/' }],
      ['1:0', { value: 'b', hyperlink: { location: 'S!A1', tooltip: 'tip' } }],
    ]),
    autoFilter: { range: { startRow: 0, startCol: 0, endRow: 4, endCol: 3 }, columns: [{ column: 1, criteria: { kind: 'values', values: ['x'] } }] },
    sortState: { range: { startRow: 0, startCol: 0, endRow: 4, endCol: 3 }, conditions: [{ column: 2 }] },
  };
  let good: Uint8Array;
  beforeAll(async () => {
    good = await exportXlsx({ sheets: [sheet] });
  });
  async function changed(part: string, edit: (text: string) => string): Promise<string[]> {
    const zip = await JSZip.loadAsync(good);
    const text = await (zip.file(part) as JSZip.JSZipObject).async('string');
    const edited = edit(text);
    expect(edited).not.toBe(text);
    zip.file(part, edited, { createFolders: false });
    return validateXlsxPackage(await zip.generateAsync({ type: 'uint8array' }));
  }
  const SHEET = 'xl/worksheets/sheet1.xml';
  const RELS_PART = 'xl/worksheets/_rels/sheet1.xml.rels';

  it('accepts the package as written', async () => {
    expect(await validateXlsxPackage(good)).toEqual([]);
  });

  it('reports a filter damaged in the sheet part, with the part named', async () => {
    expect(await changed(SHEET, (t) => t.replace('colId="1"', 'colId="7"'))).toEqual([`${SHEET}: filterColumn colId="7" is not a column of the filter (4 wide)`]);
    expect(await changed(SHEET, (t) => t.replace('<filters>', '<top10 val="0"/><filters>'))).toEqual([`${SHEET}: filterColumn 1 has not exactly one criteria element (top10, filters)`]);
    expect(await changed(SHEET, (t) => t.replace('<autoFilter ref="A1:D5">', '<autoFilter ref="oops">'))).toEqual([`${SHEET}: <autoFilter ref="oops"> is not a range`]);
  });

  it('reports a sort damaged in the sheet part, and the order of the elements', async () => {
    expect(await changed(SHEET, (t) => t.replace('<sortCondition ref="C1:C5"/>', '<sortCondition ref="C1:D5"/>'))).toEqual([`${SHEET}: sortCondition ref="C1:D5" is not one column of the sort range`]);
    expect(await changed(SHEET, (t) => t.replace(/(<autoFilter[\s\S]*<\/autoFilter>)(<hyperlinks>[\s\S]*<\/hyperlinks>)/, '$2$1'))).toEqual([expect.stringMatching(/<autoFilter> is out of order \(after <hyperlinks>\)/)]);
  });

  it('reports a link damaged in the sheet part or its relationships', async () => {
    expect(await changed(SHEET, (t) => t.replace('ref="A2"', 'ref="A1"'))).toEqual([`${SHEET}: two hyperlinks on A1`]);
    expect(await changed(SHEET, (t) => t.replace('r:id="rId1"', 'r:id="rIdGone"'))).toEqual([`${SHEET}: hyperlink A1 names rIdGone, which is not an external hyperlink relationship of the sheet`]);
    expect(await changed(RELS_PART, (t) => t.replace('Target="https://a.example/"', 'Target="javascript:alert(1)"'))).toEqual([`${SHEET}: hyperlink A1 points at an address that is not http, https, mailto or tel`]);
    expect(await changed(RELS_PART, (t) => t.replace(' TargetMode="External"', ''))).toEqual([`${RELS_PART}: relationship rId1 points at https://a.example/, which is not a part of the package`, `${SHEET}: hyperlink A1 names rId1, which is not an external hyperlink relationship of the sheet`]);
    expect(await changed(SHEET, (t) => t.replace('tooltip="tip"', 'tooltip="' + 'x'.repeat(300) + '"'))).toEqual([expect.stringMatching(/hyperlink A2 has a tooltip over 255 characters/)]);
  });
});

describe('validateXlsxPackage: the dxfId of a colour filter and of a sort by colour', () => {
  const sheet: SpreadsheetSheet = {
    name: 'S',
    cells: new Map([['0:0', { value: 'a' }]]),
    autoFilter: { range: { startRow: 0, startCol: 0, endRow: 4, endCol: 3 }, columns: [{ column: 1, criteria: { kind: 'color', cellColor: true, color: '#ff0000' } }] },
    sortState: { range: { startRow: 0, startCol: 0, endRow: 4, endCol: 3 }, conditions: [{ column: 2, sortBy: 'fontColor', color: '#00ff00' }] },
  };
  async function changed(edit: (text: string) => string): Promise<string[]> {
    const zip = await JSZip.loadAsync(await exportXlsx({ sheets: [sheet] }));
    const text = await (zip.file('xl/worksheets/sheet1.xml') as JSZip.JSZipObject).async('string');
    const edited = edit(text);
    zip.file('xl/worksheets/sheet1.xml', edited, { createFolders: false });
    return validateXlsxPackage(await zip.generateAsync({ type: 'uint8array' }));
  }

  it('accepts the dxfIds as written (0 and 1 of 2 differential formats) and reports one the styles part has no format for', async () => {
    expect(await changed((t) => t)).toEqual([]);
    expect(await changed((t) => t.replace('<colorFilter dxfId="1"/>', '<colorFilter dxfId="2"/>'))).toEqual(['xl/worksheets/sheet1.xml: colorFilter dxfId="2" but the styles part has 2 differential formats']);
    expect(await changed((t) => t.replace('sortBy="fontColor" dxfId="0"', 'sortBy="fontColor" dxfId="9"'))).toEqual(['xl/worksheets/sheet1.xml: sortCondition dxfId="9" but the styles part has 2 differential formats']);
  });
});
