import JSZip from 'jszip';
import type { SpreadsheetSheet } from '@b32nio/spindle-shared/export/xlsx';
import { DEFAULT_IMPORT_LIMITS, type ImportLimits } from '../../common/safe-zip';
import { importXlsx } from '../reader';
import { DEFAULT_THEME_COLORS } from './colors';
import { readBudget, readSheet } from './sheet';
import { parseStyles } from './styles';
import { el, MAIN_NS, REL_NS, relsXml } from './test-support';

// The autoFilter and sortState of a sheet, as readSheet gives them (FilterReader): every criteria kind, what is not valid, the budget.

function read(tail: string, limits: Partial<ImportLimits> = {}, rootAttrs = '', stylesInner = ''): { sheet: SpreadsheetSheet; warnings: string[] } {
  const warnings: string[] = [];
  const xml = `<worksheet ${MAIN_NS} ${REL_NS}${rootAttrs}><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>${tail}</worksheet>`;
  const sheet = readSheet(
    xml,
    { name: 'S', sheetId: 1, state: 'visible', relId: 'rId1', kind: 'worksheet', part: 'xl/worksheets/sheet1.xml', rels: [], commentParts: { threadedComments: [] } },
    {
      styles: parseStyles(el(`<styleSheet ${MAIN_NS}>${stylesInner}</styleSheet>`), DEFAULT_THEME_COLORS),
      sharedStrings: [],
      colors: { themeColors: DEFAULT_THEME_COLORS },
      budget: readBudget({ ...DEFAULT_IMPORT_LIMITS, ...limits }),
      warn: (m) => warnings.push(m),
    }
  );
  return { sheet, warnings };
}

const DXFS =
  '<dxfs count="3"><dxf><fill><patternFill patternType="solid"><fgColor rgb="FFFF0000"/><bgColor rgb="FFFF0000"/></patternFill></fill></dxf><dxf><font><color rgb="FF00AA11"/></font></dxf><dxf><font><b/></font></dxf></dxfs>';
const colourOf = (tail: string) => read(tail, {}, '', DXFS).sheet;

const af = (inner: string, ref = 'A1:D5') => `<autoFilter ref="${ref}">${inner}</autoFilter>`;
const col = (id: number | string, inner: string, attrs = '') => `<filterColumn colId="${id}"${attrs}>${inner}</filterColumn>`;
const one = (inner: string, attrs = '') => read(af(col(0, inner, attrs)));
const criteriaOf = (inner: string) => one(inner).sheet.autoFilter?.columns[0]?.criteria;
const INVALID = /(\d+) filter or sort setting\(s\) are not valid/;
const invalidCount = (warnings: string[]): number => Number(warnings.map((w) => INVALID.exec(w)?.[1]).find((n) => n !== undefined) ?? 0);

describe('autoFilter: values', () => {
  it('reads values, blank and the order of columns', () => {
    const { sheet, warnings } = read(af(col(2, '<filters><filter val="x"/></filters>') + col(0, '<filters blank="1"><filter val="a"/><filter val="b"/></filters>')));
    expect(warnings).toEqual([]);
    expect(sheet.autoFilter).toEqual({
      range: { startRow: 0, startCol: 0, endRow: 4, endCol: 3 },
      columns: [
        { column: 0, criteria: { kind: 'values', values: ['a', 'b'], blank: true } },
        { column: 2, criteria: { kind: 'values', values: ['x'] } },
      ],
    });
  });

  it('adds the start column of the range to colId', () => {
    const { sheet } = read(af(col(1, '<filters><filter val="a"/></filters>'), 'C2:F9'));
    expect(sheet.autoFilter?.columns[0].column).toBe(3);
  });

  it('keeps a filters element with no values (empty list) and a column with no criteria is not kept', () => {
    expect(criteriaOf('<filters/>')).toEqual({ kind: 'values', values: [] });
    const { sheet } = read(af(col(0, '', ' hiddenButton="1"')));
    expect(sheet.autoFilter?.columns).toEqual([]);
    expect(sheet.autoFilter?.incomplete).toBeUndefined();
  });

  it('reads date groups for each grouping', () => {
    const items = [
      '<dateGroupItem year="2024" dateTimeGrouping="year"/>',
      '<dateGroupItem year="2024" month="2" dateTimeGrouping="month"/>',
      '<dateGroupItem year="2024" month="2" day="29" dateTimeGrouping="day"/>',
      '<dateGroupItem year="2024" month="2" day="29" hour="23" dateTimeGrouping="hour"/>',
      '<dateGroupItem year="2024" month="2" day="29" hour="0" minute="59" dateTimeGrouping="minute"/>',
      '<dateGroupItem year="9999" month="12" day="31" hour="23" minute="59" second="59" dateTimeGrouping="second"/>',
    ].join('');
    expect(criteriaOf(`<filters>${items}</filters>`)).toEqual({
      kind: 'values',
      values: [],
      dateGroups: [
        { year: 2024, grouping: 'year' },
        { year: 2024, month: 2, grouping: 'month' },
        { year: 2024, month: 2, day: 29, grouping: 'day' },
        { year: 2024, month: 2, day: 29, hour: 23, grouping: 'hour' },
        { year: 2024, month: 2, day: 29, hour: 0, minute: 59, grouping: 'minute' },
        { year: 9999, month: 12, day: 31, hour: 23, minute: 59, second: 59, grouping: 'second' },
      ],
    });
  });

  it.each([
    ['no grouping', '<dateGroupItem year="2024"/>'],
    ['unknown grouping', '<dateGroupItem year="2024" dateTimeGrouping="week"/>'],
    ['no year', '<dateGroupItem dateTimeGrouping="year"/>'],
    ['year 0', '<dateGroupItem year="0" dateTimeGrouping="year"/>'],
    ['year 10000', '<dateGroupItem year="10000" dateTimeGrouping="year"/>'],
    ['year not whole', '<dateGroupItem year="2024.5" dateTimeGrouping="year"/>'],
    ['month missing', '<dateGroupItem year="2024" dateTimeGrouping="month"/>'],
    ['month 0', '<dateGroupItem year="2024" month="0" dateTimeGrouping="month"/>'],
    ['month 13', '<dateGroupItem year="2024" month="13" dateTimeGrouping="month"/>'],
    ['day 0', '<dateGroupItem year="2024" month="1" day="0" dateTimeGrouping="day"/>'],
    ['day 32', '<dateGroupItem year="2024" month="1" day="32" dateTimeGrouping="day"/>'],
    ['hour 24', '<dateGroupItem year="2024" month="1" day="1" hour="24" dateTimeGrouping="hour"/>'],
    ['minute 60', '<dateGroupItem year="2024" month="1" day="1" hour="1" minute="60" dateTimeGrouping="minute"/>'],
    ['second 60', '<dateGroupItem year="2024" month="1" day="1" hour="1" minute="1" second="60" dateTimeGrouping="second"/>'],
    ['second missing', '<dateGroupItem year="2024" month="1" day="1" hour="1" minute="1" dateTimeGrouping="second"/>'],
    ['__proto__ grouping', '<dateGroupItem year="2024" dateTimeGrouping="__proto__"/>'],
    ['constructor grouping', '<dateGroupItem year="2024" dateTimeGrouping="constructor"/>'],
  ])('drops the column and marks the filter incomplete for a date group with %s', (_why, item) => {
    const { sheet, warnings } = read(af(col(0, `<filters><filter val="a"/>${item}</filters>`)));
    expect(sheet.autoFilter).toEqual({ range: { startRow: 0, startCol: 0, endRow: 4, endCol: 3 }, columns: [], incomplete: true });
    expect(invalidCount(warnings)).toBe(1);
  });

  it('counts a value over 255 characters as invalid, drops the column and marks the filter incomplete; 255 is fine', () => {
    expect((criteriaOf(`<filters><filter val="${'a'.repeat(255)}"/></filters>`) as { values: string[] }).values[0]).toHaveLength(255);
    const { sheet, warnings } = one(`<filters><filter val="${'a'.repeat(256)}"/><filter val="ok"/></filters>`);
    expect(sheet.autoFilter?.columns).toEqual([]);
    expect(sheet.autoFilter?.incomplete).toBe(true);
    expect(invalidCount(warnings)).toBe(1);
  });

  it('counts a filter without val as invalid', () => {
    const { sheet, warnings } = one('<filters><filter/></filters>');
    expect(sheet.autoFilter?.incomplete).toBe(true);
    expect(invalidCount(warnings)).toBe(1);
  });

  it('flattens a huge value only by its length (a value of a million characters is one invalid item)', () => {
    const { sheet, warnings } = one(`<filters><filter val="${'x'.repeat(1_000_000)}"/></filters>`);
    expect(sheet.autoFilter?.incomplete).toBe(true);
    expect(invalidCount(warnings)).toBe(1);
  });

  it('decodes entities in values', () => {
    expect(criteriaOf('<filters><filter val="a &amp; b &lt; &quot;c&quot;&#9;"/></filters>')).toEqual({ kind: 'values', values: ['a & b < "c"\t'] });
  });
});

describe('autoFilter: custom filters', () => {
  it('reads one item with the default operator, and two items with and', () => {
    expect(criteriaOf('<customFilters><customFilter val="x*"/></customFilters>')).toEqual({ kind: 'custom', items: [{ operator: 'equal', value: 'x*' }] });
    expect(criteriaOf('<customFilters and="1"><customFilter operator="greaterThanOrEqual" val="1"/><customFilter operator="lessThanOrEqual" val="9"/></customFilters>')).toEqual({
      kind: 'custom',
      and: true,
      items: [
        { operator: 'greaterThanOrEqual', value: '1' },
        { operator: 'lessThanOrEqual', value: '9' },
      ],
    });
    expect(criteriaOf('<customFilters and="0"><customFilter val="a"/><customFilter operator="notEqual" val="b"/></customFilters>')).toEqual({
      kind: 'custom',
      items: [
        { operator: 'equal', value: 'a' },
        { operator: 'notEqual', value: 'b' },
      ],
    });
  });

  it.each(['equal', 'lessThan', 'lessThanOrEqual', 'notEqual', 'greaterThanOrEqual', 'greaterThan'])('reads the operator %s', (operator) => {
    expect(criteriaOf(`<customFilters><customFilter operator="${operator}" val="5"/></customFilters>`)).toEqual({ kind: 'custom', items: [{ operator, value: '5' }] });
  });

  it('a missing val is the empty text', () => {
    expect(criteriaOf('<customFilters><customFilter operator="notEqual"/></customFilters>')).toEqual({ kind: 'custom', items: [{ operator: 'notEqual', value: '' }] });
  });

  it.each(['between', 'Equal', '', '__proto__', 'constructor', 'toString', 'hasOwnProperty'])('drops the column for the operator "%s"', (operator) => {
    const { sheet, warnings } = one(`<customFilters><customFilter operator="${operator}" val="5"/></customFilters>`);
    expect(sheet.autoFilter).toMatchObject({ columns: [], incomplete: true });
    expect(invalidCount(warnings)).toBe(1);
  });

  it('drops the column when there are more than two items (the third is counted)', () => {
    const { sheet, warnings } = one('<customFilters><customFilter val="1"/><customFilter val="2"/><customFilter val="3"/><customFilter val="4"/></customFilters>');
    expect(sheet.autoFilter).toMatchObject({ columns: [], incomplete: true });
    expect(invalidCount(warnings)).toBe(2);
  });

  it('drops the column for a value over 255 characters, and for a customFilters with no item', () => {
    expect(one(`<customFilters><customFilter val="${'a'.repeat(256)}"/></customFilters>`).sheet.autoFilter).toMatchObject({ columns: [], incomplete: true });
    expect(one('<customFilters/>').sheet.autoFilter).toMatchObject({ columns: [], incomplete: true });
  });
});

describe('autoFilter: top 10, dynamic, colour and icon', () => {
  it('reads top10 with its defaults and its flags', () => {
    expect(criteriaOf('<top10 val="10"/>')).toEqual({ kind: 'top10', top: true, percent: false, value: 10 });
    expect(criteriaOf('<top10 top="0" percent="1" val="2.5"/>')).toEqual({ kind: 'top10', top: false, percent: true, value: 2.5 });
    expect(criteriaOf('<top10 top="false" percent="true" val="1"/>')).toEqual({ kind: 'top10', top: false, percent: true, value: 1 });
  });

  it.each(['0', '-1', 'abc', '', 'NaN', 'Infinity'])('drops the column for top10 val="%s"', (val) => {
    const { sheet, warnings } = one(`<top10 val="${val}"/>`);
    expect(sheet.autoFilter).toMatchObject({ columns: [], incomplete: true });
    // (an invalid criteria is not counted as a setting: it marks the filter incomplete)
    expect(invalidCount(warnings)).toBe(0);
  });

  it('drops the column for top10 without val', () => {
    expect(one('<top10/>').sheet.autoFilter).toMatchObject({ columns: [], incomplete: true });
  });

  const TYPES = [
    'null', 'aboveAverage', 'belowAverage', 'tomorrow', 'today', 'yesterday', 'nextWeek', 'thisWeek', 'lastWeek', 'nextMonth', 'thisMonth', 'lastMonth', 'nextQuarter', 'thisQuarter',
    'lastQuarter', 'nextYear', 'thisYear', 'lastYear', 'yearToDate', 'Q1', 'Q2', 'Q3', 'Q4', 'M1', 'M2', 'M3', 'M4', 'M5', 'M6', 'M7', 'M8', 'M9', 'M10', 'M11', 'M12',
  ];
  it.each(TYPES)('reads the dynamic filter %s', (type) => {
    expect(criteriaOf(`<dynamicFilter type="${type}"/>`)).toEqual({ kind: 'dynamic', type });
  });

  it('reads val and maxVal of a dynamic filter', () => {
    expect(criteriaOf('<dynamicFilter type="aboveAverage" val="3.5" maxVal="9"/>')).toEqual({ kind: 'dynamic', type: 'aboveAverage', value: 3.5, maxValue: 9 });
    expect(criteriaOf('<dynamicFilter type="today" val="x" maxVal="y"/>')).toEqual({ kind: 'dynamic', type: 'today' });
  });

  it.each(['M13', 'Q5', 'q1', 'tomorow', '', '__proto__', 'constructor', 'toString'])('drops the column for the dynamic type "%s"', (type) => {
    expect(one(`<dynamicFilter type="${type}"/>`).sheet.autoFilter).toMatchObject({ columns: [], incomplete: true });
  });

  it('drops the column for a dynamic filter with no type', () => {
    expect(one('<dynamicFilter/>').sheet.autoFilter).toMatchObject({ columns: [], incomplete: true });
  });


  it('reads the colour of the differential format a colour filter names: the fill for a cell colour, the font colour for a font colour', () => {
    const sheet = colourOf(af(col(0, '<colorFilter dxfId="0"/>') + col(1, '<colorFilter cellColor="0" dxfId="1"/>')));
    expect(sheet.autoFilter?.columns.map((c) => c.criteria)).toEqual([{ kind: 'color', cellColor: true, color: '#ff0000' }, { kind: 'color', cellColor: false, color: '#00aa11' }]);
  });

  it.each([
    ['no dxfId', '<colorFilter/>'],
    ['a dxfId the file has no format for', '<colorFilter dxfId="9"/>'],
    ['a dxfId that is not a number', '<colorFilter dxfId="x"/>'],
    ['a format with no fill for a cell colour', '<colorFilter dxfId="1"/>'],
    ['a format with no font colour for a font colour', '<colorFilter cellColor="0" dxfId="0"/>'],
    ['a format that sets neither', '<colorFilter dxfId="2"/>'],
  ])('reads a colour filter with %s without a colour', (_why, inner) => {
    const criteria = colourOf(af(col(0, inner))).autoFilter?.columns[0].criteria;
    expect(criteria).not.toHaveProperty('color');
    expect(criteria).toMatchObject({ kind: 'color' });
  });

  it('reads colorFilter with cellColor true by default and false when it says so', () => {
    expect(criteriaOf('<colorFilter dxfId="1"/>')).toEqual({ kind: 'color', cellColor: true });
    expect(criteriaOf('<colorFilter cellColor="0" dxfId="1"/>')).toEqual({ kind: 'color', cellColor: false });
    expect(criteriaOf('<colorFilter cellColor="false"/>')).toEqual({ kind: 'color', cellColor: false });
    expect(criteriaOf('<colorFilter cellColor="1"/>')).toEqual({ kind: 'color', cellColor: true });
  });

  it('reads an iconId of any unsigned int, as the schema types it (a file Excel wrote is not refused for an id the set lacks); the writer writes only ids the set has', () => {
    expect(criteriaOf('<iconFilter iconSet="3Arrows" iconId="5"/>')).toEqual({ kind: 'icon', iconSet: '3Arrows', iconId: 5 });
    expect(criteriaOf('<iconFilter iconSet="3Stars" iconId="4294967295"/>')).toEqual({ kind: 'icon', iconSet: '3Stars', iconId: 4294967295 });
  });

  it('reads iconFilter with a set and an id of 0 to 4', () => {
    expect(criteriaOf('<iconFilter iconSet="3Arrows" iconId="0"/>')).toEqual({ kind: 'icon', iconSet: '3Arrows', iconId: 0 });
    expect(criteriaOf('<iconFilter iconSet="5Boxes" iconId="4"/>')).toEqual({ kind: 'icon', iconSet: '5Boxes', iconId: 4 });
  });

  it.each([
    ['unknown set', '<iconFilter iconSet="9Hats" iconId="0"/>'],
    ['no set', '<iconFilter iconId="0"/>'],
    ['no id', '<iconFilter iconSet="3Arrows"/>'],
    ['id 4294967296 (past unsignedInt)', '<iconFilter iconSet="3Arrows" iconId="4294967296"/>'],
    ['id -1', '<iconFilter iconSet="3Arrows" iconId="-1"/>'],
    ['id 1.5', '<iconFilter iconSet="3Arrows" iconId="1.5"/>'],
    ['__proto__ set', '<iconFilter iconSet="__proto__" iconId="0"/>'],
    ['constructor set', '<iconFilter iconSet="constructor" iconId="0"/>'],
  ])('drops the column for an icon filter with %s', (_why, inner) => {
    expect(one(inner).sheet.autoFilter).toMatchObject({ columns: [], incomplete: true });
  });

  const AC = (choice: string, fallback = '<customFilters><customFilter operator="notEqual" val=""/></customFilters>') =>
    `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><mc:Choice Requires="x14">${choice}</mc:Choice><mc:Fallback>${fallback}</mc:Fallback></mc:AlternateContent>`;

  it('reads the x14 iconFilter in the Choice of an AlternateContent ([MS-XLSX] 2.2.4) and not the Fallback', () => {
    expect(criteriaOf(AC('<x14:iconFilter iconSet="3Stars" iconId="2"/>'))).toEqual({ kind: 'icon', iconSet: '3Stars', iconId: 2 });
    expect(criteriaOf(AC('<x14:iconFilter iconSet="5Boxes" iconId="0"/>', '<customFilters><customFilter val="x"/><customFilter val="y"/></customFilters>'))).toEqual({ kind: 'icon', iconSet: '5Boxes', iconId: 0 });
    expect(criteriaOf(AC('<x14:iconFilter iconSet="3Arrows" iconId="4"/>'))).toEqual({ kind: 'icon', iconSet: '3Arrows', iconId: 4 });
  });

  it('marks the filter incomplete for an x14 iconFilter that is not an icon, and reads nothing from a Fallback alone or an iconFilter in it', () => {
    expect(one(AC('<x14:iconFilter iconSet="3Stars" iconId="4294967296"/>')).sheet.autoFilter).toMatchObject({ columns: [], incomplete: true });
    expect(criteriaOf(AC('<x14:iconFilter iconSet="3Stars" iconId="9"/>'))).toEqual({ kind: 'icon', iconSet: '3Stars', iconId: 9 });
    expect(one(AC('<x14:iconFilter iconSet="9Hats" iconId="1"/>')).sheet.autoFilter).toMatchObject({ columns: [], incomplete: true });
    // a Fallback is what a reader that does not know x14 uses: this one does, so nothing is taken from it
    expect(one(AC('', '<iconFilter iconSet="3Arrows" iconId="1"/>')).sheet.autoFilter).toMatchObject({ columns: [] });
    expect(one('<mc:AlternateContent xmlns:mc="m"><mc:Fallback><customFilters><customFilter val="x"/></customFilters></mc:Fallback></mc:AlternateContent>').sheet.autoFilter).toMatchObject({ columns: [] });
  });

  it('reads every icon set of the format', () => {
    const sets = ['3Arrows', '3ArrowsGray', '3Flags', '3TrafficLights1', '3TrafficLights2', '3Signs', '3Symbols', '3Symbols2', '4Arrows', '4ArrowsGray', '4RedToBlack', '4Rating', '4TrafficLights', '5Arrows', '5ArrowsGray', '5Rating', '5Quarters', '3Stars', '3Triangles', '5Boxes', 'NoIcons'];
    for (const iconSet of sets) expect(criteriaOf(`<iconFilter iconSet="${iconSet}" iconId="1"/>`)).toEqual({ kind: 'icon', iconSet, iconId: iconSet === 'NoIcons' ? 0 : 1 });
  });

  it('reads only the first criteria element of a column', () => {
    expect(criteriaOf('<filters><filter val="a"/></filters><top10 val="3"/>')).toEqual({ kind: 'values', values: ['a'] });
  });

  it('a criteria kind with children it does not know (extLst) is ignored', () => {
    expect(criteriaOf('<filters><filter val="a"/></filters><extLst><ext uri="x"/></extLst>')).toEqual({ kind: 'values', values: ['a'] });
  });
});

const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const NOT_X14 = 'urn:example:other';
const CUSTOM = '<customFilters><customFilter operator="notEqual" val=""/></customFilters>';
const ICON = (set = '3Arrows', id = 1, prefix = 'x14') => `<${prefix}:iconFilter iconSet="${set}" iconId="${id}"/>`;
const FALLBACK_CRITERIA = { kind: 'custom', items: [{ operator: 'notEqual', value: '' }] };
const ICON_CRITERIA = (iconSet = '3Arrows', iconId = 1) => ({ kind: 'icon', iconSet, iconId });
/** A filterColumn's AlternateContent with its namespaces declared where the test says (`root`: on the worksheet, `ac`: on the AlternateContent). */
const alt = (choices: string, fallback: string, ac = `xmlns:mc="${MC}" xmlns:x14="${X14}"`): string => `<mc:AlternateContent ${ac}>${choices}<mc:Fallback>${fallback}</mc:Fallback></mc:AlternateContent>`;
const choice = (inner: string, requires = 'x14', decl = ''): string => `<mc:Choice Requires="${requires}"${decl}>${inner}</mc:Choice>`;
const readFilter = (inner: string, rootAttrs = ''): { sheet: SpreadsheetSheet; warnings: string[] } => read(af(col(0, inner)), {}, rootAttrs);
const criteriaIn = (inner: string, rootAttrs = ''): unknown => readFilter(inner, rootAttrs).sheet.autoFilter?.columns[0]?.criteria;
const incompleteEmpty = (inner: string, rootAttrs = ''): void => expect(readFilter(inner, rootAttrs).sheet.autoFilter).toMatchObject({ columns: [], incomplete: true });

describe('autoFilter: the mc:AlternateContent of a filter column ([MS-XLSX] 2.2.4)', () => {
  describe('Requires and the namespace', () => {
    it('takes the x14 iconFilter of a Choice that Requires a prefix of the x14 namespace', () => {
      expect(criteriaIn(alt(choice(ICON()), CUSTOM))).toEqual(ICON_CRITERIA());
    });
    it('reads the Fallback customFilters when the Choice Requires a prefix of another namespace, though it holds an iconFilter', () => {
      const other = alt(choice('<foo:iconFilter iconSet="3Arrows" iconId="1"/>', 'foo'), CUSTOM, `xmlns:mc="${MC}" xmlns:foo="${NOT_X14}"`);
      expect(criteriaIn(other)).toEqual(FALLBACK_CRITERIA);
      // the same text with the Choice's prefix standing for x14 is an icon filter
      expect(criteriaIn(other.replace(NOT_X14, X14))).toEqual(ICON_CRITERIA());
    });
    it('reads the Fallback when the Requires prefix is not declared, is empty, is missing, or is one of two of which one is unknown', () => {
      const ac = (requires: string | undefined, decl = `xmlns:mc="${MC}" xmlns:x14="${X14}"`): string =>
        `<mc:AlternateContent ${decl}><mc:Choice${requires === undefined ? '' : ` Requires="${requires}"`}>${ICON()}</mc:Choice><mc:Fallback>${CUSTOM}</mc:Fallback></mc:AlternateContent>`;
      expect(criteriaIn(ac('nope'))).toEqual(FALLBACK_CRITERIA);
      expect(criteriaIn(ac(''))).toEqual(FALLBACK_CRITERIA);
      expect(criteriaIn(ac('   '))).toEqual(FALLBACK_CRITERIA);
      expect(criteriaIn(ac(undefined))).toEqual(FALLBACK_CRITERIA);
      expect(criteriaIn(ac('x14 foo'))).toEqual(FALLBACK_CRITERIA);
      expect(criteriaIn(ac('x14 x14'))).toEqual(ICON_CRITERIA());
    });
    it('does not take the iconFilter of a Choice whose element is not in the x14 namespace, whatever the Requires says', () => {
      incompleteEmpty(alt(choice('<foo:iconFilter xmlns:foo="urn:example:other" iconSet="3Arrows" iconId="1"/>'), CUSTOM));
      incompleteEmpty(alt(choice('<iconFilter iconSet="3Arrows" iconId="1"/>'), CUSTOM));
    });
    it('resolves the prefixes where they are declared: on the worksheet, on the AlternateContent, on the Choice, on the element', () => {
      const root = ` xmlns:mc="${MC}" xmlns:x14="${X14}"`;
      expect(criteriaIn(alt(choice(ICON()), CUSTOM, ''), root)).toEqual(ICON_CRITERIA());
      expect(criteriaIn(alt(choice(ICON(), 'x14', ` xmlns:x14="${X14}"`), CUSTOM, `xmlns:mc="${MC}"`))).toEqual(ICON_CRITERIA());
      expect(criteriaIn(alt(choice(`<x14:iconFilter xmlns:x14="${X14}" iconSet="3Stars" iconId="0"/>`, 'y', ` xmlns:y="${X14}"`), CUSTOM, `xmlns:mc="${MC}"`))).toEqual(ICON_CRITERIA('3Stars', 0));
    });
    it('takes any prefix for the same namespaces, and the default namespace', () => {
      const ac = `<q:AlternateContent xmlns:q="${MC}" xmlns:z="${X14}"><q:Choice Requires="z"><z:iconFilter iconSet="5Boxes" iconId="2"/></q:Choice><q:Fallback>${CUSTOM}</q:Fallback></q:AlternateContent>`;
      expect(criteriaIn(ac)).toEqual(ICON_CRITERIA('5Boxes', 2));
      const dflt = `<AlternateContent xmlns="${MC}"><Choice Requires="z" xmlns:z="${X14}"><iconFilter xmlns="${X14}" iconSet="NoIcons" iconId="0"/></Choice><Fallback><customFilters xmlns="${MAIN_NS.replace(/^xmlns="|"$/g, '')}"/></Fallback></AlternateContent>`;
      expect(criteriaIn(dflt)).toEqual(ICON_CRITERIA('NoIcons', 0));
    });
    it('uses the nearest declaration: an inner prefix of the same name for another namespace is another namespace', () => {
      incompleteEmpty(alt(choice(`<x14:iconFilter xmlns:x14="${NOT_X14}" iconSet="3Arrows" iconId="1"/>`), CUSTOM));
      // a prefix declared on an element goes out of scope at its end: the next Choice does not see the earlier one's declaration
      const ac = `<mc:AlternateContent xmlns:mc="${MC}" xmlns:o="${NOT_X14}"><mc:Choice Requires="o" xmlns:y="${X14}"><y:customFilters/></mc:Choice><mc:Choice Requires="y"><y:iconFilter iconSet="3Arrows" iconId="1"/></mc:Choice><mc:Fallback>${CUSTOM}</mc:Fallback></mc:AlternateContent>`;
      expect(criteriaIn(ac)).toEqual(FALLBACK_CRITERIA);
    });
    it('does not take a Choice, a Fallback or an AlternateContent that is not in the markup-compatibility namespace', () => {
      const wrongChoice = `<mc:AlternateContent xmlns:mc="${MC}" xmlns:x14="${X14}" xmlns:o="${NOT_X14}"><o:Choice Requires="x14">${ICON()}</o:Choice><o:Fallback>${CUSTOM}</o:Fallback></mc:AlternateContent>`;
      incompleteEmpty(wrongChoice);
      const foreign = `<o:AlternateContent xmlns:o="${NOT_X14}" xmlns:mc="${MC}" xmlns:x14="${X14}"><mc:Choice Requires="x14">${ICON()}</mc:Choice></o:AlternateContent>`;
      // (an element of another namespace is not a criteria: the column filters nothing)
      expect(readFilter(foreign).sheet.autoFilter).toEqual({ range: expect.anything(), columns: [] });
    });
  });

  describe('which branch is read', () => {
    it('reads the Fallback customFilters (with its comparisons and `and`) when there is no Choice', () => {
      const only = `<mc:AlternateContent xmlns:mc="${MC}"><mc:Fallback><customFilters and="1"><customFilter operator="greaterThan" val="1"/><customFilter operator="lessThan" val="9"/></customFilters></mc:Fallback></mc:AlternateContent>`;
      expect(criteriaIn(only)).toEqual({ kind: 'custom', and: true, items: [{ operator: 'greaterThan', value: '1' }, { operator: 'lessThan', value: '9' }] });
    });
    it('reads only the Fallback of a Fallback: a values filter or an icon filter in it is not read, a third comparison is not valid', () => {
      incompleteEmpty(`<mc:AlternateContent xmlns:mc="${MC}"><mc:Fallback><filters><filter val="a"/></filters></mc:Fallback></mc:AlternateContent>`);
      incompleteEmpty(`<mc:AlternateContent xmlns:mc="${MC}"><mc:Fallback><customFilters><customFilter val="1"/><customFilter val="2"/><customFilter val="3"/></customFilters></mc:Fallback></mc:AlternateContent>`);
    });
    it('with two Choices, the first that is understood wins, and the Fallback is not read', () => {
      expect(criteriaIn(alt(choice(ICON('3Arrows', 1)) + choice(ICON('5Boxes', 3)), CUSTOM))).toEqual(ICON_CRITERIA('3Arrows', 1));
      const skipFirst = `<mc:AlternateContent xmlns:mc="${MC}" xmlns:x14="${X14}" xmlns:o="${NOT_X14}"><mc:Choice Requires="o"><o:iconFilter iconSet="3Flags" iconId="0"/></mc:Choice><mc:Choice Requires="x14">${ICON('5Boxes', 3)}</mc:Choice><mc:Fallback>${CUSTOM}</mc:Fallback></mc:AlternateContent>`;
      expect(criteriaIn(skipFirst)).toEqual(ICON_CRITERIA('5Boxes', 3));
    });
    it('takes the first Choice that is understood even when it holds nothing the reader takes: the next Choice and the Fallback are not read', () => {
      incompleteEmpty(alt(choice('<x14:customFilters/>') + choice(ICON('3Stars', 0)), CUSTOM));
      incompleteEmpty(alt(choice('') + choice(ICON('3Stars', 0)), CUSTOM));
    });
    it('reads the first AlternateContent only, whatever the first held', () => {
      incompleteEmpty(alt(choice('<x14:customFilters/>'), '') + alt(choice(ICON('3Stars', 0)), CUSTOM));
      incompleteEmpty(alt(choice('<x14:customFilters/>'), '') + `<mc:AlternateContent xmlns:mc="${MC}"><mc:Fallback>${CUSTOM}</mc:Fallback></mc:AlternateContent>`);
    });
    it('does not carry the branch of an AlternateContent into the elements after it', () => {
      const lone = `<mc:AlternateContent xmlns:mc="${MC}" xmlns:x14="${X14}"><mc:Choice Requires="x14"><x14:customFilters/></mc:Choice></mc:AlternateContent>`;
      incompleteEmpty(lone + `<foo><bar><x14:iconFilter xmlns:x14="${X14}" iconSet="3Stars" iconId="0"/></bar></foo>`);
    });
    it('reads only the first AlternateContent even when it gave nothing and had no Choice it understood', () => {
      const first = `<mc:AlternateContent xmlns:mc="${MC}" xmlns:o="${NOT_X14}"><mc:Choice Requires="o"><o:iconFilter iconSet="3Arrows" iconId="1"/></mc:Choice></mc:AlternateContent>`;
      incompleteEmpty(first + alt(choice(ICON('3Stars', 0)), CUSTOM));
      incompleteEmpty(first + alt('', CUSTOM));
    });
    it('reads the first AlternateContent only', () => {
      expect(criteriaIn(alt(choice(ICON('3Stars', 0)), CUSTOM) + alt(choice(ICON('5Boxes', 3)), CUSTOM))).toEqual(ICON_CRITERIA('3Stars', 0));
      // the second one's Fallback does not add its comparisons to the first one's
      expect(criteriaIn(alt(choice('<x14:customFilters/>', 'x14'), CUSTOM) + alt('', CUSTOM))).toBeUndefined();
      const two = `<mc:AlternateContent xmlns:mc="${MC}"><mc:Fallback>${CUSTOM}</mc:Fallback></mc:AlternateContent><mc:AlternateContent xmlns:mc="${MC}"><mc:Fallback>${CUSTOM}</mc:Fallback></mc:AlternateContent>`;
      expect(criteriaIn(two)).toEqual(FALLBACK_CRITERIA);
    });
    it('keeps a criteria element before the AlternateContent, and does not mix the comparisons of its Fallback into it', () => {
      expect(criteriaIn(`<customFilters><customFilter val="a"/></customFilters>${alt(choice(ICON()), CUSTOM)}`)).toEqual({ kind: 'custom', items: [{ operator: 'equal', value: 'a' }] });
      expect(criteriaIn(`<customFilters><customFilter val="a"/></customFilters><mc:AlternateContent xmlns:mc="${MC}"><mc:Fallback>${CUSTOM}</mc:Fallback></mc:AlternateContent>`)).toEqual({ kind: 'custom', items: [{ operator: 'equal', value: 'a' }] });
    });
    it('a Choice below a criteria element that is not an AlternateContent is no branch', () => {
      expect(criteriaIn(`<filters><filter val="a"/><mc:Choice xmlns:mc="${MC}" Requires="x"><x14:iconFilter/></mc:Choice></filters>${alt(choice(ICON()), CUSTOM)}`)).toEqual({ kind: 'values', values: ['a'] });
    });
  });

  describe('shapes that are not read are reported, not dropped silently', () => {
    it('the x14 customFilters, the x14 filters and an AlternateContent nested in a Choice make the filter incomplete', () => {
      incompleteEmpty(alt(choice('<x14:customFilters><x14:customFilter val="a"/></x14:customFilters>'), CUSTOM));
      incompleteEmpty(alt(choice('<x14:filters><x14:filter val="a"/></x14:filters>'), `<filters><filter val="a"/></filters>`));
      incompleteEmpty(alt(choice(`<mc:AlternateContent xmlns:mc="${MC}"><mc:Choice Requires="x14">${ICON()}</mc:Choice></mc:AlternateContent>`), CUSTOM));
      incompleteEmpty(alt(choice('<x14:customFilters/>'), ''));
    });
    it('an AlternateContent with nothing in it, or only Choices the reader does not understand and no Fallback, makes it incomplete', () => {
      incompleteEmpty(`<mc:AlternateContent xmlns:mc="${MC}"/>`);
      incompleteEmpty(`<mc:AlternateContent xmlns:mc="${MC}" xmlns:o="${NOT_X14}"><mc:Choice Requires="o"><o:iconFilter iconSet="3Arrows" iconId="1"/></mc:Choice></mc:AlternateContent>`);
    });
    it('the other columns of the filter are kept, and the warning names nothing it does not know', () => {
      const xml = af(col(0, alt(choice('<x14:customFilters/>'), CUSTOM)) + col(1, '<filters><filter val="b"/></filters>'));
      const { sheet } = read(xml);
      expect(sheet.autoFilter).toMatchObject({ incomplete: true, columns: [{ column: 1, criteria: { kind: 'values', values: ['b'] } }] });
    });
  });

  it('reads NoIcons ("No icon set", a record the specification says to ignore) as a record with the one id it may have, 0, in the x14 form (a Choice alone too)', () => {
    expect(criteriaIn(alt(choice(ICON('NoIcons', 0)), CUSTOM))).toEqual(ICON_CRITERIA('NoIcons', 0));
    expect(criteriaIn(`<mc:AlternateContent xmlns:mc="${MC}" xmlns:x14="${X14}">${choice(ICON('NoIcons', 0))}</mc:AlternateContent>`)).toEqual(ICON_CRITERIA('NoIcons', 0));
    expect(criteriaIn(alt(choice(ICON('NoIcons', 3)), CUSTOM))).toEqual(ICON_CRITERIA('NoIcons', 0));
    incompleteEmpty(alt(choice('<x14:iconFilter iconSet="NoIcons"/>'), CUSTOM));
    incompleteEmpty(alt(choice('<x14:iconFilter iconSet="NoIcon" iconId="0"/>'), CUSTOM));
  });
});

describe('autoFilter: hiddenButton, colId and the range', () => {
  it('reads hiddenButton', () => {
    const { sheet } = read(af(col(0, '<filters><filter val="a"/></filters>', ' hiddenButton="1"') + col(1, '<filters><filter val="b"/></filters>', ' hiddenButton="0"')));
    expect(sheet.autoFilter?.columns).toEqual([
      { column: 0, criteria: { kind: 'values', values: ['a'] }, hiddenButton: true },
      { column: 1, criteria: { kind: 'values', values: ['b'] } },
    ]);
  });

  it.each(['4', '99999999999999999999', '-1', '1.5', 'x', '', '__proto__', 'constructor'])('counts colId="%s" as invalid and marks the filter incomplete', (id) => {
    const { sheet, warnings } = read(af(col(id, '<filters><filter val="a"/></filters>'), 'A1:D5'));
    expect(sheet.autoFilter).toMatchObject({ columns: [], incomplete: true });
    expect(invalidCount(warnings)).toBe(1);
  });

  it('a filterColumn without colId is invalid', () => {
    const { sheet, warnings } = read(af('<filterColumn><filters><filter val="a"/></filters></filterColumn>'));
    expect(sheet.autoFilter).toMatchObject({ columns: [], incomplete: true });
    expect(invalidCount(warnings)).toBe(1);
  });

  it('keeps the first of two columns with one colId and counts the second as invalid', () => {
    const { sheet, warnings } = read(af(col(1, '<filters><filter val="first"/></filters>') + col(1, '<filters><filter val="second"/></filters>')));
    expect(sheet.autoFilter?.columns).toEqual([{ column: 1, criteria: { kind: 'values', values: ['first'] } }]);
    expect(invalidCount(warnings)).toBe(1);
  });

  it('reads a column at the last column of the sheet, and not past it', () => {
    const last = read(af(col(16_383, '<filters><filter val="a"/></filters>'), 'A1:XFD2')).sheet.autoFilter;
    expect(last?.columns.map((c) => c.column)).toEqual([16_383]);
    const wide = read(af(col(16_384, '<filters><filter val="a"/></filters>'), 'A1:XFD2'));
    expect(wide.sheet.autoFilter?.columns).toEqual([]);
    expect(invalidCount(wide.warnings)).toBe(1);
  });

  it('reads 16,384 columns and counts the ones past the range', () => {
    const cols = Array.from({ length: 16_390 }, (_, i) => col(i, '<filters><filter val="a"/></filters>')).join('');
    const { sheet, warnings } = read(af(cols, 'A1:XFD2'));
    expect(sheet.autoFilter?.columns).toHaveLength(16_384);
    expect(sheet.autoFilter?.incomplete).toBe(true);
    expect(invalidCount(warnings)).toBe(6);
  });

  it.each(['', 'nonsense', 'A1:B2:C3', 'A0:B2', 'XFE1:XFE2', 'A1:' + 'A1:'.repeat(100)])('ignores an autoFilter with the ref "%s" and counts it as invalid', (ref) => {
    const { sheet, warnings } = read(`<autoFilter ref="${ref}"><filterColumn colId="0"><filters><filter val="a"/></filters></filterColumn></autoFilter>`);
    expect(sheet.autoFilter).toBeUndefined();
    expect(invalidCount(warnings)).toBe(1);
  });

  it('ignores an autoFilter with no ref', () => {
    const { sheet, warnings } = read('<autoFilter><filterColumn colId="0"><filters><filter val="a"/></filters></filterColumn></autoFilter>');
    expect(sheet.autoFilter).toBeUndefined();
    expect(invalidCount(warnings)).toBe(1);
  });

  it('a filter with no columns is only the buttons: the range is kept', () => {
    const { sheet, warnings } = read('<autoFilter ref="B2:C9"/>');
    expect(sheet.autoFilter).toEqual({ range: { startRow: 1, startCol: 1, endRow: 8, endCol: 2 }, columns: [] });
    expect(warnings).toEqual([]);
  });

  it('a range given as one cell is a range of one cell', () => {
    expect(read('<autoFilter ref="B2"/>').sheet.autoFilter?.range).toEqual({ startRow: 1, startCol: 1, endRow: 1, endCol: 1 });
  });

  it('reads only the first autoFilter element (a repeated ref is read once, and the repeat is not read for its children)', () => {
    const { sheet } = read(
      af(col(0, '<filters><filter val="first"/></filters>'), 'A1:B2') + af(col(1, '<filters><filter val="second"/></filters>'), 'C1:D2')
    );
    expect(sheet.autoFilter).toEqual({ range: { startRow: 0, startCol: 0, endRow: 1, endCol: 1 }, columns: [{ column: 0, criteria: { kind: 'values', values: ['first'] } }] });
  });

  it('a second autoFilter after one with an invalid ref is not read either', () => {
    const { sheet } = read('<autoFilter ref="bad"/>' + af(col(0, '<filters><filter val="a"/></filters>'), 'A1:B2'));
    expect(sheet.autoFilter).toBeUndefined();
  });

  it('elements that are not filter columns in the autoFilter are ignored', () => {
    const { sheet, warnings } = read(af('<mystery><filters><filter val="a"/></filters></mystery><extLst><ext uri="x"/></extLst>' + col(0, '<filters><filter val="b"/></filters>')));
    expect(sheet.autoFilter?.columns).toEqual([{ column: 0, criteria: { kind: 'values', values: ['b'] } }]);
    expect(warnings).toEqual([]);
  });

  it('a sheet with no autoFilter has none', () => {
    const { sheet, warnings } = read('');
    expect(sheet.autoFilter).toBeUndefined();
    expect(sheet.sortState).toBeUndefined();
    expect(warnings).toEqual([]);
  });
});

describe('sortState', () => {
  const cond = (ref: string, attrs = '') => `<sortCondition ref="${ref}"${attrs}/>`;
  const sort = (ref: string, conds: string, attrs = '') => `<sortState ref="${ref}"${attrs}>${conds}</sortState>`;

  it('reads the sort of the sheet', () => {
    const { sheet, warnings } = read(sort('A2:D9', cond('B2:B9', ' descending="1"') + cond('C2:C9')));
    expect(warnings).toEqual([]);
    expect(sheet.sortState).toEqual({
      range: { startRow: 1, startCol: 0, endRow: 8, endCol: 3 },
      conditions: [{ column: 1, descending: true }, { column: 2 }],
    });
  });

  it('reads the sort inside the autoFilter', () => {
    const { sheet } = read(af(col(0, '<filters><filter val="a"/></filters>') + sort('A2:D5', cond('D2:D5', ' descending="true"'))));
    expect(sheet.sortState).toEqual({ range: { startRow: 1, startCol: 0, endRow: 4, endCol: 3 }, conditions: [{ column: 3, descending: true }] });
    expect(sheet.autoFilter?.columns).toHaveLength(1);
  });

  it('the one inside the autoFilter wins when both are there, and the sheet one is used with no autoFilter', () => {
    const inner = af(sort('A2:D5', cond('B2:B5')));
    const outer = sort('A2:D9', cond('C2:C9'));
    expect(read(inner + outer).sheet.sortState?.conditions).toEqual([{ column: 1 }]);
    expect(read(outer).sheet.sortState?.conditions).toEqual([{ column: 2 }]);
    // an autoFilter with no usable sort of its own: the sheet one is used
    expect(read(af('') + outer).sheet.sortState?.conditions).toEqual([{ column: 2 }]);
    // an autoFilter with a bad ref is no filter: the sheet's sort counts
    expect(read(`<autoFilter ref="bad">${sort('A2:D5', cond('B2:B5'))}</autoFilter>` + outer).sheet.sortState?.conditions).toEqual([{ column: 2 }]);
  });

  it('keeps the flags columnSort and caseSensitive, and sortBy, customList as flags of a condition', () => {
    const { sheet } = read(
      sort('A1:D9', cond('A1:A9', ' sortBy="cellColor"') + cond('B1:B9', ' sortBy="fontColor" descending="1"') + cond('C1:C9', ' sortBy="icon"') + cond('D1:D9', ' sortBy="value" customList="a,b,c"'), ' columnSort="1" caseSensitive="1"')
    );
    expect(sheet.sortState).toEqual({
      range: { startRow: 0, startCol: 0, endRow: 8, endCol: 3 },
      columnSort: true,
      caseSensitive: true,
      conditions: [{ column: 0, sortBy: 'cellColor' }, { column: 1, descending: true, sortBy: 'fontColor' }, { column: 2, sortBy: 'icon' }, { column: 3, customList: 'a,b,c' }],
    });
  });

  it('reads the colour of the differential format a sort by colour names, and the set and id of a sort by icon', () => {
    const sheet = colourOf(
      sort('A1:D9', cond('A1:A9', ' sortBy="cellColor" dxfId="0"') + cond('B1:B9', ' sortBy="fontColor" dxfId="1"') + cond('C1:C9', ' sortBy="cellColor" dxfId="7"') + cond('D1:D9', ' sortBy="icon" iconSet="3Arrows" iconId="2"'))
    );
    expect(sheet.sortState?.conditions).toEqual([
      { column: 0, sortBy: 'cellColor', color: '#ff0000' },
      { column: 1, sortBy: 'fontColor', color: '#00aa11' },
      { column: 2, sortBy: 'cellColor' },
      { column: 3, sortBy: 'icon', iconSet: '3Arrows', iconId: 2 },
    ]);
  });

  it.each([
    ['no set', ' sortBy="icon" iconId="1"'],
    ['a set that is not one', ' sortBy="icon" iconSet="9Stars" iconId="1"'],
    ['no id', ' sortBy="icon" iconSet="3Arrows"'],
    ['an id past the set', ' sortBy="icon" iconSet="3Arrows" iconId="3"'],
    ['a negative id', ' sortBy="icon" iconSet="3Arrows" iconId="-1"'],
  ])('reads a sort by icon with %s without a set and an id', (_why, attrs) => {
    expect(read(sort('A1:A9', cond('A1:A9', attrs))).sheet.sortState?.conditions).toEqual([{ column: 0, sortBy: 'icon' }]);
  });

  it('keeps a custom list of 255 characters and drops one of 256', () => {
    const sheet = read(sort('A1:B9', cond('A1:A9', ` customList="${'x'.repeat(255)}"`) + cond('B1:B9', ` customList="${'x'.repeat(256)}"`)));
    expect(sheet.sheet.sortState?.conditions).toEqual([{ column: 0, customList: 'x'.repeat(255) }]);
  });

  it('does not take a colour, an icon or a custom list from a condition of another kind, and drops a custom list over 255 characters', () => {
    const sheet = colourOf(sort('A1:D9', cond('A1:A9', ' dxfId="0" iconSet="3Arrows" iconId="1"') + cond('B1:B9', ` customList="${'x'.repeat(256)}"`) + cond('C1:C9', ' sortBy="fontColor" iconSet="3Arrows" iconId="1" dxfId="1"')));
    expect(sheet.sortState?.conditions).toEqual([{ column: 0 }, { column: 2, sortBy: 'fontColor', color: '#00aa11' }]);
  });

  it('an empty customList is no custom list; false flags are not set', () => {
    const { sheet } = read(sort('A1:A9', cond('A1:A9', ' customList="" descending="0"'), ' columnSort="0" caseSensitive="false"'));
    expect(sheet.sortState).toEqual({ range: { startRow: 0, startCol: 0, endRow: 8, endCol: 0 }, conditions: [{ column: 0 }] });
  });

  it('reads the first sortState of the sheet and the first of the autoFilter only', () => {
    const { sheet } = read(
      af(sort('A2:D5', cond('A2:A5')) + sort('A2:D5', cond('B2:B5'))) + sort('A2:D9', cond('C2:C9')) + sort('A2:D9', cond('D2:D9'))
    );
    expect(sheet.sortState?.conditions).toEqual([{ column: 0 }]);
    expect(read(sort('A2:D9', cond('C2:C9')) + sort('A2:D9', cond('D2:D9'))).sheet.sortState?.conditions).toEqual([{ column: 2 }]);
  });

  it('a sort with no usable condition is not kept', () => {
    expect(read(sort('A1:A9', '')).sheet.sortState).toBeUndefined();
    expect(read(sort('A1:A9', cond('bad'))).sheet.sortState).toBeUndefined();
  });

  it.each([
    ['an invalid ref', cond('zzz')],
    ['no ref', '<sortCondition/>'],
    ['a ref over several columns', cond('A1:B9')],
    ['an unknown sortBy', cond('A1:A9', ' sortBy="smell"')],
    ['sortBy __proto__', cond('A1:A9', ' sortBy="__proto__"')],
    ['sortBy constructor', cond('A1:A9', ' sortBy="constructor"')],
  ])('counts a condition with %s as invalid and keeps the others', (_why, bad) => {
    const { sheet, warnings } = read(sort('A1:D9', bad + cond('B1:B9')));
    expect(sheet.sortState?.conditions).toEqual([{ column: 1 }]);
    expect(invalidCount(warnings)).toBe(1);
  });

  it('keeps 64 conditions and counts the rest as invalid', () => {
    const conds = Array.from({ length: 70 }, (_, i) => cond(`${String.fromCharCode(65 + (i % 26))}1:${String.fromCharCode(65 + (i % 26))}9`)).join('');
    const { sheet, warnings } = read(sort('A1:Z9', conds));
    expect(sheet.sortState?.conditions).toHaveLength(64);
    expect(invalidCount(warnings)).toBe(6);
  });

  it('a sortState with an invalid ref is counted, and its conditions are not read', () => {
    const { sheet, warnings } = read(sort('bad', cond('A1:A9')));
    expect(sheet.sortState).toBeUndefined();
    expect(invalidCount(warnings)).toBe(1);
  });

  it('a sortCondition outside a sortState is not a condition', () => {
    expect(read(`<sortCondition ref="A1:A9"/>`).sheet.sortState).toBeUndefined();
    expect(read(af(cond('A1:A9'))).sheet.sortState).toBeUndefined();
  });
});

describe('the budget (maxFilterItems)', () => {
  const values = (n: number, prefix = 'v') => `<filters>${Array.from({ length: n }, (_, i) => `<filter val="${prefix}${i}"/>`).join('')}</filters>`;

  it('keeps items up to the budget; the column that lost some is dropped and the filter is incomplete', () => {
    const { sheet, warnings } = read(af(col(0, values(2)) + col(1, values(5)) + col(2, values(1))), { maxFilterItems: 4 });
    // the first column takes 2, the second takes 2 and is cut at the third, the third has nothing left
    expect(sheet.autoFilter?.columns.map((c) => c.column)).toEqual([0]);
    expect(sheet.autoFilter?.incomplete).toBe(true);
    expect(warnings.some((w) => /maxFilterItems \(4, for the workbook\)/.test(w))).toBe(true);
  });

  it('an exact fit is complete', () => {
    const { sheet, warnings } = read(af(col(0, values(3))), { maxFilterItems: 3 });
    expect(sheet.autoFilter?.columns).toHaveLength(1);
    expect(sheet.autoFilter?.incomplete).toBeUndefined();
    expect(warnings).toEqual([]);
  });

  it('date groups, comparisons and sort conditions draw on the same budget', () => {
    const group = '<dateGroupItem year="2024" dateTimeGrouping="year"/>';
    expect(read(af(col(0, `<filters>${group}${group}</filters>`)), { maxFilterItems: 1 }).sheet.autoFilter).toMatchObject({ columns: [], incomplete: true });
    expect(read(af(col(0, '<customFilters><customFilter val="1"/><customFilter val="2"/></customFilters>')), { maxFilterItems: 1 }).sheet.autoFilter).toMatchObject({ columns: [], incomplete: true });
    const { sheet, warnings } = read('<sortState ref="A1:C9"><sortCondition ref="A1:A9"/><sortCondition ref="B1:B9"/><sortCondition ref="C1:C9"/></sortState>', { maxFilterItems: 2 });
    expect(sheet.sortState?.conditions).toEqual([{ column: 0 }, { column: 1 }]);
    expect(warnings.some((w) => /maxFilterItems/.test(w))).toBe(true);
  });

  it('a value that is not valid does not use the budget', () => {
    const { sheet } = read(af(col(0, `<filters><filter val="${'a'.repeat(300)}"/></filters>`) + col(1, values(1))), { maxFilterItems: 1 });
    expect(sheet.autoFilter?.columns.map((c) => c.column)).toEqual([1]);
  });

  it('is shared by the sheets that share the budget', () => {
    const budget = readBudget({ ...DEFAULT_IMPORT_LIMITS, maxFilterItems: 3 });
    const warnings: string[] = [];
    const run = (name: string) =>
      readSheet(
        `<worksheet ${MAIN_NS}><sheetData/>${af(col(0, values(2)))}</worksheet>`,
        { name, sheetId: 1, state: 'visible', relId: 'rId1', kind: 'worksheet', part: 'xl/worksheets/sheet1.xml', rels: [], commentParts: { threadedComments: [] } },
        { styles: parseStyles(el(`<styleSheet ${MAIN_NS}/>`), DEFAULT_THEME_COLORS), sharedStrings: [], colors: { themeColors: DEFAULT_THEME_COLORS }, budget, warn: (m) => warnings.push(m) }
      );
    expect(run('One').autoFilter?.columns).toHaveLength(1);
    expect(run('Two').autoFilter).toMatchObject({ columns: [], incomplete: true });
    expect(budget.loss.items()).toEqual([expect.objectContaining({ id: 'xlsx.package.sizeLimit', label: 'filter value(s) and sort condition(s) left out', count: 1, where: ['Two'] })]);
  });

  it('is a limit-loss item of the package reader, with the id and the limit option named', async () => {
    const items = Array.from({ length: 10 }, (_, i) => `<filter val="v${i}"/>`).join('');
    const sheetXml = `<worksheet ${MAIN_NS}><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><autoFilter ref="A1:A2"><filterColumn colId="0"><filters>${items}</filters></filterColumn></autoFilter></worksheet>`;
    const zip = new JSZip();
    zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>');
    zip.file('_rels/.rels', relsXml([['rId1', 'officeDocument', 'xl/workbook.xml']]));
    zip.file('xl/workbook.xml', `<workbook ${MAIN_NS} ${REL_NS}><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`);
    zip.file('xl/_rels/workbook.xml.rels', relsXml([['rId1', 'worksheet', 'worksheets/sheet1.xml']]));
    zip.file('xl/worksheets/sheet1.xml', sheetXml);
    const bytes = await zip.generateAsync({ type: 'uint8array' });

    const cut = await importXlsx(bytes, { limits: { maxFilterItems: 4 } });
    expect(cut.sheets[0].autoFilter).toMatchObject({ columns: [], incomplete: true });
    expect(cut.limitLoss).toEqual([
      expect.objectContaining({ id: 'xlsx.package.sizeLimit', label: 'filter value(s) and sort condition(s) left out', count: 6, where: ['S'] }),
    ]);
    expect(cut.limitLoss?.[0].effect).toMatch(/^lost: .*maxFilterItems \(4\).*raise it with the `limits` option/);
    expect(cut.warnings.filter((w) => /maxFilterItems/.test(w))).toHaveLength(1);

    const whole = await importXlsx(bytes);
    expect(whole.sheets[0].autoFilter?.columns[0].criteria).toMatchObject({ kind: 'values' });
    expect(whole.limitLoss).toEqual([]);
  });
});

describe('hostile values', () => {
  it('keeps __proto__, constructor and toString as plain filter values and does not touch the prototypes', () => {
    const values = ['__proto__', 'constructor', 'toString', 'hasOwnProperty', 'prototype'].map((v) => `<filter val="${v}"/>`).join('');
    const { sheet, warnings } = read(af(col(0, `<filters>${values}</filters>`)));
    expect(warnings).toEqual([]);
    expect((sheet.autoFilter?.columns[0].criteria as { values: string[] }).values).toEqual(['__proto__', 'constructor', 'toString', 'hasOwnProperty', 'prototype']);
    expect(Object.getPrototypeOf(sheet.autoFilter)).toBe(Object.prototype);
    expect(({} as Record<string, unknown>).polluted).toBeUndefined();
    expect(Object.keys(Object.prototype)).toEqual([]);
  });

  it('attributes named __proto__ and constructor on the filter elements are ignored', () => {
    const { sheet } = read(
      `<autoFilter ref="A1:B2" __proto__="x" constructor="y"><filterColumn colId="0" __proto__="z" toString="t"><filters __proto__="1" blank="1"><filter __proto__="q" val="a"/></filters></filterColumn><sortState ref="A1:B2" __proto__="x"><sortCondition __proto__="y" ref="A1:A2"/></sortState></autoFilter>`
    );
    expect(sheet.autoFilter?.columns).toEqual([{ column: 0, criteria: { kind: 'values', values: ['a'], blank: true } }]);
    expect(sheet.sortState?.conditions).toEqual([{ column: 0 }]);
    expect(Object.keys(sheet.autoFilter as object).sort()).toEqual(['columns', 'range']);
    expect(({} as Record<string, unknown>).y).toBeUndefined();
  });

  it('hostile names as custom values and as numbers are values, not behaviour', () => {
    expect(criteriaOf('<customFilters><customFilter operator="equal" val="__proto__"/></customFilters>')).toEqual({ kind: 'custom', items: [{ operator: 'equal', value: '__proto__' }] });
  });

  it('very large numbers in attributes are invalid or kept as numbers, never a crash', () => {
    expect(criteriaOf('<top10 val="1e308"/>')).toMatchObject({ kind: 'top10', value: 1e308 });
    expect(one('<dateGroupItem year="99999999999" dateTimeGrouping="year"/>').sheet.autoFilter).toBeDefined();
    const { sheet } = read(af(col(0, `<filters><dateGroupItem year="${'9'.repeat(400)}" dateTimeGrouping="year"/></filters>`)));
    expect(sheet.autoFilter).toMatchObject({ columns: [], incomplete: true });
  });
});

describe('autoFilter: the scan budget', () => {
  it('counts the children of the filter against maxScannedElements: the scan stops there, with the warning of the sheet reader', () => {
    // the sheet's cell, then more elements than the budget has left
    const { warnings } = read(af(col(0, '<filters><filter val="a"/><filter val="b"/><filter val="c"/><filter val="d"/></filters>')), { maxScannedElements: 3 });
    expect(warnings.some((w) => /maxScannedElements/.test(w))).toBe(true);
  });
});
