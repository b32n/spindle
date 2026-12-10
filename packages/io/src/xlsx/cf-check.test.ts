import data from './schema/attributes.json';
import type { SchemaData } from './schema/xsd-attributes';
import { cfRuleProblem } from './cf-check';
import { CF_ICON_SETS, CF_TEXT_TYPES, CF_TIME_PERIODS, CF_VALUE_TYPES } from './cf-values';
import { parseRuleXml } from './cf-keep';

// The check of one `cfRule` against the schema (CT_CfRule and what it holds): what the writer applies to a rule kept as written and the validator to every rule written. Its attribute lists and enumerations are
// compared with the allow-list made from the schema.

const MAIN = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';
const problem = (xml: string): string | undefined => cfRuleProblem(parseRuleXml(xml.replace('<cfRule', `<cfRule ${MAIN}`)));
const SCHEMA = data as unknown as SchemaData;
type Entry = { a: Record<string, { r?: boolean; v: { k: string; e?: string[]; lo?: number; hi?: number } }>; c: Record<string, string> };
const entry = (name: string): Entry => (SCHEMA.types as unknown as Record<string, Entry>)[name];

const SCALE = '<colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FF000000"/><color rgb="FF111111"/></colorScale>';
const BAR = '<dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF000000"/></dataBar>';
const SET = (name: string, n: number) => `<iconSet iconSet="${name}">${'<cfvo type="percent" val="0"/>'.repeat(n)}</iconSet>`;

describe('the rules it accepts', () => {
  it.each([
    ['cellIs', '<cfRule type="cellIs" priority="1" operator="equal"><formula>1</formula></cfRule>'],
    ['cellIs between', '<cfRule type="cellIs" priority="1" operator="between"><formula>1</formula><formula>2</formula></cfRule>'],
    ['expression', '<cfRule type="expression" priority="-1" dxfId="3" stopIfTrue="true"><formula>A1&gt;1</formula></cfRule>'],
    ['containsBlanks', '<cfRule type="containsBlanks" priority="1"><formula>1</formula></cfRule>'],
    ['top10', '<cfRule type="top10" priority="1" rank="3" percent="1" bottom="0"/>'],
    ['aboveAverage', '<cfRule type="aboveAverage" priority="1" aboveAverage="0" equalAverage="1" stdDev="-2"/>'],
    ['duplicateValues', '<cfRule type="duplicateValues" priority="1"/>'],
    ['uniqueValues', '<cfRule type="uniqueValues" priority="1"/>'],
    ['containsText', '<cfRule type="containsText" priority="1" operator="containsText" text="a"><formula>1</formula></cfRule>'],
    ['a text rule with no operator', '<cfRule type="endsWith" priority="1" text="a"><formula>1</formula></cfRule>'],
    ['timePeriod', '<cfRule type="timePeriod" priority="1" timePeriod="today"><formula>1</formula></cfRule>'],
    ['timePeriod with no formula', '<cfRule type="timePeriod" priority="1" timePeriod="today"/>'],
    ['colorScale', `<cfRule type="colorScale" priority="1">${SCALE}</cfRule>`],
    ['dataBar with its extension', `<cfRule type="dataBar" priority="1">${BAR.replace('<dataBar>', '<dataBar minLength="0" maxLength="100" showValue="0">')}<extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}"><any xmlns="urn:a"><deep/></any></ext></extLst></cfRule>`],
    ['iconSet', `<cfRule type="iconSet" priority="1">${SET('4Rating', 4)}</cfRule>`],
    ['iconSet with no name (3 icons)', `<cfRule type="iconSet" priority="1"><iconSet showValue="1" percent="0" reverse="true">${'<cfvo type="num" val="1" gte="0"><extLst/></cfvo>'.repeat(3)}</iconSet></cfRule>`],
    ['a rule of any content in its extension', '<cfRule type="duplicateValues" priority="1"><extLst><ext uri="x"><a><b c="d"/></a></ext></extLst></cfRule>'],
    ['an extension with white space around its element', '<cfRule type="duplicateValues" priority="1"><extLst><ext> <a/> </ext><ext uri="y"><b/></ext></extLst></cfRule>'],
  ])('%s', (_name, xml) => {
    expect(problem(xml)).toBeUndefined();
  });
});

describe('the rules it refuses', () => {
  it.each([
    ['not a cfRule', '<foo/>', /^<foo> is not a cfRule/],
    ['no priority', '<cfRule type="duplicateValues"/>', /has no priority/],
    ['an attribute outside the schema', '<cfRule type="duplicateValues" priority="1" foo="1"/>', /attribute foo is not one of <cfRule>/],
    ['a type outside ST_CfType', '<cfRule type="x" priority="1"/>', /type="x" is not a value the schema allows/],
    ['a priority that is not an int', '<cfRule type="duplicateValues" priority="1.5"/>', /priority="1.5"/],
    ['a boolean that is not one', '<cfRule type="duplicateValues" priority="1" stopIfTrue="yes"/>', /stopIfTrue="yes"/],
    ['an operator outside the enumeration', '<cfRule type="cellIs" priority="1" operator="x"><formula>1</formula></cfRule>', /operator="x"/],
    ['a rank past an unsigned int', '<cfRule type="top10" priority="1" rank="4294967296"/>', /rank=/],
    ['a negative dxfId', '<cfRule type="duplicateValues" priority="1" dxfId="-1"/>', /dxfId="-1"/],
    ['a child outside the schema', '<cfRule type="duplicateValues" priority="1"><weird/></cfRule>', /<weird> is not a child of <cfRule>/],
    ['a child of another namespace', '<cfRule type="duplicateValues" priority="1" xmlns:z="urn:z"><z:formula/></cfRule>', /<formula> is not a child of <cfRule>/],
    ['children out of order', `<cfRule type="expression" priority="1"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF000000"/></dataBar><formula>1</formula></cfRule>`, /<formula> is out of order in <cfRule>/],
    ['four formulas', '<cfRule type="expression" priority="1"><formula>1</formula><formula>1</formula><formula>1</formula><formula>1</formula></cfRule>', /has 4 <formula> \(0 to 3 allowed\)/],
    ['two colour scales', `<cfRule type="colorScale" priority="1">${SCALE}${SCALE}</cfRule>`, /has 2 <colorScale>/],
    ['a colour scale of one threshold', '<cfRule type="colorScale" priority="1"><colorScale><cfvo type="min"/><color rgb="FF000000"/><color rgb="FF000000"/></colorScale></cfRule>', /has 1 <cfvo> \(2 or more allowed\)/],
    ['a colour scale with more thresholds than colours', '<cfRule type="colorScale" priority="1"><colorScale><cfvo type="min"/><cfvo type="max"/><cfvo type="max"/><color rgb="FF000000"/><color rgb="FF000000"/></colorScale></cfRule>', /as many colours as thresholds/],
    ['a colour scale with an attribute', '<cfRule type="colorScale" priority="1"><colorScale a="1"><cfvo type="min"/><cfvo type="max"/><color/><color/></colorScale></cfRule>', /attribute a is not one of <colorScale>/],
    ['a data bar with three thresholds', '<cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"/><cfvo type="max"/><cfvo type="max"/><color rgb="FF000000"/></dataBar></cfRule>', /has 3 <cfvo> \(2 allowed\)/],
    ['a data bar with no colour', '<cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"/><cfvo type="max"/></dataBar></cfRule>', /has 0 <color> \(1 allowed\)/],
    ['a data bar length past an unsigned int', `<cfRule type="dataBar" priority="1">${BAR.replace('<dataBar>', '<dataBar minLength="-1">')}</cfRule>`, /minLength="-1"/],
    ['an icon set outside the 17', `<cfRule type="iconSet" priority="1">${SET('3Stars', 3)}</cfRule>`, /iconSet="3Stars"/],
    ['an icon set of the wrong number of thresholds', `<cfRule type="iconSet" priority="1">${SET('5Arrows', 4)}</cfRule>`, /an icon set of 5 icons has 4 threshold/],
    ['an icon set with one threshold', `<cfRule type="iconSet" priority="1">${SET('3Arrows', 1)}</cfRule>`, /has 1 <cfvo> \(2 or more allowed\)/],
    ['a threshold with no type', `<cfRule type="dataBar" priority="1"><dataBar><cfvo/><cfvo type="max"/><color rgb="FF000000"/></dataBar></cfRule>`, /<cfvo> has no type/],
    ['a threshold type outside ST_CfvoType', `<cfRule type="dataBar" priority="1"><dataBar><cfvo type="autoMin"/><cfvo type="max"/><color rgb="FF000000"/></dataBar></cfRule>`, /type="autoMin"/],
    ['a threshold with two extension lists', `<cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"><extLst/><extLst/></cfvo><cfvo type="max"/><color rgb="FF000000"/></dataBar></cfRule>`, /has 2 <extLst> \(0 to 1 allowed\)/],
    ['a colour with a bad tint', `<cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"/><cfvo type="max"/><color tint="x"/></dataBar></cfRule>`, /tint="x"/],
    ['a colour whose rgb is not eight hexadecimal digits (ST_UnsignedIntHex)', `<cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="red"/></dataBar></cfRule>`, /rgb="red"/],
    ['a colour whose rgb has six digits', `<cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF00FF"/></dataBar></cfRule>`, /rgb="FF00FF"/],
    ['a colour whose rgb has nine digits', `<cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF0000000"/></dataBar></cfRule>`, /rgb="FF0000000"/],
    ['a colour with a child', `<cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"/><cfvo type="max"/><color><x/></color></dataBar></cfRule>`, /<x> is not a child of <color>/],
    ['a formula with a child', '<cfRule type="expression" priority="1"><formula><x/></formula></cfRule>', /<x> is not a child of <formula>/],
    ['an extension list with a child that is not an ext', '<cfRule type="duplicateValues" priority="1"><extLst><x/></extLst></cfRule>', /<x> is not a child of <extLst>/],
    ['an extension with two children', '<cfRule type="duplicateValues" priority="1"><extLst><ext uri="u"><a/><b/></ext></extLst></cfRule>', /an <ext> has one child element, no text and no attribute but uri/],
    ['an extension with no child', '<cfRule type="duplicateValues" priority="1"><extLst><ext uri="u"/></extLst></cfRule>', /an <ext> has one child element/],
    ['an extension with text', '<cfRule type="duplicateValues" priority="1"><extLst><ext uri="u">text<a/></ext></extLst></cfRule>', /an <ext> has one child element/],
    ['an extension with an attribute', '<cfRule type="duplicateValues" priority="1"><extLst><ext uri="u" foo="1"><a/></ext></extLst></cfRule>', /an <ext> has one child element/],
    ['an extension list with an attribute', '<cfRule type="duplicateValues" priority="1"><extLst a="1"/></cfRule>', /attribute a is not one of <extLst>/],
    ['no type', '<cfRule priority="1"/>', /^cfRule: no type/],
    ['a cellIs with no operator', '<cfRule type="cellIs" priority="1"><formula>1</formula></cfRule>', /needs a comparison operator/],
    ['a cellIs with a text operator', '<cfRule type="cellIs" priority="1" operator="beginsWith"><formula>1</formula></cfRule>', /needs a comparison operator/],
    ['a cellIs between with one formula', '<cfRule type="cellIs" priority="1" operator="between"><formula>1</formula></cfRule>', /operator between has 1 formula/],
    ['an expression with no formula', '<cfRule type="expression" priority="1"/>', /has 0 formula\(s\), one is needed/],
    ['a containsErrors with two formulas', '<cfRule type="containsErrors" priority="1"><formula>1</formula><formula>2</formula></cfRule>', /has 2 formula\(s\), one is needed/],
    ['a top10 with no rank', '<cfRule type="top10" priority="1"/>', /has no rank/],
    ['a text rule with no text', '<cfRule type="beginsWith" priority="1"><formula>1</formula></cfRule>', /has no text/],
    ['a text rule with an empty text', '<cfRule type="beginsWith" priority="1" text=""><formula>1</formula></cfRule>', /has no text/],
    ['a text rule with another operator', '<cfRule type="endsWith" priority="1" text="a" operator="beginsWith"><formula>1</formula></cfRule>', /has the operator beginsWith/],
    ['a text rule with two formulas', '<cfRule type="endsWith" priority="1" text="a"><formula>1</formula><formula>2</formula></cfRule>', /has 2 formula\(s\)/],
    ['a timePeriod with no period', '<cfRule type="timePeriod" priority="1"/>', /has no timePeriod/],
    ['a colorScale rule with no scale', '<cfRule type="colorScale" priority="1"/>', /has no colorScale/],
    ['a dataBar rule with no bar', '<cfRule type="dataBar" priority="1"/>', /has no dataBar/],
    ['an iconSet rule with no set', '<cfRule type="iconSet" priority="1"/>', /has no iconSet/],
  ])('%s', (_name, xml, pattern) => {
    expect(problem(xml)).toMatch(pattern);
  });

  it('refuses what is not XML (no element)', () => {
    expect(cfRuleProblem(parseRuleXml(''))).toBe('it is not XML');
  });

  it('reads names of the prototype as names (an attribute, a child)', () => {
    expect(problem('<cfRule type="duplicateValues" priority="1" __proto__="1"/>')).toMatch(/attribute __proto__ is not one of/);
    expect(problem('<cfRule type="duplicateValues" priority="1" constructor="1"/>')).toMatch(/attribute constructor is not one of/);
    expect(problem('<cfRule type="duplicateValues" priority="1"><toString/></cfRule>')).toMatch(/<toString> is not a child/);
    expect(problem('<cfRule type="__proto__" priority="1"/>')).toMatch(/type="__proto__"/);
  });
});

describe('it agrees with the schema', () => {
  it('has the attributes and the enumerations of CT_CfRule, CT_DataBar, CT_IconSet and CT_Cfvo (an element it accepts with every attribute the schema lists, none outside)', () => {
    for (const attribute of Object.keys(entry('m:CT_CfRule').a)) {
      const rule = entry('m:CT_CfRule').a[attribute].v;
      const sample = rule.k === 'bool' ? '1' : rule.k === 'int' ? '1' : rule.k === 'enum' ? (rule.e as string[])[0] : 'a';
      // (an attribute alone, on a rule that has what its type needs: only the one under test can be the problem)
      const type = attribute === 'type' ? sample : 'duplicateValues';
      const tail = type === 'cellIs' ? ' operator="equal"><formula>1</formula></cfRule>' : '/>';
      const xml = `<cfRule type="${type}" priority="1"${attribute === 'type' || attribute === 'priority' ? '' : ` ${attribute}="${sample}"`}${tail}`;
      if (type === 'cellIs') expect(problem(xml)).toBeUndefined();
      else if (attribute === 'type') expect(String(problem(`<cfRule priority="1" type="${sample}"/>`))).not.toMatch(/is not a value the schema allows|is not one of/);
      else expect(String(problem(xml))).not.toMatch(/is not a value the schema allows|attribute .* is not one of/);
    }
    for (const value of entry('m:CT_CfRule').a.type.v.e as string[]) expect(String(problem(`<cfRule type="${value}" priority="1"/>`))).not.toMatch(/type=".*" is not a value/);
    expect(Object.keys(entry('m:CT_CfRule').a).sort()).toEqual(['aboveAverage', 'bottom', 'dxfId', 'equalAverage', 'operator', 'percent', 'priority', 'rank', 'stdDev', 'stopIfTrue', 'text', 'timePeriod', 'type']);
    expect(Object.keys(entry('m:CT_DataBar').a).sort()).toEqual(['maxLength', 'minLength', 'showValue']);
    expect(Object.keys(entry('m:CT_IconSet').a).sort()).toEqual(['iconSet', 'percent', 'reverse', 'showValue']);
    expect(Object.keys(entry('m:CT_Cfvo').a).sort()).toEqual(['gte', 'type', 'val']);
    expect(Object.keys(entry('m:CT_Color').a).sort()).toEqual(['auto', 'indexed', 'rgb', 'theme', 'tint']);
    expect(Object.keys(entry('m:CT_CfRule').c).sort()).toEqual(['m:colorScale', 'm:dataBar', 'm:extLst', 'm:formula', 'm:iconSet']);
    expect(Object.keys(entry('m:CT_ColorScale').c).sort()).toEqual(['m:cfvo', 'm:color']);
    expect(Object.keys(entry('m:CT_DataBar').c).sort()).toEqual(['m:cfvo', 'm:color']);
    expect(Object.keys(entry('m:CT_IconSet').c)).toEqual(['m:cfvo']);
    expect(Object.keys(entry('m:CT_Cfvo').c)).toEqual(['m:extLst']);
    expect(entry('m:CT_CfRule').a.priority.r).toBe(true);
    expect(entry('m:CT_Cfvo').a.type.r).toBe(true);
  });

  it('accepts every value of the enumerations and the numbers of icons of the 17 sets', () => {
    for (const period of CF_TIME_PERIODS) expect(problem(`<cfRule type="timePeriod" priority="1" timePeriod="${period}"/>`)).toBeUndefined();
    for (const type of CF_VALUE_TYPES) expect(problem(`<cfRule type="dataBar" priority="1"><dataBar><cfvo type="${type}"/><cfvo type="max"/><color rgb="FF000000"/></dataBar></cfRule>`)).toBeUndefined();
    for (const [name, count] of CF_ICON_SETS) expect(problem(`<cfRule type="iconSet" priority="1">${SET(name, count)}</cfRule>`)).toBeUndefined();
    for (const type of CF_TEXT_TYPES.keys()) expect(problem(`<cfRule type="${type}" priority="1" text="a"><formula>1</formula></cfRule>`)).toBeUndefined();
  });
});
