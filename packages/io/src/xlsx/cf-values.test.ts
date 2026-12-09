import data from './schema/attributes.json';
import type { SchemaData } from './schema/xsd-attributes';
import {
  CF_COMPARISONS,
  CF_ICON_SETS,
  CF_MODELLED_ATTRIBUTES,
  CF_TEXT_TYPES,
  CF_TIME_PERIODS,
  CF_VALUE_TYPES,
  CF_FORMULA_TYPES,
  CF_GUID,
  CF_OWN_ATTRIBUTES,
  cellName,
  quoteText,
  readStartTag,
  rewriteStartTag,
  textRuleFormula,
  timePeriodFormula,
  xsdInteger,
} from './cf-values';

// The lists of cf-values.ts are the schema's: they are compared with the allow-list made from it (schema/attributes.json), the one that checks every package the writer makes.

const SCHEMA = data as unknown as SchemaData;
const typeOf = (name: string) => (SCHEMA.types as unknown as Record<string, { a: Record<string, { v: { k: string; e?: string[] } }> }>)[name];
const enumOf = (type: string, attribute: string): string[] => typeOf(type).a[attribute].v.e as string[];

describe('the lists agree with the schema', () => {
  it('ST_ConditionalFormattingOperator: the comparisons and the four text operators are all of it', () => {
    const all = enumOf('m:CT_CfRule', 'operator');
    expect([...CF_COMPARISONS, ...[...CF_TEXT_TYPES.values()].map((t) => t.operator)].sort()).toEqual([...all].sort());
  });

  it('ST_CfType: every type has its modelled attributes, and the formula-only and text types are types of the schema', () => {
    const types = enumOf('m:CT_CfRule', 'type');
    expect([...CF_MODELLED_ATTRIBUTES.keys()].sort()).toEqual([...types].sort());
    for (const type of [...CF_FORMULA_TYPES, ...CF_TEXT_TYPES.keys()]) expect(types).toContain(type);
    const attributes = Object.keys(typeOf('m:CT_CfRule').a);
    for (const modelled of CF_MODELLED_ATTRIBUTES.values()) for (const name of modelled) expect(attributes).toContain(name);
    for (const own of CF_OWN_ATTRIBUTES) expect(attributes).toContain(own);
  });

  it('ST_TimePeriod, ST_CfvoType and ST_IconSetType', () => {
    expect([...CF_TIME_PERIODS].sort()).toEqual([...enumOf('m:CT_CfRule', 'timePeriod')].sort());
    expect([...CF_VALUE_TYPES].sort()).toEqual([...enumOf('m:CT_Cfvo', 'type')].sort());
    expect([...CF_ICON_SETS.keys()].sort()).toEqual([...enumOf('m:CT_IconSet', 'iconSet')].sort());
    // (the number of icons of a set is the digit its name starts with)
    for (const [name, count] of CF_ICON_SETS) expect(count).toBe(Number(name[0]));
  });
});

describe('xsdInteger', () => {
  it('reads whole numbers in digits within a range, nothing else', () => {
    expect(xsdInteger('5', 0, 10)).toBe(5);
    expect(xsdInteger('-5', -10, 10)).toBe(-5);
    expect(xsdInteger('+5', 0, 10)).toBe(5);
    expect(xsdInteger('11', 0, 10)).toBeUndefined();
    expect(xsdInteger('-1', 0, 10)).toBeUndefined();
    for (const bad of [undefined, '', ' 5', '5 ', '5.0', '1e2', '0x1', 'x', '12345678901']) expect(xsdInteger(bad, -1e12, 1e12)).toBeUndefined();
  });
});

describe('cellName and quoteText', () => {
  it('names a 0-based cell and quotes a text for a formula', () => {
    expect(cellName(0, 0)).toBe('A1');
    expect(cellName(9, 25)).toBe('Z10');
    expect(cellName(0, 26)).toBe('AA1');
    expect(cellName(1_048_575, 16_383)).toBe('XFD1048576');
    expect(quoteText('a"b""c')).toBe('"a""b""""c"');
  });
});

describe('the formulas of the text and time rules', () => {
  it('make a text rule\'s formula for each match', () => {
    expect(textRuleFormula('contains', 'a', 'A1')).toBe('NOT(ISERROR(SEARCH("a",A1)))');
    expect(textRuleFormula('notContains', 'a', 'A1')).toBe('ISERROR(SEARCH("a",A1))');
    expect(textRuleFormula('beginsWith', 'a', 'A1')).toBe('LEFT(A1,LEN("a"))="a"');
    expect(textRuleFormula('endsWith', 'a', 'A1')).toBe('RIGHT(A1,LEN("a"))="a"');
  });

  it('make a formula for each period, with the anchor in it, and the names of functions the editor knows', () => {
    const forms = [...CF_TIME_PERIODS].map((p) => timePeriodFormula(p as 'today', 'C7'));
    expect(new Set(forms).size).toBe(CF_TIME_PERIODS.size);
    for (const form of forms) {
      expect(form).toContain('C7');
      expect(form).toMatch(/^[A-Z][A-Z]*\(/);
      expect(form.length).toBeLessThan(200);
    }
    expect(timePeriodFormula('today', 'B2')).toBe('FLOOR(B2,1)=TODAY()');
  });
});

describe('GUID', () => {
  it('is a GUID in braces, in either case', () => {
    expect(CF_GUID.test('{E1B1C2D3-0001-4A00-8000-000000000001}')).toBe(true);
    expect(CF_GUID.test('{e1b1c2d3-0001-4a00-8000-000000000001}')).toBe(true);
    for (const bad of ['E1B1C2D3-0001-4A00-8000-000000000001', '{E1B1C2D3-0001-4A00-8000-00000000000}', '{E1B1C2D3-0001-4A00-8000-00000000000G}', '{E1B1C2D3-0001-4A00-8000-000000000001}x', '', '{}']) expect(CF_GUID.test(bad)).toBe(false);
  });
});

describe('the start tag of a rule kept as written', () => {
  it('reads the name, the attributes as written (any quotes) and the rest', () => {
    expect(readStartTag(`<x:cfRule  a = "1"\tb='2' xmlns:x="u"/>`)).toEqual({
      name: 'x:cfRule',
      attrs: [{ name: 'a', text: 'a = "1"' }, { name: 'b', text: "b='2'" }, { name: 'xmlns:x', text: 'xmlns:x="u"' }],
      selfClosing: true,
      rest: '',
    });
    expect(readStartTag('<a><b/></a>')).toEqual({ name: 'a', attrs: [], selfClosing: false, rest: '<b/></a>' });
    expect(readStartTag('<a x="1" ></a>')).toMatchObject({ selfClosing: false, rest: '</a>' });
    expect(readStartTag(`<a x="1"${' '.repeat(100)}/>`)).toMatchObject({ selfClosing: true, rest: '' });
  });

  it('is nothing for text that does not begin with a start tag of that form', () => {
    for (const bad of ['', 'text', '</a>', '<a x=1/>', '<a x="1"', '<a x>', '<!-- c --><a/>']) expect(readStartTag(bad)).toBeUndefined();
  });

  it('takes attributes out and puts attributes in, in place', () => {
    expect(rewriteStartTag('<cfRule  type="a" priority="3"   dxfId=\'1\' stopIfTrue="1"><formula>1</formula></cfRule>', CF_OWN_ATTRIBUTES, '')).toBe('<cfRule type="a"><formula>1</formula></cfRule>');
    expect(rewriteStartTag('<cfRule type="a"/>', CF_OWN_ATTRIBUTES, ' priority="2" dxfId="0"')).toBe('<cfRule type="a" priority="2" dxfId="0"/>');
    // (a prefixed attribute of the same local name is another attribute)
    expect(rewriteStartTag('<cfRule x:priority="1" priority="2"/>', CF_OWN_ATTRIBUTES, '')).toBe('<cfRule x:priority="1"/>');
    // (stable: the second time the text is the same)
    const once = rewriteStartTag('<cfRule   a="1"    priority="2"/>', CF_OWN_ATTRIBUTES, '');
    expect(rewriteStartTag(once, CF_OWN_ATTRIBUTES, '')).toBe(once);
    expect(rewriteStartTag('not a tag', CF_OWN_ATTRIBUTES, ' x="1"')).toBe('not a tag');
  });

  it('keeps the names of the prototype as names', () => {
    expect(rewriteStartTag('<cfRule __proto__="1" constructor="2" toString="3" priority="1"/>', CF_OWN_ATTRIBUTES, '')).toBe('<cfRule __proto__="1" constructor="2" toString="3"/>');
  });
});
