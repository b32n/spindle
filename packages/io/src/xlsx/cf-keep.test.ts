import { cfRawProblem, cfTreeProblem, extLink, parseRuleXml, ruleExtras, withoutComments } from './cf-keep';
import { MAX_CF_RAW_CHARS } from './cf-values';

// The one predicate of what a rule kept as written must be (the reader, the writer and the loss detector all use it): the tree of the schema's check with the model's own attributes put right, and the text checks the writer makes.

const MAIN = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';
const FOUR = `<colorScale>${'<cfvo type="num" val="1"/>'.repeat(4)}${'<color rgb="FF000000"/>'.repeat(4)}</colorScale>`;
const rule = (attrs: string, inner = ''): string => `<cfRule ${MAIN} ${attrs}>${inner}</cfRule>`;

describe('cfTreeProblem', () => {
  it('has no problem with a rule the schema allows, whatever its own attributes (priority, dxfId, stopIfTrue) are, since the writer makes them again', () => {
    expect(cfTreeProblem(parseRuleXml(rule('type="colorScale"', FOUR)))).toBeUndefined();
    expect(cfTreeProblem(parseRuleXml(rule('type="colorScale" priority="x" dxfId="-3" stopIfTrue="maybe"', FOUR)))).toBeUndefined();
    expect(cfTreeProblem(parseRuleXml(rule('type="colorScale" priority="7"', FOUR)))).toBeUndefined();
  });

  it('names the problem of a rule it does not allow, and of no tree at all', () => {
    expect(cfTreeProblem(parseRuleXml(rule('type="futureKind" priority="1"')))).toMatch(/not a value the schema allows/);
    expect(cfTreeProblem(parseRuleXml(rule('type="top10" priority="1"')))).toBe('cfRule: a top10 rule has no rank');
    expect(cfTreeProblem(undefined)).toBe('it is not XML');
  });

  it('does not change the tree it is given', () => {
    const tree = parseRuleXml(rule('type="colorScale" priority="9" dxfId="1"', FOUR));
    expect(cfTreeProblem(tree)).toBeUndefined();
    expect(tree?.attrs.priority).toBe('9');
    expect(tree?.attrs.dxfId).toBe('1');
  });

  it('reads attribute names that are names of the prototype as names', () => {
    expect(cfTreeProblem(parseRuleXml(rule('type="colorScale" __proto__="x"', FOUR)))).toBe('cfRule: attribute __proto__ is not one of <cfRule>');
  });
});

describe('cfRawProblem', () => {
  it('has no problem with one valid element', () => {
    expect(cfRawProblem(rule('type="colorScale"', FOUR))).toBeUndefined();
  });

  it('refuses a text over the bound, a character XML cannot hold, markup that is not an element, an attribute with a prefix and an element the schema does not allow', () => {
    expect(cfRawProblem(rule('type="colorScale"', FOUR + ' '.repeat(MAX_CF_RAW_CHARS)))).toMatch(/is over 16384 characters/);
    expect(cfRawProblem(rule('type="colorScale"', `${FOUR}\u0001`))).toMatch(/character XML cannot hold/);
    expect(cfRawProblem(`<!DOCTYPE x>${rule('type="colorScale"', FOUR)}`)).toMatch(/^its original text has /);
    expect(cfRawProblem(rule('type="colorScale"', `${FOUR}<!-- c -->`))).toMatch(/not one element of XML/);
    expect(cfRawProblem(rule('type="colorScale" a:b="1" xmlns:a="urn:a"', FOUR))).toMatch(/attribute with a prefix on the rule/);
    expect(cfRawProblem(rule('type="futureKind"'))).toMatch(/^its original text is not valid: /);
  });
});

describe('withoutComments', () => {
  it('takes out every comment, and leaves a text with none or with one that is not closed as it is', () => {
    expect(withoutComments('<a><!-- 1 --><b/><!-- 2 --></a>')).toBe('<a><b/></a>');
    expect(withoutComments('<a/>')).toBe('<a/>');
    expect(withoutComments('<a><!-- never closed')).toBe('<a><!-- never closed');
    expect(withoutComments('<a><!-- 1 --><!-- never closed')).toBe('<a><!-- never closed');
  });
});

describe('extLink and ruleExtras', () => {
  const guid = '{E1B1C2D3-0001-4A00-8000-000000000001}';
  const link = `<ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:id>${guid}</x14:id></ext>`;
  const other = '<ext uri="{c}"><any a="1"/></ext>';

  it('extLink is the GUID of the link of a rule to its Excel 2010 twin, and nothing for any other extension', () => {
    const ext = (xml: string) => parseRuleXml(`<cfRule ${MAIN} type="duplicateValues" priority="1"><extLst>${xml}</extLst></cfRule>`)?.children[0].children[0];
    expect(extLink(ext(link) as never)).toBe(guid);
    expect(extLink(ext(other) as never)).toBeUndefined();
    expect(extLink(ext(link.replace('{B025', '{B026')) as never)).toBeUndefined();
    expect(extLink(ext(link.replace(guid, 'x')) as never)).toBeUndefined();
  });

  it('gives the attributes the type does not model and the namespace declarations, and the extensions but the link, as written', () => {
    const raw = `<cfRule xmlns:q="urn:q" ${MAIN} type="expression" priority="1" dxfId="2" stopIfTrue="1" percent="1"><formula>A1</formula><extLst>${other}${link}<ext uri="{d}"><x/></ext></extLst></cfRule>`;
    expect(ruleExtras(raw)).toEqual({ attrs: ' xmlns:q="urn:q" percent="1"', exts: [other, '<ext uri="{d}"><x/></ext>'] });
    // (a type with modelled attributes: they are the model's, not extras)
    expect(ruleExtras('<cfRule type="top10" priority="1" rank="3" percent="1" bottom="1" aboveAverage="0"/>')).toEqual({ attrs: ' aboveAverage="0"', exts: [] });
  });

  it('gives only the first extension list, nothing for a type it does not know the attributes of but the ones of the model, and nothing for text that is no element', () => {
    expect(ruleExtras(`<cfRule type="x" priority="1" foo="1"><extLst>${other}</extLst><extLst>${other}${other}</extLst></cfRule>`)).toEqual({ attrs: ' foo="1"', exts: [other] });
    expect(ruleExtras('<cfRule type="expression" priority="1" operator="lessThan" rank="9"/>', 'cellIs')).toEqual({ attrs: ' rank="9"', exts: [] });
    expect(ruleExtras('not xml')).toEqual({ attrs: '', exts: [] });
    expect(ruleExtras('<cfRule type="duplicateValues" priority="1"/>')).toEqual({ attrs: '', exts: [] });
  });
});
