import { cfRawProblem, cfTreeProblem, parseRuleXml, withoutComments } from './cf-keep';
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
