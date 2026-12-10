import { strictElementProblem } from './strict-xml';

// One element of strict XML (the text a rule kept as written is written back as).

describe('strictElementProblem', () => {
  it.each([
    '<a/>',
    '<a b="1"/>',
    "<a b='1' c=\"2\"></a>",
    '<a b="x &amp; &lt;&gt; &quot;&apos; &#65; &#x41; &#10;">text &amp; more<b/><c d="1">t</c></a>',
    '<a xmlns:x="urn:x" x:b="1"><x:c/></a>',
    '<x:a xmlns:x="urn:x"><y:b xmlns:y="urn:y" y:c="1"/></x:a>',
    '<a xmlns="urn:a"><b xmlns=""/></a>',
    '<a xml:space="preserve"> </a>',
    '<a\n  b="1"\t/>',
    '<a b = "1" ></a >',
    '<a>>]]</a>',
  ])('accepts %j', (xml) => {
    expect(strictElementProblem(xml)).toBeUndefined();
  });

  it.each([
    ['text before', 'x<a/>', 'it does not begin with an element'],
    ['nothing', '', 'it does not begin with an element'],
    ['text after', '<a/>x', 'it has text outside the element'],
    ['a second element', '<a/><b/>', 'it has more than the one element'],
    ['a comment', '<a><!-- c --></a>', 'markup that is not an element'],
    ['a CDATA section', '<a><![CDATA[x]]></a>', 'markup that is not an element'],
    ['a document type', '<!DOCTYPE a><a/>', 'markup that is not an element'],
    ['a document type inside', '<a><!DOCTYPE a></a>', 'markup that is not an element'],
    ['a processing instruction', '<a><?x y?></a>', 'markup that is not an element'],
    ['an unquoted attribute', '<a b=1/>', 'not of the form'],
    ['a value with <', '<a b="<"/>', 'not of the form'],
    ['a repeated attribute', '<a b="1" b="2"/>', 'the attribute b is there twice'],
    ['attributes with no blank between', '<a b="1"c="2"/>', 'not of the form'],
    ['a name that starts with a digit', '<1/>', 'markup that is not an element'],
    ['a stray &', '<a b="1">x & y</a>', 'text with an & that is not a reference'],
    ['an unknown entity', '<a>&bogus;</a>', 'text with an & that is not a reference'],
    ['a stray & in a value', '<a b="&x"/>', 'the attribute b has an & that is not a reference'],
    ['a character reference to a control', '<a>&#1;</a>', 'text with an & that is not a reference'],
    ['a character reference past Unicode', '<a b="&#x110000;"/>', 'the attribute b has an & that is not a reference'],
    ['a character reference to a surrogate', '<a>&#xD800;</a>', 'text with an & that is not a reference'],
    ['a reference with no end', '<a>&amp</a>', 'text with an & that is not a reference'],
    ['a ]]> in text', '<a>]]></a>', 'or ]]>'],
    ['a character XML cannot hold', '<a>\u0001</a>', 'a character XML cannot hold'],
    ['an end tag of another element', '<a><b></a></b>', 'an end tag is not of the element that is open'],
    ['an end tag after the element', '<a/></a>', 'it has more than the one element'],
    ['an end tag with nothing open', '</a>', 'an end tag is not of the element that is open'],
    ['an end tag that is not one', '<a></a b="1">', 'an end tag is not of the element that is open'],
    ['an element that is not closed', '<a><b></b>', 'an element is not closed'],
    ['text after the last tag of an element that is not closed', '<a>text', 'an element is not closed'],
    ['a tag that is not closed', '<a b="1"', 'a tag is not of the form'],
    ['a prefix that is not declared', '<x:a/>', 'the prefix x is not declared'],
    ['an attribute prefix that is not declared', '<a x:b="1"/>', 'the prefix x is not declared'],
    ['a prefix declared as nothing', '<a xmlns:x=""/>', 'a prefix is declared as nothing'],
    ['a prefix declared below', '<a><b xmlns:x="u"/><x:c/></a>', 'the prefix x is not declared'],
  ])('refuses %s', (_name, xml, reason) => {
    expect(strictElementProblem(xml)).toContain(reason);
  });

  it('refuses nesting past the depth bound (32 by default) and accepts the bound itself', () => {
    const nested = (n: number): string => '<a>'.repeat(n) + '</a>'.repeat(n);
    expect(strictElementProblem(nested(32))).toBeUndefined();
    expect(strictElementProblem(nested(33))).toBe('it is nested deeper than 32 elements');
    expect(strictElementProblem(nested(3), 2)).toBe('it is nested deeper than 2 elements');
  });

  it('is linear in the text (a hundred thousand attributes and blanks do not stall it)', () => {
    const started = Date.now();
    expect(strictElementProblem(`<a ${Array.from({ length: 20_000 }, (_, i) => `a${i}="1"`).join(' ')}/>`)).toBeUndefined();
    expect(strictElementProblem(`<a${' '.repeat(100_000)}b`)).toContain('not of the form');
    expect(strictElementProblem(`<a>${'&amp;'.repeat(100_000)}</a>`)).toBeUndefined();
    expect(Date.now() - started).toBeLessThan(5_000);
  });

  it('reads names of the prototype as names', () => {
    expect(strictElementProblem('<__proto__ constructor="1" toString="2"><hasOwnProperty/></__proto__>')).toBeUndefined();
    expect(strictElementProblem('<a __proto__:x="1"/>')).toBe('the prefix __proto__ is not declared');
    expect(strictElementProblem('<a xmlns:__proto__="u" __proto__:x="1"/>')).toBeUndefined();
  });
});
