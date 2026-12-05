import { declaredIn, keptElement, relationshipIds, scanTags, standalone, wrappedElement, NS_MC, type FragmentTag } from './fragments';
import { KEPT_SHEET_ELEMENTS } from './policy';
import type { SaxScope } from '../read/sax';

const NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS_R_STRICT = 'http://purl.oclc.org/ooxml/officeDocument/relationships';

const tags = (xml: string): { ok: boolean; seen: FragmentTag[] } => {
  const seen: FragmentTag[] = [];
  return { ok: scanTags(xml, (t) => seen.push(t)), seen };
};

describe('scanTags', () => {
  it('reports each start tag with its attributes as written, in order, and skips everything else', () => {
    const { ok, seen } = tags(`<?xml version="1.0"?><!-- <a/> --><a x="1" y='2'><![CDATA[<b/>]]><!DOCTYPE z><c/></a><d r:id="rId1"/>`);
    expect(ok).toBe(true);
    expect(seen).toEqual([
      { name: 'a', attrs: [['x', '1'], ['y', '2']] },
      { name: 'c', attrs: [] },
      { name: 'd', attrs: [['r:id', 'rId1']] },
    ]);
  });
  it('answers false for markup it cannot follow: a cut tag, an unclosed comment, CDATA, instruction or end tag, a tag with no name', () => {
    for (const bad of ['<a x="1"', '<a', '<!-- never closed', '<![CDATA[ never', '<? never', '</a', '<>', '< a/>']) expect(tags(bad).ok).toBe(false);
  });
  it('gives up on a tag with more than 1,024 attributes (a hostile tag is never held whole)', () => {
    const many = `<a ${Array.from({ length: 1030 }, (_, i) => `a${i}="1"`).join(' ')}/>`;
    expect(tags(many).ok).toBe(false);
    expect(tags(`<a ${Array.from({ length: 1024 }, (_, i) => `a${i}="1"`).join(' ')}/>`).ok).toBe(true);
  });
  it('reads text with no tag at all as nothing', () => {
    expect(tags('just text')).toEqual({ ok: true, seen: [] });
  });
});

describe('relationshipIds', () => {
  const inherited = new Map([['r', NS_R]]);
  it('collects the values of the attributes in the relationships namespace, once each, in order, and ignores empty ones', () => {
    expect(relationshipIds('<x><a r:id="rId2"/><b r:embed="rId1" r:link=""/><c r:id="rId2"/><d id="rId9"/></x>', inherited)).toEqual(['rId2', 'rId1']);
  });
  it('knows the prefix by what it stands for, whatever the prefix is (declared on the element, or on the part root)', () => {
    expect(relationshipIds(`<a xmlns:rel="${NS_R}" rel:id="rId5"/>`, new Map())).toEqual(['rId5']);
    expect(relationshipIds(`<a rel:id="rId5"/>`, new Map([['rel', NS_R]]))).toEqual(['rId5']);
    expect(relationshipIds(`<a xmlns:s="${NS_R_STRICT}" s:id="rId3"/>`, new Map())).toEqual(['rId3']);
    // an attribute whose prefix is some other namespace is no relationship
    expect(relationshipIds('<a xmlns:q="urn:q" q:id="rId5"/>', inherited)).toEqual([]);
    // and an undeclared prefix is none either
    expect(relationshipIds('<a z:id="rId5"/>', new Map())).toEqual([]);
  });
  it('refuses a fragment where a prefix stands for the relationships namespace and for another one (the meaning would depend on where it is)', () => {
    expect(relationshipIds(`<a r:id="rId1"><b xmlns:r="urn:other" r:id="rId2"/></a>`, inherited)).toBeUndefined();
    expect(relationshipIds(`<a xmlns:r="urn:other" r:id="rId1"/>`, inherited)).toBeUndefined();
  });
  it('is undefined for markup it cannot follow, and empty for a default namespace declaration (which is no prefix)', () => {
    expect(relationshipIds('<a r:id="rId1"', inherited)).toBeUndefined();
    expect(relationshipIds(`<a xmlns="${NS_R}" id="rId1"/>`, inherited)).toEqual([]);
  });
});

describe('wrappedElement', () => {
  const names = new Set(['controls', 'oleObjects']);
  it('is the first of the names the markup holds, by local name, under any prefix', () => {
    expect(wrappedElement('<mc:AlternateContent><mc:Choice Requires="x14"><x:controls><control/></x:controls></mc:Choice></mc:AlternateContent>', names)).toBe('controls');
    expect(wrappedElement('<mc:AlternateContent><oleObjects/><controls/></mc:AlternateContent>', names)).toBe('oleObjects');
  });
  it('is undefined when the markup holds none of them (or is cut short)', () => {
    expect(wrappedElement('<mc:AlternateContent><mc:Choice><sheetPr/></mc:Choice></mc:AlternateContent>', names)).toBeUndefined();
    expect(wrappedElement('<mc:AlternateContent', names)).toBeUndefined();
  });
});

describe('standalone', () => {
  const root = new Map([['', NS_MAIN], ['r', NS_R], ['x14', 'urn:x14'], ['mc', NS_MC], ['xr', 'urn:xr']]);
  it('adds the declarations of the root that the fragment uses, in a name or in an attribute value, and not the ones the writer\'s root has', () => {
    expect(standalone('<extLst><ext uri="u"><x14:a/></ext></extLst>', root)).toBe('<extLst xmlns:x14="urn:x14"><ext uri="u"><x14:a/></ext></extLst>');
    expect(standalone('<mc:AlternateContent><mc:Choice Requires="x14"><controls/></mc:Choice></mc:AlternateContent>', root)).toBe(
      `<mc:AlternateContent xmlns:x14="urn:x14" xmlns:mc="${NS_MC}"><mc:Choice Requires="x14"><controls/></mc:Choice></mc:AlternateContent>`
    );
    // nothing to add: the same text
    expect(standalone('<pageSetup orientation="landscape" r:id="rId1"/>', root)).toBe('<pageSetup orientation="landscape" r:id="rId1"/>');
  });
  it('keeps a declaration the fragment makes itself, and a prefix it does not use is not added', () => {
    expect(standalone('<a xmlns:x14="urn:mine" x14:b="1"/>', root)).toBe('<a xmlns:x14="urn:mine" x14:b="1"/>');
    expect(standalone('<a b="1"/>', new Map([['xr', 'urn:xr']]))).toBe('<a b="1"/>');
  });
  it('adds a default namespace that is not the main one (the root is a prefixed element then), and escapes the address', () => {
    expect(standalone('<m:pageSetup/>', new Map([['', 'urn:a&b'], ['m', NS_MAIN]]))).toBe('<m:pageSetup xmlns="urn:a&amp;b" xmlns:m="' + NS_MAIN + '"/>');
  });
  it('reads the tag with attributes in either quote style', () => {
    expect(standalone(`<a b='1' c="2">x14:y</a>`, root)).toBe(`<a xmlns:x14="urn:x14" b='1' c="2">x14:y</a>`);
  });
});

describe('declaredIn and keptElement', () => {
  const scope = (declared: Array<[string, string]>, parent?: SaxScope): SaxScope => ({ parent, declared: new Map(declared) });
  it('collects every declaration in scope, the nearest winning', () => {
    const outer = scope([['', NS_MAIN], ['a', 'urn:outer']]);
    const inner = scope([['a', 'urn:inner'], ['b', 'urn:b']], outer);
    expect([...declaredIn(inner)].sort()).toEqual([['', NS_MAIN], ['a', 'urn:inner'], ['b', 'urn:b']]);
    expect(declaredIn(undefined).size).toBe(0);
  });
  it('keeps the listed elements of the main namespace and an mc:AlternateContent, and nothing else', () => {
    const s = scope([['', NS_MAIN], ['mc', NS_MC], ['o', 'urn:other']]);
    expect(keptElement(KEPT_SHEET_ELEMENTS, 'pageSetup', s, 'pageSetup')).toBe('pageSetup');
    expect(keptElement(KEPT_SHEET_ELEMENTS, 'sheetData', s, 'sheetData')).toBeUndefined();
    expect(keptElement(KEPT_SHEET_ELEMENTS, 'AlternateContent', s, 'mc:AlternateContent')).toBe('AlternateContent');
    // a name in another namespace is not the element, and neither is an AlternateContent that is not the markup-compatibility one
    expect(keptElement(KEPT_SHEET_ELEMENTS, 'pageSetup', s, 'o:pageSetup')).toBeUndefined();
    expect(keptElement(KEPT_SHEET_ELEMENTS, 'AlternateContent', s, 'o:AlternateContent')).toBeUndefined();
    expect(keptElement(KEPT_SHEET_ELEMENTS, 'pageSetup', undefined, 'pageSetup')).toBeUndefined();
  });
});
