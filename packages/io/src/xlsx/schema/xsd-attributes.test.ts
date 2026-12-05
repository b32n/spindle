import { buildSchemaData, schemaDataToJson, type SchemaSource } from './xsd-attributes';

// The allow-list builder reads schema text, so each construct of XML Schema it handles is tested on a small schema here: elements and their
// types (named, inline, referenced, derived, recursive), attributes (required, enumerated, ranged, patterned, grouped, qualified, referenced),
// content models (sequence, choice, all, group, any), and what it refuses (a reference to a schema it was not given).

const XSD = 'xmlns:xsd="http://www.w3.org/2001/XMLSchema"';
const T = 'urn:t';
const O = 'urn:o';

/** The main test schema: namespace `urn:t`, elements qualified, attributes not. */
const MAIN = `<xsd:schema ${XSD} xmlns="${T}" xmlns:o="${O}" targetNamespace="${T}" elementFormDefault="qualified">
  <xsd:element name="doc" type="CT_Doc"/>
  <xsd:element name="note" type="xsd:string"/>
  <xsd:complexType name="CT_Doc">
    <xsd:sequence>
      <xsd:element name="item" type="CT_Item" minOccurs="0" maxOccurs="unbounded"/>
      <xsd:element ref="note"/>
      <xsd:element name="inline">
        <xsd:complexType><xsd:attribute name="v" type="xsd:boolean"/></xsd:complexType>
      </xsd:element>
      <xsd:element name="text" type="ST_Mode"/>
      <xsd:element name="bare"/>
      <xsd:element ref="o:alien"/>
      <xsd:element name="alienTyped" type="o:CT_Alien"/>
      <xsd:choice><xsd:element name="a" type="xsd:string"/><xsd:element name="b" type="xsd:string"/></xsd:choice>
      <xsd:group ref="G"/>
      <xsd:any processContents="lax"/>
    </xsd:sequence>
    <xsd:attribute name="id" type="xsd:unsignedByte" use="required"/>
    <xsd:attribute name="flag" type="xsd:boolean"/>
    <xsd:attribute name="mode" type="ST_Mode" use="optional"/>
    <xsd:attribute name="ratio" type="xsd:double"/>
    <xsd:attribute name="when" type="xsd:dateTime"/>
    <xsd:attribute name="name" type="xsd:string"/>
    <xsd:attribute name="code" type="ST_Code"/>
    <xsd:attribute name="small" type="ST_Small"/>
    <xsd:attribute name="atLeast" type="ST_AtLeast"/>
    <xsd:attribute name="atMost" type="ST_AtMost"/>
    <xsd:attribute name="either" type="ST_Either"/>
    <xsd:attribute name="mixed" type="ST_Mixed"/>
    <xsd:attribute name="odd" type="ST_Odd"/>
    <xsd:attribute name="plain" type="ST_Plain"/>
    <xsd:attribute name="nobase"><xsd:simpleType><xsd:restriction><xsd:enumeration value="x"/></xsd:restriction></xsd:simpleType></xsd:attribute>
    <xsd:attribute name="loose"/>
    <xsd:attribute name="inlineList"><xsd:simpleType><xsd:list itemType="xsd:int"/></xsd:simpleType></xsd:attribute>
    <xsd:attribute name="qualified" type="xsd:int" form="qualified"/>
    <xsd:attribute ref="o:spid"/>
    <xsd:attribute ref="o:untyped"/>
    <xsd:attribute ref="xml:lang"/>
    <xsd:attributeGroup ref="AG"/>
  </xsd:complexType>
  <xsd:attributeGroup name="AG"><xsd:attribute name="grouped" type="xsd:short" use="required"/></xsd:attributeGroup>
  <xsd:group name="G"><xsd:sequence><xsd:element name="inGroup" type="CT_Item"/></xsd:sequence></xsd:group>
  <xsd:complexType name="CT_Item">
    <xsd:sequence>
      <xsd:element name="item" type="CT_Item" minOccurs="0"/>
      <xsd:element name="leaf" type="CT_Leaf" minOccurs="0"/>
    </xsd:sequence>
    <xsd:attribute name="n" type="xsd:int"/>
  </xsd:complexType>
  <xsd:complexType name="CT_Leaf">
    <xsd:simpleContent><xsd:extension base="xsd:string"><xsd:attribute name="lang" type="xsd:string"/></xsd:extension></xsd:simpleContent>
  </xsd:complexType>
  <xsd:complexType name="CT_Derived">
    <xsd:complexContent>
      <xsd:extension base="CT_Item">
        <xsd:sequence><xsd:element name="more" type="xsd:string"/></xsd:sequence>
        <xsd:attribute name="extra" type="xsd:byte"/>
      </xsd:extension>
    </xsd:complexContent>
  </xsd:complexType>
  <xsd:complexType name="CT_DerivedOpen">
    <xsd:complexContent><xsd:extension base="CT_Open"/></xsd:complexContent>
  </xsd:complexType>
  <xsd:complexType name="CT_Open"><xsd:sequence><xsd:any/></xsd:sequence></xsd:complexType>
  <xsd:complexType name="CT_Empty"/>
  <xsd:simpleType name="ST_Mode"><xsd:restriction base="xsd:string"><xsd:enumeration value="on"/><xsd:enumeration value="off"/></xsd:restriction></xsd:simpleType>
  <xsd:simpleType name="ST_Code"><xsd:restriction base="xsd:string"><xsd:pattern value="[A-Z]{2}[0-9]+"/></xsd:restriction></xsd:simpleType>
  <xsd:simpleType name="ST_Small"><xsd:restriction base="xsd:int"><xsd:minInclusive value="1"/><xsd:maxInclusive value="9"/></xsd:restriction></xsd:simpleType>
  <xsd:simpleType name="ST_AtLeast"><xsd:restriction base="xsd:unsignedInt"><xsd:minInclusive value="5"/></xsd:restriction></xsd:simpleType>
  <xsd:simpleType name="ST_AtMost"><xsd:restriction base="xsd:int"><xsd:maxInclusive value="5"/></xsd:restriction></xsd:simpleType>
  <xsd:simpleType name="ST_Either"><xsd:union memberTypes="ST_Mode ST_Code"><xsd:simpleType><xsd:restriction base="xsd:string"><xsd:enumeration value="auto"/></xsd:restriction></xsd:simpleType></xsd:union></xsd:simpleType>
  <xsd:simpleType name="ST_Mixed"><xsd:union memberTypes="ST_Mode xsd:int"/></xsd:simpleType>
  <xsd:simpleType name="ST_Odd"><xsd:restriction base="xsd:string"><xsd:pattern value="[\\p{IsBasicLatin}-[\\p{Cc}]]+"/></xsd:restriction></xsd:simpleType>
  <xsd:simpleType name="ST_Plain"><xsd:restriction base="ST_Mixed"/></xsd:simpleType>
</xsd:schema>`;

/** Another namespace: the attributes `spid` (typed) and `untyped`, and nothing else is looked at. */
const OTHER = `<xsd:schema ${XSD} xmlns="${O}" targetNamespace="${O}">
  <xsd:attribute name="spid" type="xsd:long"/>
  <xsd:attribute name="untyped"/>
  <xsd:complexType name="CT_Alien"><xsd:attribute name="never"/></xsd:complexType>
  <xsd:element name="alien" type="CT_Alien"/>
</xsd:schema>`;

const source = (code: string, text: string, roots: string[]): SchemaSource => ({ code, text, roots });
const opaque = [{ code: 'x', ns: 'urn:x' }];
const build = () => buildSchemaData([source('t', MAIN, ['doc', 'note']), source('o', OTHER, [])], opaque);

describe('buildSchemaData: elements and their types', () => {
  const data = build();
  const doc = data.types['t:CT_Doc'];

  it('names the namespaces and the roots, and sorts every table', () => {
    expect(data.namespaces).toEqual({ t: T, o: O, x: 'urn:x' });
    expect(data.roots).toEqual({ 't:doc': 't:CT_Doc', 't:note': '#text' });
    expect(Object.keys(data.types)).toEqual([...Object.keys(data.types)].sort());
    expect(Object.keys(doc.a)).toEqual([...Object.keys(doc.a)].sort());
  });

  it('gives each child the type it is declared with: named, referenced, inline, simple, bare, of another schema', () => {
    expect(doc.c['t:item']).toBe('t:CT_Item');
    expect(doc.c['t:note']).toBe('#text');
    expect(doc.c['t:inline']).toBe('t:CT_Doc/inline');
    expect(data.types['t:CT_Doc/inline'].a).toEqual({ v: { v: { k: 'bool' } } });
    expect(doc.c['t:text']).toBe('#text');
    expect(doc.c['t:bare']).toBe('#text');
    expect(doc.c['o:alien']).toBe('o:CT_Alien');
    expect(doc.c['t:alienTyped']).toBe('o:CT_Alien');
  });

  it('reads children out of a choice, a group and the sequence, and that the type holds anything after an xsd:any', () => {
    expect(doc.c['t:a']).toBe('#text');
    expect(doc.c['t:b']).toBe('#text');
    expect(doc.c['t:inGroup']).toBe('t:CT_Item');
    expect(doc.any).toBe(true);
    expect(data.types['t:CT_Item'].any).toBeUndefined();
  });

  it('handles a type that holds itself, a simple-content type, an extension (attributes and children of the base too) and one that holds anything', () => {
    expect(data.types['t:CT_Item'].c).toEqual({ 't:item': 't:CT_Item', 't:leaf': 't:CT_Leaf' });
    expect(data.types['t:CT_Leaf']).toEqual({ a: { lang: { v: { k: 'str' } } }, c: {} });
    const derived = buildSchemaData([source('t', MAIN, ['doc']), source('o', OTHER, [])], opaque);
    expect(derived.types['t:CT_Item'].a.n).toEqual({ v: { k: 'int', lo: -2147483648, hi: 2147483647 } });
    const extra = buildSchemaData(
      [source('t', MAIN.replace('<xsd:element name="note" type="xsd:string"/>', '<xsd:element name="note" type="xsd:string"/><xsd:element name="derived" type="CT_Derived"/><xsd:element name="derivedOpen" type="CT_DerivedOpen"/><xsd:element name="empty" type="CT_Empty"/>'), ['derived', 'derivedOpen', 'empty']), source('o', OTHER, [])],
      opaque
    );
    expect(extra.types['t:CT_Derived']).toEqual({
      a: { extra: { v: { k: 'int', lo: -128, hi: 127 } }, n: { v: { k: 'int', lo: -2147483648, hi: 2147483647 } } },
      c: { 't:item': 't:CT_Item', 't:leaf': 't:CT_Leaf', 't:more': '#text' },
    });
    expect(extra.types['t:CT_DerivedOpen']).toEqual({ a: {}, c: {}, any: true });
    expect(extra.types['t:CT_Empty']).toEqual({ a: {}, c: {} });
  });

  it('takes an element or a type of an opaque namespace as a child that holds anything, without looking it up', () => {
    const text = MAIN.replace('<xsd:element ref="o:alien"/>', '<xsd:element ref="x:thing"/>').replace('xmlns:o=', 'xmlns:x="urn:x" xmlns:o=').replace('type="o:CT_Alien"', 'type="x:CT_Thing"');
    const withOpaque = buildSchemaData([source('t', text, ['doc']), source('o', OTHER, [])], opaque);
    expect(withOpaque.types['t:CT_Doc'].c['x:thing']).toBe('#any');
    expect(withOpaque.types['t:CT_Doc'].c['t:alienTyped']).toBe('#any');
    expect(withOpaque.types['#any']).toEqual({ a: {}, c: {}, any: true });
    expect(withOpaque.types['#text']).toEqual({ a: {}, c: {} });
  });

  it('puts the elements of a schema whose elements are not qualified under no namespace, unless the element says it is', () => {
    const plain = `<xsd:schema ${XSD} targetNamespace="${T}" xmlns="${T}"><xsd:element name="r"><xsd:complexType><xsd:sequence><xsd:element name="u" type="xsd:string"/><xsd:element name="q" type="xsd:string" form="qualified"/></xsd:sequence><xsd:attribute name="a" type="xsd:int"/></xsd:complexType></xsd:element></xsd:schema>`;
    const d = buildSchemaData([source('t', plain, ['*'])]);
    expect(d.types['t:r'].c).toEqual({ ':u': '#text', 't:q': '#text' });
  });

  it('takes every global element of a schema when the roots are *', () => {
    expect(buildSchemaData([source('t', MAIN, ['*']), source('o', OTHER, [])], opaque).roots).toEqual({ 't:doc': 't:CT_Doc', 't:note': '#text' });
  });
});

describe('buildSchemaData: attributes and their values', () => {
  const doc = build().types['t:CT_Doc'];

  it('records which attributes are required', () => {
    expect(doc.a.id).toEqual({ r: true, v: { k: 'int', lo: 0, hi: 255 } });
    expect(doc.a.grouped).toEqual({ r: true, v: { k: 'int', lo: -32768, hi: 32767 } });
    expect(doc.a.flag).toEqual({ v: { k: 'bool' } });
    expect(doc.a.mode.r).toBeUndefined();
  });

  it('maps the simple types of XML Schema: boolean, double, dateTime, string, the integers with their ranges', () => {
    expect(doc.a.ratio).toEqual({ v: { k: 'num' } });
    expect(doc.a.when).toEqual({ v: { k: 'dt' } });
    expect(doc.a.name).toEqual({ v: { k: 'str' } });
    expect(doc.a.loose).toEqual({ v: { k: 'str' } });
    expect(doc.a.inlineList).toEqual({ v: { k: 'str' } });
  });

  it('reads enumerations, patterns (only those JavaScript can compile), ranges with one or both ends, and unions', () => {
    expect(doc.a.mode.v).toEqual({ k: 'enum', e: ['on', 'off'] });
    expect(doc.a.nobase.v).toEqual({ k: 'enum', e: ['x'] });
    expect(doc.a.code.v).toEqual({ k: 'pat', p: '[A-Z]{2}[0-9]+' });
    expect(doc.a.odd.v).toEqual({ k: 'str' });
    expect(doc.a.small.v).toEqual({ k: 'int', lo: 1, hi: 9 });
    expect(doc.a.atLeast.v).toEqual({ k: 'int', lo: 5, hi: 4294967295 });
    expect(doc.a.atMost.v).toEqual({ k: 'int', lo: -2147483648, hi: 5 });
    expect(doc.a.either.v).toEqual({ k: 'str' });
    expect(doc.a.mixed.v).toEqual({ k: 'str' });
    expect(doc.a.plain.v).toEqual({ k: 'str' });
  });

  it('merges a union of enumerations into one enumeration', () => {
    const text = MAIN.replace('<xsd:simpleType name="ST_Mixed"><xsd:union memberTypes="ST_Mode xsd:int"/></xsd:simpleType>', '<xsd:simpleType name="ST_Mixed"><xsd:union memberTypes="ST_Mode"><xsd:simpleType><xsd:restriction base="xsd:string"><xsd:enumeration value="auto"/></xsd:restriction></xsd:simpleType></xsd:union></xsd:simpleType>');
    expect(buildSchemaData([source('t', text, ['doc']), source('o', OTHER, [])], opaque).types['t:CT_Doc'].a.mixed.v).toEqual({ k: 'enum', e: ['on', 'off', 'auto'] });
  });

  it('keys an attribute in a namespace by its code, resolves a reference to a global attribute and skips xml:lang', () => {
    expect(doc.a['o:spid']).toEqual({ v: { k: 'int', lo: Number.MIN_SAFE_INTEGER, hi: Number.MAX_SAFE_INTEGER } });
    expect(doc.a['o:untyped']).toEqual({ v: { k: 'str' } });
    expect(doc.a['t:qualified']).toEqual({ v: { k: 'int', lo: -2147483648, hi: 2147483647 } });
    expect(Object.keys(doc.a).some((k) => k.includes('lang'))).toBe(false);
  });

  it('keys every attribute of a schema whose attributes are qualified by its code', () => {
    const qualified = `<xsd:schema ${XSD} targetNamespace="${T}" xmlns="${T}" attributeFormDefault="qualified"><xsd:element name="r"><xsd:complexType><xsd:attribute name="a" type="xsd:int"/></xsd:complexType></xsd:element></xsd:schema>`;
    expect(buildSchemaData([source('t', qualified, ['r'])]).types['t:r'].a).toEqual({ 't:a': { v: { k: 'int', lo: -2147483648, hi: 2147483647 } } });
  });

  it('knows the other integer types by their ranges', () => {
    const names = ['short', 'long', 'unsignedShort', 'unsignedLong', 'nonNegativeInteger', 'positiveInteger', 'integer', 'float', 'decimal'];
    const text = `<xsd:schema ${XSD} targetNamespace="${T}" xmlns="${T}"><xsd:element name="r"><xsd:complexType>${names.map((n) => `<xsd:attribute name="${n}" type="xsd:${n}"/>`).join('')}</xsd:complexType></xsd:element></xsd:schema>`;
    const a = buildSchemaData([source('t', text, ['r'])]).types['t:r'].a;
    expect(a.short.v).toEqual({ k: 'int', lo: -32768, hi: 32767 });
    expect(a.long.v).toEqual({ k: 'int', lo: Number.MIN_SAFE_INTEGER, hi: Number.MAX_SAFE_INTEGER });
    expect(a.unsignedShort.v).toEqual({ k: 'int', lo: 0, hi: 65535 });
    expect(a.unsignedLong.v).toEqual({ k: 'int', lo: 0, hi: Number.MAX_SAFE_INTEGER });
    expect(a.nonNegativeInteger.v).toEqual({ k: 'int', lo: 0, hi: Number.MAX_SAFE_INTEGER });
    expect(a.positiveInteger.v).toEqual({ k: 'int', lo: 1, hi: Number.MAX_SAFE_INTEGER });
    expect(a.integer.v).toEqual({ k: 'int', lo: Number.MIN_SAFE_INTEGER, hi: Number.MAX_SAFE_INTEGER });
    expect(a.float.v).toEqual({ k: 'num' });
    expect(a.decimal.v).toEqual({ k: 'num' });
  });
});

describe('buildSchemaData: how references are found, and what is refused', () => {
  it('finds a bare type in a schema with no default namespace, and a type of another namespace by its local name when one has it', () => {
    const bare = `<xsd:schema ${XSD} targetNamespace="${T}"><xsd:element name="r" type="CT_R"/><xsd:complexType name="CT_R"><xsd:attribute name="a" type="ST_A"/></xsd:complexType><xsd:simpleType name="ST_A"><xsd:restriction base="xsd:string"><xsd:enumeration value="1"/></xsd:restriction></xsd:simpleType></xsd:schema>`;
    expect(buildSchemaData([source('t', bare, ['r'])]).types['t:CT_R'].a.a.v).toEqual({ k: 'enum', e: ['1'] });
    const shared = `<xsd:schema ${XSD} targetNamespace="urn:s"><xsd:simpleType name="ST_Guid"><xsd:restriction base="xsd:string"><xsd:pattern value="g+"/></xsd:restriction></xsd:simpleType></xsd:schema>`;
    const user = `<xsd:schema ${XSD} xmlns:x="${T}" xmlns="urn:u" targetNamespace="urn:u"><xsd:element name="r"><xsd:complexType><xsd:attribute name="id" type="x:ST_Guid"/></xsd:complexType></xsd:element></xsd:schema>`;
    expect(buildSchemaData([source('s', shared, []), source('u', user, ['r']), source('t', `<xsd:schema ${XSD} targetNamespace="${T}"/>`, [])]).types['u:r'].a.id.v).toEqual({ k: 'pat', p: 'g+' });
  });

  it('refuses a type no schema has, a prefix nobody declared, a schema that was not given, a root that is not there and a code used twice', () => {
    const missing = MAIN.replace('type="ST_Mode" use="optional"', 'type="ST_Nope" use="optional"');
    expect(() => buildSchemaData([source('t', missing, ['doc']), source('o', OTHER, [])], opaque)).toThrow('simple type ST_Nope is not declared');
    const prefix = MAIN.replace('type="ST_Mode" use="optional"', 'type="q:ST_Nope" use="optional"');
    expect(() => buildSchemaData([source('t', prefix, ['doc']), source('o', OTHER, [])], opaque)).toThrow('the prefix q of q:ST_Nope is not declared');
    expect(() => buildSchemaData([source('t', MAIN, ['doc'])], opaque)).toThrow('attribute o:spid is not declared');
    expect(() => buildSchemaData([source('t', MAIN, ['nothing']), source('o', OTHER, [])], opaque)).toThrow('the root element nothing is not in the schema t');
    expect(() => buildSchemaData([source('t', MAIN, ['doc']), source('t', OTHER, [])])).toThrow('namespace code t is used for two namespaces');
    const complexMissing = MAIN.replace('type="CT_Item" minOccurs="0" maxOccurs="unbounded"', 'type="CT_Nope" minOccurs="0" maxOccurs="unbounded"');
    expect(() => buildSchemaData([source('t', complexMissing, ['doc']), source('o', OTHER, [])], opaque)).toThrow('complex type CT_Nope is not declared');
  });

  it('lets two schemas of one namespace share a code', () => {
    const two = buildSchemaData([source('t', MAIN, ['doc']), source('t', `<xsd:schema ${XSD} targetNamespace="${T}"/>`, []), source('o', OTHER, [])], opaque);
    expect(two.namespaces.t).toBe(T);
  });

  it('gives a schema with no target namespace the empty one, and reads a union of inline types only', () => {
    const bare = `<xsd:schema ${XSD}><xsd:element name="r"><xsd:complexType><xsd:attribute name="u"><xsd:simpleType><xsd:union><xsd:simpleType><xsd:restriction base="xsd:string"><xsd:enumeration value="a"/></xsd:restriction></xsd:simpleType></xsd:union></xsd:simpleType></xsd:attribute></xsd:complexType></xsd:element></xsd:schema>`;
    const d = buildSchemaData([source('n', bare, ['r'])]);
    expect(d.namespaces.n).toBe('');
    expect(d.types['n:r'].a.u.v).toEqual({ k: 'enum', e: ['a'] });
  });
});

describe('schemaDataToJson', () => {
  it('writes one line for the namespaces, one for the roots and one for each type, and the file reads back as the data', () => {
    const data = build();
    const json = schemaDataToJson(data);
    expect(JSON.parse(json)).toEqual(data);
    const lines = json.split('\n');
    expect(lines[0]).toMatch(/^\{"namespaces":/);
    expect(lines[1]).toMatch(/^"roots":/);
    expect(lines.filter((l) => l.startsWith('"t:CT_Doc":'))).toHaveLength(1);
    expect(json.endsWith('}}\n')).toBe(true);
  });
});
