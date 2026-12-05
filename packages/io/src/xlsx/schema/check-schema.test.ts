import { checkSchema, valueProblem } from './check-schema';
import data from './attributes.json';
import type { SchemaData } from './xsd-attributes';

// The check of one part against the allow-list made from the ECMA-376 schemas: the values each kind of rule accepts, and what the walk
// reports (an attribute the element may not carry, a required one that is missing, a value outside the schema's, a child the parent may
// not hold), and what it leaves alone (xml:space, namespace declarations, elements that hold anything, the open namespaces).

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const sheet = (inner: string, attrs = ''): string => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="${MAIN}" xmlns:r="${REL}"${attrs}>${inner}</worksheet>`;
const check = (xml: string, root = 'm:worksheet'): string[] => checkSchema('p.xml', xml, root);

describe('valueProblem', () => {
  it('accepts a string whatever it is', () => {
    expect(valueProblem({ k: 'str' }, '')).toBeUndefined();
    expect(valueProblem({ k: 'str' }, 'anything <at> all')).toBeUndefined();
  });
  it.each([['1'], ['0'], ['true'], ['false']])('accepts the boolean %s', (v) => expect(valueProblem({ k: 'bool' }, v)).toBeUndefined());
  it.each([['yes'], ['2'], ['True'], ['']])('refuses the boolean %j', (v) => expect(valueProblem({ k: 'bool' }, v)).toBe('not a boolean (1, 0, true, false)'));
  it.each([['1'], ['-1.5'], ['.5'], ['3.'], ['1e10'], ['-2.5E-3'], ['INF'], ['-INF'], ['NaN']])('accepts the number %s', (v) => expect(valueProblem({ k: 'num' }, v)).toBeUndefined());
  it.each([['abc'], [''], ['1e'], ['0x10'], ['1,5']])('refuses the number %j', (v) => expect(valueProblem({ k: 'num' }, v)).toBe('not a number'));
  it.each([['2024-01-02T03:04:05'], ['2024-01-02T03:04:05.123Z'], ['2024-01-02T03:04:05+01:00']])('accepts the date and time %s', (v) => expect(valueProblem({ k: 'dt' }, v)).toBeUndefined());
  it.each([['2024-01-02'], ['yesterday'], ['']])('refuses the date and time %j', (v) => expect(valueProblem({ k: 'dt' }, v)).toBe('not a date and time'));
  it('checks an integer for its form and its range, an open end being open', () => {
    const rule = { k: 'int', lo: 1, hi: 9 } as const;
    expect(valueProblem(rule, '1')).toBeUndefined();
    expect(valueProblem(rule, '9')).toBeUndefined();
    expect(valueProblem(rule, '+5')).toBeUndefined();
    expect(valueProblem(rule, '0')).toBe('outside 1 to 9');
    expect(valueProblem(rule, '10')).toBe('outside 1 to 9');
    expect(valueProblem(rule, '1.5')).toBe('not an integer');
    expect(valueProblem(rule, '')).toBe('not an integer');
    expect(valueProblem({ k: 'int' }, '-123456789')).toBeUndefined();
    expect(valueProblem({ k: 'int', lo: 5 }, '4')).toBe('outside 5 to ∞');
    expect(valueProblem({ k: 'int', hi: 5 }, '6')).toBe('outside -∞ to 5');
  });
  it('checks an enumeration, with its values in the message', () => {
    expect(valueProblem({ k: 'enum', e: ['a', 'b'] }, 'b')).toBeUndefined();
    expect(valueProblem({ k: 'enum', e: ['a', 'b'] }, 'c')).toBe('not one of a, b');
  });
  it('checks a pattern as a whole, and compiles each pattern once', () => {
    const rule = { k: 'pat', p: '[A-Z]{2}[0-9]+' } as const;
    expect(valueProblem(rule, 'AB12')).toBeUndefined();
    expect(valueProblem(rule, 'AB12x')).toBe('not of the form [A-Z]{2}[0-9]+');
    expect(valueProblem(rule, 'xAB12')).toBe('not of the form [A-Z]{2}[0-9]+');
    expect(valueProblem(rule, 'AB34')).toBeUndefined();
  });
});

describe('checkSchema: what a part may hold', () => {
  it('accepts a worksheet with the elements and attributes the schema gives', () => {
    expect(check(sheet('<sheetViews><sheetView workbookViewId="0" tabSelected="1" zoomScale="120"/></sheetViews><cols><col min="1" max="2" width="12.5" style="3" customWidth="1" hidden="0"/></cols><sheetData><row r="1" s="2" customFormat="1" ht="30" customHeight="1"><c r="A1" s="1" t="s"><v>0</v></c></row></sheetData>'))).toEqual([]);
  });

  it('refuses customFormat on a col, which only a row may carry', () => {
    expect(check(sheet('<cols><col min="1" max="1" width="9" style="1" customFormat="1"/></cols>'))).toEqual(['p.xml: <col> has the attribute customFormat, which the schema does not give it']);
    expect(check(sheet('<sheetData><row r="1" customFormat="1"/></sheetData>'))).toEqual([]);
  });

  it('names a required attribute that is missing, without its namespace code', () => {
    expect(check(sheet('<cols><col max="1" width="9"/></cols>'))).toEqual(['p.xml: <col> lacks the attribute min, which the schema requires']);
  });

  it('refuses a value outside the enumeration, the range, the boolean or the number of its attribute, and shortens a long one', () => {
    expect(check(sheet('<sheetData><row r="1"><c r="A1" t="q"/></row></sheetData>'))).toEqual([expect.stringContaining('<c t="q">: the value is not one of b, n, e, s, str, inlineStr')]);
    expect(check(sheet('<cols><col min="1" max="1" width="wide"/></cols>'))).toEqual(['p.xml: <col width="wide">: the value is not a number']);
    expect(check(sheet('<cols><col min="1" max="1" width="9" hidden="maybe"/></cols>'))).toEqual(['p.xml: <col hidden="maybe">: the value is not a boolean (1, 0, true, false)']);
    expect(check(sheet('<cols><col min="-1" max="1" width="9"/></cols>'))).toEqual(['p.xml: <col min="-1">: the value is outside 0 to 4294967295']);
    const long = 'x'.repeat(100);
    expect(check(sheet(`<cols><col min="${long}" max="1" width="9"/></cols>`))).toEqual([`p.xml: <col min="${'x'.repeat(40)}">: the value is not an integer`]);
  });

  it('decodes the entities of a value before it checks it', () => {
    expect(check(sheet('<sheetData><row r="1"><c r="A1" t="&#98;"/></row></sheetData>'))).toEqual([]);
  });

  it('refuses a child the parent may not hold, and an element with no namespace or in one the schema does not know', () => {
    expect(check(sheet('<cols><colour/></cols>'))).toEqual(['p.xml: <colour> is not a child the schema gives <cols>']);
    expect(check(sheet('<cols><col xmlns="" min="1" max="1" width="9"/></cols>'))).toEqual(['p.xml: <col> is not a child the schema gives <cols>']);
    expect(check(sheet('<cols><a:col xmlns:a="urn:nothing" min="1" max="1" width="9"/></cols>'))).toEqual(['p.xml: <col> is not a child the schema gives <cols>']);
  });

  it('leaves alone what an element that holds anything holds, and what the schema leaves open', () => {
    expect(check(sheet('<extLst><ext uri="{1}"><anything xmlns="urn:x" any="thing"><deep/></anything></ext></extLst>'))).toEqual([]);
    expect(check(sheet('<extLst><ext uri="{1}" bogus="1"/></extLst>'))).toEqual(['p.xml: <ext> has the attribute bogus, which the schema does not give it']);
  });

  it('skips namespace declarations and xml:space, and refuses another xml: attribute', () => {
    expect(check(sheet('<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t xml:space="preserve"> a </t></is></c></row></sheetData>', ' xmlns:x14ac="urn:y"'))).toEqual([]);
    expect(check(sheet('<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t xml:lang="en">a</t></is></c></row></sheetData>'))).toEqual(['p.xml: <t> has the attribute xml:lang, which the schema does not give it']);
  });

  it('refuses an attribute of a namespace the schema does not know, and takes a namespace declared on the element it is used on', () => {
    expect(check(sheet('<sheetData><row r="1" x:spans="1:2" xmlns:x="urn:z"/></sheetData>'))).toEqual(['p.xml: <row> has the attribute x:spans, which the schema does not give it']);
    expect(check(sheet('<sheetData><row r="1" a:spans="1:2" xmlns:a="urn:z"/></sheetData>'))).toEqual(['p.xml: <row> has the attribute a:spans, which the schema does not give it']);
    expect(check(sheet('<sheetData><row r="1" q:spans="1:2"/></sheetData>'))).toEqual(['p.xml: <row> has the attribute q:spans, which the schema does not give it']);
  });

  it('takes an attribute of the relationships namespace under any prefix', () => {
    const xml = `<worksheet xmlns="${MAIN}" xmlns:q="${REL}"><sheetData/><legacyDrawing q:id="rId1"/></worksheet>`;
    expect(check(xml)).toEqual([]);
    expect(check(`<worksheet xmlns="${MAIN}"><sheetData/><legacyDrawing id="rId1"/></worksheet>`)).toEqual(['p.xml: <legacyDrawing> has the attribute id, which the schema does not give it', 'p.xml: <legacyDrawing> lacks the attribute id, which the schema requires']);
  });

  describe('the x14 icon filter of [MS-XLSX] 2.2.4 (mc:AlternateContent in a filterColumn: the one markup-compatibility allowance)', () => {
    const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
    const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
    const NS = `xmlns:mc="${MC}" xmlns:x14="${X14}"`;
    const FALLBACK = '<mc:Fallback><customFilters><customFilter operator="notEqual" val=""/></customFilters></mc:Fallback>';
    const column = (inner: string): string => sheet(`<autoFilter ref="A1:B2"><filterColumn colId="0">${inner}</filterColumn></autoFilter>`);
    const form = (choice: string, fallback = FALLBACK, requires = 'Requires="x14"', ac = NS): string => `<mc:AlternateContent ${ac}><mc:Choice ${requires}>${choice}</mc:Choice>${fallback}</mc:AlternateContent>`;
    const icon = (set: string, id = '1'): string => `<x14:iconFilter iconSet="${set}" iconId="${id}"/>`;

    it('accepts the three Excel 2010 sets, and the 17, in the x14 iconFilter inside the form', () => {
      for (const set of ['3Stars', '3Triangles', '5Boxes', '3Arrows']) expect(check(column(form(icon(set))))).toEqual([]);
      // (NoIcons is a record to be ignored: its Choice stands alone, and a Fallback or a Choice alone for another set is refused)
      expect(check(column(form(icon('NoIcons', '0'), '')))).toEqual([]);
      expect(check(column(form(icon('NoIcons', '0'))))).toEqual(['p.xml: <AlternateContent> of a filterColumn must hold one Choice alone (NoIcons is not a filter), not Choice, Fallback']);
      expect(check(column(form(icon('3Stars'), '')))).toEqual(['p.xml: <AlternateContent> of a filterColumn must hold one Choice and then one Fallback, not Choice']);
      // (prefixes are the writer's choice: the namespaces count)
      const other = `<q:AlternateContent xmlns:q="${MC}" xmlns:z="${X14}"><q:Choice Requires="z"><z:iconFilter iconSet="3Stars" iconId="0"/></q:Choice>${FALLBACK.replace(/mc:/g, 'q:')}</q:AlternateContent>`;
      expect(check(column(other))).toEqual([]);
      // (declared on the root, as Excel has them)
      expect(check(`<worksheet xmlns="${MAIN}" ${NS}><autoFilter ref="A1:B2"><filterColumn colId="0">${form(icon('5Boxes'), FALLBACK, 'Requires="x14"', '')}</filterColumn></autoFilter></worksheet>`)).toEqual([]);
    });

    it('still refuses the three sets in the base iconFilter and in the x14 form with a value outside its enumeration or id', () => {
      const bad = (xml: string): string[] => check(column(xml));
      expect(bad(form(icon('4Boxes')))).toHaveLength(1);
      expect(bad(form(icon('3Stars', '-1')))).toHaveLength(1);
      expect(bad(form('<x14:iconFilter iconSet="3Stars"/>'))).toEqual(['p.xml: <iconFilter> lacks the attribute iconId, which the schema requires']);
      expect(bad('<iconFilter iconSet="3Stars" iconId="1"/>')).toHaveLength(1);
      // the x14 element outside the Choice is not a child of the filterColumn
      expect(bad(icon('3Stars').replace('<x14:iconFilter', `<x14:iconFilter ${NS}`))).toEqual(['p.xml: <iconFilter> is not a child the schema gives <filterColumn>']);
    });

    it('takes the default namespace, a declaration on the Choice, and text or a processing instruction inside it', () => {
      const fallback = `<Fallback><customFilters xmlns="${MAIN}"><customFilter operator="notEqual" val=""/></customFilters></Fallback>`;
      expect(check(column(`<AlternateContent xmlns="${MC}"><Choice Requires="x14" xmlns:x14="${X14}">${icon('3Stars')}</Choice>${fallback}</AlternateContent>`))).toEqual([]);
      expect(check(column(`<mc:AlternateContent xmlns:mc="${MC}"><mc:Choice Requires="x14" xmlns:x14="${X14}">text<?pi x?>${icon('5Boxes')}</mc:Choice>${FALLBACK}</mc:AlternateContent>`))).toEqual([]);
    });

    it('refuses a form that is not the one the allowance gives', () => {
      const bad = (xml: string): string[] => check(column(xml));
      expect(bad(form(icon('3Stars'), FALLBACK, ''))).toEqual(['p.xml: <Choice> does not Require the x14 namespace by a prefix in scope']);
      expect(bad(form(icon('3Stars'), FALLBACK, 'Requires="x15"'))).toEqual(['p.xml: <Choice> does not Require the x14 namespace by a prefix in scope']);
      expect(bad(form(icon('3Stars'), FALLBACK, 'Requires="x14 mc"'))).toEqual(['p.xml: <Choice> does not Require the x14 namespace by a prefix in scope']);
      expect(bad(form(icon('3Stars'), FALLBACK, 'Requires="x14" Other="1"'))).toEqual(['p.xml: <Choice> has the attribute Other, which markup compatibility does not give it']);
      expect(bad(form(icon('3Stars'), FALLBACK, 'Requires="x14"', `${NS} Ignorable="x14"`))).toEqual(['p.xml: <AlternateContent> has the attribute Ignorable, which markup compatibility does not give it']);
      expect(bad(form(icon('3Stars'), '<mc:Fallback><filters/></mc:Fallback>'))).toEqual([]);
      expect(bad(form(icon('3Stars'), '<mc:Fallback><x14:iconFilter iconSet="3Stars" iconId="1"/></mc:Fallback>'))).toEqual(['p.xml: <iconFilter> is not a child the schema gives <Fallback> of an <AlternateContent> in a filterColumn']);
      expect(bad(form('<customFilters/>'))).toEqual(['p.xml: <customFilters> is not a child the schema gives <Choice> of an <AlternateContent> in a filterColumn']);
      expect(bad(`<mc:AlternateContent ${NS}><mc:Choice Requires="x14">${icon('3Stars')}</mc:Choice></mc:AlternateContent>`)).toEqual(['p.xml: <AlternateContent> of a filterColumn must hold one Choice and then one Fallback, not Choice']);
      expect(bad(`<mc:AlternateContent ${NS}/>`)).toEqual(['p.xml: <AlternateContent> of a filterColumn must hold one Choice and then one Fallback, not nothing']);
      expect(bad(`<mc:AlternateContent ${NS}><mc:Other/><?pi x?>text</mc:AlternateContent>`)).toEqual(['p.xml: <Other> is not a child of <AlternateContent> (Choice, then Fallback)', 'p.xml: <AlternateContent> of a filterColumn must hold one Choice and then one Fallback, not nothing']);
      // an AlternateContent anywhere else, or of another namespace, is no allowed child
      expect(check(sheet(`<autoFilter ref="A1:B2">${form(icon('3Stars'))}</autoFilter>`))).toEqual(['p.xml: <AlternateContent> is not a child the schema gives <autoFilter>']);
      expect(bad(`<q:AlternateContent xmlns:q="urn:other"/>`)).toEqual(['p.xml: <AlternateContent> is not a child the schema gives <filterColumn>']);
    });
  });

  it('accepts the 17 icon sets of ST_IconSetType and refuses the three of Excel 2010 (3Stars, 3Triangles, 5Boxes) and any other in the base iconFilter', () => {
    const filter = (set: string): string => sheet(`<autoFilter ref="A1:B2"><filterColumn colId="0"><iconFilter iconSet="${set}" iconId="1"/></filterColumn></autoFilter>`);
    for (const set of ['3Arrows', '5Quarters', '3Symbols2', '4RedToBlack']) expect(check(filter(set))).toEqual([]);
    for (const set of ['3Stars', '3Triangles', '5Boxes', '4Boxes']) expect(check(filter(set))).toHaveLength(1);
  });

  it('reports each distinct problem once and no more than forty', () => {
    const many = Array.from({ length: 100 }, (_, i) => `<c${i}/>`).join('');
    expect(check(sheet(`<cols>${many}</cols>`))).toHaveLength(40);
    expect(check(sheet(`<sheetData>${'<row r="1" bogus="1"/>'.repeat(50)}</sheetData>`))).toHaveLength(1);
  });

  it('skips a processing instruction inside an element and the text of mixed content', () => {
    expect(check(sheet('<cols>text<?pi data?><col min="1" max="1" width="9"/></cols>'))).toEqual([]);
  });
});

describe('checkSchema: the root', () => {
  it('says when there is no root element, or it is not the one the part must have', () => {
    expect(check('')).toEqual(['p.xml: has no root element']);
    expect(check('<?xml version="1.0"?>')).toEqual(['p.xml: has no root element']);
    expect(check('not xml')).toEqual(['p.xml: has no root element']);
    expect(check('<!DOCTYPE x [ <worksheet/>')).toEqual(['p.xml: has no root element']);
    expect(check(`<workbook xmlns="${MAIN}"/>`)).toEqual(['p.xml: the root is <workbook>, not <worksheet>']);
    expect(check('<worksheet/>')).toEqual(['p.xml: the root is <worksheet>, not <worksheet>']);
    expect(check(`<a:worksheet xmlns:a="${MAIN}"/>`)).toEqual([]);
  });

  it('checks the other kinds of part from their roots: content types, relationships, threaded comments, app properties', () => {
    expect(checkSchema('c', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/a.xml" ContentType="x/y"/></Types>', 'ct:Types')).toEqual([]);
    expect(checkSchema('r', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="t" Target="a.xml" TargetMode="Sideways"/></Relationships>', 'rel:Relationships')).toEqual(['r: <Relationship TargetMode="Sideways">: the value is not one of External, Internal']);
    const tc = 'http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments';
    expect(checkSchema('t', `<ThreadedComments xmlns="${tc}"><threadedComment ref="A1" dT="2024-01-02T03:04:05.000" personId="{0A1B2C3D-1111-4222-8333-444455556666}" id="{0A1B2C3D-1111-4222-8333-444455556667}"><text>hi</text></threadedComment></ThreadedComments>`, 'tc:ThreadedComments')).toEqual([]);
    expect(checkSchema('t', `<ThreadedComments xmlns="${tc}"><threadedComment personId="nope" id="{0A1B2C3D-1111-4222-8333-444455556667}"/></ThreadedComments>`, 'tc:ThreadedComments')).toEqual([expect.stringContaining('<threadedComment personId="nope">: the value is not of the form')]);
    const app = 'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties';
    expect(checkSchema('a', `<Properties xmlns="${app}" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><Application>S</Application><TitlesOfParts><vt:vector size="1" baseType="lpstr"><vt:lpstr>a</vt:lpstr></vt:vector></TitlesOfParts></Properties>`, 'ep:Properties')).toEqual([]);
  });

  it('checks the children of the root <xml> of a VML drawing as schema elements, and the root itself', () => {
    const vml = (inner: string, root = 'xml'): string => `<${root} xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">${inner}</${root}>`;
    expect(checkSchema('v.vml', vml('<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout><v:shape id="s1" type="#t"><x:ClientData ObjectType="Note"><x:Row>0</x:Row></x:ClientData></v:shape>text'), 'vml')).toEqual([]);
    expect(checkSchema('v.vml', vml('<v:shape id="s1" nope="1"/>'), 'vml')).toEqual(['v.vml: <shape> has the attribute nope, which the schema does not give it']);
    expect(checkSchema('v.vml', vml('<v:nothing/>'), 'vml')).toEqual(['v.vml: <nothing> is not an element of the VML schemas']);
    expect(checkSchema('v.vml', vml('', 'html'), 'vml')).toEqual(['v.vml: the root is not <xml>']);
  });
});

describe('names that are members of Object.prototype', () => {
  it.each(['constructor', 'toString', 'hasOwnProperty', 'valueOf', 'isPrototypeOf'])('refuses the attribute %s on an element like any other the schema does not give', (name) => {
    expect(check(sheet(`<sheetData><row r="1" ${name}="1"/></sheetData>`))).toEqual([`p.xml: <row> has the attribute ${name}, which the schema does not give it`]);
    expect(check(sheet('', ` ${name}="1"`))).toEqual([`p.xml: <worksheet> has the attribute ${name}, which the schema does not give it`]);
  });
  it.each(['constructor', 'toString', 'hasOwnProperty'])('refuses the child element %s without throwing (the XML parser renames or drops such a name; the walk takes the table lookups as own entries only)', (name) => {
    for (const xml of [sheet(`<${name}/>`), sheet(`<sheetData><row r="1"><${name}/></row></sheetData>`), `<${name} xmlns="${MAIN}"/>`]) {
      expect(() => check(xml)).not.toThrow();
      expect(check(xml)).not.toEqual([]);
    }
    expect(() => check(`<xml><${name}/></xml>`, 'vml')).not.toThrow();
    expect(check(`<xml><${name}/></xml>`, 'vml')).not.toEqual([]);
  });
  it('refuses a prefixed attribute named so', () => {
    expect(check(sheet('', ` r:constructor="1"`))).toEqual(['p.xml: <worksheet> has the attribute r:constructor, which the schema does not give it']);
  });
  it('does not throw on __proto__ as an attribute: the part is refused', () => {
    expect(() => check(sheet('', ' __proto__="1"'))).not.toThrow();
    expect(check(sheet('', ' __proto__="1"'))).not.toEqual([]);
  });
  it('still checks a filter column\'s alternate content with member names around it', () => {
    expect(check(sheet('<autoFilter ref="A1:B2"><filterColumn colId="0" constructor="1"/></autoFilter>'))).toEqual(['p.xml: <filterColumn> has the attribute constructor, which the schema does not give it']);
  });
});

describe('the committed allow-list (attributes.json)', () => {
  const schema = data as unknown as SchemaData;

  it('has the roots the validator checks the parts of a package from', () => {
    for (const root of ['m:worksheet', 'm:workbook', 'm:styleSheet', 'm:sst', 'm:comments', 'm:metadata', 'ct:Types', 'rel:Relationships', 'tc:ThreadedComments', 'tc:personList', 'ep:Properties', 'cp:coreProperties']) expect(schema.roots[root]).toBeDefined();
  });

  it('gives customFormat to a row and not to a col, the attribute the writer once put on both', () => {
    expect(schema.types['m:CT_Row'].a.customFormat).toEqual({ v: { k: 'bool' } });
    expect(schema.types['m:CT_Col'].a.customFormat).toBeUndefined();
    expect(Object.keys(schema.types['m:CT_Col'].a).sort()).toEqual(['bestFit', 'collapsed', 'customWidth', 'hidden', 'max', 'min', 'outlineLevel', 'phonetic', 'style', 'width']);
  });

  it('refers only to types it holds, and to namespaces it names', () => {
    const codes = new Set(Object.keys(schema.namespaces));
    for (const [key, type] of Object.entries(schema.types)) {
      for (const [child, childType] of Object.entries(type.c)) {
        expect(schema.types[childType]).toBeDefined();
        expect(codes.has(child.slice(0, child.indexOf(':'))) || child.startsWith(':')).toBe(true);
      }
      for (const name of Object.keys(type.a)) if (name.includes(':')) expect(codes.has(name.slice(0, name.indexOf(':')))).toBe(true);
      expect(key).toBeTruthy();
    }
    for (const type of Object.values(schema.roots)) expect(schema.types[type]).toBeDefined();
  });
});
