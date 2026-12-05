import { XMLParser } from 'fast-xml-parser';

// ---------------------------------------------------------------------------
// From XML Schema files to the allow-list the structural validator checks a package against (`attributes.json`, made by
// `scripts/xlsx-fidelity/gen-schema-attributes.mts` from the ECMA-376 transitional schemas: see `README.md` in this folder).
//
// For every element the schema declares (reachable from the roots asked for) it records, as DATA:
//   - the attributes the element may carry, which are required, and for each the values the schema allows (an enumeration, an integer
//     range, a pattern, a boolean, a number);
//   - the child elements it may hold and the type of each (so `<col customFormat="1"/>` and `<c><x/></c>` are both found), or that it
//     holds anything (`xsd:any`: the extension lists).
// It reads schema TEXT given by the caller and touches no file, so it is run by jest on small schemas; the one run on the real
// files is the script. Test support, not part of the build (see `tsconfig.json`).
// ---------------------------------------------------------------------------

/** What a simple type allows: the kind is checked by `checkValue` of the validator. */
export type ValueRule =
  | { k: 'str' }
  | { k: 'bool' }
  | { k: 'num' }
  | { k: 'dt' }
  | { k: 'int'; lo?: number; hi?: number }
  | { k: 'enum'; e: string[] }
  | { k: 'pat'; p: string };

export interface AttributeRule {
  /** Present (true) when the schema requires the attribute. */
  r?: true;
  v: ValueRule;
}

export interface TypeRule {
  /** Attributes by name: the local name, or `{namespace code}:name` for one in a namespace. */
  a: Record<string, AttributeRule>;
  /** Children by `{namespace code}:name`: the key of the type of each (`#text` for an element that holds text only). */
  c: Record<string, string>;
  /** The element holds elements of any kind (`xsd:any`). */
  any?: true;
}

export interface SchemaData {
  /** Namespace codes used in the keys below, and the namespace each stands for. */
  namespaces: Record<string, string>;
  /** Root elements (`{code}:name`) and the key of the type of each. */
  roots: Record<string, string>;
  types: Record<string, TypeRule>;
}

export interface SchemaSource {
  /** The code (`m`, `v`, …) the keys of this namespace get; two sources of one namespace share it. */
  code: string;
  text: string;
  /** The global elements that start the walk: their names, or `'*'` for every global element of the file. */
  roots: string[];
}

type Node = Record<string, unknown>;

const XS = 'http://www.w3.org/2001/XMLSchema';
const XML_NS = 'http://www.w3.org/XML/1998/namespace';
const TEXT = '#text';
const ANY = '#any';

const parser = new XMLParser({ ignoreAttributes: false, attributeNamePrefix: '@', isArray: (_name, _path, _leaf, isAttribute) => !isAttribute, parseAttributeValue: false, parseTagValue: false, processEntities: true });

const localOf = (name: string): string => name.slice(name.indexOf(':') + 1);
const attrOf = (n: Node, name: string): string | undefined => (typeof n[`@${name}`] === 'string' ? (n[`@${name}`] as string) : undefined);
/** The child elements of `n` with a local name (any prefix), in the order of the keys. */
function kidsOf(n: Node, ...names: string[]): Node[] {
  const out: Node[] = [];
  for (const key of Object.keys(n)) {
    if (key.startsWith('@') || key === '#text') continue;
    // (an element with no attribute and no content, such as `<xsd:any/>`, is parsed as an empty string)
    if (names.includes(localOf(key))) out.push(...(n[key] as unknown[]).map((x) => (typeof x === 'object' && x !== null ? (x as Node) : {})));
  }
  return out;
}
const kidOf = (n: Node, ...names: string[]): Node | undefined => kidsOf(n, ...names)[0];

interface Schema {
  code: string;
  ns: string;
  /** Prefix (`''` for the default) to namespace. */
  prefixes: Map<string, string>;
  qualifiedElements: boolean;
  qualifiedAttributes: boolean;
  root: Node;
}

const INT_RANGES: Record<string, [number, number] | undefined> = {
  byte: [-128, 127],
  short: [-32768, 32767],
  int: [-2147483648, 2147483647],
  long: [Number.MIN_SAFE_INTEGER, Number.MAX_SAFE_INTEGER],
  unsignedByte: [0, 255],
  unsignedShort: [0, 65535],
  unsignedInt: [0, 4294967295],
  unsignedLong: [0, Number.MAX_SAFE_INTEGER],
  nonNegativeInteger: [0, Number.MAX_SAFE_INTEGER],
  positiveInteger: [1, Number.MAX_SAFE_INTEGER],
  integer: [Number.MIN_SAFE_INTEGER, Number.MAX_SAFE_INTEGER],
};

/** A pattern facet as a rule, when JavaScript can compile it (a few use the .NET classes `\p{IsBasicLatin}`): any other is no check, like a string. */
function jsPattern(p: string): ValueRule {
  try {
    new RegExp(`^(?:${p})$`, 'u');
    return { k: 'pat', p };
  } catch {
    return { k: 'str' };
  }
}

function builtin(name: string): ValueRule {
  if (name === 'boolean') return { k: 'bool' };
  if (name === 'double' || name === 'float' || name === 'decimal') return { k: 'num' };
  if (name === 'dateTime') return { k: 'dt' };
  const range = INT_RANGES[name];
  return range === undefined ? { k: 'str' } : { k: 'int', lo: range[0], hi: range[1] };
}

/**
 * The allow-list of the schemas given, from the roots they name. An element or a type of an `opaque` namespace (the drawing and the
 * variant-type schemas, which the writer never emits) is not looked up: it is a child that holds anything. Throws on any other reference it
 * cannot resolve (a schema it was not given).
 */
export function buildSchemaData(sources: ReadonlyArray<SchemaSource>, opaque: ReadonlyArray<{ code: string; ns: string }> = []): SchemaData {
  const schemas: Schema[] = [];
  const namespaces: Record<string, string> = {};
  for (const source of sources) {
    const parsed = parser.parse(source.text) as Node;
    const root = (parsed[Object.keys(parsed).find((k) => localOf(k) === 'schema') as string] as Node[])[0];
    const prefixes = new Map<string, string>();
    for (const key of Object.keys(root)) if (key === '@xmlns') prefixes.set('', root[key] as string);
    for (const key of Object.keys(root)) if (key.startsWith('@xmlns:')) prefixes.set(key.slice(7), root[key] as string);
    const ns = attrOf(root, 'targetNamespace') ?? '';
    if (namespaces[source.code] !== undefined && namespaces[source.code] !== ns) throw new Error(`namespace code ${source.code} is used for two namespaces`);
    namespaces[source.code] = ns;
    schemas.push({ code: source.code, ns, prefixes, qualifiedElements: attrOf(root, 'elementFormDefault') === 'qualified', qualifiedAttributes: attrOf(root, 'attributeFormDefault') === 'qualified', root });
  }
  // global declarations by `{namespace}name`
  const declarations = (kind: string): Map<string, { node: Node; schema: Schema }> => {
    const map = new Map<string, { node: Node; schema: Schema }>();
    for (const schema of schemas) for (const n of kidsOf(schema.root, kind)) map.set(`${schema.ns}|${attrOf(n, 'name')}`, { node: n, schema });
    return map;
  };
  const elements = declarations('element');
  const complexTypes = declarations('complexType');
  const simpleTypes = declarations('simpleType');
  const groups = declarations('group');
  const attributeGroups = declarations('attributeGroup');
  const globalAttributes = declarations('attribute');

  /** A QName of `schema` as `{namespace}|local`. */
  const qname = (schema: Schema, name: string): { ns: string; local: string } => {
    const colon = name.indexOf(':');
    if (colon < 0) return { ns: schema.prefixes.get('') ?? schema.ns, local: name };
    const prefix = name.slice(0, colon);
    const ns = prefix === 'xml' ? XML_NS : prefix === 'xsd' || prefix === 'xs' ? XS : schema.prefixes.get(prefix);
    if (ns === undefined) throw new Error(`the prefix ${prefix} of ${name} is not declared`);
    return { ns, local: name.slice(colon + 1) };
  };
  const find = <T>(map: Map<string, T>, schema: Schema, name: string, what: string): T => {
    const q = qname(schema, name);
    // a Microsoft schema names the basic types (ST_Guid, ST_Xstring) in the main namespace where the transitional schema has them in the
    // shared one: so when the namespace has no such declaration the try is the local name, if one declaration in all the schemas has it
    const same = [...map].filter(([key]) => key.endsWith(`|${q.local}`));
    const found = map.get(`${q.ns}|${q.local}`) ?? (same.length === 1 ? same[0][1] : undefined);
    if (found === undefined) throw new Error(`${what} ${name} is not declared in the schemas given`);
    return found;
  };

  // simple types -> value rules
  const simpleMemo = new Map<string, ValueRule>();
  const valueOfType = (schema: Schema, name: string): ValueRule => {
    const q = qname(schema, name);
    if (q.ns === XS) return builtin(q.local);
    const found = find(simpleTypes, schema, name, 'simple type');
    const key = `${found.schema.ns}|${attrOf(found.node, 'name')}`;
    let rule = simpleMemo.get(key);
    if (rule === undefined) {
      rule = valueOfSimple(found.schema, found.node);
      simpleMemo.set(key, rule);
    }
    return rule;
  };
  const valueOfSimple = (schema: Schema, node: Node): ValueRule => {
    const restriction = kidOf(node, 'restriction');
    if (restriction !== undefined) {
      const base = attrOf(restriction, 'base');
      let rule: ValueRule = base === undefined ? { k: 'str' } : valueOfType(schema, base);
      const values = kidsOf(restriction, 'enumeration').map((e) => attrOf(e, 'value') as string);
      if (values.length > 0) return { k: 'enum', e: values };
      const pattern = kidOf(restriction, 'pattern');
      if (pattern !== undefined && rule.k === 'str') return jsPattern(attrOf(pattern, 'value') as string);
      const min = kidOf(restriction, 'minInclusive');
      const max = kidOf(restriction, 'maxInclusive');
      if (rule.k === 'int') rule = { k: 'int', lo: min === undefined ? rule.lo : Number(attrOf(min, 'value')), hi: max === undefined ? rule.hi : Number(attrOf(max, 'value')) };
      return rule;
    }
    const union = kidOf(node, 'union');
    if (union !== undefined) {
      // a union of enumerations is one enumeration; any other union holds what a string holds
      const members = (attrOf(union, 'memberTypes') ?? '').split(/\s+/).filter(Boolean).map((m) => valueOfType(schema, m));
      members.push(...kidsOf(union, 'simpleType').map((s) => valueOfSimple(schema, s)));
      return members.every((m) => m.k === 'enum') ? { k: 'enum', e: members.flatMap((m) => (m as { e: string[] }).e) } : { k: 'str' };
    }
    return { k: 'str' };
  };

  for (const o of opaque) namespaces[o.code] = o.ns;
  const opaqueCode = (ns: string): string | undefined => opaque.find((o) => o.ns === ns)?.code;
  const types: Record<string, TypeRule> = { [TEXT]: { a: {}, c: {} }, [ANY]: { a: {}, c: {}, any: true } };
  const building = new Set<string>();

  const attributesOf = (schema: Schema, node: Node, into: Record<string, AttributeRule>): void => {
    for (const a of kidsOf(node, 'attribute')) {
      const ref = attrOf(a, 'ref');
      let name: string;
      let value: ValueRule;
      if (ref !== undefined) {
        const q = qname(schema, ref);
        if (q.ns === XML_NS) continue;
        const decl = find(globalAttributes, schema, ref, 'attribute');
        name = `${decl.schema.code}:${q.local}`;
        const type = attrOf(decl.node, 'type');
        value = type === undefined ? { k: 'str' } : valueOfType(decl.schema, type);
      } else {
        const local = attrOf(a, 'name') as string;
        name = schema.qualifiedAttributes || attrOf(a, 'form') === 'qualified' ? `${schema.code}:${local}` : local;
        const type = attrOf(a, 'type');
        const inline = kidOf(a, 'simpleType');
        value = type !== undefined ? valueOfType(schema, type) : inline !== undefined ? valueOfSimple(schema, inline) : { k: 'str' };
      }
      into[name] = attrOf(a, 'use') === 'required' ? { r: true, v: value } : { v: value };
    }
    for (const g of kidsOf(node, 'attributeGroup')) {
      const group = find(attributeGroups, schema, attrOf(g, 'ref') as string, 'attribute group');
      attributesOf(group.schema, group.node, into);
    }
  };

  const childrenOf = (schema: Schema, node: Node, owner: string, into: TypeRule): void => {
    for (const el of kidsOf(node, 'element')) {
      const ref = attrOf(el, 'ref');
      const refCode = ref === undefined ? undefined : opaqueCode(qname(schema, ref).ns);
      if (ref !== undefined && refCode !== undefined) into.c[`${refCode}:${qname(schema, ref).local}`] = ANY;
      else if (ref !== undefined) {
        const decl = find(elements, schema, ref, 'element');
        const key = `${decl.schema.code}:${attrOf(decl.node, 'name')}`;
        into.c[key] = typeOfElement(decl.schema, decl.node, key);
      } else {
        const local = attrOf(el, 'name') as string;
        const qualified = schema.qualifiedElements || attrOf(el, 'form') === 'qualified';
        into.c[qualified ? `${schema.code}:${local}` : `:${local}`] = typeOfElement(schema, el, `${owner}/${local}`);
      }
    }
    if (kidsOf(node, 'any').length > 0) into.any = true;
    for (const g of kidsOf(node, 'group')) {
      const group = find(groups, schema, attrOf(g, 'ref') as string, 'group');
      childrenOf(group.schema, group.node, owner, into);
    }
    for (const part of kidsOf(node, 'sequence', 'choice', 'all')) childrenOf(schema, part, owner, into);
  };

  const complexOf = (schema: Schema, node: Node, key: string): string => {
    if (types[key] !== undefined || building.has(key)) return key;
    building.add(key);
    const rule: TypeRule = { a: {}, c: {} };
    types[key] = rule;
    const content = kidOf(node, 'complexContent');
    const simple = kidOf(node, 'simpleContent');
    const derived = kidOf(content ?? simple ?? {}, 'extension', 'restriction');
    if (derived !== undefined) {
      const base = attrOf(derived, 'base');
      if (content !== undefined && base !== undefined && qname(schema, base).ns !== XS) {
        const found = find(complexTypes, schema, base, 'complex type');
        const baseKey = `${found.schema.code}:${attrOf(found.node, 'name')}`;
        complexOf(found.schema, found.node, baseKey);
        Object.assign(rule.a, types[baseKey].a);
        Object.assign(rule.c, types[baseKey].c);
        if (types[baseKey].any) rule.any = true;
      }
      attributesOf(schema, derived, rule.a);
      childrenOf(schema, derived, key, rule);
    } else {
      attributesOf(schema, node, rule.a);
      childrenOf(schema, node, key, rule);
    }
    building.delete(key);
    return key;
  };

  const isSimple = (schema: Schema, name: string): boolean => {
    try {
      find(simpleTypes, schema, name, 'simple type');
      return true;
    } catch {
      return false;
    }
  };

  const typeOfElement = (schema: Schema, el: Node, ownerKey: string): string => {
    const type = attrOf(el, 'type');
    if (type !== undefined) {
      const q = qname(schema, type);
      if (opaqueCode(q.ns) !== undefined) return ANY;
      if (q.ns === XS || isSimple(schema, type)) return TEXT;
      const found = find(complexTypes, schema, type, 'complex type');
      return complexOf(found.schema, found.node, `${found.schema.code}:${attrOf(found.node, 'name')}`);
    }
    const inline = kidOf(el, 'complexType');
    return inline === undefined ? TEXT : complexOf(schema, inline, ownerKey);
  };

  const roots: Record<string, string> = {};
  sources.forEach((source, i) => {
    const schema = schemas[i];
    const globals = kidsOf(schema.root, 'element');
    const wanted = source.roots.includes('*') ? globals : globals.filter((g) => source.roots.includes(attrOf(g, 'name') as string));
    for (const name of source.roots) if (name !== '*' && !wanted.some((g) => attrOf(g, 'name') === name)) throw new Error(`the root element ${name} is not in the schema ${source.code}`);
    for (const g of wanted) roots[`${source.code}:${attrOf(g, 'name')}`] = typeOfElement(schema, g, `${source.code}:${attrOf(g, 'name')}`);
  });
  const sorted = (o: Record<string, unknown>): string[] => Object.keys(o).sort();
  const out: SchemaData = { namespaces, roots: {}, types: {} };
  for (const k of sorted(roots)) out.roots[k] = roots[k];
  for (const k of sorted(types)) {
    const t = types[k];
    const copy: TypeRule = { a: {}, c: {} };
    for (const a of sorted(t.a)) copy.a[a] = t.a[a];
    for (const c of sorted(t.c)) copy.c[c] = t.c[c];
    if (t.any) copy.any = true;
    out.types[k] = copy;
  }
  return out;
}

/** The data as the committed file holds it: one line for the namespaces, one for the roots and one for each type, so a change to the schema is a short diff. */
export function schemaDataToJson(data: SchemaData): string {
  const types = Object.keys(data.types).map((k) => `${JSON.stringify(k)}:${JSON.stringify(data.types[k])}`);
  return `{"namespaces":${JSON.stringify(data.namespaces)},\n"roots":${JSON.stringify(data.roots)},\n"types":{\n${types.join(',\n')}\n}}\n`;
}
