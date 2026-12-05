import { parseXmlTree } from '../../common/safe-xml';
import { decodeEntities } from '../xml';
import data from './attributes.json';
import type { SchemaData, ValueRule } from './xsd-attributes';

// ---------------------------------------------------------------------------
// The check of one XML part against the allow-list made from the ECMA-376 schemas (`attributes.json`, see `README.md`): every element is
// one its parent may hold, every attribute is one its element may carry, every required attribute is there, and every value is one the
// schema allows for it (an enumeration, an integer range, a pattern, a boolean, a number). It is what catches `<col customFormat="1"/>`,
// which element order and counts do not. Element ORDER is not checked here (the validator does it for workbook and worksheet).
// Part of the test support, not of the build (see `tsconfig.json`).
// ---------------------------------------------------------------------------

const SCHEMA = data as unknown as SchemaData;

const OPEN = '#any';
/**
 * The one allowance made for markup compatibility ([ISO/IEC 29500-3] 7.5), which is no schema element and so is not in the allow-list:
 * `mc:AlternateContent` inside a `filterColumn`, with `mc:Choice` (Requires the x14 namespace; holds the x14 `iconFilter`) and then
 * `mc:Fallback` (holds what a `filterColumn` holds; none for `NoIcons`, a record to be ignored), the form [MS-XLSX] 2.2.4 gives an icon filter by an Excel 2010 icon set. Nowhere else.
 */
const MC_NS = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const MC_PARENTS: ReadonlySet<string> = new Set(['m:CT_FilterColumn']);
const X14_ICON_FILTER = 'x14:iconFilter';
const CODE_OF = new Map(Object.entries(SCHEMA.namespaces).map(([code, ns]) => [ns, code]));
/** Problems reported per part: a sheet with a wrong attribute on a thousand cells says it once per distinct message, and no more than this many. */
const MAX_PROBLEMS = 40;

type RawNode = Record<string, unknown> & { ':@'?: Record<string, string> };

const DOUBLE = /^(?:[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?|[+-]?INF|NaN)$/;
const DATE_TIME = /^-?\d{4,}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(?:\.\d+)?(?:Z|[+-]\d{2}:\d{2})?$/;
const patterns = new Map<string, RegExp>();

/** Why `value` is not one the rule allows, or `undefined` when it is. */
export function valueProblem(rule: ValueRule, value: string): string | undefined {
  switch (rule.k) {
    case 'str':
      return undefined;
    case 'bool':
      return /^(?:1|0|true|false)$/.test(value) ? undefined : 'not a boolean (1, 0, true, false)';
    case 'num':
      return DOUBLE.test(value) ? undefined : 'not a number';
    case 'dt':
      return DATE_TIME.test(value) ? undefined : 'not a date and time';
    case 'int': {
      if (!/^[+-]?\d+$/.test(value)) return 'not an integer';
      const n = Number(value);
      return (rule.lo === undefined || n >= rule.lo) && (rule.hi === undefined || n <= rule.hi) ? undefined : `outside ${rule.lo ?? '-∞'} to ${rule.hi ?? '∞'}`;
    }
    case 'enum':
      return rule.e.includes(value) ? undefined : `not one of ${rule.e.join(', ')}`;
    case 'pat': {
      let re = patterns.get(rule.p);
      if (re === undefined) patterns.set(rule.p, (re = new RegExp(`^(?:${rule.p})$`, 'u')));
      return re.test(value) ? undefined : `not of the form ${rule.p}`;
    }
  }
}

/** `table[key]` when `key` is the table's own: an attribute or element named like a member of `Object.prototype` (`constructor`, `toString`) is no entry of the schema. */
const own = <T>(table: Record<string, T>, key: string): T | undefined => (Object.prototype.hasOwnProperty.call(table, key) ? table[key] : undefined);

/** The tag of a node of the raw tree (`undefined` for a text node). */
const tagOf = (node: RawNode): string => Object.keys(node).find((k) => k !== ':@' && k !== '#text') as string;

/** The namespaces in scope: prefix (`''` for the default) to namespace. */
type Scope = Map<string, string>;

/**
 * The problems of the part `xml` against the schema: `root` is the element the part must have (`m:worksheet`), or `'vml'` for a VML drawing,
 * whose root `<xml>` is no schema element and whose children are checked as roots. `part` is named in each problem.
 */
export function checkSchema(part: string, xml: string, root: string): string[] {
  const tree = parseXmlTree(xml);
  const problems = new Set<string>();
  const say = (message: string): void => {
    if (problems.size < MAX_PROBLEMS) problems.add(`${part}: ${message}`);
  };
  const top = (tree ?? []).find((n) => {
    const tag = tagOf(n as RawNode);
    return tag !== undefined && !tag.startsWith('?');
  }) as RawNode | undefined;
  if (top === undefined) return [`${part}: has no root element`];

  /** `{code}:name` of a tag in scope (`:name` with no namespace; `?:name` for a namespace the schema does not know). */
  const keyOf = (tag: string, scope: Scope, isAttribute: boolean): string => {
    const colon = tag.indexOf(':');
    const local = tag.slice(colon + 1);
    if (isAttribute && colon < 0) return local;
    const uri = scope.get(colon < 0 ? '' : tag.slice(0, colon));
    if (uri === undefined) return `:${local}`;
    return `${CODE_OF.get(uri) ?? `?${uri}`}:${local}`;
  };

  /** The namespaces in scope inside `node`: its parent's and its own declarations (a copy only where it declares one: a sheet of a million cells copies nothing). */
  const enter = (node: RawNode, parent: Scope): Scope => {
    const attrs = node[':@'] ?? {};
    const declared = Object.keys(attrs).filter((k) => k === '@_xmlns' || k.startsWith('@_xmlns:'));
    if (declared.length === 0) return parent;
    const scope: Scope = new Map(parent);
    for (const key of declared) scope.set(key === '@_xmlns' ? '' : key.slice(8), attrs[key]);
    return scope;
  };

  const uriOf = (tag: string, scope: Scope): string | undefined => scope.get(tag.includes(':') ? tag.slice(0, tag.indexOf(':')) : '');

  /** The named allowance for `mc:AlternateContent` (see `MC_PARENTS`): `parent` is the rule of the element that holds it. */
  const visitAlternate = (node: RawNode, parent: { c: Record<string, string> }, scope: Scope): void => {
    const tag = tagOf(node);
    for (const key of Object.keys(node[':@'] ?? {})) if (!/^@_xmlns(?::|$)/.test(key)) say(`<AlternateContent> has the attribute ${key.slice(2)}, which markup compatibility does not give it`);
    const order: string[] = [];
    // `NoIcons` is a record the specification says to ignore, so its Choice stands without a Fallback (a Fallback would be a filter for a reader that does not know x14)
    let noIcons = false;
    for (const kid of node[tag] as RawNode[]) {
      if ('#text' in kid) continue;
      const kidTag = tagOf(kid);
      if (kidTag.startsWith('?')) continue;
      const kidScope = enter(kid, scope);
      const local = kidTag.slice(kidTag.indexOf(':') + 1);
      if (uriOf(kidTag, kidScope) !== MC_NS || (local !== 'Choice' && local !== 'Fallback')) {
        say(`<${local}> is not a child of <AlternateContent> (Choice, then Fallback)`);
        continue;
      }
      order.push(local);
      const attrs = kid[':@'] ?? {};
      for (const key of Object.keys(attrs)) {
        if (/^@_xmlns(?::|$)/.test(key)) continue;
        if (local === 'Choice' && key === '@_Requires') continue;
        say(`<${local}> has the attribute ${key.slice(2)}, which markup compatibility does not give it`);
      }
      if (local === 'Choice') {
        // Requires names prefixes, each in scope: the only namespace the Choice may need here is the x14 one
        const requires = (attrs['@_Requires'] ?? '').split(/\s+/).filter((r) => r !== '');
        if (requires.length !== 1 || kidScope.get(requires[0]) !== SCHEMA.namespaces.x14) say('<Choice> does not Require the x14 namespace by a prefix in scope');
      }
      for (const inner of kid[kidTag] as RawNode[]) {
        if ('#text' in inner) continue;
        const innerTag = tagOf(inner);
        if (innerTag.startsWith('?')) continue;
        const innerScope = enter(inner, kidScope);
        const key = keyOf(innerTag, innerScope, false);
        const innerLocal = innerTag.slice(innerTag.indexOf(':') + 1);
        const type = local === 'Choice' ? (key === X14_ICON_FILTER ? own(SCHEMA.roots, key) : undefined) : own(parent.c, key);
        if (local === 'Choice' && key === X14_ICON_FILTER && inner[':@']?.['@_iconSet'] === 'NoIcons') noIcons = true;
        if (type !== undefined) visit(inner, type, innerScope, innerLocal);
        else say(`<${innerLocal}> is not a child the schema gives <${local}> of an <AlternateContent> in a filterColumn`);
      }
    }
    if (order.join() !== (noIcons ? 'Choice' : 'Choice,Fallback')) say(`<AlternateContent> of a filterColumn must hold ${noIcons ? 'one Choice alone (NoIcons is not a filter)' : 'one Choice and then one Fallback'}, not ${order.join(', ') || 'nothing'}`);
  };

  /** Checks `node` of the type `typeKey`; `scope` is the namespaces in scope inside it. */
  const visit = (node: RawNode, typeKey: string, scope: Scope, name: string): void => {
    // an element of a namespace the allow-list leaves open (the drawing, the variant types, Dublin Core) is not looked into
    if (typeKey === OPEN) return;
    const tag = tagOf(node);
    const attrs = node[':@'] ?? {};
    const rule = SCHEMA.types[typeKey];
    const seen = new Set<string>();
    for (const key of Object.keys(attrs)) {
      const raw = key.slice(2);
      if (raw === 'xmlns' || raw.startsWith('xmlns:')) continue;
      if (raw.startsWith('xml:')) {
        // xml:space is no attribute of the schema but what a text element needs to keep its blanks
        if (raw !== 'xml:space') say(`<${name}> has the attribute ${raw}, which the schema does not give it`);
        continue;
      }
      const attrKey = keyOf(raw, scope, true);
      const allowed = own(rule.a, attrKey);
      if (allowed === undefined) {
        say(`<${name}> has the attribute ${raw}, which the schema does not give it`);
        continue;
      }
      seen.add(attrKey);
      const value = decodeEntities(attrs[key]);
      const problem = valueProblem(allowed.v, value);
      if (problem !== undefined) say(`<${name} ${raw}="${value.slice(0, 40)}">: the value is ${problem}`);
    }
    for (const attrKey of Object.keys(rule.a)) if (rule.a[attrKey].r === true && !seen.has(attrKey)) say(`<${name}> lacks the attribute ${attrKey.replace(/^[a-z0-9]+:/, '')}, which the schema requires`);
    for (const kid of node[tag] as RawNode[]) {
      if ('#text' in kid) continue;
      const kidTag = tagOf(kid);
      if (kidTag.startsWith('?')) continue;
      const kidScope = enter(kid, scope);
      const childType = own(rule.c, keyOf(kidTag, kidScope, false));
      const local = kidTag.slice(kidTag.indexOf(':') + 1);
      if (childType !== undefined) visit(kid, childType, kidScope, local);
      else if (local === 'AlternateContent' && uriOf(kidTag, kidScope) === MC_NS && MC_PARENTS.has(typeKey)) visitAlternate(kid, rule, kidScope);
      else if (rule.any !== true) say(`<${local}> is not a child the schema gives <${name}>`);
    }
  };

  const rootTag = tagOf(top);
  const scope = enter(top, new Map());
  if (root === 'vml') {
    if (rootTag !== 'xml') say('the root is not <xml>');
    for (const kid of top[rootTag] as RawNode[]) {
      if ('#text' in kid) continue;
      const kidTag = tagOf(kid);
      const kidScope = enter(kid, scope);
      const type = own(SCHEMA.roots, keyOf(kidTag, kidScope, false));
      const local = kidTag.slice(kidTag.indexOf(':') + 1);
      if (type === undefined) say(`<${local}> is not an element of the VML schemas`);
      else visit(kid, type, kidScope, local);
    }
  } else {
    const key = keyOf(rootTag, scope, false);
    if (key !== root) say(`the root is <${rootTag.slice(rootTag.indexOf(':') + 1)}>, not <${root.slice(root.indexOf(':') + 1)}>`);
    else visit(top, SCHEMA.roots[root], scope, rootTag.slice(rootTag.indexOf(':') + 1));
  }
  return [...problems];
}
