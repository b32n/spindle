import { isMain, type XmlElement } from './xml';
import { parseDecimal } from './read/values';
import { CF_COMPARISONS, CF_DEFAULT_ICON_SET, CF_FORMULA_TYPES, CF_ICON_SETS, CF_TEXT_TYPES, CF_TIME_PERIODS, CF_TWO_OPERANDS, CF_VALUE_TYPES, INT_MAX, INT_MIN, UINT_MAX, xsdInteger } from './cf-values';

// ---------------------------------------------------------------------------
// A `cfRule` element against the schema of ECMA-376 (CT_CfRule, CT_ColorScale, CT_DataBar, CT_IconSet, CT_Cfvo, CT_Color; ST_CfType, ST_ConditionalFormattingOperator, ST_TimePeriod, ST_CfvoType, ST_IconSetType;
// sml.xsd is the only text of the standard on hand, so its clause numbers are not quoted): the attributes each element may carry with the values they may have, the children and their order and
// counts. The writer applies it to a rule kept as written before it writes it (a rule is never written as it is not valid), and the structural validator applies it to every rule of every package the writer makes.
// What is inside an `ext` is anything (the schema says so) and is not looked into. Part of the build (the writer uses it).
// ---------------------------------------------------------------------------

/** `ST_CfType`. */
const CF_TYPES: ReadonlySet<string> = new Set([
  'expression', 'cellIs', 'colorScale', 'dataBar', 'iconSet', 'top10', 'uniqueValues', 'duplicateValues', 'containsText', 'notContainsText', 'beginsWith', 'endsWith', 'containsBlanks', 'notContainsBlanks',
  'containsErrors', 'notContainsErrors', 'timePeriod', 'aboveAverage',
]);

/** `ST_ConditionalFormattingOperator`: the eight comparisons and the four of the text rules. */
const CF_OPERATORS: ReadonlySet<string> = new Set(['lessThan', 'lessThanOrEqual', 'equal', 'notEqual', 'greaterThanOrEqual', 'greaterThan', 'between', 'notBetween', 'containsText', 'notContains', 'beginsWith', 'endsWith']);

type Check = (value: string) => boolean;

const bool: Check = (v) => v === '1' || v === '0' || v === 'true' || v === 'false';
const uint: Check = (v) => xsdInteger(v, 0, UINT_MAX) !== undefined;
const int: Check = (v) => xsdInteger(v, INT_MIN, INT_MAX) !== undefined;
const num: Check = (v) => parseDecimal(v) !== undefined;
const text: Check = () => true;
// (`ST_UnsignedIntHex` of sml.xsd: `xsd:hexBinary` of length 4, that is eight hexadecimal digits, as `AARRGGBB`; the schema gives CT_Color no choice among rgb, theme, indexed and auto, so none is checked)
const hex8: Check = (v) => /^[0-9A-Fa-f]{8}$/.test(v);
const oneOf =
  (set: ReadonlySet<string>): Check =>
  (v) =>
    set.has(v);

interface Spec {
  attrs: ReadonlyMap<string, Check>;
  /** Attributes the schema requires. */
  required?: readonly string[];
  /** The children, in the order of the schema. */
  children: readonly string[];
}

const SPECS: ReadonlyMap<string, Spec> = new Map<string, Spec>([
  [
    'cfRule',
    {
      attrs: new Map<string, Check>([
        ['type', oneOf(CF_TYPES)], ['dxfId', uint], ['priority', int], ['stopIfTrue', bool], ['aboveAverage', bool], ['percent', bool], ['bottom', bool], ['operator', oneOf(CF_OPERATORS)],
        ['text', text], ['timePeriod', oneOf(CF_TIME_PERIODS)], ['rank', uint], ['stdDev', int], ['equalAverage', bool],
      ]),
      required: ['priority'],
      children: ['formula', 'colorScale', 'dataBar', 'iconSet', 'extLst'],
    },
  ],
  ['formula', { attrs: new Map(), children: [] }],
  ['colorScale', { attrs: new Map(), children: ['cfvo', 'color'] }],
  ['dataBar', { attrs: new Map<string, Check>([['minLength', uint], ['maxLength', uint], ['showValue', bool]]), children: ['cfvo', 'color'] }],
  ['iconSet', { attrs: new Map<string, Check>([['iconSet', oneOf(new Set(CF_ICON_SETS.keys()))], ['showValue', bool], ['percent', bool], ['reverse', bool]]), children: ['cfvo'] }],
  ['cfvo', { attrs: new Map<string, Check>([['type', oneOf(CF_VALUE_TYPES)], ['val', text], ['gte', bool]]), required: ['type'], children: ['extLst'] }],
  ['color', { attrs: new Map<string, Check>([['rgb', hex8], ['theme', uint], ['indexed', uint], ['auto', bool], ['tint', num]]), children: [] }],
  ['extLst', { attrs: new Map(), children: ['ext'] }],
]);

/** How many of each child the schema allows: `[min, max]` (the number of `cfvo` and `color` of a scale, a bar and a set). */
const COUNTS: ReadonlyMap<string, ReadonlyMap<string, readonly [number, number]>> = new Map([
  ['cfRule', new Map<string, readonly [number, number]>([['formula', [0, 3]], ['colorScale', [0, 1]], ['dataBar', [0, 1]], ['iconSet', [0, 1]], ['extLst', [0, 1]]])],
  ['colorScale', new Map<string, readonly [number, number]>([['cfvo', [2, Infinity]], ['color', [2, Infinity]]])],
  ['dataBar', new Map<string, readonly [number, number]>([['cfvo', [2, 2]], ['color', [1, 1]]])],
  ['iconSet', new Map<string, readonly [number, number]>([['cfvo', [2, Infinity]]])],
  ['cfvo', new Map<string, readonly [number, number]>([['extLst', [0, 1]]])],
  ['extLst', new Map<string, readonly [number, number]>([['ext', [0, Infinity]]])],
]);

/** Elements whose children keep no order beyond the schema's own (a scale's `cfvo`s come before its `color`s): the order is the position in `Spec.children`. */
function problemOf(el: XmlElement, path: string): string | undefined {
  const spec = SPECS.get(el.name);
  if (spec === undefined || !isMain(el)) return `${path}: <${el.name}> is not an element the schema has here`;
  for (const [name, value] of Object.entries(el.attrs)) {
    const check = spec.attrs.get(name);
    if (check === undefined) return `${path}: attribute ${name} is not one of <${el.name}>`;
    if (!check(value)) return `${path}: ${name}="${value.slice(0, 40)}" is not a value the schema allows`;
  }
  for (const name of spec.required ?? []) if (!Object.prototype.hasOwnProperty.call(el.attrs, name)) return `${path}: <${el.name}> has no ${name}`;
  let last = -1;
  const seen = new Map<string, number>();
  for (const child of el.children) {
    const at = spec.children.indexOf(child.name);
    if (at < 0 || !isMain(child)) return `${path}: <${child.name}> is not a child of <${el.name}>`;
    if (at < last) return `${path}: <${child.name}> is out of order in <${el.name}>`;
    last = at;
    seen.set(child.name, (seen.get(child.name) ?? 0) + 1);
    // (an `ext` holds one element of any namespace and no text, and has a `uri` and no other attribute; what is inside it is not looked into)
    if (el.name === 'extLst') {
      if (child.children.length !== 1 || child.text.trim() !== '' || Object.keys(child.attrs).some((k) => k !== 'uri')) return `${path}/ext: an <ext> has one child element, no text and no attribute but uri`;
      continue;
    }
    const inner = problemOf(child, `${path}/${child.name}`);
    if (inner !== undefined) return inner;
  }
  for (const [name, [min, max]] of COUNTS.get(el.name) ?? []) {
    const n = seen.get(name) ?? 0;
    if (n < min || n > max) return `${path}: <${el.name}> has ${n} <${name}> (${min === max ? min : max === Infinity ? `${min} or more` : `${min} to ${max}`} allowed)`;
  }
  return undefined;
}

/** What each `type` needs to mean something (the schema leaves these optional): the attribute or the children it is about. */
function typeProblem(el: XmlElement): string | undefined {
  const type = el.attrs.type;
  if (type === undefined) return 'cfRule: no type';
  const count = (name: string): number => el.children.filter((c) => c.name === name).length;
  const formulas = count('formula');
  const child = (name: string): XmlElement | undefined => el.children.find((c) => c.name === name);
  if (type === 'cellIs') {
    const operator = el.attrs.operator;
    if (operator === undefined || !CF_COMPARISONS.has(operator)) return 'cfRule: a cellIs rule needs a comparison operator';
    return formulas === (CF_TWO_OPERANDS.has(operator) ? 2 : 1) ? undefined : `cfRule: a cellIs rule with operator ${operator} has ${formulas} formula(s)`;
  }
  if (type === 'expression' || CF_FORMULA_TYPES.has(type)) return formulas === 1 ? undefined : `cfRule: a ${type} rule has ${formulas} formula(s), one is needed`;
  if (type === 'top10') return el.attrs.rank === undefined ? 'cfRule: a top10 rule has no rank' : undefined;
  const text = CF_TEXT_TYPES.get(type);
  if (text !== undefined) {
    if (el.attrs.text === undefined || el.attrs.text === '') return `cfRule: a ${type} rule has no text`;
    if (el.attrs.operator !== undefined && el.attrs.operator !== text.operator) return `cfRule: a ${type} rule has the operator ${el.attrs.operator}`;
    return formulas === 1 ? undefined : `cfRule: a ${type} rule has ${formulas} formula(s), one is needed`;
  }
  if (type === 'timePeriod') return el.attrs.timePeriod === undefined ? 'cfRule: a timePeriod rule has no timePeriod' : undefined;
  if (type === 'colorScale') {
    const scale = child('colorScale');
    if (scale === undefined) return 'cfRule: a colorScale rule has no colorScale';
    return scale.children.filter((c) => c.name === 'cfvo').length === scale.children.filter((c) => c.name === 'color').length ? undefined : 'cfRule: a colour scale has as many colours as thresholds';
  }
  if (type === 'dataBar') return child('dataBar') === undefined ? 'cfRule: a dataBar rule has no dataBar' : undefined;
  if (type === 'iconSet') {
    const set = child('iconSet');
    if (set === undefined) return 'cfRule: an iconSet rule has no iconSet';
    const icons = CF_ICON_SETS.get(set.attrs.iconSet ?? CF_DEFAULT_ICON_SET);
    return set.children.length === icons ? undefined : `cfRule: an icon set of ${icons} icons has ${set.children.length} threshold(s)`;
  }
  return undefined;
}

/** Why a `cfRule` (as a tree) is not one the schema allows, or `undefined` when it is (and has what its type needs). */
export const cfRuleProblem = (rule: XmlElement | undefined): string | undefined => (rule === undefined ? 'it is not XML' : rule.name === 'cfRule' ? (problemOf(rule, 'cfRule') ?? typeProblem(rule)) : `<${rule.name}> is not a cfRule`);
