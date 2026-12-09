import type { SpreadsheetCfIconSet, SpreadsheetCfKind, SpreadsheetCfOperator, SpreadsheetCfTimePeriod, SpreadsheetCfValueType } from '@b32nio/spindle-shared/export/xlsx';

// ---------------------------------------------------------------------------
// What conditional formatting (`conditionalFormatting`, `cfRule`) may hold in a file, as the schema of ECMA-376 defines it (CT_CfRule, CT_ColorScale, CT_DataBar, CT_IconSet, CT_Cfvo,
// ST_CfType, ST_ConditionalFormattingOperator, ST_TimePeriod, ST_CfvoType, ST_IconSetType; sml.xsd is the only text of the standard available to check against: the clause numbers
// of its prose are not quoted, and nothing here says what Excel does with a value, D8). One module for the reader, the writer, the structural validator and the loss detector, so the four
// agree; `cf-values.test.ts` pins the lists to the allow-list made from the schema (`schema/attributes.json`).
// ---------------------------------------------------------------------------

/** `ST_ConditionalFormattingOperator` of a `cellIs` rule: the comparisons (the schema's list also holds the four of the text rules, which are rules of their own here). */
export const CF_COMPARISONS: ReadonlySet<string> = new Set<SpreadsheetCfOperator>(['lessThan', 'lessThanOrEqual', 'equal', 'notEqual', 'greaterThanOrEqual', 'greaterThan', 'between', 'notBetween']);

/** The operators that take two formulas. */
export const CF_TWO_OPERANDS: ReadonlySet<string> = new Set(['between', 'notBetween']);

/** `ST_CfType` of the rules that are only a formula, besides `expression`. */
export const CF_FORMULA_TYPES: ReadonlySet<string> = new Set(['containsBlanks', 'notContainsBlanks', 'containsErrors', 'notContainsErrors']);

/** The text rules: `ST_CfType` to the match of the model and the `operator` the file gives it (CT_CfRule `operator`: `containsText`, `notContains`, `beginsWith`, `endsWith`). */
export const CF_TEXT_TYPES: ReadonlyMap<string, { match: 'contains' | 'notContains' | 'beginsWith' | 'endsWith'; operator: string }> = new Map([
  ['containsText', { match: 'contains', operator: 'containsText' }],
  ['notContainsText', { match: 'notContains', operator: 'notContains' }],
  ['beginsWith', { match: 'beginsWith', operator: 'beginsWith' }],
  ['endsWith', { match: 'endsWith', operator: 'endsWith' }],
]);

/** The file's type of a text rule, by the match of the model. */
export const CF_TEXT_FILE_TYPE: ReadonlyMap<string, string> = new Map([
  ['contains', 'containsText'],
  ['notContains', 'notContainsText'],
  ['beginsWith', 'beginsWith'],
  ['endsWith', 'endsWith'],
]);

/** `ST_CfvoType`. */
export const CF_VALUE_TYPES: ReadonlySet<string> = new Set<SpreadsheetCfValueType>(['num', 'percent', 'max', 'min', 'formula', 'percentile']);

/** The `cfvo` types that carry a number in `val`. */
export const CF_NUMERIC_VALUE_TYPES: ReadonlySet<string> = new Set(['num', 'percent', 'percentile']);

/** `ST_TimePeriod`. */
export const CF_TIME_PERIODS: ReadonlySet<string> = new Set<SpreadsheetCfTimePeriod>(['today', 'yesterday', 'tomorrow', 'last7Days', 'thisMonth', 'lastMonth', 'nextMonth', 'thisWeek', 'lastWeek', 'nextWeek']);

/** `ST_IconSetType` (the 17 names of the schema) with the number of icons of each, which is the number of thresholds (`cfvo`) a rule of the set has. */
export const CF_ICON_SETS: ReadonlyMap<string, number> = new Map<SpreadsheetCfIconSet, number>([
  ['3Arrows', 3], ['3ArrowsGray', 3], ['3Flags', 3], ['3TrafficLights1', 3], ['3TrafficLights2', 3], ['3Signs', 3], ['3Symbols', 3], ['3Symbols2', 3],
  ['4Arrows', 4], ['4ArrowsGray', 4], ['4RedToBlack', 4], ['4Rating', 4], ['4TrafficLights', 4],
  ['5Arrows', 5], ['5ArrowsGray', 5], ['5Rating', 5], ['5Quarters', 5],
]);

/** The icon set a rule has when `iconSet` is absent (CT_IconSet's default). */
export const CF_DEFAULT_ICON_SET: SpreadsheetCfIconSet = '3TrafficLights1';

/** The `uri` of the extension in a `cfRule`'s own `extLst` that links the rule to its Excel 2010 twin in the sheet's `extLst` ([MS-XLSX] x14 `id`, the GUID of the x14 `cfRule`). */
export const CF_EXT_ID_URI = '{B025F937-C7B1-47D3-B67F-A62EFF666E3E}';

/** A GUID in braces, as the x14 `id` of a rule holds it. */
export const CF_GUID = /^\{[0-9A-Fa-f]{8}(-[0-9A-Fa-f]{4}){3}-[0-9A-Fa-f]{12}\}$/;

/** The `cfRule` attributes a rule of the model carries for each file type: what is outside the set is not modelled, and the element is kept as written. */
const COMMON_ATTRIBUTES = ['type', 'priority', 'dxfId', 'stopIfTrue'];
export const CF_MODELLED_ATTRIBUTES: ReadonlyMap<string, ReadonlySet<string>> = new Map(
  (
    [
      ['cellIs', ['operator']],
      ['expression', []],
      ['containsBlanks', []],
      ['notContainsBlanks', []],
      ['containsErrors', []],
      ['notContainsErrors', []],
      ['top10', ['rank', 'percent', 'bottom']],
      ['aboveAverage', ['aboveAverage', 'equalAverage', 'stdDev']],
      ['duplicateValues', []],
      ['uniqueValues', []],
      ['containsText', ['operator', 'text']],
      ['notContainsText', ['operator', 'text']],
      ['beginsWith', ['operator', 'text']],
      ['endsWith', ['operator', 'text']],
      ['timePeriod', ['timePeriod']],
      ['colorScale', []],
      ['dataBar', []],
      ['iconSet', []],
    ] as Array<[string, string[]]>
  ).map(([type, extra]) => [type, new Set([...COMMON_ATTRIBUTES, ...extra])])
);

/** Longest `text` of a text rule (characters): the editor's own bound (Excel's longest formula text is 8,192 and a quoted text in one is shorter; not a number from the schema). */
export const MAX_CF_TEXT = 255;

/** Longest formula or `cfvo` value text kept (characters): Excel's own limit for a formula (8,192). */
export const MAX_CF_FORMULA_CHARS = 8192;

/** Longest `cfRule` element kept as written (characters): a rule has a few hundred, the bound is the editor's own. */
export const MAX_CF_RAW_CHARS = 16 * 1024;

/** Most ranges one `conditionalFormatting` block keeps: the editor's own bound (a sheet has 17 billion cells, and a block of thousands of single cells is already unusual). */
export const MAX_CF_BLOCK_RANGES = 1024;

/** Most elements (the rule's own included) a `cfRule` is read from: a rule with more is not modelled, it is kept as written. A colour scale with three stops has 8, an icon set with five and an extension 12. */
export const MAX_CF_RULE_ELEMENTS = 64;

/** The `priority` and `stdDev` of the schema are `xsd:int`, the others (`dxfId`, `rank`, `minLength`...) `xsd:unsignedInt`. */
export const INT_MIN = -2147483648;
export const INT_MAX = 2147483647;
export const UINT_MAX = 4294967295;

const INTEGER = /^[+-]?\d{1,10}$/;

/** A whole number written in digits (an optional sign), in `[lo, hi]`, or `undefined` for anything else (`1.0`, `1e3`, blanks, an empty text, a number out of range). */
export function xsdInteger(text: string | undefined, lo: number, hi: number): number | undefined {
  if (text === undefined || !INTEGER.test(text)) return undefined;
  const n = Number(text);
  return n >= lo && n <= hi ? n : undefined;
}

/** `A1` of a 0-based cell: the cell a rule's relative references start from. */
export function cellName(row: number, col: number): string {
  let letters = '';
  for (let n = col + 1; n > 0; n = Math.floor((n - 1) / 26)) letters = String.fromCharCode(65 + ((n - 1) % 26)) + letters;
  return `${letters}${row + 1}`;
}

/** A text as a formula's string literal (quotes doubled). */
export const quoteText = (text: string): string => `"${text.replace(/"/g, '""')}"`;

/**
 * The formula of a text rule, the forms producers write for the four matches, relative to the cell `anchor` (the top left cell of the rule's first range): `NOT(ISERROR(SEARCH(...)))`,
 * `ISERROR(SEARCH(...))`, `LEFT(...)=` and `RIGHT(...)=`. The editor evaluates a text rule from its `text`; this is what a file gets (UNVERIFIED in Excel: these are the usual spellings, not a text of the standard).
 */
export function textRuleFormula(match: 'contains' | 'notContains' | 'beginsWith' | 'endsWith', text: string, anchor: string): string {
  const quoted = quoteText(text);
  switch (match) {
    case 'contains':
      return `NOT(ISERROR(SEARCH(${quoted},${anchor})))`;
    case 'notContains':
      return `ISERROR(SEARCH(${quoted},${anchor}))`;
    case 'beginsWith':
      return `LEFT(${anchor},LEN(${quoted}))=${quoted}`;
    default:
      return `RIGHT(${anchor},LEN(${quoted}))=${quoted}`;
  }
}

/**
 * The formula a `timePeriod` rule is written with beside its `timePeriod` attribute, relative to the cell `anchor`: the spellings producers use (the week ones use WEEKDAY with Sunday as the first day, as
 * the default of the function does). UNVERIFIED in Excel: the editor evaluates the rule from the period, and the schema (CT_CfRule) allows a formula next to it without saying what it is for.
 */
export function timePeriodFormula(period: SpreadsheetCfTimePeriod, a: string): string {
  switch (period) {
    case 'today':
      return `FLOOR(${a},1)=TODAY()`;
    case 'yesterday':
      return `FLOOR(${a},1)=TODAY()-1`;
    case 'tomorrow':
      return `FLOOR(${a},1)=TODAY()+1`;
    case 'last7Days':
      return `AND(TODAY()-FLOOR(${a},1)<=6,FLOOR(${a},1)<=TODAY())`;
    case 'thisMonth':
      return `AND(MONTH(${a})=MONTH(TODAY()),YEAR(${a})=YEAR(TODAY()))`;
    case 'lastMonth':
      return `AND(MONTH(${a})=MONTH(EDATE(TODAY(),0-1)),YEAR(${a})=YEAR(EDATE(TODAY(),0-1)))`;
    case 'nextMonth':
      return `AND(MONTH(${a})=MONTH(EDATE(TODAY(),0+1)),YEAR(${a})=YEAR(EDATE(TODAY(),0+1)))`;
    case 'thisWeek':
      return `AND(TODAY()-ROUNDDOWN(${a},0)<=WEEKDAY(TODAY())-1,ROUNDDOWN(${a},0)-TODAY()<=7-WEEKDAY(TODAY()))`;
    case 'lastWeek':
      return `AND(TODAY()-ROUNDDOWN(${a},0)>=(WEEKDAY(TODAY())),TODAY()-ROUNDDOWN(${a},0)<(WEEKDAY(TODAY())+7))`;
    default:
      return `AND(ROUNDDOWN(${a},0)-TODAY()>(7-WEEKDAY(TODAY())),ROUNDDOWN(${a},0)-TODAY()<(15-WEEKDAY(TODAY())))`;
  }
}

/** The kinds of a rule, for the places that tell which file type a kind is written as. */
export type CfKindName = SpreadsheetCfKind['kind'];

// ---- the start tag of a rule kept as written ------------------------------------------------------------------------------------------------
// A rule kept as written (`raw`) does not hold the three attributes the model has fields for (`priority`, `dxfId`, `stopIfTrue`): the reader takes them out of its start tag and the writer puts the model's in, so the text
// of a rule is the same however many times it is read and written (a `dxfId` is an index the writer makes again, a `priority` is the model's).

const ATTRIBUTE = /\s*([^\s=/>]+)\s*=\s*(?:"[^"]*"|'[^']*')/y;
const TAG_END = /\s*(\/?)>/y;

/** The attributes the model owns on a rule's start tag. */
export const CF_OWN_ATTRIBUTES: ReadonlySet<string> = new Set(['priority', 'dxfId', 'stopIfTrue']);

/** The start tag of an element's text: its name, its attributes as written (name and text), and the text after the tag; `undefined` when the text does not begin with a start tag of that form. */
export function readStartTag(xml: string): { name: string; attrs: Array<{ name: string; text: string }>; selfClosing: boolean; rest: string } | undefined {
  const open = /^<([^\s/>]+)/.exec(xml);
  if (open === null) return undefined;
  const attrs: Array<{ name: string; text: string }> = [];
  let at = open[0].length;
  for (;;) {
    ATTRIBUTE.lastIndex = at;
    const m = ATTRIBUTE.exec(xml);
    if (m === null) break;
    attrs.push({ name: m[1], text: m[0].trimStart() });
    at += m[0].length;
  }
  TAG_END.lastIndex = at;
  const close = TAG_END.exec(xml);
  return close === null ? undefined : { name: open[1], attrs, selfClosing: close[1] === '/', rest: xml.slice(at + close[0].length) };
}

/** `xml` with the attributes of its start tag that `drop` names taken out and `add` (attribute text, a leading blank each) put after the others; unchanged when it has no start tag of the form `readStartTag` reads. */
export function rewriteStartTag(xml: string, drop: ReadonlySet<string>, add: string): string {
  const tag = readStartTag(xml);
  if (tag === undefined) return xml;
  return `<${tag.name}${tag.attrs.filter((a) => !drop.has(a.name)).map((a) => ` ${a.text}`).join('')}${add}${tag.selfClosing ? '/>' : '>'}${tag.rest}`;
}
