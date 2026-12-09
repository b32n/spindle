import type { SpreadsheetCfIconSet, SpreadsheetCfRule, SpreadsheetCfValue, SpreadsheetConditionalFormat, SpreadsheetMergedRange } from '@b32nio/spindle-shared/export/xlsx';
import { isMain, namespaceCode, NOT_XML, type XmlElement } from '../xml';
import {
  CF_COMPARISONS,
  CF_DEFAULT_ICON_SET,
  CF_FORMULA_TYPES,
  CF_ICON_SETS,
  CF_MODELLED_ATTRIBUTES,
  CF_NUMERIC_VALUE_TYPES,
  CF_OWN_ATTRIBUTES,
  CF_TEXT_TYPES,
  CF_TIME_PERIODS,
  CF_TWO_OPERANDS,
  CF_VALUE_TYPES,
  INT_MAX,
  INT_MIN,
  MAX_CF_BLOCK_RANGES,
  MAX_CF_FORMULA_CHARS,
  MAX_CF_RAW_CHARS,
  MAX_CF_RULE_ELEMENTS,
  rewriteStartTag,
  MAX_CF_TEXT,
  UINT_MAX,
  xsdInteger,
} from '../cf-values';
import { cfElement, cfRawProblem, cfTreeProblem, extLink, withoutComments } from '../cf-keep';
import { declaredIn, standalone } from '../opaque/fragments';
import { flat } from './capped';
import { readColor, DEFAULT_THEME_COLORS, type ColorContext } from './colors';
import type { LookCache } from './cell-style';
import { parseRangeRef } from './cell-ref';
import { namespaceOf, scanXml, type SaxAttrs, type SaxScope } from './sax';
import type { ReadBudget } from './sheet';
import { parseDecimal, xsdBoolAttr } from './values';

// ---------------------------------------------------------------------------
// Conditional formatting of a worksheet (S17): the `conditionalFormatting` blocks and their `cfRule`s, read as events beside `sheetData` (a block is never a tree; a rule is a small
// one of at most `MAX_CF_RULE_ELEMENTS` elements, built from the events of its own element and dropped when it is read). Everything is validated against the schema of ECMA-376 (CT_ConditionalFormatting,
// CT_CfRule, CT_ColorScale, CT_DataBar, CT_IconSet, CT_Cfvo; the allow-list is `cf-values.ts`, pinned to `schema/attributes.json` by a test; sml.xsd is the only text of the standard on hand, so the
// clause numbers of its prose are not quoted): an attribute outside its enumeration or range, a count of children the schema or the type does not allow, a colour that is not one.
//
// What a rule becomes (`SpreadsheetCfRule`):
//   - a rule the editor models is its `kind` with the fields of that kind, `priority`, `stopIfTrue` and the `format` of its `dxfId` (the `dxfs` entry, read as the editor's flat style and number format);
//   - a rule the editor does not fully model keeps `raw`, the original `cfRule` element made to stand alone (the namespaces it uses declared on it). A rule with an unknown `type`, or
//     one whose structure or values are not valid for its type, is `opaque`: only `raw`, not applied. A rule that is modelled but has more than the model holds (an attribute outside the
//     modelled set, a child other than its formulas and its colour scale, data bar or icon set, an extension other than the link to its Excel 2010 twin, a value out of range) keeps `raw` too and is applied from its structured part (the formula of a text rule, or of a time period rule, is not a reason: the
//     writer makes it again). The link (`extLst/ext[@uri=CF_EXT_ID_URI]/x14:id`) is `extId`, not raw;
//   - the Excel 2010 form of a rule (`x14:conditionalFormatting` in the sheet's `extLst`) is not read here: it stays in the kept extension list.
//
// Bounds (hostile files): rules, ranges and the characters of kept raw text draw on the package's budget (`ImportLimits.maxCfRules`, `maxCfRanges`, `maxCfRawChars`; one block keeps at most
// `MAX_CF_BLOCK_RANGES` ranges, one rule at most `MAX_CF_RAW_CHARS` of raw text); every cut is counted in the loss report (`xlsx.package.sizeLimit`) and a warning. A rule past the rules budget is not
// built at all, so a million of them cost a scan and no memory. The strings kept are copies of their own (`flat`). Attributes come as null-prototype objects and nothing is indexed by a name of the file.
// ---------------------------------------------------------------------------

/** What `parseCfRule` makes of one `cfRule`. */
export interface ParsedRule {
  /** The rule as the editor holds it (no `format`: that is the `dxfId`'s, and no `raw`). */
  rule: SpreadsheetCfRule;
  /** The file's `dxfId`, when it is a valid one. */
  dxfId?: number;
  /** The element has more than the rule holds (or, for an `opaque` rule, all of it): it is to be kept as written. */
  raw: boolean;
}

/** The colours the detector resolves with when it has no workbook: the Office theme (every `theme` index of the file is one of them) and the default palette. */
export const DEFAULT_CF_COLORS: ColorContext = { themeColors: DEFAULT_THEME_COLORS };

const kidsOf = (el: XmlElement, name: string): XmlElement[] => el.children.filter((c) => c.name === name && isMain(c));

/** A threshold (`cfvo`) of a colour scale, data bar or icon set; `undefined` when it is not a valid one. `extra` is set when the element has something the model does not hold. */
function readCfvo(el: XmlElement, extra: { n: boolean }): SpreadsheetCfValue | undefined {
  const type = el.attrs.type;
  if (type === undefined || !CF_VALUE_TYPES.has(type)) return undefined;
  const out: SpreadsheetCfValue = { type: type as SpreadsheetCfValue['type'] };
  const val = el.attrs.val;
  if (CF_NUMERIC_VALUE_TYPES.has(type)) {
    if (val === undefined || parseDecimal(val) === undefined) return undefined;
    out.value = flat(val.trim());
  } else if (type === 'formula') {
    if (val === undefined || val.trim() === '' || val.length > MAX_CF_FORMULA_CHARS || NOT_XML.test(val)) return undefined;
    out.value = flat(val);
  }
  const gte = el.attrs.gte;
  if (gte !== undefined) {
    const flag = xsdBoolAttr(gte);
    if (flag === undefined) return undefined;
    if (!flag) out.gte = false;
  }
  // (`val` of a `min` or `max` is ignored by the schema's meaning of the type; any other attribute or a child is more than the model holds)
  if (Object.keys(el.attrs).some((k) => k !== 'type' && k !== 'val' && k !== 'gte') || el.children.length > 0) extra.n = true;
  return out;
}

/** A colour (`color`): its `#rrggbb`, or `undefined` for one that cannot be resolved (`auto`, a bad `rgb`, an index the palette lacks). */
function readCfColor(el: XmlElement, colors: ColorContext, extra: { n: boolean }): string | undefined {
  if (Object.keys(el.attrs).some((k) => k !== 'rgb' && k !== 'theme' && k !== 'indexed' && k !== 'auto' && k !== 'tint') || el.children.length > 0) extra.n = true;
  return readColor(el, colors)?.resolved;
}

/** The text of a formula element when it is one the editor can hold (not empty, within Excel's length, no character XML cannot hold). */
function formulaText(el: XmlElement): string | undefined {
  const t = el.text;
  return t.trim() === '' || t.length > MAX_CF_FORMULA_CHARS || NOT_XML.test(t) ? undefined : flat(t);
}

/**
 * One `cfRule` as the editor holds it. Never throws, and
 * everything it keeps is a copy of its own.
 */
export function parseCfRule(el: XmlElement, colors: ColorContext): ParsedRule {
  const a = el.attrs;
  const priority = xsdInteger(a.priority, INT_MIN, INT_MAX);
  const stopFlag = a.stopIfTrue === undefined ? false : xsdBoolAttr(a.stopIfTrue);
  const dxfId = a.dxfId === undefined ? undefined : xsdInteger(a.dxfId, 0, UINT_MAX);
  // what is not valid in the common attributes is not modelled: the element is kept as written
  let raw = (a.stopIfTrue !== undefined && stopFlag === undefined) || (a.dxfId !== undefined && dxfId === undefined) || priority === undefined;
  const common = { priority: priority ?? INT_MAX, ...(stopFlag === true ? { stopIfTrue: true as const } : {}) };
  const done = (rule: SpreadsheetCfRule): ParsedRule => ({ rule, ...(dxfId === undefined ? {} : { dxfId }), raw });
  const opaque = (): ParsedRule => {
    raw = true;
    return done({ kind: 'opaque', ...common });
  };
  const type = a.type;
  const allowed = type === undefined ? undefined : CF_MODELLED_ATTRIBUTES.get(type);
  // (the schema requires `priority`: a rule without a usable one is read as the last of the rules (the largest priority), as one with an invalid `dxfId` or stop flag is read without it: applied, kept as written, and written back with a priority, so the file the editor writes holds what it applied)
  if (type === undefined || allowed === undefined) return opaque();
  for (const name of Object.keys(a)) if (!allowed.has(name)) raw = true;

  const consumed = new Set<XmlElement>();
  const take = (name: string): XmlElement[] => {
    const found = kidsOf(el, name);
    for (const c of found) consumed.add(c);
    return found;
  };
  const formulas = (n: number): string[] | undefined => {
    const found = take('formula');
    if (found.length !== n) return undefined;
    const texts = found.map(formulaText);
    return texts.every((t): t is string => t !== undefined) ? texts : undefined;
  };
  const flag = (name: string): boolean | undefined => {
    const v = a[name];
    if (v === undefined) return undefined;
    const b = xsdBoolAttr(v);
    if (b === undefined) raw = true;
    return b;
  };
  const extra = { n: false };
  let rule: SpreadsheetCfRule | undefined;

  if (type === 'cellIs') {
    const operator = a.operator;
    const two = operator !== undefined && CF_TWO_OPERANDS.has(operator);
    const list = operator !== undefined && CF_COMPARISONS.has(operator) ? formulas(two ? 2 : 1) : undefined;
    if (list === undefined) return opaque();
    rule = { kind: 'cellIs', operator: operator as 'equal', formulas: list, ...common };
  } else if (type === 'expression' || CF_FORMULA_TYPES.has(type)) {
    const list = formulas(1);
    if (list === undefined) return opaque();
    rule = { kind: 'expression', formula: list[0], ...(type === 'expression' ? {} : { fileType: type as 'containsBlanks' }), ...common };
  } else if (type === 'top10') {
    const rank = xsdInteger(a.rank, 1, UINT_MAX);
    if (rank === undefined) return opaque();
    rule = { kind: 'top10', rank, ...(flag('percent') === true ? { percent: true as const } : {}), ...(flag('bottom') === true ? { bottom: true as const } : {}), ...common };
  } else if (type === 'aboveAverage') {
    const stdDev = a.stdDev === undefined ? undefined : xsdInteger(a.stdDev, 1, INT_MAX);
    if (a.stdDev !== undefined && stdDev === undefined) raw = true;
    rule = {
      kind: 'aboveAverage',
      ...(flag('aboveAverage') === false ? { below: true as const } : {}),
      ...(flag('equalAverage') === true ? { equalAverage: true as const } : {}),
      ...(stdDev === undefined ? {} : { stdDev }),
      ...common,
    };
  } else if (type === 'duplicateValues' || type === 'uniqueValues') {
    rule = { kind: 'duplicateValues', ...(type === 'uniqueValues' ? { unique: true as const } : {}), ...common };
  } else if (CF_TEXT_TYPES.has(type)) {
    const spec = CF_TEXT_TYPES.get(type) as { match: 'contains'; operator: string };
    const text = a.text;
    if (text === undefined || text === '' || text.length > MAX_CF_TEXT || NOT_XML.test(text) || (a.operator !== undefined && a.operator !== spec.operator)) return opaque();
    // (the formula the file gives beside the text is the writer's to make again, as a time period's is: the editor applies the text, and the formula it writes follows the rows and columns; one formula is what the schema's type has, any other count is not valid and is not kept)
    if (take('formula').length !== 1) raw = true;
    rule = { kind: 'containsText', match: spec.match, text: flat(text), ...common };
  } else if (type === 'timePeriod') {
    const period = a.timePeriod;
    if (period === undefined || !CF_TIME_PERIODS.has(period)) return opaque();
    // (the formula the file gives beside the period is the writer's to make again)
    take('formula');
    rule = { kind: 'timePeriod', period: period as 'today', ...common };
  } else if (type === 'colorScale') {
    const scales = take('colorScale');
    if (scales.length !== 1) return opaque();
    const scale = scales[0];
    const values = kidsOf(scale, 'cfvo');
    const colorEls = kidsOf(scale, 'color');
    if (Object.keys(scale.attrs).length > 0 || values.length + colorEls.length !== scale.children.length) extra.n = true;
    if ((values.length !== 2 && values.length !== 3) || colorEls.length !== values.length) return opaque();
    const stops: Array<{ value: SpreadsheetCfValue; color: string }> = [];
    for (let i = 0; i < values.length; i++) {
      const value = readCfvo(values[i], extra);
      const color = readCfColor(colorEls[i], colors, extra);
      if (value === undefined || color === undefined) return opaque();
      stops.push({ value, color });
    }
    rule = { kind: 'colorScale', stops, ...common };
  } else if (type === 'dataBar') {
    const bars = take('dataBar');
    if (bars.length !== 1) return opaque();
    const bar = bars[0];
    const values = kidsOf(bar, 'cfvo');
    const colorEls = kidsOf(bar, 'color');
    if (values.length + colorEls.length !== bar.children.length) extra.n = true;
    if (values.length !== 2 || colorEls.length !== 1) return opaque();
    const min = readCfvo(values[0], extra);
    const max = readCfvo(values[1], extra);
    const color = readCfColor(colorEls[0], colors, extra);
    if (min === undefined || max === undefined || color === undefined) return opaque();
    // the lengths are percentages of the cell's width (the schema's type is any unsigned int; a value over 100 is not one the editor draws, so it is left to the raw element)
    const length = (name: string): number | undefined => {
      const n = bar.attrs[name] === undefined ? undefined : xsdInteger(bar.attrs[name], 0, 100);
      if (bar.attrs[name] !== undefined && n === undefined) extra.n = true;
      return n;
    };
    const minLength = length('minLength');
    const maxLength = length('maxLength');
    const showValue = bar.attrs.showValue === undefined ? undefined : xsdBoolAttr(bar.attrs.showValue);
    if (bar.attrs.showValue !== undefined && showValue === undefined) extra.n = true;
    if (Object.keys(bar.attrs).some((k) => k !== 'minLength' && k !== 'maxLength' && k !== 'showValue')) extra.n = true;
    rule = { kind: 'dataBar', min, max, color, ...(minLength === undefined ? {} : { minLength }), ...(maxLength === undefined ? {} : { maxLength }), ...(showValue === false ? { showValue: false as const } : {}), ...common };
  } else {
    const sets = take('iconSet');
    if (sets.length !== 1) return opaque();
    const set = sets[0];
    const name = set.attrs.iconSet ?? CF_DEFAULT_ICON_SET;
    const count = CF_ICON_SETS.get(name);
    const values = kidsOf(set, 'cfvo');
    if (values.length !== set.children.length) extra.n = true;
    if (count === undefined || values.length !== count) return opaque();
    const thresholds: SpreadsheetCfValue[] = [];
    for (const v of values) {
      const value = readCfvo(v, extra);
      if (value === undefined) return opaque();
      thresholds.push(value);
    }
    const flagOf = (n: string): boolean | undefined => {
      const v = set.attrs[n] === undefined ? undefined : xsdBoolAttr(set.attrs[n]);
      if (set.attrs[n] !== undefined && v === undefined) extra.n = true;
      return v;
    };
    const showValue = flagOf('showValue');
    const percent = flagOf('percent');
    const reverse = flagOf('reverse');
    if (Object.keys(set.attrs).some((k) => k !== 'iconSet' && k !== 'showValue' && k !== 'percent' && k !== 'reverse')) extra.n = true;
    rule = {
      kind: 'iconSet',
      iconSet: name as SpreadsheetCfIconSet,
      thresholds,
      ...(showValue === false ? { showValue: false as const } : {}),
      ...(percent === false ? { percent: false as const } : {}),
      ...(reverse === true ? { reverse: true as const } : {}),
      ...common,
    };
  }

  // the rule's own extension list: the link to its Excel 2010 twin is modelled (data bars and icon sets only), every other extension is kept as written
  const lists = take('extLst');
  if (lists.length > 0) {
    const target = rule.kind === 'dataBar' || rule.kind === 'iconSet' ? rule : undefined;
    for (const list of lists) {
      if (Object.keys(list.attrs).length > 0) extra.n = true;
      for (const ext of list.children) {
        const id = target !== undefined && target.extId === undefined ? extLink(ext) : undefined;
        if (id === undefined || target === undefined) extra.n = true;
        else target.extId = id;
      }
    }
  }
  if (extra.n || el.children.some((c) => !consumed.has(c))) raw = true;
  return done(rule);
}

/** The `sqref` of a block: its ranges (each a valid range of the sheet), and how many entries were not one or were left out. */
export function parseSqref(sqref: string, room: number): { ranges: SpreadsheetMergedRange[]; invalid: number; leftOut: number } {
  const ranges: SpreadsheetMergedRange[] = [];
  let invalid = 0;
  let leftOut = 0;
  const n = sqref.length;
  let i = 0;
  while (i < n) {
    // (the list is separated by blanks: found by hand, so a hundred thousand entries are not an array of them first)
    while (i < n && isBlank(sqref.charCodeAt(i))) i++;
    const from = i;
    while (i < n && !isBlank(sqref.charCodeAt(i))) i++;
    if (i === from) break;
    const token = sqref.slice(from, i);
    const range = parseRangeRef(token);
    if (range === undefined) invalid++;
    else if (ranges.length < Math.min(room, MAX_CF_BLOCK_RANGES)) ranges.push(range);
    else leftOut++;
  }
  return { ranges, invalid, leftOut };
}

const isBlank = (c: number): boolean => c === 32 || c === 9 || c === 10 || c === 13;

interface RuleState {
  /** Offset in the part's text of the start of the `cfRule` start tag. */
  start: number;
  scope: SaxScope | undefined;
  root: XmlElement;
  /** Open elements (built ones), the rule's own first. */
  stack: XmlElement[];
  /** Elements built so far; `over`: more were met than are built, so the rule is not read as a tree. */
  built: number;
  over: boolean;
  /** Open elements that are not built (past the cap): their ends are not the stack's. */
  skipped: number;
}

interface BlockState {
  ranges: SpreadsheetMergedRange[];
  rules: SpreadsheetCfRule[];
  pivot: boolean;
  /** Entries of the `sqref` that were left out (over the budget or the block's bound). */
  leftOut: number;
  /** No usable range: its rules are not read. */
  dead: boolean;
}

/** What the reader of a sheet gives the reader of its conditional formats. */
export interface CfEnvironment {
  colors: ColorContext;
  /** The workbook's formats: the `dxfs` entries are looked up through it (made once, shared by all the sheets). */
  formats: LookCache;
  budget: ReadBudget;
  /** The sheet's name as quoted in a warning, and as the loss items name it. */
  label: string;
  name: string;
  warn: (message: string) => void;
  /** The part's text (the raw text of a rule is cut from it). */
  text: string;
}

/** Reads the `conditionalFormatting` blocks of one sheet from the scanner's events (the sheet reader routes them while a block is open). */
export class CfReader {
  readonly formats: SpreadsheetConditionalFormat[] = [];
  private block: BlockState | undefined;
  private rule: RuleState | undefined;
  /** The depth of an element whose content is ignored (a rule of a block that has no usable range, a rule past the budget, a child of the block that is not a rule). */
  private ignoring = 0;
  private rulesCut = 0;
  private rangesCut = 0;
  private rawCut = 0;
  private deadBlocks = 0;
  private badRanges = 0;
  private blockExtensions = 0;
  private missingFormats = 0;
  private droppedRules = 0;
  private unsupported = 0;
  private declared: { scope: SaxScope | undefined; map: Map<string, string> } | undefined;

  constructor(private readonly env: CfEnvironment) {}

  /** The start of a `conditionalFormatting` element (depth 2). */
  openBlock(attrs: SaxAttrs): void {
    // (the ranges are drawn from the budget when the block has a rule that is kept: a block of rules that were all cut costs nothing)
    const { ranges, invalid, leftOut } = parseSqref(attrs.sqref ?? '', this.env.budget.cfRanges);
    this.badRanges += invalid;
    const pivot = attrs.pivot === undefined ? false : xsdBoolAttr(attrs.pivot) === true;
    if (ranges.length === 0) this.deadBlocks++;
    this.block = { ranges, rules: [], pivot, leftOut, dead: ranges.length === 0 };
  }

  /** An element inside the block (depth 3 and deeper), start tag at `start`. */
  start(depth: number, tag: string, attrs: SaxAttrs, start: number, scope: SaxScope | undefined, qname: string): void {
    const block = this.block as BlockState;
    if (this.ignoring > 0) return;
    if (depth === 3) {
      const ns = namespaceCode(namespaceOf(scope, qname));
      if (tag !== 'cfRule' || (ns !== 'main' && ns !== '')) {
        // (an extension list of the block, or a foreign element: not modelled, not kept)
        this.blockExtensions++;
        this.ignoring = depth;
        return;
      }
      if (block.dead) {
        // (a block whose ranges were all left out by the budget loses its rules to the budget (counted: `xlsx.package.sizeLimit`); one that never had a valid range loses them to the file, which the loss detector reports as not kept, as `unsupported` does)
        if (block.leftOut > 0) this.rulesCut++;
        else this.unsupported++;
        this.ignoring = depth;
        return;
      }
      if (this.env.budget.cfRules <= 0) {
        this.rulesCut++;
        this.ignoring = depth;
        return;
      }
      this.env.budget.cfRules--;
      const root = element(tag, ns, attrs);
      this.rule = { start, scope, root, stack: [root], built: 1, over: false, skipped: 0 };
      return;
    }
    // (below a rule that is open: a block's own children are rules, or ignored)
    const rule = this.rule as RuleState;
    if (rule.skipped > 0 || rule.built >= MAX_CF_RULE_ELEMENTS) {
      rule.over = true;
      rule.skipped++;
      return;
    }
    const el = element(tag, namespaceCode(namespaceOf(scope, qname)), attrs);
    rule.stack[rule.stack.length - 1].children.push(el);
    rule.stack.push(el);
    rule.built++;
  }

  /** Character data inside the block: kept only for the elements that hold a text the rule uses (`formula`, `id`), and only as much as a formula may have. */
  text(chunk: string): void {
    const rule = this.rule;
    if (rule === undefined || rule.skipped > 0) return;
    const el = rule.stack[rule.stack.length - 1];
    if (el.name !== 'formula' && el.name !== 'id') return;
    const room = MAX_CF_FORMULA_CHARS + 1 - el.text.length;
    if (room > 0) el.text += chunk.length > room ? chunk.slice(0, room) : chunk;
  }

  /** The end of an element inside the block (`depth` as at its start); `end` is the offset after its end tag. */
  end(depth: number, end: number): void {
    if (this.ignoring > 0) {
      if (depth === this.ignoring) this.ignoring = 0;
      return;
    }
    // (every element of depth 3 either starts an ignored subtree or is a rule, so one is open here)
    const rule = this.rule as RuleState;
    if (depth === 3) {
      this.finishRule(rule, end);
      this.rule = undefined;
    } else if (rule.skipped > 0) rule.skipped--;
    else {
      const el = rule.stack.pop() as XmlElement;
      el.text = flat(el.text);
    }
  }

  /** The namespaces in scope at a rule; the rules of a block share one scope unless they declare their own, so a root that declares a thousand prefixes is gathered once, not for every rule. */
  private declaredFor(scope: SaxScope | undefined): Map<string, string> {
    if (this.declared === undefined || this.declared.scope !== scope) this.declared = { scope, map: declaredIn(scope) };
    return this.declared.map;
  }

  private finishRule(rule: RuleState, end: number): void {
    const { env } = this;
    const block = this.block as BlockState;
    // (a rule that is too big to read as a tree, and the rules of a pivot block, whose ranges are pivot areas, not cells: kept as written, not applied)
    const parsed: ParsedRule = rule.over || block.pivot ? opaqueRule(rule.root) : parseCfRule(rule.root, env.colors);
    const out: SpreadsheetCfRule = parsed.rule;
    if (parsed.dxfId !== undefined) {
      const format = env.formats.dxf(parsed.dxfId);
      if (format !== undefined) out.format = format;
      else if (env.formats.styles.dxfs[parsed.dxfId] === undefined) this.missingFormats++;
    } else if (rule.root.attrs.dxfId !== undefined) {
      // (an index that is no unsigned int names no differential format of the file: the rule has none, as for one the file does not have)
      this.missingFormats++;
    }
    if (parsed.raw) {
      const length = end - rule.start;
      const text = length > env.budget.cfRaw ? undefined : cfRuleText(env.text.slice(rule.start, end), this.declaredFor(rule.scope));
      // (text the writer could not write back is not kept: the one check of `cf-keep.ts`; a rule that is only that text has nothing left, one the editor models goes on without it)
      if (text !== undefined && cfRawProblem(text) !== undefined) {
        this.unsupported++;
        if (out.kind === 'opaque') return;
      } else if (text !== undefined && text.length <= env.budget.cfRaw) {
        env.budget.cfRaw -= text.length;
        out.raw = text;
      } else {
        this.rawCut++;
        // (a rule that is only its raw text has nothing left)
        if (out.kind === 'opaque') {
          this.droppedRules++;
          return;
        }
      }
    }
    block.rules.push(out);
  }

  /** The end of the `conditionalFormatting` element. */
  closeBlock(): void {
    const block = this.block as BlockState;
    this.block = undefined;
    this.ignoring = 0;
    // (the ranges a block leaves out are counted whether or not a rule of it is kept: a block of rules that were all cut still lost its ranges to the budget)
    this.rangesCut += block.leftOut;
    if (block.rules.length === 0) return;
    this.env.budget.cfRanges -= block.ranges.length;
    this.formats.push({ ranges: block.ranges, rules: block.rules, ...(block.pivot ? { pivot: true as const } : {}) });
  }

  /** Tell the warnings and the loss report what this sheet's blocks left out. */
  finish(): void {
    const { budget, label, name, warn } = this.env;
    if (this.rulesCut > 0 && budget.loss.add('cfRules', name, this.rulesCut)) warn(`${label}: conditional format rules past the import limit maxCfRules (${budget.limits.maxCfRules}, for the workbook), or in blocks whose ranges were all past maxCfRanges, were left out; the other sheets that lose some are counted in the import report.`);
    if (this.rangesCut > 0 && budget.loss.add('cfRanges', name, this.rangesCut)) warn(`${label}: conditional format ranges past the import limit maxCfRanges (${budget.limits.maxCfRanges}, for the workbook) or ${MAX_CF_BLOCK_RANGES} in one block were left out; the rules of those blocks apply to fewer cells than the file says.`);
    if (this.rawCut > 0 && budget.loss.add('cfRaw', name, this.rawCut)) warn(`${label}: the original text of conditional format rules past the import limit maxCfRawChars (${budget.limits.maxCfRawChars}, for the workbook) or over ${MAX_CF_RAW_CHARS} characters was not kept; a rule that only exists as that text was left out.`);
    if (this.deadBlocks > 0) warn(`${label}: ${this.deadBlocks} conditional format block(s) have no usable range (sqref="..."); their rules were left out.`);
    if (this.badRanges > 0) warn(`${label}: ${this.badRanges} conditional format range(s) are not a range of the sheet (sqref); they were left out.`);
    if (this.blockExtensions > 0) warn(`${label}: ${this.blockExtensions} extension list(s) or foreign element(s) of conditional format blocks were not kept (xlsx.cf.unsupported).`);
    if (this.missingFormats > 0) warn(`${label}: ${this.missingFormats} conditional format rule(s) name a differential format (dxfId) the file does not have; they have no format.`);
    if (this.unsupported > 0) warn(`${label}: ${this.unsupported} conditional format rule(s) are not valid for the file format (a type it does not define, or a value or an element it does not allow) or are in a block with no range of the sheet; such a rule was not kept (xlsx.cf.unsupported), and a rule the editor applies lost the part of it that is not valid.`);
    if (this.droppedRules > 0) warn(`${label}: ${this.droppedRules} conditional format rule(s) were left out: kept as written only, and the text is over the bound.`);
  }
}

const element = cfElement;

/** A rule kept as written only: its priority, stop flag and format as the file has them, when they are valid. */
function opaqueRule(el: XmlElement): ParsedRule {
  const priority = xsdInteger(el.attrs.priority, INT_MIN, INT_MAX);
  const dxfId = el.attrs.dxfId === undefined ? undefined : xsdInteger(el.attrs.dxfId, 0, UINT_MAX);
  return { rule: { kind: 'opaque', priority: priority ?? INT_MAX, ...(xsdBoolAttr(el.attrs.stopIfTrue) === true ? { stopIfTrue: true as const } : {}) }, ...(dxfId === undefined ? {} : { dxfId }), raw: true };
}

/** The texts of the formulas a rule is evaluated from, as the file has them: the operands of a `cellIs`, the formula of an expression, the formulas of the thresholds of a colour scale, data bar or icon set. */
export function cfFormulaTexts(rule: SpreadsheetCfRule): string[] {
  const out: string[] = [];
  const value = (v: SpreadsheetCfValue): void => {
    if (v.type === 'formula') out.push(v.value as string);
  };
  if (rule.kind === 'cellIs') out.push(...rule.formulas);
  else if (rule.kind === 'expression') out.push(rule.formula);
  else if (rule.kind === 'colorScale') rule.stops.forEach((s) => value(s.value));
  else if (rule.kind === 'dataBar') {
    value(rule.min);
    value(rule.max);
  } else if (rule.kind === 'iconSet') rule.thresholds.forEach(value);
  return out;
}

/** The original text of a rule the reader keeps: the rule as written, without comments, with the namespaces it needs declared and its own priority, stop flag and format left out; `undefined` when it is over `MAX_CF_RAW_CHARS`. */
export function cfRuleText(source: string, declared: ReadonlyMap<string, string>): string | undefined {
  return source.length > MAX_CF_RAW_CHARS ? undefined : rewriteStartTag(standalone(flat(withoutComments(source)), declared), CF_OWN_ATTRIBUTES, '');
}

/**
 * The text the reader would keep (`cfRuleText`) of each `cfRule` of each main-namespace `conditionalFormatting` block of a worksheet's XML, in document order: one list per block, one entry per child named `cfRule`. The loss
 * detector reads a tree, which has no text; this is what it asks to say about a rule what the reader does with the text of it (`cfRawProblem`), not a second reading of it.
 */
export function cfRuleTexts(xml: string): Array<Array<string | undefined>> {
  const blocks: Array<Array<string | undefined>> = [];
  let depth = 0;
  let block: Array<string | undefined> | undefined;
  let rule: { start: number; scope: SaxScope | undefined } | undefined;
  scanXml(xml, {
    open(name, _attrs, _selfClosing, start, _end, scope, qname) {
      depth++;
      if (depth === 2 && name === 'conditionalFormatting' && namespaceCode(namespaceOf(scope, qname)) === 'main') blocks.push((block = []));
      else if (depth === 3 && block !== undefined && name === 'cfRule') rule = { start, scope };
    },
    close(_name, end) {
      if (depth === 3 && block !== undefined && rule !== undefined) block.push(cfRuleText(xml.slice(rule.start, end), declaredIn(rule.scope)));
      if (depth === 3) rule = undefined;
      if (depth === 2) block = undefined;
      depth--;
    },
  });
  return blocks;
}

/** What the reader does with a rule (`cfRuleFate`): the editor applies it, it keeps it as written and saves it back without applying it, it cannot keep it, or its text is over the bound of a kept rule (`cut`: the reader counts that one in the import limits' own item), or a formula of it is over the bound the host keeps (`tooLong`: the host leaves the rule out and counts it). */
export type CfRuleFate = 'applied' | 'kept' | 'unsupported' | 'cut' | 'tooLong';

/**
 * What the reader does with this rule (as the loss detector's tree has it), by the same reading as the reader: a rule in a pivot block, with more elements than a rule is read from, or `opaque` (`parseCfRule`) is kept as written
 * and not applied, and so is one with a formula the host cannot calculate (when the host says which it can keep: `usable`, the text of one as the file has it; the rule is kept with its formula as text); a rule that is
 * to be kept as written but whose element could not be written back (`cfTreeProblem`: a `type` the file format does not define, a value out of its enumeration, an element the schema does not allow there) is
 * 'unsupported', not kept (S17, `xlsx.cf.unsupported`; with `source`, the text of the rule as `cfRuleTexts` gives it, the reader's own check of the text). One reading for the reader's host and the detector, so the report says what the import did.
 */
export function cfRuleFate(rule: XmlElement, pivot: boolean, usable?: (formula: string) => boolean, source?: { text: string | undefined }, maxFormulaChars?: number): CfRuleFate {
  const stack = [rule];
  let elements = 0;
  while (stack.length > 0 && elements <= MAX_CF_RULE_ELEMENTS) {
    const el = stack.pop() as XmlElement;
    elements++;
    for (const child of el.children) stack.push(child);
  }
  const whole = pivot || elements > MAX_CF_RULE_ELEMENTS;
  const parsed = whole ? undefined : parseCfRule(rule, DEFAULT_CF_COLORS);
  // (a formula over the host's bound is not kept whatever else the rule is: the host cuts the rule, as the detector says)
  if (parsed !== undefined && maxFormulaChars !== undefined && cfFormulaTexts(parsed.rule).some((f) => f.length > maxFormulaChars)) return 'tooLong';
  // (a rule the editor models and has no more than it models is not kept as written: its element is not looked at)
  if (parsed !== undefined && !parsed.raw) return usable !== undefined && cfFormulaTexts(parsed.rule).some((f) => !usable(f)) ? 'kept' : 'applied';
  const modelled = parsed !== undefined && parsed.rule.kind !== 'opaque';
  // (given the rule's text as the file has it, the check is the reader's own: the text is what is kept, so the bounds and the markup it refuses count, not only the tree)
  if (source === undefined ? cfTreeProblem(rule) !== undefined : source.text !== undefined && cfRawProblem(source.text) !== undefined) return 'unsupported';
  if (source !== undefined && source.text === undefined && !modelled) return 'cut';
  const applied = modelled && (usable === undefined || cfFormulaTexts((parsed as ParsedRule).rule).every(usable));
  return applied ? 'applied' : 'kept';
}
