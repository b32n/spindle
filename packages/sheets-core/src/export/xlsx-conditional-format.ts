// Conditional formats between the file's interchange form (`SpreadsheetConditionalFormat`: blocks of ranges with rules, formulas as the file's A1 text relative to the top left cell of the block's first range) and the editor's model
// (`conditional-format.ts`: rules with ranges in stable ids and formulas as trees in stable ids), for the XLSX import and export (S17).
//
// Import (`importCfBlocks`, once the sheets of the file have been made, so that rows and columns have ids): one rule of the model for each rule of the file, numbered by the order they apply in: the sheet's rules are sorted by (the file's
// priority, then their place in the file) and given the priorities 1..n and the ids `r00001`, `r00002`... in that order (zero padded: the keys the rules are shared under sort in the order the rules apply in), whatever the numbers
// of the file were (it may repeat a priority across blocks, or skip some), so a workbook opened from its own export is the same model: the export writes the priorities as they are and groups the rules into blocks by their ranges, which
// changes the order of the file and not the order the rules apply in; a formula is parsed relative to the anchor (the top left cell of the block's first range) and made a tree in stable ids; a formula the engine cannot calculate (or one over the
// bounds of a rule's tree) is kept as its text only, and the rule is not applied: the loss detector counts the rule in `xlsx.conditionalFormatting` (`cfFormulaUsable` is what it asks, so the report and the import agree by
// construction). What the editor's model cannot hold (over `MAX_CF_RULES_PER_SHEET` rules or `MAX_CF_RANGES_SHEET` ranges on a sheet, a formula over `MAX_CF_FORMULA_CHARS`) is cut in file order and counted (`xlsx.package.sizeLimit`).
//
// Export (`exportCfBlocks`): the rules that have a range left where the rows and columns are now (a rule whose lines were all deleted is gone as a deleted range is), each formula rendered to A1 text relative to the CURRENT
// anchor from its tree (moved by the difference when the first range that is left is not at the rule's anchor) (a rule without a tree is written with its text as it came), grouped into blocks of rules that have the same ranges in the order they apply in, the priorities of the sheet written as they are when they
// are all different and numbered 1.. in the order of (priority, id) when two are the same; the writer (`@b32nio/spindle-io`) allocates the differential formats and checks every value again.

import type { ImportLossItem, SpreadsheetCfRule, SpreadsheetCfValue, SpreadsheetConditionalFormat, SpreadsheetDefaultFormat, SpreadsheetMergedRange } from '@b32nio/spindle-shared/export/xlsx';
import {
  MAX_CF_AST_NODES,
  MAX_CF_FORMULA_CHARS,
  MAX_CF_RANGES_SHEET,
  MAX_CF_RULES_PER_SHEET,
  MAX_CF_RAW_ROOM,
  MAX_CF_RULES_ROOM,
  cfRuleIdAt,
  compareCfRules,
  type CfBorder,
  type CfFormat,
  type CfFormula,
  type CfLeftOut,
  type CfRule,
  type CfValue,
} from '../conditional-format';
import { FormulaParser } from '../formula-parser/parser';
import { adjustStableAstForCopy, renderStableAst, toStableAst, type SheetResolver, type StableFormulaNode } from '../formula-parser/stable-ast';
import { sanitizeStableAst } from '../formula-parser/stable-ast-sanitize';
import type { ParseResult } from '../formula-parser/types';
import type { MergedRegion, Sheet } from '../types';
import { fromExcelNumberFormatCode, toExcelNumberFormatCode } from './xlsx-number-format';

// ---- formulas --------------------------------------------------------------------------------------------------------------------------------

/** What turning a file's formula into a tree needs: the engine's parser, the workbook's resolver of sheet names, and the editor form of a file's text (no `_xlfn.` prefixes). */
export interface CfFormulaHost {
  parse(formula: string, row: number, col: number): ParseResult;
  resolver: SheetResolver;
  /** The text as the editor reads it (the file's prefixes of newer functions removed). */
  fromFile(text: string): string;
}

/** A sheet that makes no ids and has nothing to resolve: what a formula is checked with when there is no workbook (the loss detector asks before a file is opened). */
const NO_SHEET = { ensureRowId: () => 'r', ensureColId: () => 'c' } as unknown as Sheet;
const NO_SHEETS: SheetResolver = { getSheet: () => undefined };
let checker: FormulaParser | undefined;

/**
 * Whether the editor can keep this formula of a file (the text as the editor reads it, without `=`) as a tree: it parses, calls only functions the engine has, and has at most `MAX_CF_AST_NODES` nodes and
 * `MAX_CF_AST_DEPTH` levels, as `sanitizeStableAst` checks. The one decision the import and the loss detector both make, so the report says what the import does.
 */
export function cfFormulaUsable(text: string): boolean {
  checker ??= new FormulaParser();
  const parsed = checker.parse(`=${text}`, 0, 0);
  return !parsed.error && sanitizeStableAst(toStableAst(parsed.ast, NO_SHEETS, NO_SHEET, 0, 0), MAX_CF_AST_NODES) !== undefined;
}

/** A formula of a file for the model: the tree relative to the anchor when the editor can keep it (and the editor's text), otherwise the text as the file had it, with no tree. */
export function formulaIn(text: string, host: CfFormulaHost, sheet: Sheet, row: number, col: number): CfFormula {
  const editor = host.fromFile(text);
  const parsed = host.parse(`=${editor}`, row, col);
  const ast = parsed.error ? undefined : sanitizeStableAst(toStableAst(parsed.ast, host.resolver, sheet, row, col), MAX_CF_AST_NODES);
  return ast === undefined ? { text } : { text: editor, ast };
}

/** A threshold of a file for the model (`value` is a number's text for `num`, `percent` and `percentile`, a formula's text for `formula`). */
function valueIn(v: SpreadsheetCfValue, one: (text: string) => CfFormula): CfValue {
  const gte = v.gte === false ? { gte: false as const } : {};
  if (v.type === 'min' || v.type === 'max') return { type: v.type, ...gte };
  if (v.type === 'formula') return { type: 'formula', formula: one(v.value as string), ...gte };
  return { type: v.type, value: Number(v.value), ...gte };
}

// ---- the differential format -----------------------------------------------------------------------------------------------------------------

const SIDES = [['top', 'borderTop'], ['right', 'borderRight'], ['bottom', 'borderBottom'], ['left', 'borderLeft']] as const;

/** The format of a file's differential format for the model: the closed record of what a conditional format changes (the number format code is the editor's reading of it, as a cell's is). */
function formatIn(format: SpreadsheetDefaultFormat): CfFormat | undefined {
  const out: CfFormat = {};
  const s = format.style;
  if (s !== undefined) {
    if (s.bold !== undefined) out.bold = s.bold;
    if (s.italic !== undefined) out.italic = s.italic;
    if (s.underline !== undefined) out.underline = s.underline;
    if (s.underlineStyle !== undefined) out.underlineKind = s.underlineStyle;
    if (s.strikethrough !== undefined) out.strikethrough = s.strikethrough;
    if (s.fontColor !== undefined) out.fontColor = s.fontColor;
    if (s.backgroundColor !== undefined) out.backgroundColor = s.backgroundColor;
    if (s.fillPattern !== undefined) out.fillPattern = s.fillPattern;
    if (s.patternColor !== undefined) out.patternColor = s.patternColor;
    for (const [side, field] of SIDES) {
      const b = s.border?.[side];
      if (b !== undefined) out[field] = { style: b.style, ...(b.color === undefined ? {} : { color: b.color }) };
    }
  }
  const code = format.numberFormat?.code;
  if (code !== undefined) {
    // (the same mapping as the number format of a cell: a code the editor keeps verbatim comes back as the same text)
    const normal = toExcelNumberFormatCode(fromExcelNumberFormatCode(code));
    if (normal.length > 0) out.numberFormat = normal;
  }
  return Object.keys(out).length > 0 ? out : undefined;
}

/** A model format as the interchange format (what the writer takes). */
function formatOut(format: CfFormat): SpreadsheetDefaultFormat {
  const style: NonNullable<SpreadsheetDefaultFormat['style']> = {};
  if (format.bold !== undefined) style.bold = format.bold;
  if (format.italic !== undefined) style.italic = format.italic;
  if (format.underline !== undefined) style.underline = format.underline;
  if (format.underlineKind !== undefined) style.underlineStyle = format.underlineKind;
  if (format.strikethrough !== undefined) style.strikethrough = format.strikethrough;
  if (format.fontColor !== undefined) style.fontColor = format.fontColor;
  if (format.backgroundColor !== undefined) style.backgroundColor = format.backgroundColor;
  if (format.fillPattern !== undefined) style.fillPattern = format.fillPattern;
  if (format.patternColor !== undefined) style.patternColor = format.patternColor;
  const border: NonNullable<NonNullable<SpreadsheetDefaultFormat['style']>['border']> = {};
  for (const [side, field] of SIDES) {
    const b: CfBorder | undefined = format[field];
    if (b !== undefined) border[side] = { style: b.style, ...(b.color === undefined ? {} : { color: b.color }) };
  }
  if (Object.keys(border).length > 0) style.border = border;
  return { ...(Object.keys(style).length > 0 ? { style } : {}), ...(format.numberFormat === undefined ? {} : { numberFormat: { code: format.numberFormat } }) };
}

// ---- import ----------------------------------------------------------------------------------------------------------------------------------

/** What the import of one sheet's conditional formats left out of the model. */
export interface CfImported {
  rules: CfRule[];
  /** Rules the model's limits could not hold: over the rules or ranges of a sheet, or with a formula over the length a rule keeps. */
  cut: number;
}

/**
 * The rules of a sheet's blocks for the model, in file order. `sheet` has its rows and columns (ids are made at the corners of the ranges). A rule is cut (and counted) when the sheet already has
 * `MAX_CF_RULES_PER_SHEET` rules or would have over `MAX_CF_RANGES_SHEET` ranges, or a formula of it is over `MAX_CF_FORMULA_CHARS` characters; the rules after the first one that does not fit are cut too (a cut by
 * order). The caps are parameters so the logic is tested with small ones.
 */
export function importCfBlocks(blocks: readonly SpreadsheetConditionalFormat[], sheet: Sheet, host: CfFormulaHost, limits: { rules?: number; ranges?: number } = {}): CfImported {
  const maxRules = limits.rules ?? MAX_CF_RULES_PER_SHEET;
  let rangeRoom = limits.ranges ?? MAX_CF_RANGES_SHEET;
  const rules: CfRule[] = [];
  let cut = 0;
  let full = false;
  for (const block of blocks) {
    if (block.ranges.length === 0) continue;
    const anchor = block.ranges[0];
    const ranges: MergedRegion[] = block.ranges.map((r) => ({ startRowId: sheet.ensureRowId(r.startRow), startColId: sheet.ensureColId(r.startCol), endRowId: sheet.ensureRowId(r.endRow), endColId: sheet.ensureColId(r.endCol) }));
    for (const rule of block.rules) {
      if (full || rules.length >= maxRules || ranges.length > rangeRoom) {
        full = true;
        cut++;
        continue;
      }
      const made = ruleIn(rule, cfRuleIdAt(rules.length), ranges, block.pivot === true, (text) => formulaIn(text, host, sheet, anchor.startRow, anchor.startCol));
      if (made === undefined) {
        cut++;
        continue;
      }
      rangeRoom -= ranges.length;
      // (the anchor cell as ids, taken once: where it is later is read from the order maps, so the formulas keep their meaning when the first range goes or moves)
      rules.push({ ...made, anchor: { rowId: ranges[0].startRowId, colId: ranges[0].startColId } });
    }
  }
  // (the cuts above are in file order; what is left is then numbered by the order it applies in: the sort is stable on the place in the file, so equal priorities of two blocks keep the file's order)
  const order = rules.map((_, i) => i).sort((a, b) => rules[a].priority - rules[b].priority || a - b);
  return { rules: order.map((from, rank) => ({ ...rules[from], id: cfRuleIdAt(rank), priority: rank + 1 }) as CfRule), cut };
}

/** One rule of a file for the model, or `undefined` when a formula of it is longer than a rule keeps. */
function ruleIn(rule: SpreadsheetCfRule, id: string, ranges: MergedRegion[], pivot: boolean, one: (text: string) => CfFormula): CfRule | undefined {
  const over = (texts: readonly (string | undefined)[]): boolean => texts.some((t) => t !== undefined && t.length > MAX_CF_FORMULA_CHARS);
  const value = (v: SpreadsheetCfValue): CfValue => valueIn(v, one);
  // (`own` is what is the kind's: the rule's common fields are taken out, and put back one by one below)
  const { format, priority, stopIfTrue, raw, ...own } = rule;
  let kind: Record<string, unknown> = own;
  switch (rule.kind) {
    case 'cellIs':
      if (over(rule.formulas)) return undefined;
      kind = { ...own, formulas: rule.formulas.map(one) };
      break;
    case 'expression':
      if (over([rule.formula])) return undefined;
      kind = { ...own, formula: one(rule.formula) };
      break;
    case 'colorScale':
      if (over(rule.stops.map((s) => s.value.value))) return undefined;
      kind = { ...own, stops: rule.stops.map((s) => ({ value: value(s.value), color: s.color })) };
      break;
    case 'dataBar':
      if (over([rule.min.value, rule.max.value])) return undefined;
      kind = { ...own, min: value(rule.min), max: value(rule.max) };
      break;
    case 'iconSet':
      if (over(rule.thresholds.map((t) => t.value))) return undefined;
      kind = { ...own, thresholds: rule.thresholds.map(value) };
      break;
    default:
  }
  const fmt = format === undefined ? undefined : formatIn(format);
  return {
    ...kind,
    id,
    ranges,
    priority,
    ...(stopIfTrue === true ? { stopIfTrue: true as const } : {}),
    ...(fmt === undefined ? {} : { format: fmt }),
    ...(pivot ? { pivot: true as const } : {}),
    ...(raw === undefined ? {} : { raw }),
  } as CfRule;
}

const lostIn = (list: readonly string[]): string[] => list.slice(0, 5);

/** The import item for the rules the editor's model could not hold: over the rules or ranges a sheet has, or with a formula that is too long (`xlsx.package.sizeLimit`, counted, in file order). */
export function cfCutItem(count: number, where: readonly string[]): ImportLossItem {
  return {
    id: 'xlsx.package.sizeLimit',
    label: 'conditional format rule(s) past the limits of the editor',
    count,
    where: lostIn(where),
    effect: `lost: the editor keeps at most ${MAX_CF_RULES_PER_SHEET} rules and ${MAX_CF_RANGES_SHEET} ranges for a sheet, and a formula of a rule of at most ${MAX_CF_FORMULA_CHARS} characters (the rules of a file are taken in the order of the file), so the ${count} rule(s) that did not fit are not in the workbook and are not written back`,
    state: 'lost',
  };
}

/** The import item for the rules a file opened into a shared workbook could not bring to the room: over its cap (`xlsx.package.sizeLimit`, counted; they are not in the shared workbook). */
export function roomCfItem(left: CfLeftOut, max: number = MAX_CF_RULES_ROOM, maxRaw: number = MAX_CF_RAW_ROOM): ImportLossItem {
  return {
    id: 'xlsx.package.sizeLimit',
    label: 'conditional format rule(s) left out of the shared workbook because they are over what a room carries',
    count: left.count,
    where: left.where,
    effect: `lost: a shared workbook carries at most ${max} conditional format rules and ${maxRaw} characters of the original text they keep over all its sheets, whatever the import limits are (the rules of the file are taken in the order of its sheets and rules), so the others are not in the shared workbook and are not written back; open the file in a workbook that is not shared to have all of them`,
    state: 'lost',
  };
}

// ---- export ----------------------------------------------------------------------------------------------------------------------------------

const refOf = (r: { startRow: number; startCol: number; endRow: number; endCol: number }): SpreadsheetMergedRange => ({ startRow: r.startRow, startCol: r.startCol, endRow: r.endRow, endCol: r.endCol });

/** The key two rules that have the same ranges (in the same order, and both pivot or neither) share: the block they are written in. */
const blockKey = (ranges: readonly SpreadsheetMergedRange[], pivot: boolean): string => `${pivot ? 'p' : ''}${ranges.map((r) => `${r.startRow},${r.startCol},${r.endRow},${r.endCol}`).join(';')}`;

/**
 * The conditional formats of `sheet` for the file: its rules that have a range left (where the rows and columns are now), as blocks. The formulas of a tree are rendered to A1 text with the sheet's resolver (a
 * reference to a line that was deleted is `#REF!`, as in a cell's formula); what the writer cannot write it leaves out and reports (`xlsx.cf.dropped`). `undefined` when no rule is left (the sheet has none, or all were deleted).
 */
export function exportCfBlocks(sheet: Sheet, resolver: SheetResolver): SpreadsheetConditionalFormat[] | undefined {
  const resolved = [...sheet.getConditionalFormats()].sort((a, b) => compareCfRules(a.rule, b.rule));
  if (resolved.length === 0) return undefined;
  // the priorities as they are when every one is different (the file's own numbers), else 1.. in the order the rules apply in
  const distinct = new Set(resolved.map((r) => r.rule.priority)).size === resolved.length;
  const blocks = new Map<string, SpreadsheetConditionalFormat>();
  resolved.forEach(({ rule, ranges, anchor }, i) => {
    const files = ranges.map(refOf);
    // (the file's formulas are relative to the top left cell of the block's first range, and the rule's are to its anchor: when the first range that is left is not at the anchor, a relative reference is moved by the difference)
    const [dRow, dCol] = [ranges[0].startRow - anchor.row, ranges[0].startCol - anchor.col];
    const shifted = (ast: StableFormulaNode): StableFormulaNode => (dRow === 0 && dCol === 0 ? ast : adjustStableAstForCopy(ast, resolver, sheet, anchor.row, anchor.col, ranges[0].startRow, ranges[0].startCol));
    const text = (f: CfFormula): string => (f.ast === undefined ? f.text : renderStableAst(shifted(f.ast), resolver, sheet).slice(1));
    const out = ruleOut(rule, distinct ? rule.priority : i + 1, text);
    const key = blockKey(files, rule.pivot === true);
    const block = blocks.get(key);
    if (block === undefined) blocks.set(key, { ...(rule.pivot === true ? { pivot: true as const } : {}), ranges: files, rules: [out] });
    else block.rules.push(out);
  });
  return [...blocks.values()];
}

function valueOut(v: CfValue, text: (f: CfFormula) => string): SpreadsheetCfValue {
  const gte = v.gte === false ? { gte: false as const } : {};
  if (v.type === 'min' || v.type === 'max') return { type: v.type, ...gte };
  if (v.type === 'formula') return { type: 'formula', value: text(v.formula), ...gte };
  return { type: v.type, value: String((v as { value: number }).value), ...gte };
}

/** One rule of the model for the file, with the priority it is written with. */
function ruleOut(rule: CfRule, priority: number, text: (f: CfFormula) => string): SpreadsheetCfRule {
  // (what is the model's alone is not the file's: the id, the ranges, the anchor and the pivot mark are the block's; `own` is what is the kind's)
  const { id: _id, ranges: _ranges, anchor: _anchor, pivot: _pivot, priority: _priority, format, stopIfTrue, raw, ...own } = rule;
  let kind: Record<string, unknown> = own;
  switch (rule.kind) {
    case 'cellIs':
      kind = { ...own, formulas: rule.formulas.map(text) };
      break;
    case 'expression':
      kind = { ...own, formula: text(rule.formula) };
      break;
    case 'colorScale':
      kind = { ...own, stops: rule.stops.map((s) => ({ value: valueOut(s.value, text), color: s.color })) };
      break;
    case 'dataBar':
      kind = { ...own, min: valueOut(rule.min, text), max: valueOut(rule.max, text) };
      break;
    case 'iconSet':
      kind = { ...own, thresholds: rule.thresholds.map((t) => valueOut(t, text)) };
      break;
    default:
  }
  return {
    ...kind,
    priority,
    ...(stopIfTrue === true ? { stopIfTrue: true as const } : {}),
    ...(format === undefined ? {} : { format: formatOut(format) }),
    ...(raw === undefined ? {} : { raw }),
  } as SpreadsheetCfRule;
}

/** Every formula text of the blocks passed through `fn` (the file's sheet names differ from the editor's when a name does not fit the file format). */
export function mapCfBlockFormulas(blocks: readonly SpreadsheetConditionalFormat[], fn: (text: string) => string): void {
  const value = (v: SpreadsheetCfValue): void => {
    if (v.type === 'formula' && v.value !== undefined) v.value = fn(v.value);
  };
  for (const block of blocks) {
    for (const rule of block.rules) {
      if (rule.kind === 'cellIs') rule.formulas = rule.formulas.map(fn);
      else if (rule.kind === 'expression') rule.formula = fn(rule.formula);
      else if (rule.kind === 'colorScale') rule.stops.forEach((s) => value(s.value));
      else if (rule.kind === 'dataBar') {
        value(rule.min);
        value(rule.max);
      } else if (rule.kind === 'iconSet') rule.thresholds.forEach(value);
    }
  }
}
