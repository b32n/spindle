// The data validations of a sheet (S18): the rules the file's `dataValidations` block holds, as the editor keeps them. A rule is a set of ranges in the stable ids of rows and columns (like a conditional format rule, a merged
// region or an object of a drawing: where it is now is read from the converged order maps and, for a corner whose line was deleted, from the heirs every peer has (`kept-heirs.ts`), never written), what it allows (its
// type and operator), its bounds or its source (formulas as trees in stable ids, relative to the top left cell of the rule's first range, or the items of a list typed in), and its messages. A formula the engine cannot
// calculate has only its text (`CfFormula.ast` absent): the rule is kept, written back as it came and not enforced. Nothing here is evaluated or shown (that is `dv-check`).
//
// What crosses a boundary (a file, a peer, a saved document) is rebuilt by `sanitizeDvRule`, never spread: every enumeration is checked against the lists of the file format (ECMA-376 CT_DataValidation,
// ST_DataValidationType, ST_DataValidationOperator, ST_DataValidationErrorStyle, ST_DataValidationImeMode; sml.xsd is the only text of the standard on hand, clause numbers unverified), every string is bounded, every id is
// valid, every count is bounded.

import type { SpreadsheetDvErrorStyle, SpreadsheetDvImeMode, SpreadsheetDvOperator, SpreadsheetDvType } from '@b32nio/spindle-shared/export/xlsx';
import { MAX_CF_AST_DEPTH, MAX_CF_AST_NODES, MAX_CF_FORMULA_CHARS, MAX_CF_RANGES_PER_RULE, get, isObject, own, resolveCfAnchor, resolveCfRanges, sanitizeAnchor, sanitizeCfFormula, sanitizeRanges, whole } from './conditional-format';
import type { CfAnchor, CfCellRange, CfFormula, CfPlaces } from './conditional-format';
import type { StableFormulaNode } from './formula-parser/stable-ast';
import { isObjectId } from './objects';
import type { MergedRegion } from './types';

// ---- bounds ----------------------------------------------------------------------------------------------------------------------------------

/** Most validations one sheet holds (the import cuts a file's rules at this, in file order, and says so). */
export const MAX_DV_RULES_PER_SHEET = 5000;
/** Most validations a shared workbook holds over all its sheets (a flat key each in the shared document). */
export const MAX_DV_RULES_ROOM = 20_000;
/** Most ranges one validation has, and one sheet's validations have in all. */
export const MAX_DV_RANGES_PER_RULE = MAX_CF_RANGES_PER_RULE;
export const MAX_DV_RANGES_SHEET = 50_000;
/** Longest formula text a validation keeps (characters), and the most nodes and levels its tree has. */
export const MAX_DV_FORMULA_CHARS = MAX_CF_FORMULA_CHARS;
export const MAX_DV_AST_NODES = MAX_CF_AST_NODES;
export const MAX_DV_AST_DEPTH = MAX_CF_AST_DEPTH;
/** Longest list typed into a rule (characters of the text between the quotes as the file has it: the limit of Excel's Source box as understood, UNVERIFIED), and most items it has. */
export const MAX_DV_INLINE_CHARS = 255;
export const MAX_DV_INLINE_ITEMS = 128;
/** Longest title and longest message of a validation (characters: the limits of Excel's dialog boxes as understood, UNVERIFIED). */
export const MAX_DV_TITLE = 32;
export const MAX_DV_MESSAGE = 255;

// ---- the model -------------------------------------------------------------------------------------------------------------------------------

/** The types of a validation that compare the entry with one or two bounds. */
export type DvCompareType = 'whole' | 'decimal' | 'date' | 'time' | 'textLength';

/**
 * One validation rule, as the editor holds it. Not editable in the UI: it is replaced whole, when a file is opened (a host may set them). The formulas are what the file has in `formula1` and `formula2`:
 * the bound or bounds of a comparing type, the source of a list (a reference or a name, or `items` for a list typed in: the file's `"a,b,c"`), the formula of a custom rule.
 */
export interface DvRule {
  /** Unique on its sheet (the key it is shared under: `dv:<id>`), in the order of the file (zero padded). */
  id: string;
  /** The cells the rule covers, as stable ids at their corners (`startRowId`/`startColId` the top left, `endRowId`/`endColId` the bottom right). */
  ranges: MergedRegion[];
  /** The cell the formulas are relative to, as the ids of its row and column (taken once at the import; where it is now is read from the order maps: see `CfRule.anchor`). */
  anchor?: CfAnchor;
  type: SpreadsheetDvType;
  /** Of the comparing types (`between` when the file has none); absent for the others. */
  operator?: SpreadsheetDvOperator;
  formula1?: CfFormula;
  formula2?: CfFormula;
  /** A list typed into the rule: the file's `"Yes,No"` (formula1 is then absent). */
  items?: string[];
  /** An empty entry is valid (the file's `allowBlank`). */
  allowBlank?: true;
  /** The file's `showDropDown="1"` HIDES the arrow of a list (the attribute is inverted in the file format): the dropdown is not offered. */
  hideDropDown?: true;
  showInputMessage?: true;
  showErrorMessage?: true;
  /** `stop` is the file's default (absent). */
  errorStyle?: SpreadsheetDvErrorStyle;
  errorTitle?: string;
  error?: string;
  promptTitle?: string;
  prompt?: string;
  imeMode?: SpreadsheetDvImeMode;
}

/** What a sheet's `dataValidations` element has beside its list (`disablePrompts`, `xWindow`, `yWindow`): shared as the one flat key `dvSettings`. */
export interface DvSettings {
  disablePrompts?: true;
  xWindow?: number;
  yWindow?: number;
}

// ---- the lists of the file format -------------------------------------------------------------------------------------------------------------

const TYPES: ReadonlySet<string> = new Set<SpreadsheetDvType>(['none', 'whole', 'decimal', 'list', 'date', 'time', 'textLength', 'custom']);
const COMPARE_TYPES: ReadonlySet<string> = new Set<DvCompareType>(['whole', 'decimal', 'date', 'time', 'textLength']);
const OPERATORS: ReadonlySet<string> = new Set<SpreadsheetDvOperator>(['between', 'notBetween', 'equal', 'notEqual', 'lessThan', 'lessThanOrEqual', 'greaterThan', 'greaterThanOrEqual']);
const ERROR_STYLES: ReadonlySet<string> = new Set<SpreadsheetDvErrorStyle>(['warning', 'information']);
const IME_MODES: ReadonlySet<string> = new Set<SpreadsheetDvImeMode>(['noControl', 'off', 'on', 'disabled', 'hiragana', 'fullKatakana', 'halfKatakana', 'fullAlpha', 'halfAlpha', 'fullHangul', 'halfHangul']);
const UINT_MAX = 4_294_967_295;

/** Whether `type` compares the entry with bounds. */
export const isCompareType = (type: string): type is DvCompareType => COMPARE_TYPES.has(type);
/** Whether `operator` has two bounds. */
export const isTwoBounds = (operator: string | undefined): boolean => operator === 'between' || operator === 'notBetween';

// ---- a list typed into a rule -----------------------------------------------------------------------------------------------------------------

/**
 * The items of a list typed in, from the text of `formula1` as the file has it (`"Yes,No,Maybe"`): the text between the quotes (a doubled quote inside stands for one), cut at the commas. `undefined` when the text is not a
 * string literal alone (a reference, a name, an expression, text after the closing quote), or is over what a typed list holds (`MAX_DV_INLINE_CHARS` characters, `MAX_DV_INLINE_ITEMS` items): the rule is then a formula.
 */
export function parseInlineList(text: string): string[] | undefined {
  const t = text.trim();
  if (t.length < 2 || t[0] !== '"' || t[t.length - 1] !== '"') return undefined;
  let body = '';
  for (let i = 1; i < t.length - 1; i++) {
    if (t[i] === '"') {
      // (a quote inside the text is doubled: a single one ends the literal early, so what follows it is not part of a plain list)
      if (t[i + 1] !== '"' || i + 1 >= t.length - 1) return undefined;
      i++;
    }
    body += t[i];
  }
  if (body.length === 0 || body.length > MAX_DV_INLINE_CHARS) return undefined;
  const items = body.split(',');
  return items.length > MAX_DV_INLINE_ITEMS ? undefined : items.map(own);
}

/** The text of `formula1` for a list typed in: the items joined by commas in quotes, a quote doubled. */
export const inlineListText = (items: readonly string[]): string => `"${items.join(',').replace(/"/g, '""')}"`;

/** Whether `items` is a list the file format holds typed in: at least one item, at most `MAX_DV_INLINE_ITEMS`, at most `MAX_DV_INLINE_CHARS` characters in all (the commas count), no item with a comma. */
export function validInlineItems(items: unknown): items is string[] {
  if (!Array.isArray(items) || items.length === 0 || items.length > MAX_DV_INLINE_ITEMS) return false;
  let chars = items.length - 1;
  for (let i = 0; i < items.length; i++) {
    const item: unknown = items[i];
    if (typeof item !== 'string' || item.includes(',')) return false;
    chars += item.length;
  }
  return chars > 0 && chars <= MAX_DV_INLINE_CHARS;
}

// ---- sanitizing ------------------------------------------------------------------------------------------------------------------------------

/** A message or title: a string within `max` characters (an empty one is no message). */
function text(value: unknown, max: number): string | undefined {
  return typeof value === 'string' && value.length > 0 && value.length <= max ? own(value) : undefined;
}

const flag = (value: Record<string, unknown>, key: string): { [k: string]: true } => (get(value, key) === true ? { [key]: true } : {});

/** The settings of a sheet's `dataValidations` element from anything a peer holds; `undefined` when it sets nothing. */
export function sanitizeDvSettings(value: unknown): DvSettings | undefined {
  if (!isObject(value)) return undefined;
  const [x, y] = [get(value, 'xWindow'), get(value, 'yWindow')];
  const out: DvSettings = {
    ...(get(value, 'disablePrompts') === true ? { disablePrompts: true as const } : {}),
    ...(whole(x, 0, UINT_MAX) ? { xWindow: x } : {}),
    ...(whole(y, 0, UINT_MAX) ? { yWindow: y } : {}),
  };
  return Object.keys(out).length > 0 ? out : undefined;
}

/**
 * A rule from anything a peer or a saved document holds, rebuilt field by field: `undefined` when it is not a well-formed one (an unknown type or operator, a missing bound, a list with no source, no range). `key`
 * is the id the value is shared under: the rule's own id must be it (a peer cannot write one rule under another's key).
 */
export function sanitizeDvRule(value: unknown, key?: string): DvRule | undefined {
  if (!isObject(value)) return undefined;
  const id = get(value, 'id');
  if (!isObjectId(id) || (key !== undefined && id !== key)) return undefined;
  const ranges = sanitizeRanges(get(value, 'ranges'), MAX_DV_RANGES_PER_RULE);
  const type = get(value, 'type');
  if (ranges === undefined || typeof type !== 'string' || !TYPES.has(type)) return undefined;
  const operatorField = get(value, 'operator');
  if (operatorField !== undefined && (typeof operatorField !== 'string' || !OPERATORS.has(operatorField))) return undefined;
  const compares = isCompareType(type);
  // (the comparing types have an operator, `between` when the file has none; the others have none)
  const operator = compares ? ((operatorField ?? 'between') as SpreadsheetDvOperator) : undefined;
  const formula1 = get(value, 'formula1') === undefined ? undefined : sanitizeCfFormula(get(value, 'formula1'));
  const formula2 = get(value, 'formula2') === undefined ? undefined : sanitizeCfFormula(get(value, 'formula2'));
  const itemsField = get(value, 'items');
  const items = itemsField === undefined ? undefined : validInlineItems(itemsField) ? itemsField.map(own) : null;
  // (a present field that is not valid makes the rule not valid: it is not read with the field left out, which would be a different rule)
  if (items === null || (get(value, 'formula1') !== undefined && formula1 === undefined) || (get(value, 'formula2') !== undefined && formula2 === undefined)) return undefined;
  if (items !== undefined && (type !== 'list' || formula1 !== undefined)) return undefined;
  if (type === 'list' && items === undefined && formula1 === undefined) return undefined;
  if ((compares || type === 'custom') && formula1 === undefined) return undefined;
  if (compares && isTwoBounds(operator) && formula2 === undefined) return undefined;
  const style = get(value, 'errorStyle');
  const ime = get(value, 'imeMode');
  const [errorTitle, error, promptTitle, prompt] = [text(get(value, 'errorTitle'), MAX_DV_TITLE), text(get(value, 'error'), MAX_DV_MESSAGE), text(get(value, 'promptTitle'), MAX_DV_TITLE), text(get(value, 'prompt'), MAX_DV_MESSAGE)];
  const anchor = sanitizeAnchor(get(value, 'anchor'));
  return {
    id: own(id),
    ranges,
    ...(anchor === undefined ? {} : { anchor }),
    type: type as SpreadsheetDvType,
    ...(operator === undefined ? {} : { operator }),
    ...(formula1 === undefined ? {} : { formula1 }),
    ...(formula2 === undefined || !(compares && isTwoBounds(operator)) ? {} : { formula2 }),
    ...(items === undefined ? {} : { items }),
    ...flag(value, 'allowBlank'),
    ...flag(value, 'hideDropDown'),
    ...flag(value, 'showInputMessage'),
    ...flag(value, 'showErrorMessage'),
    ...(typeof style === 'string' && ERROR_STYLES.has(style) ? { errorStyle: style as SpreadsheetDvErrorStyle } : {}),
    ...(errorTitle === undefined ? {} : { errorTitle }),
    ...(error === undefined ? {} : { error }),
    ...(promptTitle === undefined ? {} : { promptTitle }),
    ...(prompt === undefined ? {} : { prompt }),
    ...(typeof ime === 'string' && IME_MODES.has(ime) ? { imeMode: ime as SpreadsheetDvImeMode } : {}),
  };
}

/** The caps of one sheet's rules. */
export interface DvCaps {
  rules?: number;
  ranges?: number;
}

/**
 * The rules of a sheet from a list (a saved document): each well-formed one, ids unique (the first wins), in order, until `caps.rules` rules (default `MAX_DV_RULES_PER_SHEET`) or `caps.ranges` ranges in all
 * (default `MAX_DV_RANGES_SHEET`) are held: the first rule that does not fit ends the list (the cut is by order, so every peer reads the same). `undefined` when none is left.
 */
export function sanitizeDvRules(value: unknown, caps: DvCaps = {}): DvRule[] | undefined {
  if (!Array.isArray(value)) return undefined;
  const maxRules = caps.rules ?? MAX_DV_RULES_PER_SHEET;
  let ranges = caps.ranges ?? MAX_DV_RANGES_SHEET;
  const out: DvRule[] = [];
  const seen = new Set<string>();
  // (what is not a rule is passed over, at most as many items as could be rules: a list of a million junk entries costs a bounded look)
  const looked = Math.min(value.length, 2 * maxRules);
  for (let i = 0; i < looked && out.length < maxRules; i++) {
    const rule = sanitizeDvRule(value[i]);
    if (rule === undefined || seen.has(rule.id)) continue;
    if (rule.ranges.length > ranges) break;
    ranges -= rule.ranges.length;
    seen.add(rule.id);
    out.push(rule);
  }
  return out.length > 0 ? out : undefined;
}

/** The id the rules of a file are given, in file order: zero padded so the keys they are shared under sort in the order of the file. */
export const dvRuleIdAt = (index: number): string => `v${String(index + 1).padStart(5, '0')}`;

/** The order rules are looked at in for a cell that two cover: by id in code-unit order (never `localeCompare`: the same on every peer and runtime). */
export const compareDvRules = (a: Pick<DvRule, 'id'>, b: Pick<DvRule, 'id'>): number => (a.id === b.id ? 0 : a.id < b.id ? -1 : 1);

// ---- formulas of a rule ----------------------------------------------------------------------------------------------------------------------

/** The formulas of a rule, in the order they are written: the first bound or source, then the second bound. */
export function dvFormulasOf(rule: DvRule): CfFormula[] {
  const out: CfFormula[] = [];
  if (rule.formula1 !== undefined) out.push(rule.formula1);
  if (rule.formula2 !== undefined) out.push(rule.formula2);
  return out;
}

/** `rule` with each of its formulas replaced by `fn` of it; the same object when none changed. */
export function mapDvFormulas(rule: DvRule, fn: (formula: CfFormula) => CfFormula): DvRule {
  const one = rule.formula1 === undefined ? undefined : fn(rule.formula1);
  const two = rule.formula2 === undefined ? undefined : fn(rule.formula2);
  if (one === rule.formula1 && two === rule.formula2) return rule;
  return { ...rule, ...(one === undefined ? {} : { formula1: one }), ...(two === undefined ? {} : { formula2: two }) };
}

/** `rule` with each tree `fn` gives a new one for replaced (`fn` returns `undefined` for no change); the same object when none changed. */
export const mapDvTrees = (rule: DvRule, fn: (ast: StableFormulaNode) => StableFormulaNode | undefined): DvRule =>
  mapDvFormulas(rule, (f) => {
    const ast = f.ast === undefined ? undefined : fn(f.ast);
    return ast === undefined || ast === f.ast ? f : { ...f, ast };
  });

// ---- where a rule is now (read from the converged order maps) --------------------------------------------------------------------------------

/** A rule where its cells are now: the rule, its ranges and its anchor cell; only rules with a range left are given. */
export interface ResolvedDvRule {
  rule: DvRule;
  ranges: CfCellRange[];
  /** The cell the rule's formulas are relative to (`resolveCfAnchor`). */
  anchor: { row: number; col: number };
}

/** Every rule of `rules` that has a range left, with where its ranges and its anchor are now, in the order of their ids (a corner whose line was deleted is the first of its heirs that stays: see `resolveCfRanges`). */
export function resolveDvRules(places: CfPlaces, rules: readonly DvRule[]): ResolvedDvRule[] {
  const out: ResolvedDvRule[] = [];
  for (const rule of rules) {
    const ranges = resolveCfRanges(rule, places);
    if (ranges.length > 0) out.push({ rule, ranges, anchor: resolveCfAnchor(rule, places, ranges) as { row: number; col: number } });
  }
  // (for a cell that two rules cover the first by id wins: the checker takes the first that covers)
  return out.sort((a, b) => compareDvRules(a.rule, b.rule));
}

// ---- the caps of a room ----------------------------------------------------------------------------------------------------------------------

/** What a file's rules that the shared document cannot carry left out: how many, and the first few sheets. */
export interface DvLeftOut {
  count: number;
  where: string[];
}

/** The rules of the first sheets, as many as fit `max` in all (in the order they come; the first rule of a sheet that does not fit ends that sheet's list): what is over it is left out and counted, with the sheets it was left out of. */
export function capDvForRoom(sheets: ReadonlyArray<{ name: string; rules: readonly DvRule[] | undefined }>, max: number = MAX_DV_RULES_ROOM): { rules: Array<DvRule[] | undefined>; left: DvLeftOut } {
  let room = max;
  const left: DvLeftOut = { count: 0, where: [] };
  const rules = sheets.map((s) => {
    const list = s.rules ?? [];
    const n = Math.min(list.length, room);
    room -= n;
    const over = list.length - n;
    if (over > 0) {
      left.count += over;
      if (left.where.length < 5) left.where.push(s.name);
    }
    return n > 0 ? list.slice(0, n) : undefined;
  });
  return { rules, left };
}

/** The rules of a sheet (a sheet or its config), never undefined. */
export function dvRulesOf(sheet: { config: { dvRules?: readonly DvRule[] } }): readonly DvRule[] {
  return sheet.config.dvRules ?? [];
}
