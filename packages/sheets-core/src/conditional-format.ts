// The conditional formats of a sheet (S17): the rules the file's `conditionalFormatting` blocks hold, as the editor keeps them. A rule is a set of ranges in the stable ids of rows and columns (like a merged region, a kept
// range or an object of a drawing: where it is now is read from the converged order maps and, for a corner whose line was deleted, from the heirs every peer has (`kept-heirs.ts`), never written), a priority, a differential
// format, and what it does (its kind). The formulas of a rule are trees in stable ids (`StableFormulaNode`), built relative to the top left cell of the rule's first range, so a reference follows an insert or a delete as
// the references of a cell do; a formula the engine cannot calculate has only its text (`CfFormula.ast` absent): the rule is kept, written back as it came and not applied. Nothing here is evaluated or drawn (that is `cf-eval`).
//
// What crosses a boundary (a file, a peer, a saved document) is rebuilt by `sanitizeCfRule`, never spread: every enumeration is checked against the lists of the file format (ECMA-376 CT_CfRule, CT_ColorScale, CT_DataBar,
// CT_IconSet, CT_Cfvo; sml.xsd is the only text of the standard on hand, clause numbers unverified), every number is finite and in its range, every colour is `#rrggbb`, every id is valid, every count and string is bounded.

import type { SpreadsheetCfIconSet, SpreadsheetCfOperator, SpreadsheetCfTimePeriod } from '@b32nio/spindle-shared/export/xlsx';
import { MAX_STABLE_AST_DEPTH, MAX_STABLE_AST_NODES, sanitizeStableAst } from './formula-parser/stable-ast-sanitize';
import type { StableCellRef, StableFormulaNode } from './formula-parser/stable-ast';
import { resolveLine, type KeptHeirs } from './kept-heirs';
import { isLineId } from './line-format';
import { isObjectId } from './objects';
import type { MergedRegion, Sheet } from './types';
import type { StructuralEdit } from './formula-parser/ref-shift';

// ---- bounds ----------------------------------------------------------------------------------------------------------------------------------

/** Most rules one sheet holds (the import cuts a file's rules at this, in file order, and says so). */
export const MAX_CF_RULES_PER_SHEET = 5000;
/** Most rules a shared workbook holds over all its sheets (a flat key each in the shared document). */
export const MAX_CF_RULES_ROOM = 20_000;
/** Most characters of kept original text (`raw`) the rules of a shared workbook hold over all its sheets: the import limit `maxCfRawChars` of the reader, so a file that was read whole is carried whole. */
export const MAX_CF_RAW_ROOM = 8 * 1024 * 1024;
/** Most ranges one rule has, and one sheet's rules have in all. */
export const MAX_CF_RANGES_PER_RULE = 1024;
export const MAX_CF_RANGES_SHEET = 50_000;
/** Longest formula text a rule keeps (characters), and the most nodes and levels its tree has. */
export const MAX_CF_FORMULA_CHARS = 2048;
export const MAX_CF_AST_NODES = MAX_STABLE_AST_NODES;
export const MAX_CF_AST_DEPTH = MAX_STABLE_AST_DEPTH;
/** Longest text of a text rule, and of a number format code of a format. */
export const MAX_CF_TEXT = 255;
/** Most characters of the original `cfRule` element a rule keeps as written. */
export const MAX_CF_RAW = 16 * 1024;

const INT_MIN = -2_147_483_648;
const INT_MAX = 2_147_483_647;
const UINT_MAX = 4_294_967_295;

// ---- the model -------------------------------------------------------------------------------------------------------------------------------

/**
 * A formula of a rule: its tree in stable ids, relative to the top left cell of the rule's first range, and the text the file gave. The tree is absent when the engine cannot parse or calculate the
 * formula (or it is over the bounds): the rule is then not applied, and `text` is written back unchanged. When the tree is there it is what counts (the text is stale after the first edit of rows or columns).
 */
export interface CfFormula {
  ast?: StableFormulaNode;
  text: string;
}

/** A threshold (`cfvo`): a number, a percent or percentile, the lowest or highest value, or a formula. `gte: false` (icon sets): the value must be greater than it. */
export type CfValue = { type: 'min' | 'max'; gte?: false } | { type: 'num' | 'percent' | 'percentile'; value: number; gte?: false } | { type: 'formula'; formula: CfFormula; gte?: false };

/** The line styles of a border of a differential format (ST_BorderStyle without `none`). */
export type CfBorderStyle = 'thin' | 'hair' | 'dotted' | 'dashed' | 'dashDot' | 'dashDotDot' | 'double' | 'medium' | 'mediumDashed' | 'mediumDashDot' | 'mediumDashDotDot' | 'slantDashDot' | 'thick';

export interface CfBorder {
  style: CfBorderStyle;
  /** `#rrggbb`; absent: automatic. */
  color?: string;
}

/**
 * What a rule changes of a cell's own format (a differential format, `dxf`): a closed record. A flag that is `false` switches the cell's own off. `numberFormat` is an Excel format code. `fillPattern` and
 * `patternColor` are a pattern fill other than solid (drawn as a flat colour by the editor) and are kept so that the file is written back as it was.
 */
export interface CfFormat {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  underlineKind?: 'double' | 'singleAccounting' | 'doubleAccounting';
  strikethrough?: boolean;
  fontColor?: string;
  /** The fill: a solid fill's colour, or the colour behind a pattern. */
  backgroundColor?: string;
  fillPattern?: string;
  patternColor?: string;
  borderTop?: CfBorder;
  borderRight?: CfBorder;
  borderBottom?: CfBorder;
  borderLeft?: CfBorder;
  numberFormat?: string;
}

/** The ids of the row and the column of a rule's anchor cell. */
export interface CfAnchor {
  rowId: string;
  colId: string;
}

/** What a rule does, by `kind` (the file's `type`, the variants of one idea folded together: as `SpreadsheetCfKind`, with the formulas as trees). */
export type CfKind =
  | { kind: 'cellIs'; operator: SpreadsheetCfOperator; formulas: CfFormula[] }
  | { kind: 'expression'; formula: CfFormula; fileType?: 'containsBlanks' | 'notContainsBlanks' | 'containsErrors' | 'notContainsErrors' }
  | { kind: 'top10'; rank: number; percent?: true; bottom?: true }
  | { kind: 'aboveAverage'; below?: true; equalAverage?: true; stdDev?: number }
  | { kind: 'duplicateValues'; unique?: true }
  | { kind: 'containsText'; match: 'contains' | 'notContains' | 'beginsWith' | 'endsWith'; text: string }
  | { kind: 'timePeriod'; period: SpreadsheetCfTimePeriod }
  | { kind: 'colorScale'; stops: Array<{ value: CfValue; color: string }> }
  | { kind: 'dataBar'; min: CfValue; max: CfValue; color: string; minLength?: number; maxLength?: number; showValue?: false; extId?: string }
  | { kind: 'iconSet'; iconSet: SpreadsheetCfIconSet; thresholds: CfValue[]; showValue?: false; percent?: false; reverse?: true; extId?: string }
  | { kind: 'opaque' };

/** One conditional format rule, as the editor holds it. Not editable: it is replaced whole, when a file is opened. */
export type CfRule = CfKind & {
  /** Unique on its sheet (the key it is shared under: `cf:<id>`). */
  id: string;
  /** The ranges the rule applies to, as stable ids at their corners (`startRowId`/`startColId` the top left, `endRowId`/`endColId` the bottom right). */
  ranges: MergedRegion[];
  /**
   * The cell the formulas of the rule are relative to, as the ids of its row and column: the top left cell of the first range of the file's block, taken once at the import (a rule from a peer or a saved document
   * may have none: the top left cell of its first range that is left is used then). Where it is now is read from the order maps and the heirs of a deleted line (`resolveCfAnchor`), so a rule's formulas
   * do not change meaning when the first range is deleted or moves; a sort puts its ids at its place, like a corner.
   */
  anchor?: CfAnchor;
  /** A whole number; lower numbers first. Not necessarily distinct (a file may repeat one across blocks): ties are broken by the id, in code-unit order. */
  priority: number;
  stopIfTrue?: true;
  format?: CfFormat;
  /** The ranges are pivot table areas (`pivot="1"` on the file's block): written back as that. */
  pivot?: true;
  /** The original `cfRule` element, as the reader kept it (see `SpreadsheetCfRule.raw`), when the rule has more than the editor models. */
  raw?: string;
};

// ---- the lists of the file format -------------------------------------------------------------------------------------------------------------

const OPERATORS: ReadonlySet<string> = new Set<SpreadsheetCfOperator>(['lessThan', 'lessThanOrEqual', 'equal', 'notEqual', 'greaterThanOrEqual', 'greaterThan', 'between', 'notBetween']);
const FILE_TYPES: ReadonlySet<string> = new Set(['containsBlanks', 'notContainsBlanks', 'containsErrors', 'notContainsErrors']);
const MATCHES: ReadonlySet<string> = new Set(['contains', 'notContains', 'beginsWith', 'endsWith']);
const TIME_PERIODS: ReadonlySet<string> = new Set<SpreadsheetCfTimePeriod>(['today', 'yesterday', 'tomorrow', 'last7Days', 'thisMonth', 'lastMonth', 'nextMonth', 'thisWeek', 'lastWeek', 'nextWeek']);
/** `ST_IconSetType` with the number of icons (thresholds) of each. */
export const CF_ICON_SET_SIZES: ReadonlyMap<string, number> = new Map<SpreadsheetCfIconSet, number>([
  ['3Arrows', 3], ['3ArrowsGray', 3], ['3Flags', 3], ['3TrafficLights1', 3], ['3TrafficLights2', 3], ['3Signs', 3], ['3Symbols', 3], ['3Symbols2', 3],
  ['4Arrows', 4], ['4ArrowsGray', 4], ['4RedToBlack', 4], ['4Rating', 4], ['4TrafficLights', 4],
  ['5Arrows', 5], ['5ArrowsGray', 5], ['5Rating', 5], ['5Quarters', 5],
]);
const BORDER_STYLES: ReadonlySet<string> = new Set<CfBorderStyle>(['thin', 'hair', 'dotted', 'dashed', 'dashDot', 'dashDotDot', 'double', 'medium', 'mediumDashed', 'mediumDashDot', 'mediumDashDotDot', 'slantDashDot', 'thick']);
const UNDERLINE_KINDS: ReadonlySet<string> = new Set(['double', 'singleAccounting', 'doubleAccounting']);
const FILL_PATTERNS: ReadonlySet<string> = new Set([
  'mediumGray', 'darkGray', 'lightGray', 'darkHorizontal', 'darkVertical', 'darkDown', 'darkUp', 'darkGrid', 'darkTrellis', 'lightHorizontal', 'lightVertical', 'lightDown', 'lightUp', 'lightGrid', 'lightTrellis', 'gray125', 'gray0625',
]);
const COLOR = /^#[0-9a-fA-F]{6}$/;
/** A GUID in braces: the `x14:id` that links a data bar or icon set to its Excel 2010 twin. */
const GUID = /^\{[0-9A-Fa-f]{8}(-[0-9A-Fa-f]{4}){3}-[0-9A-Fa-f]{12}\}$/;

// ---- sanitizing ------------------------------------------------------------------------------------------------------------------------------

export const isObject = (v: unknown): v is Record<string, unknown> => typeof v === 'object' && v !== null && !Array.isArray(v);
/** The value of an own property: a peer's object can have any prototype, and `toString` or `constructor` are not fields. */
export const get = (o: Record<string, unknown>, key: string): unknown => (Object.prototype.hasOwnProperty.call(o, key) ? o[key] : undefined);
export const own = (s: string): string => `\0${s}`.slice(1);
export const whole = (v: unknown, lo: number, hi: number): v is number => typeof v === 'number' && Number.isInteger(v) && v >= lo && v <= hi;
const color = (v: unknown): string | undefined => (typeof v === 'string' && COLOR.test(v) ? v.toLowerCase() : undefined);

function sanitizeBorder(value: unknown): CfBorder | undefined {
  if (!isObject(value)) return undefined;
  const style = get(value, 'style');
  if (typeof style !== 'string' || !BORDER_STYLES.has(style)) return undefined;
  const c = get(value, 'color');
  const out: CfBorder = { style: style as CfBorderStyle };
  if (c !== undefined) {
    const clean = color(c);
    if (clean === undefined) return undefined;
    out.color = clean;
  }
  return out;
}

/** A differential format from anything a peer holds, field by field; `undefined` when it is not one or sets nothing (a field with a bad value is left out, the others stay). */
export function sanitizeCfFormat(value: unknown): CfFormat | undefined {
  if (!isObject(value)) return undefined;
  const out: CfFormat = {};
  for (const flag of ['bold', 'italic', 'underline', 'strikethrough'] as const) {
    const v = get(value, flag);
    if (typeof v === 'boolean') out[flag] = v;
  }
  const kind = get(value, 'underlineKind');
  if (typeof kind === 'string' && UNDERLINE_KINDS.has(kind)) out.underlineKind = kind as CfFormat['underlineKind'];
  for (const field of ['fontColor', 'backgroundColor', 'patternColor'] as const) {
    const c = color(get(value, field));
    if (c !== undefined) out[field] = c;
  }
  const pattern = get(value, 'fillPattern');
  if (typeof pattern === 'string' && FILL_PATTERNS.has(pattern)) out.fillPattern = pattern;
  for (const side of ['borderTop', 'borderRight', 'borderBottom', 'borderLeft'] as const) {
    const b = sanitizeBorder(get(value, side));
    if (b !== undefined) out[side] = b;
  }
  const code = get(value, 'numberFormat');
  if (typeof code === 'string' && code.length > 0 && code.length <= MAX_CF_TEXT) out.numberFormat = own(code);
  return Object.keys(out).length > 0 ? out : undefined;
}

/** A formula: its text (required, bounded), and its tree when it is a valid one within the bounds (an invalid tree is no tree: the text stays, the rule is not applied). */
export function sanitizeCfFormula(value: unknown): CfFormula | undefined {
  if (!isObject(value)) return undefined;
  const text = get(value, 'text');
  if (typeof text !== 'string' || text.length === 0 || text.length > MAX_CF_FORMULA_CHARS) return undefined;
  const ast = get(value, 'ast') === undefined ? undefined : sanitizeStableAst(get(value, 'ast'), MAX_CF_AST_NODES);
  return { text: own(text), ...(ast === undefined ? {} : { ast }) };
}

function sanitizeValue(value: unknown): CfValue | undefined {
  if (!isObject(value)) return undefined;
  const type = get(value, 'type');
  const gte = get(value, 'gte') === false ? { gte: false as const } : {};
  if (type === 'min' || type === 'max') return { type, ...gte };
  if (type === 'num' || type === 'percent' || type === 'percentile') {
    const n = get(value, 'value');
    return typeof n === 'number' && Number.isFinite(n) ? { type, value: n, ...gte } : undefined;
  }
  if (type === 'formula') {
    const formula = sanitizeCfFormula(get(value, 'formula'));
    return formula === undefined ? undefined : { type, formula, ...gte };
  }
  return undefined;
}

const flag = (value: Record<string, unknown>, key: string): { [k: string]: true } => (get(value, key) === true ? { [key]: true } : {});

/** The `x14:id` link of a data bar or an icon set, when it is a GUID. */
const extLink = (value: Record<string, unknown>): { extId?: string } => {
  const id = get(value, 'extId');
  return typeof id === 'string' && GUID.test(id) ? { extId: own(id) } : {};
};

function sanitizeKind(value: Record<string, unknown>): CfKind | undefined {
  const kind = get(value, 'kind');
  switch (kind) {
    case 'cellIs': {
      const operator = get(value, 'operator');
      const list = get(value, 'formulas');
      if (typeof operator !== 'string' || !OPERATORS.has(operator) || !Array.isArray(list)) return undefined;
      const wanted = operator === 'between' || operator === 'notBetween' ? 2 : 1;
      if (list.length !== wanted) return undefined;
      // (a loop, not `map` and `every`: those skip the holes of a sparse array)
      const formulas: CfFormula[] = [];
      for (let i = 0; i < list.length; i++) {
        const f = sanitizeCfFormula(list[i]);
        if (f === undefined) return undefined;
        formulas.push(f);
      }
      return { kind, operator: operator as SpreadsheetCfOperator, formulas };
    }
    case 'expression': {
      const formula = sanitizeCfFormula(get(value, 'formula'));
      const fileType = get(value, 'fileType');
      if (formula === undefined || (fileType !== undefined && (typeof fileType !== 'string' || !FILE_TYPES.has(fileType)))) return undefined;
      return { kind, formula, ...(fileType === undefined ? {} : { fileType: fileType as 'containsBlanks' }) };
    }
    case 'top10': {
      const rank = get(value, 'rank');
      return whole(rank, 1, UINT_MAX) ? { kind, rank, ...flag(value, 'percent'), ...flag(value, 'bottom') } : undefined;
    }
    case 'aboveAverage': {
      const stdDev = get(value, 'stdDev');
      if (stdDev !== undefined && !whole(stdDev, 1, INT_MAX)) return undefined;
      return { kind, ...flag(value, 'below'), ...flag(value, 'equalAverage'), ...(stdDev === undefined ? {} : { stdDev: stdDev as number }) };
    }
    case 'duplicateValues':
      return { kind, ...flag(value, 'unique') };
    case 'containsText': {
      const match = get(value, 'match');
      const text = get(value, 'text');
      if (typeof match !== 'string' || !MATCHES.has(match) || typeof text !== 'string' || text.length === 0 || text.length > MAX_CF_TEXT) return undefined;
      return { kind, match: match as 'contains', text: own(text) };
    }
    case 'timePeriod': {
      const period = get(value, 'period');
      return typeof period === 'string' && TIME_PERIODS.has(period) ? { kind, period: period as SpreadsheetCfTimePeriod } : undefined;
    }
    case 'colorScale': {
      const list = get(value, 'stops');
      if (!Array.isArray(list) || (list.length !== 2 && list.length !== 3)) return undefined;
      const stops: Array<{ value: CfValue; color: string }> = [];
      for (const item of list) {
        if (!isObject(item)) return undefined;
        const v = sanitizeValue(get(item, 'value'));
        const c = color(get(item, 'color'));
        if (v === undefined || c === undefined) return undefined;
        stops.push({ value: v, color: c });
      }
      return { kind, stops };
    }
    case 'dataBar': {
      const min = sanitizeValue(get(value, 'min'));
      const max = sanitizeValue(get(value, 'max'));
      const c = color(get(value, 'color'));
      const [minLength, maxLength] = [get(value, 'minLength'), get(value, 'maxLength')];
      if (min === undefined || max === undefined || c === undefined) return undefined;
      if ((minLength !== undefined && !whole(minLength, 0, 100)) || (maxLength !== undefined && !whole(maxLength, 0, 100))) return undefined;
      return {
        kind,
        min,
        max,
        color: c,
        ...(minLength === undefined ? {} : { minLength: minLength as number }),
        ...(maxLength === undefined ? {} : { maxLength: maxLength as number }),
        ...(get(value, 'showValue') === false ? { showValue: false as const } : {}),
        ...extLink(value),
      };
    }
    case 'iconSet': {
      const name = get(value, 'iconSet');
      const list = get(value, 'thresholds');
      const count = typeof name === 'string' ? CF_ICON_SET_SIZES.get(name) : undefined;
      if (count === undefined || !Array.isArray(list) || list.length !== count) return undefined;
      const thresholds: CfValue[] = [];
      for (let i = 0; i < list.length; i++) {
        const t = sanitizeValue(list[i]);
        if (t === undefined) return undefined;
        thresholds.push(t);
      }
      return {
        kind,
        iconSet: name as SpreadsheetCfIconSet,
        thresholds,
        ...(get(value, 'showValue') === false ? { showValue: false as const } : {}),
        ...(get(value, 'percent') === false ? { percent: false as const } : {}),
        ...flag(value, 'reverse'),
        ...extLink(value),
      };
    }
    case 'opaque':
      return { kind };
    default:
      return undefined;
  }
}

/** The ranges of a rule: at least one and at most `MAX_CF_RANGES_PER_RULE`, each four valid ids; `undefined` when any is not valid. */
export function sanitizeRanges(value: unknown, max: number = MAX_CF_RANGES_PER_RULE): MergedRegion[] | undefined {
  if (!Array.isArray(value) || value.length === 0 || value.length > max) return undefined;
  const out: MergedRegion[] = [];
  for (const item of value) {
    if (!isObject(item)) return undefined;
    const [startRowId, startColId, endRowId, endColId] = [get(item, 'startRowId'), get(item, 'startColId'), get(item, 'endRowId'), get(item, 'endColId')];
    if (!isLineId(startRowId) || !isLineId(startColId) || !isLineId(endRowId) || !isLineId(endColId)) return undefined;
    out.push({ startRowId: own(startRowId), startColId: own(startColId), endRowId: own(endRowId), endColId: own(endColId) });
  }
  return out;
}

/** An anchor from anything a peer holds: two valid line ids; `undefined` otherwise (the rule then has none, and its first range stands in). */
export function sanitizeAnchor(value: unknown): CfAnchor | undefined {
  if (!isObject(value)) return undefined;
  const [rowId, colId] = [get(value, 'rowId'), get(value, 'colId')];
  return isLineId(rowId) && isLineId(colId) ? { rowId: own(rowId), colId: own(colId) } : undefined;
}

/**
 * A rule from anything a peer or a saved document holds, rebuilt field by field: `undefined` when it is not a well-formed one (an unknown kind, a value out of range, a formula without text, no range). `key`
 * is the id the value is shared under: the rule's own id must be it (a peer cannot write one rule under another's key).
 */
export function sanitizeCfRule(value: unknown, key?: string): CfRule | undefined {
  if (!isObject(value)) return undefined;
  const id = get(value, 'id');
  if (!isObjectId(id) || (key !== undefined && id !== key)) return undefined;
  const priority = get(value, 'priority');
  const ranges = sanitizeRanges(get(value, 'ranges'));
  const kind = sanitizeKind(value);
  if (!whole(priority, INT_MIN, INT_MAX) || ranges === undefined || kind === undefined) return undefined;
  const raw = get(value, 'raw');
  if (raw !== undefined && (typeof raw !== 'string' || raw.length === 0 || raw.length > MAX_CF_RAW)) return undefined;
  // (a rule that the editor does not apply is its original text: without it there is nothing to write back)
  if (kind.kind === 'opaque' && raw === undefined) return undefined;
  const format = get(value, 'format') === undefined ? undefined : sanitizeCfFormat(get(value, 'format'));
  const anchor = sanitizeAnchor(get(value, 'anchor'));
  return {
    ...kind,
    id: own(id),
    ranges,
    ...(anchor === undefined ? {} : { anchor }),
    priority,
    ...(get(value, 'stopIfTrue') === true ? { stopIfTrue: true as const } : {}),
    ...(format === undefined ? {} : { format }),
    ...(get(value, 'pivot') === true ? { pivot: true as const } : {}),
    ...(raw === undefined ? {} : { raw: own(raw as string) }),
  } as CfRule;
}

/** The caps of one sheet's rules. */
export interface CfCaps {
  rules?: number;
  ranges?: number;
}

/**
 * The rules of a sheet from a list (a saved document): each well-formed one, ids unique (the first wins), in order, until `caps.rules` rules (default `MAX_CF_RULES_PER_SHEET`) or `caps.ranges` ranges in all
 * (default `MAX_CF_RANGES_SHEET`) are held: the first rule that does not fit ends the list (the cut is by order, so every peer reads the same). `undefined` when none is left.
 */
export function sanitizeCfRules(value: unknown, caps: CfCaps = {}): CfRule[] | undefined {
  if (!Array.isArray(value)) return undefined;
  const maxRules = caps.rules ?? MAX_CF_RULES_PER_SHEET;
  let ranges = caps.ranges ?? MAX_CF_RANGES_SHEET;
  const out: CfRule[] = [];
  const seen = new Set<string>();
  // (what is not a rule is passed over, at most as many items as could be rules: a list of a million junk entries costs a bounded look)
  const looked = Math.min(value.length, 2 * maxRules);
  for (let i = 0; i < looked && out.length < maxRules; i++) {
    const rule = sanitizeCfRule(value[i]);
    if (rule === undefined || seen.has(rule.id)) continue;
    if (rule.ranges.length > ranges) break;
    ranges -= rule.ranges.length;
    seen.add(rule.id);
    out.push(rule);
  }
  return out.length > 0 ? out : undefined;
}

/** The rules of a sheet (a sheet or its config), never undefined. */
export function cfRulesOf(sheet: { config: { cfRules?: readonly CfRule[] } }): readonly CfRule[] {
  return sheet.config.cfRules ?? [];
}

/** The order rules apply in: by priority, then by id in code-unit order (never `localeCompare`: the same on every peer and runtime). */
export function compareCfRules(a: Pick<CfRule, 'priority' | 'id'>, b: Pick<CfRule, 'priority' | 'id'>): number {
  return a.priority !== b.priority ? a.priority - b.priority : a.id === b.id ? 0 : a.id < b.id ? -1 : 1;
}

/** The id the rules of a file are given, in file order: zero padded so the keys they are shared under sort in the order of the file. */
export const cfRuleIdAt = (index: number): string => `r${String(index + 1).padStart(5, '0')}`;

// ---- formulas of a rule ----------------------------------------------------------------------------------------------------------------------

/** The formulas of a rule, in the order they are written: the operands of a `cellIs`, the formula of an expression, the formulas of the thresholds. */
export function cfFormulasOf(rule: CfRule): CfFormula[] {
  const out: CfFormula[] = [];
  const value = (v: CfValue): void => {
    if (v.type === 'formula') out.push(v.formula);
  };
  switch (rule.kind) {
    case 'cellIs':
      out.push(...rule.formulas);
      break;
    case 'expression':
      out.push(rule.formula);
      break;
    case 'colorScale':
      rule.stops.forEach((s) => value(s.value));
      break;
    case 'dataBar':
      value(rule.min);
      value(rule.max);
      break;
    case 'iconSet':
      rule.thresholds.forEach(value);
      break;
    default:
  }
  return out;
}

/** `rule` with each of its formulas replaced by `fn` of it; the same object when none changed. */
export function mapCfFormulas(rule: CfRule, fn: (formula: CfFormula) => CfFormula): CfRule {
  let changed = false;
  const one = (f: CfFormula): CfFormula => {
    const next = fn(f);
    if (next !== f) changed = true;
    return next;
  };
  const value = (v: CfValue): CfValue => (v.type === 'formula' ? { ...v, formula: one(v.formula) } : v);
  let next: CfRule;
  switch (rule.kind) {
    case 'cellIs':
      next = { ...rule, formulas: rule.formulas.map(one) };
      break;
    case 'expression':
      next = { ...rule, formula: one(rule.formula) };
      break;
    case 'colorScale':
      next = { ...rule, stops: rule.stops.map((s) => ({ ...s, value: value(s.value) })) };
      break;
    case 'dataBar':
      next = { ...rule, min: value(rule.min), max: value(rule.max) };
      break;
    case 'iconSet':
      next = { ...rule, thresholds: rule.thresholds.map(value) };
      break;
    default:
      return rule;
  }
  return changed ? next : rule;
}

/** `rule` with each tree `fn` gives a new one for replaced (`fn` returns `undefined` for no change); the same object when none changed. */
export const mapCfTrees = (rule: CfRule, fn: (ast: StableFormulaNode) => StableFormulaNode | undefined): CfRule =>
  mapCfFormulas(rule, (f) => {
    const ast = f.ast === undefined ? undefined : fn(f.ast);
    return ast === undefined || ast === f.ast ? f : { ...f, ast };
  });

// ---- where a rule is now (read from the converged order maps) --------------------------------------------------------------------------------

/** What a resolver needs of a sheet: where a row or column id is now (`undefined` when the line is gone), and the heirs of the corners a delete took away. */
export interface CfPlaces {
  getRowIndex(rowId: string): number | undefined;
  getColIndex(colId: string): number | undefined;
  keptHeirs?: KeptHeirs;
}

/** A range of cells, 0-based and inclusive. */
export interface CfCellRange {
  startRow: number;
  startCol: number;
  endRow: number;
  endCol: number;
}

/**
 * Where the ranges of `rule` are now. A corner whose line was deleted is the first of its heirs that stays (the top and left corners move down and right, the bottom and right ones up and left: as the
 * corners of a kept range and of an object do), so a range keeps what survives of it; a range with a corner that is nowhere, or whose corners crossed (every line between them was deleted), is not a range any more and
 * is left out. Ranges are not clipped to the sheet (the writer does). An undo of the delete brings the lines back and the range with them.
 */
export function resolveCfRanges(rule: Pick<CfRule, 'ranges'>, places: CfPlaces): CfCellRange[] {
  const out: CfCellRange[] = [];
  for (const r of rule.ranges) {
    const startRow = places.getRowIndex(r.startRowId) ?? resolveLine(places.keptHeirs, 'row', r.startRowId, 'after', (id) => places.getRowIndex(id));
    const startCol = places.getColIndex(r.startColId) ?? resolveLine(places.keptHeirs, 'col', r.startColId, 'after', (id) => places.getColIndex(id));
    const endRow = places.getRowIndex(r.endRowId) ?? resolveLine(places.keptHeirs, 'row', r.endRowId, 'before', (id) => places.getRowIndex(id));
    const endCol = places.getColIndex(r.endColId) ?? resolveLine(places.keptHeirs, 'col', r.endColId, 'before', (id) => places.getColIndex(id));
    if (startRow === undefined || startCol === undefined || endRow === undefined || endCol === undefined || endRow < startRow || endCol < startCol) continue;
    out.push({ startRow, startCol, endRow, endCol });
  }
  return out;
}

/**
 * Where the anchor cell of `rule` is now: its row and column ids found in the order maps, or, for a line that was deleted, the first of its heirs that stays (the line after it: as the top left corner of a range
 * does); a rule with no anchor, or one of which a line is nowhere, has the top left cell of its first range that is left (`ranges`, as `resolveCfRanges` gave them); `undefined` when it has none.
 */
export function resolveCfAnchor(rule: Pick<CfRule, 'anchor'>, places: CfPlaces, ranges: readonly CfCellRange[]): { row: number; col: number } | undefined {
  const { anchor } = rule;
  if (anchor !== undefined) {
    const row = places.getRowIndex(anchor.rowId) ?? resolveLine(places.keptHeirs, 'row', anchor.rowId, 'after', (id) => places.getRowIndex(id));
    const col = places.getColIndex(anchor.colId) ?? resolveLine(places.keptHeirs, 'col', anchor.colId, 'after', (id) => places.getColIndex(id));
    if (row !== undefined && col !== undefined) return { row, col };
  }
  return ranges.length === 0 ? undefined : { row: ranges[0].startRow, col: ranges[0].startCol };
}

/** A rule where its cells are now: the rule, its ranges and its anchor cell; only rules with a range left are given. */
export interface ResolvedCfRule {
  rule: CfRule;
  ranges: CfCellRange[];
  /** The cell the rule's formulas are relative to (`resolveCfAnchor`). */
  anchor: { row: number; col: number };
}

/** Every rule of `rules` that has a range left, with where its ranges and its anchor are now, in the order of `rules`. */
export function resolveCfRules(places: CfPlaces, rules: readonly CfRule[]): ResolvedCfRule[] {
  const out: ResolvedCfRule[] = [];
  for (const rule of rules) {
    const ranges = resolveCfRanges(rule, places);
    if (ranges.length > 0) out.push({ rule, ranges, anchor: resolveCfAnchor(rule, places, ranges) as { row: number; col: number } });
  }
  return out;
}

// ---- edits of the lines of the sheet ----------------------------------------------------------------------------------------------------------

/** The ids at the corners of the ranges of `rules` on one axis, added to `into` (the corners that need heirs when their lines are deleted). */
export function cfCornerIds(rules: ReadonlyArray<Pick<CfRule, 'ranges' | 'anchor'>>, axis: 'row' | 'col', into: Set<string>): void {
  for (const rule of rules) {
    if (rule.anchor !== undefined) into.add(axis === 'row' ? rule.anchor.rowId : rule.anchor.colId);
    for (const r of rule.ranges) {
      into.add(axis === 'row' ? r.startRowId : r.startColId);
      into.add(axis === 'row' ? r.endRowId : r.endColId);
    }
  }
}

/** `rules` with the row ids of their corners and anchors replaced by `rows` (a sort moves the ids of the rows it sorts, and a rule is a place on the sheet). The same array when nothing changed. */
export function moveCfRowIds<R extends Pick<CfRule, 'ranges' | 'anchor'>>(rules: readonly R[], rows: ReadonlyMap<string, string>): readonly R[] {
  let changed = false;
  const next = rules.map((rule) => {
    let touched = false;
    // (the anchor cell is a place too)
    const movedAnchor = rule.anchor === undefined ? undefined : rows.get(rule.anchor.rowId);
    if (movedAnchor !== undefined) touched = true;
    const ranges = rule.ranges.map((r) => {
      const [start, end] = [rows.get(r.startRowId), rows.get(r.endRowId)];
      if (start === undefined && end === undefined) return r;
      touched = true;
      return { ...r, ...(start === undefined ? {} : { startRowId: start }), ...(end === undefined ? {} : { endRowId: end }) };
    });
    if (!touched) return rule;
    changed = true;
    return { ...rule, ranges, ...(movedAnchor === undefined ? {} : { anchor: { ...(rule.anchor as CfAnchor), rowId: movedAnchor } }) };
  });
  return changed ? next : rules;
}

/**
 * `ast` with each cell reference (a cell, a range's corners) replaced by `fn` of it; a copy that shares what did not change, `undefined` when nothing did (a history snapshot shares the nodes, so a tree is never
 * edited in place). A node of a reference to the positional kind (`unresolvedRow`: a sheet that did not exist, a 3D span) has ids that are no line's, so `fn` finds nothing there.
 */
function mapAstRefs(ast: StableFormulaNode, fn: (ref: StableCellRef) => StableCellRef, ranges: boolean): StableFormulaNode | undefined {
  let out = ast;
  const edit = (): StableFormulaNode => (out === ast ? (out = { ...ast }) : out);
  if (ast.cellRef !== undefined) {
    const next = fn(ast.cellRef);
    if (next !== ast.cellRef) edit().cellRef = next;
  }
  if (ranges && ast.rangeRef !== undefined) {
    const [start, end] = [fn(ast.rangeRef.start), fn(ast.rangeRef.end)];
    if (start !== ast.rangeRef.start || end !== ast.rangeRef.end) edit().rangeRef = { ...ast.rangeRef, start, end };
  }
  if (ast.args !== undefined) {
    const args = ast.args.map((a) => mapAstRefs(a, fn, ranges) ?? a);
    if (args.some((a, i) => a !== (ast.args as StableFormulaNode[])[i])) edit().args = args;
  }
  for (const side of ['left', 'right'] as const) {
    const child = ast[side];
    const next = child === undefined ? undefined : mapAstRefs(child, fn, ranges);
    if (next !== undefined) edit()[side] = next;
  }
  return out === ast ? undefined : out;
}

/**
 * A sort exchanged the ids of rows (`rows`: the id that sat at a place, the id that sits there now): the references of a rule's formula are the places they were written for, as the rule's ranges are, so their row
 * ids become the ids now at those places. Ids are unique over the workbook, so only the references to the rows that were sorted are touched, whatever sheet the rule is on. `undefined` when nothing changed.
 */
export const moveAstRowIds = (ast: StableFormulaNode, rows: ReadonlyMap<string, string>): StableFormulaNode | undefined =>
  mapAstRefs(ast, (ref) => (rows.has(ref.rowId) ? { ...ref, rowId: rows.get(ref.rowId) as string } : ref), true);

/**
 * Before a delete of rows or columns of `sheet` takes their ids: a RELATIVE reference to a single cell of a rule's formula whose row (or column) is among them moves to the line that takes its place (the first one
 * after the deleted block, the last one before it when none is after), as the corner of a range does, so a rule over `A5:A10` with `$B5>6` still reads its own row's `B` when row 5 goes. An absolute reference to a
 * deleted line is `#REF!`, as in a cell's formula (UNVERIFIED in Excel, which keeps the formulas of a rule relative to the first cell of its range). The ranges of a tree are `retargetRangesForDelete`'s. `undefined` when nothing changed.
 */
export function retargetAstCellsForDelete(ast: StableFormulaNode, sheet: Sheet, edit: StructuralEdit): StableFormulaNode | undefined {
  const rows = edit.axis === 'row';
  const [from, to] = [edit.start, edit.start + edit.count];
  const size = rows ? sheet.rowCount : sheet.colCount;
  const heir = to < size ? to : edit.start - 1;
  if (heir < 0) return undefined;
  return mapAstRefs(
    ast,
    (ref) => {
      if (rows ? ref.rowAbsolute : ref.colAbsolute) return ref;
      const at = rows ? sheet.getRowIndex(ref.rowId) : sheet.getColIndex(ref.colId);
      if (at === undefined || at < from || at >= to) return ref;
      return rows ? { ...ref, rowId: sheet.ensureRowId(heir) } : { ...ref, colId: sheet.ensureColId(heir) };
    },
    false
  );
}

// ---- the caps of a room ----------------------------------------------------------------------------------------------------------------------

/** What a file's rules that the shared document cannot carry left out: how many, and the first few sheets. */
export interface CfLeftOut {
  count: number;
  where: string[];
}

/** The rules of the first sheets, as many as fit `max` in all and whose kept original text (`raw`) is at most `maxRaw` characters in all (in the order they come; the first rule of a sheet that does not fit ends that sheet's list): what is over it is left out and counted, with the sheets it was left out of. */
export function capCfForRoom(
  sheets: ReadonlyArray<{ name: string; rules: readonly CfRule[] | undefined }>,
  max: number = MAX_CF_RULES_ROOM,
  maxRaw: number = MAX_CF_RAW_ROOM
): { rules: Array<CfRule[] | undefined>; left: CfLeftOut } {
  let room = max;
  let rawRoom = maxRaw;
  const left: CfLeftOut = { count: 0, where: [] };
  const rules = sheets.map((s) => {
    const list = s.rules ?? [];
    let n = 0;
    while (n < list.length && n < room && (list[n].raw?.length ?? 0) <= rawRoom) rawRoom -= list[n++].raw?.length ?? 0;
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
