import {
  checkLinkAddress,
  cleanLocation,
  cleanTooltip,
  escapeWildcard,
  filterNumber,
  isEvaluableCriteria,
  parseWildcard,
} from '@b32nio/spindle-shared';
import type { SpreadsheetFilterCriteria, SpreadsheetFilterOperator, SpreadsheetSortCondition } from '@b32nio/spindle-shared/export/xlsx';
import { frozenValues } from './features/filter';
import { isLineId } from './line-format';
import { MAX_SHEET_COLS } from './formula-parser/types';
import { MAX_SORT_KEYS, sanitizeCount } from './sheet-properties';
import type { AutoFilterRegion, CellHyperlink, ColumnFilter, FilterCriteria, MergedRegion, SortExtra } from './types';

// ---------------------------------------------------------------------------
// Filters and links as the editor holds them (S10). A value reaches the model from a file, a collaborator or a saved document, so each
// passes through a function here that returns a fresh, valid value or `undefined`: nothing is spread, every string is bounded, every
// number finite, and every choice is checked against its list (a hostile `__proto__`, `constructor`, array or NaN gives `undefined`).
// ---------------------------------------------------------------------------

/** Most values of one multi-select filter kept (a column of a million rows has at most that many items worth listing). */
export const MAX_FILTER_VALUES = 100_000;
/** Longest filter text (Excel's own limit). */
export const MAX_FILTER_TEXT = 255;

/** A hyperlink as a string (a plain external address) or an object (tooltip, internal location), or `undefined` when it is not a valid link. Never throws. */
export function sanitizeHyperlink(value: unknown): CellHyperlink | undefined {
  if (typeof value === 'string') {
    const checked = checkLinkAddress(value);
    return checked.ok ? checked.url : undefined;
  }
  if (typeof value !== 'object' || value === null || Array.isArray(value)) return undefined;
  const { url, location, tooltip } = value as { url?: unknown; location?: unknown; tooltip?: unknown };
  const tip = cleanTooltip(tooltip);
  if (url !== undefined) {
    const checked = checkLinkAddress(url);
    if (!checked.ok) return undefined;
    return tip === undefined ? checked.url : { url: checked.url, tooltip: tip };
  }
  const place = cleanLocation(location);
  if (place === undefined) return undefined;
  return tip === undefined ? { location: place } : { location: place, tooltip: tip };
}

/** The address of an external link, `undefined` for an internal one (what the toolbar's link dialog shows and edits). */
export function hyperlinkUrl(link: CellHyperlink | undefined): string | undefined {
  if (typeof link === 'string') return link;
  return link !== undefined && 'url' in link ? link.url : undefined;
}

/** The text of a link in the link dialog: the address of an external one, `#` and the place of an internal one (as Excel's "place in this document" shows it); `undefined` for no link. */
export function hyperlinkText(link: CellHyperlink | undefined): string | undefined {
  if (link === undefined) return undefined;
  if (typeof link === 'string') return link;
  return 'url' in link ? link.url : `#${link.location}`;
}

/** The link a person typed: `#Sheet2!A1` is an internal one, anything else an address that must pass the link rules; `undefined` when it is not a valid link (an empty text is none). */
export function parseHyperlinkInput(text: string): CellHyperlink | undefined {
  const t = text.trim();
  if (t.startsWith('#')) {
    const location = cleanLocation(t.slice(1));
    return location === undefined ? undefined : { location };
  }
  return sanitizeHyperlink(t);
}

/** A region of stable ids, or `undefined` for anything that is not four valid ids. `incomplete` is kept only as `true`. */
export function sanitizeRegion(value: unknown): AutoFilterRegion | undefined {
  if (typeof value !== 'object' || value === null || Array.isArray(value)) return undefined;
  const { startRowId, startColId, endRowId, endColId, incomplete } = value as Record<string, unknown>;
  if (!isLineId(startRowId) || !isLineId(startColId) || !isLineId(endRowId) || !isLineId(endColId)) return undefined;
  return { startRowId, startColId, endRowId, endColId, ...(incomplete === true ? { incomplete: true as const } : {}) };
}

/** A region of stable ids with nothing else (the sort's range), or `undefined`. */
export function sanitizePlainRegion(value: unknown): MergedRegion | undefined {
  const region = sanitizeRegion(value);
  return region && { startRowId: region.startRowId, startColId: region.startColId, endRowId: region.endRowId, endColId: region.endColId };
}

const text = (v: unknown): v is string => typeof v === 'string' && v.length <= MAX_FILTER_TEXT;
const num = (v: unknown): v is number => typeof v === 'number' && Number.isFinite(v);
/** A colour as `#rrggbb` (the colour of a differential format that a colour filter or a sort by colour names), or `undefined`. */
const colour = (v: unknown): string | undefined => (typeof v === 'string' && /^#[0-9a-fA-F]{6}$/.test(v) ? v : undefined);

/** The values of a multi-select filter from a Set or an array (the shared document holds an array: a Set does not survive its encoding). */
function valuesOf(value: unknown): Set<string | number> | undefined {
  const items = value instanceof Set ? [...value] : Array.isArray(value) ? value : undefined;
  if (items === undefined) return undefined;
  const out = new Set<string | number>();
  for (const item of items) {
    if (out.size >= MAX_FILTER_VALUES) break;
    if (text(item)) out.add(`\0${item}`.slice(1));
    else if (num(item)) out.add(item);
  }
  return out;
}

const OPERATORS: ReadonlySet<string> = new Set(['equal', 'lessThan', 'lessThanOrEqual', 'notEqual', 'greaterThanOrEqual', 'greaterThan']);

/** The spec of an extra criteria: only the fields of one of the six kinds, each checked; `undefined` for anything else. */
export function sanitizeSpec(value: unknown): SpreadsheetFilterCriteria | undefined {
  if (typeof value !== 'object' || value === null || Array.isArray(value)) return undefined;
  const v = value as Record<string, unknown>;
  switch (v.kind) {
    case 'values': {
      const values = Array.isArray(v.values) ? v.values.filter(text).slice(0, MAX_FILTER_VALUES) : undefined;
      if (values === undefined) return undefined;
      const groups = Array.isArray(v.dateGroups) ? v.dateGroups.slice(0, MAX_FILTER_VALUES).flatMap((g) => sanitizeDateGroup(g) ?? []) : [];
      return { kind: 'values', values, ...(v.blank === true ? { blank: true as const } : {}), ...(groups.length > 0 ? { dateGroups: groups } : {}) };
    }
    case 'custom': {
      if (!Array.isArray(v.items) || v.items.length < 1 || v.items.length > 2) return undefined;
      const items: Array<{ operator: SpreadsheetFilterOperator; value: string }> = [];
      for (const item of v.items as unknown[]) {
        const i = item as { operator?: unknown; value?: unknown } | null;
        if (typeof i !== 'object' || i === null || typeof i.operator !== 'string' || !OPERATORS.has(i.operator) || !text(i.value)) return undefined;
        items.push({ operator: i.operator as SpreadsheetFilterOperator, value: i.value });
      }
      return { kind: 'custom', ...(v.and === true ? { and: true as const } : {}), items };
    }
    case 'top10':
      return num(v.value) && v.value > 0 ? { kind: 'top10', top: v.top !== false, percent: v.percent === true, value: v.value } : undefined;
    case 'dynamic':
      if (typeof v.type !== 'string' || !/^[A-Za-z0-9]{1,24}$/.test(v.type)) return undefined;
      return { kind: 'dynamic', type: v.type, ...(num(v.value) ? { value: v.value } : {}), ...(num(v.maxValue) ? { maxValue: v.maxValue } : {}) };
    case 'color':
      return { kind: 'color', cellColor: v.cellColor !== false, ...(colour(v.color) === undefined ? {} : { color: colour(v.color) as string }) };
    case 'icon':
      // (the sets are `3Arrows`.. and `NoIcons`, whose one id is 0 as [MS-XLSX] CT_IconFilter says; an id of another is any unsigned int, as it types it: whether a set has it is for the writer to say)
      return typeof v.iconSet === 'string' && /^(?:[0-9][A-Za-z0-9]{1,24}|NoIcons)$/.test(v.iconSet) && typeof v.iconId === 'number' && Number.isInteger(v.iconId) && v.iconId >= 0 && v.iconId <= 4_294_967_295
        ? { kind: 'icon', iconSet: v.iconSet, iconId: v.iconSet === 'NoIcons' ? 0 : v.iconId }
        : undefined;
    default:
      return undefined;
  }
}

function sanitizeDateGroup(value: unknown): NonNullable<Extract<SpreadsheetFilterCriteria, { kind: 'values' }>['dateGroups']>[number] | undefined {
  if (typeof value !== 'object' || value === null) return undefined;
  const g = value as Record<string, unknown>;
  const grouping = g.grouping;
  const order = ['year', 'month', 'day', 'hour', 'minute', 'second'] as const;
  if (typeof grouping !== 'string' || !(order as readonly string[]).includes(grouping) || typeof g.year !== 'number' || !Number.isInteger(g.year) || g.year < 1 || g.year > 9999) return undefined;
  const out: Record<string, unknown> = { year: g.year, grouping };
  const limits: Record<string, [number, number]> = { month: [1, 12], day: [1, 31], hour: [0, 23], minute: [0, 59], second: [0, 59] };
  for (const name of order.slice(1, order.indexOf(grouping as (typeof order)[number]) + 1)) {
    const n = g[name];
    if (typeof n !== 'number' || !Number.isInteger(n) || n < limits[name][0] || n > limits[name][1]) return undefined;
    out[name] = n;
  }
  return out as never;
}

/** The criteria a value stands for, or `undefined`. */
export function sanitizeCriteria(value: unknown): FilterCriteria | undefined {
  if (typeof value !== 'object' || value === null || Array.isArray(value)) return undefined;
  const c = value as Record<string, unknown>;
  switch (c.type) {
    case 'equals':
    case 'notEquals':
      return text(c.value) || num(c.value) ? { type: c.type, value: text(c.value) ? `\0${c.value}`.slice(1) : c.value } : undefined;
    case 'contains':
    case 'notContains':
    case 'startsWith':
    case 'endsWith':
      return text(c.value) ? { type: c.type, value: `\0${c.value}`.slice(1) } : undefined;
    case 'greaterThan':
    case 'lessThan':
    case 'greaterThanOrEqual':
    case 'lessThanOrEqual':
      return num(c.value) ? { type: c.type, value: c.value } : undefined;
    case 'between':
      return num(c.min) && num(c.max) ? { type: 'between', min: c.min, max: c.max } : undefined;
    case 'custom': {
      const values = valuesOf(c.values);
      return values === undefined ? undefined : { type: 'custom', values: frozenValues(values) };
    }
    case 'extra': {
      const spec = sanitizeSpec(c.spec);
      return spec === undefined ? undefined : { type: 'extra', spec };
    }
    default:
      return undefined;
  }
}

/**
 * The preserved record of an x14 icon filter of `NoIcons` ([MS-XLSX] CT_IconFilter: "this record does not specify a filter and MUST be ignored"): kept in the
 * sheet's filters in the shape of an extra (no new shared-document shape), but inert data, never a criterion: the filter's evaluation, drop-down, hidden rows
 * and the import's explanation of the rows the file hid all skip it (`Sheet.getFilters` leaves it out), and the export writes it back as the file had it.
 */
export const isInertFilter = (filter: ColumnFilter): boolean => filter.criteria.type === 'extra' && filter.criteria.spec.kind === 'icon' && filter.criteria.spec.iconSet === 'NoIcons';

/** A column filter a value stands for (a fresh object with the column, the type and the criteria), or `undefined`. */
export function sanitizeColumnFilter(value: unknown): ColumnFilter | undefined {
  if (typeof value !== 'object' || value === null || Array.isArray(value)) return undefined;
  const { column, type, criteria } = value as { column?: unknown; type?: unknown; criteria?: unknown };
  const clean = sanitizeCriteria(criteria);
  if (clean === undefined) return undefined;
  const col = typeof column === 'number' && Number.isInteger(column) && column >= 0 && column < 16_384 ? column : 0;
  return { column: col, type: type === 'number' || type === 'date' ? type : 'text', criteria: clean };
}

/** A filter as the shared document holds it: JSON (a multi-select's values as an array). */
export function filterToJson(filter: ColumnFilter): unknown {
  const { criteria } = filter;
  return criteria.type === 'custom'
    ? { column: filter.column, type: filter.type, criteria: { type: 'custom', values: [...criteria.values] } }
    : { column: filter.column, type: filter.type, criteria };
}

const asNumber = (s: string): number | string => filterNumber(s) ?? s;

/**
 * The editor's criteria for what the file's column filter says, or `undefined` when it cannot be evaluated (kept as an extra). `isEvaluableCriteria`
 * decides; the two forms of each comparison (`*x*` and the like) are the ones `parseWildcard` knows.
 */
export function criteriaFromSpec(spec: SpreadsheetFilterCriteria): { type: ColumnFilter['type']; criteria: FilterCriteria } | undefined {
  if (!isEvaluableCriteria(spec)) return undefined;
  if (spec.kind === 'values') {
    // (the entries are the texts the file's cells show: the filter matches them against what a cell shows, case-insensitively)
    const values = new Set<string | number>(spec.values);
    if (spec.blank === true) values.add('');
    return { type: [...values].some((v) => typeof v === 'string' && filterNumber(v) === undefined && v !== '') ? 'text' : 'number', criteria: { type: 'custom', values: frozenValues(values) } };
  }
  // (what is evaluable is a list of values or a custom filter)
  const [a, b] = (spec as Extract<SpreadsheetFilterCriteria, { kind: 'custom' }>).items;
  if (b !== undefined) {
    const lo = a.operator === 'greaterThanOrEqual' ? a : b;
    const hi = a.operator === 'greaterThanOrEqual' ? b : a;
    return { type: 'number', criteria: { type: 'between', min: filterNumber(lo.value) as number, max: filterNumber(hi.value) as number } };
  }
  if (a.operator === 'equal' || a.operator === 'notEqual') {
    const p = parseWildcard(a.value) as NonNullable<ReturnType<typeof parseWildcard>>;
    const negated = a.operator === 'notEqual';
    if (p.kind === 'equals') {
      const value = asNumber(p.text);
      return { type: typeof value === 'number' ? 'number' : 'text', criteria: { type: negated ? 'notEquals' : 'equals', value } };
    }
    if (negated) return { type: 'text', criteria: { type: 'notContains', value: p.text } };
    return { type: 'text', criteria: { type: p.kind as 'contains' | 'startsWith' | 'endsWith', value: p.text } };
  }
  const value = filterNumber(a.value) as number;
  return { type: 'number', criteria: { type: a.operator as 'greaterThan' | 'lessThan' | 'greaterThanOrEqual' | 'lessThanOrEqual', value } };
}

const custom = (operator: SpreadsheetFilterOperator, value: string | number): { operator: SpreadsheetFilterOperator; value: string } => ({ operator, value: String(value) });

/** The file's criteria for an editor filter: what `criteriaFromSpec` reads, written back (a text with a wildcard character is escaped). */
export function specFromCriteria(criteria: FilterCriteria): SpreadsheetFilterCriteria {
  const lit = (v: string | number): string => (typeof v === 'string' ? escapeWildcard(v) : String(v));
  switch (criteria.type) {
    case 'custom': {
      const values: string[] = [];
      let blank = false;
      for (const v of criteria.values) {
        if (v === '') blank = true;
        else values.push(String(v));
      }
      return { kind: 'values', values, ...(blank ? { blank: true as const } : {}) };
    }
    case 'equals':
      return { kind: 'custom', items: [custom('equal', lit(criteria.value))] };
    case 'notEquals':
      return { kind: 'custom', items: [custom('notEqual', lit(criteria.value))] };
    case 'contains':
      return { kind: 'custom', items: [custom('equal', `*${escapeWildcard(criteria.value)}*`)] };
    case 'notContains':
      return { kind: 'custom', items: [custom('notEqual', `*${escapeWildcard(criteria.value)}*`)] };
    case 'startsWith':
      return { kind: 'custom', items: [custom('equal', `${escapeWildcard(criteria.value)}*`)] };
    case 'endsWith':
      return { kind: 'custom', items: [custom('equal', `*${escapeWildcard(criteria.value)}`)] };
    case 'greaterThan':
      return { kind: 'custom', items: [custom('greaterThan', criteria.value)] };
    case 'lessThan':
      return { kind: 'custom', items: [custom('lessThan', criteria.value)] };
    case 'greaterThanOrEqual':
      return { kind: 'custom', items: [custom('greaterThanOrEqual', criteria.value)] };
    case 'lessThanOrEqual':
      return { kind: 'custom', items: [custom('lessThanOrEqual', criteria.value)] };
    case 'between':
      return { kind: 'custom', and: true, items: [custom('greaterThanOrEqual', criteria.min), custom('lessThanOrEqual', criteria.max)] };
    case 'extra':
      return criteria.spec;
  }
}

/** Whether a region value is one of two corners of a rectangle of ids (the shape checked by `sanitizeRegion`), for callers that hold a `MergedRegion`. */
export const sameRegion = (a: MergedRegion, b: MergedRegion): boolean =>
  a.startRowId === b.startRowId && a.startColId === b.startColId && a.endRowId === b.endRowId && a.endColId === b.endColId;

const SORT_BY: ReadonlySet<string> = new Set(['cellColor', 'fontColor', 'icon']);

/**
 * A sort the editor cannot apply (by colour, icon or a custom list), as a file records it: up to {@link MAX_SORT_KEYS} conditions, each with a valid column and only the fields the
 * file format holds for its kind; `undefined` when no condition is valid. Fresh objects: nothing is spread.
 */
export function sanitizeSortExtra(value: unknown): SortExtra | undefined {
  if (typeof value !== 'object' || value === null) return undefined;
  const v = value as { conditions?: unknown; caseSensitive?: unknown };
  if (!Array.isArray(v.conditions)) return undefined;
  const conditions: SpreadsheetSortCondition[] = [];
  for (let i = 0; i < v.conditions.length && conditions.length < MAX_SORT_KEYS; i++) {
    const c: unknown = v.conditions[i];
    if (typeof c !== 'object' || c === null) continue;
    const { column, descending, sortBy, color, iconSet, iconId, customList } = c as Record<string, unknown>;
    const col = sanitizeCount(column, MAX_SHEET_COLS - 1);
    if (col === undefined) continue;
    const out: SpreadsheetSortCondition = { column: col };
    if (descending === true) out.descending = true;
    if (typeof sortBy === 'string' && SORT_BY.has(sortBy)) out.sortBy = sortBy as 'cellColor' | 'fontColor' | 'icon';
    if (out.sortBy === 'cellColor' || out.sortBy === 'fontColor') {
      const rgb = colour(color);
      if (rgb !== undefined) out.color = rgb;
    }
    if (out.sortBy === 'icon' && typeof iconSet === 'string' && /^(?:[0-9][A-Za-z0-9]{1,24}|NoIcons)$/.test(iconSet) && num(iconId) && Number.isInteger(iconId) && iconId >= 0 && iconId <= 4_294_967_295) {
      out.iconSet = iconSet;
      out.iconId = iconId;
    }
    if (text(customList) && customList !== '') out.customList = customList;
    conditions.push(out);
  }
  return conditions.length === 0 ? undefined : { ...(v.caseSensitive === true ? { caseSensitive: true as const } : {}), conditions };
}
