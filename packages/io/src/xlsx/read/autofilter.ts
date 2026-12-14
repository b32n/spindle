import type {
  SpreadsheetAutoFilter,
  SpreadsheetDateGroup,
  SpreadsheetFilterColumn,
  SpreadsheetFilterCriteria,
  SpreadsheetFilterOperator,
  SpreadsheetMergedRange,
  SpreadsheetSortCondition,
  SpreadsheetSortState,
} from '@b32nio/spindle-shared/export/xlsx';
import { NS_X14, requiresX14 } from '../xml';
import { flat } from './capped';
import { MAX_COL, parseRangeRef } from './cell-ref';
import { namespaceOf, resolvePrefix, type SaxAttrs, type SaxScope } from './sax';
import { intAttr, numAttr, xsdBoolAttr } from './values';

// ---------------------------------------------------------------------------
// `autoFilter` (with its `filterColumn` criteria and the `sortState` it may hold) and the sheet's own `sortState`, read from the events of the
// sheet part one element at a time, so nothing is held but what is kept. Everything is bounded and validated against the enumerations of
// ECMA-376 (18.3.2): the range must be a range, a `colId` a column inside it, a text at most 255 characters (Excel's limit), an operator,
// a dynamic-filter type, an icon set and a date grouping must be in their lists, and the numbers numbers; what is not valid is left out and
// counted. The items kept (values, date groups, comparisons, sort conditions) draw on one budget for the package (`ImportLimits.maxFilterItems`);
// a column whose criteria were cut or invalid marks the filter `incomplete`: the rows the file hid are then kept hidden, not recomputed.
// ---------------------------------------------------------------------------

/** Markup compatibility ([ISO/IEC 29500-3] 7.5) and the x14 namespace of [MS-XLSX]: where the `mc:AlternateContent` of a filter column and its `iconFilter` live. */
export const NS_MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';

/** The largest `iconId` (`xsd:unsignedInt`): the schema gives no smaller one, so the reader accepts any (a file Excel wrote is not refused); the writer writes only the ids a set has. */
export const MAX_ICON_ID = 4_294_967_295;

/** Longest text of a filter value (Excel's own limit). */
export const MAX_FILTER_TEXT = 255;
/** Most sort conditions (Excel's limit is 64). */
export const MAX_SORT_CONDITIONS = 64;

const OPERATORS: ReadonlySet<string> = new Set(['equal', 'lessThan', 'lessThanOrEqual', 'notEqual', 'greaterThanOrEqual', 'greaterThan']);

/** ST_DynamicFilterType. */
const DYNAMIC_TYPES: ReadonlySet<string> = new Set([
  'null', 'aboveAverage', 'belowAverage', 'tomorrow', 'today', 'yesterday', 'nextWeek', 'thisWeek', 'lastWeek', 'nextMonth', 'thisMonth', 'lastMonth',
  'nextQuarter', 'thisQuarter', 'lastQuarter', 'nextYear', 'thisYear', 'lastYear', 'yearToDate',
  'Q1', 'Q2', 'Q3', 'Q4', 'M1', 'M2', 'M3', 'M4', 'M5', 'M6', 'M7', 'M8', 'M9', 'M10', 'M11', 'M12',
]);

/** ST_IconSetType: the 17 sets of ECMA-376, the three of Excel 2010 and `NoIcons` ([MS-XLSX] x14, "No icon set"; the four are written only in the x14 `iconFilter`, read in either). `NoIcons` is not a filter on cells
 * without an icon: CT_IconFilter says "If iconSet is 'NoIcons', this value MUST be 0 and this record does not specify a filter and MUST be ignored." The record is kept (with `iconId` 0) as preserved, inert data: the editor's model never takes it for a criterion. */
const ICON_SETS: ReadonlySet<string> = new Set([
  '3Arrows', '3ArrowsGray', '3Flags', '3TrafficLights1', '3TrafficLights2', '3Signs', '3Symbols', '3Symbols2', '4Arrows', '4ArrowsGray',
  '4RedToBlack', '4Rating', '4TrafficLights', '5Arrows', '5ArrowsGray', '5Rating', '5Quarters', '3Stars', '3Triangles', '5Boxes', 'NoIcons',
]);

/**
 * The largest `iconId` an icon set has: the number in its name is how many icons it holds, numbered from 0 (`3Stars` has 0 to 2); `NoIcons`
 * has the one id 0: [MS-XLSX] CT_IconFilter says "If iconSet is 'NoIcons', this value MUST be 0 and this record does not specify a filter and MUST be ignored." (for the 3-, 4- and 5-icon sets it bounds `iconId` at 2, 3 and 4).
 * `undefined` for a name that is no set.
 */
export const maxIconId = (set: string): number | undefined => (set === 'NoIcons' ? 0 : ICON_SETS.has(set) ? Number(set[0]) - 1 : undefined);

const GROUPINGS: ReadonlySet<string> = new Set(['year', 'month', 'day', 'hour', 'minute', 'second']);
const SORT_BY: ReadonlySet<string> = new Set(['value', 'cellColor', 'fontColor', 'icon']);

/** What the filter reader still may keep, over the package. */
export interface FilterBudget {
  /** Filter values, date groups, comparisons and sort conditions still to be kept. */
  filterItems: number;
}

/** What was left out of one sheet's filter and sort, for the sheet reader to count and warn about. */
export interface FilterLeftOut {
  /** Items past the budget. */
  overBudget: number;
  /** Columns, values and conditions that are not valid (a column outside the range, a value over 255 characters, an operator not in the list...). */
  invalid: number;
}

const rangeOf = (ref: string | undefined): SpreadsheetMergedRange | undefined => (ref === undefined ? undefined : parseRangeRef(ref));

interface Pending {
  column: number;
  hiddenButton: boolean;
  /** The container of the criteria (`filters`, `customFilters`, ...) and what has been read of it. */
  kind?: 'values' | 'custom' | 'top10' | 'dynamic' | 'color' | 'icon';
  values: string[];
  blank: boolean;
  dateGroups: SpreadsheetDateGroup[];
  and: boolean;
  items: Array<{ operator: SpreadsheetFilterOperator; value: string }>;
  criteria?: SpreadsheetFilterCriteria;
  /** `mc:AlternateContent` elements of the column ([MS-XLSX] 2.2.4): only the first is read. */
  alternates: number;
  /** The last child of the column is an `mc:AlternateContent` (so a `Choice` or `Fallback` below it is one). */
  inAlternate: boolean;
  /** A `Choice` the reader understands (it Requires only the x14 namespace) was met: the first is read, the others and the `Fallback` are not. */
  picked: boolean;
  /** The branch of the `mc:AlternateContent` being read: `skip` for one that is not read. */
  branch?: 'Choice' | 'Fallback' | 'skip';
  invalid: boolean;
  cut: boolean;
}

export class FilterReader {
  private range: SpreadsheetMergedRange | undefined;
  private readonly columns = new Map<number, SpreadsheetFilterColumn>();
  private pending: Pending | undefined;
  private incomplete = false;
  private filterSeen = false;
  /** The element being read is the first `autoFilter` (a later one, and what is below it, is not read). */
  private inFirstFilter = false;
  private sortSeen = new Set<string>();
  private readonly sorts: { inner?: SpreadsheetSortState; sheet?: SpreadsheetSortState } = {};
  private sortCurrent: SpreadsheetSortState | undefined;
  readonly leftOut: FilterLeftOut = { overBudget: 0, invalid: 0 };

  /**
   * `dxfColour` is the colour a differential format gives (its fill for `fill`, its font colour for `font`), for the `dxfId` of a colour filter or of a sort by colour;
   * `undefined` for one the file lacks or one without that colour.
   */
  constructor(
    private readonly budget: FilterBudget,
    private readonly dxfColour: (dxfId: number, part: 'fill' | 'font') => string | undefined,
  ) {}

  /** Take one item from the budget; `false` (and counted) when it is spent. */
  private take(): boolean {
    if (this.budget.filterItems > 0) {
      this.budget.filterItems--;
      return true;
    }
    this.leftOut.overBudget++;
    return false;
  }

  /**
   * One start tag below the worksheet: `depth` 2 is the element itself. Only `autoFilter` and `sortState` elements at the top (the first of each
   * is read, as for the other single elements) and their descendants matter.
   */
  open(depth: number, top: string, tag: string, attrs: SaxAttrs, scope: SaxScope | undefined, qname: string): void {
    if (depth === 2) {
      this.inFirstFilter = tag === 'autoFilter' && !this.filterSeen;
      if (tag === 'autoFilter') this.openFilter(attrs);
      else if (tag === 'sortState') this.openSort('sheet', attrs);
      return;
    }
    if (top === 'autoFilter' && this.inFirstFilter && this.range !== undefined) {
      if (depth === 3 && tag === 'filterColumn') this.openColumn(attrs);
      else if (depth === 3 && tag === 'sortState') this.openSort('inner', attrs);
      else if (depth === 4 && this.pending !== undefined && this.sortCurrent === undefined) {
        const alternate = tag === 'AlternateContent' && namespaceOf(scope, qname) === NS_MC;
        this.pending.inAlternate = alternate;
        this.pending.branch = undefined;
        if (alternate) this.pending.alternates++;
        else this.openCriteria(tag, attrs);
      } else if (depth === 5 && this.pending !== undefined) {
        // an mc:AlternateContent in the column ([MS-XLSX] 2.2.4): the first Choice that Requires only the x14 namespace is read (the x14 `iconFilter`),
        // else the Fallback, what a reader that does not know x14 uses; a Choice of other markup, and what is below the one read, is not
        if (this.pending.inAlternate && (tag === 'Choice' || tag === 'Fallback') && namespaceOf(scope, qname) === NS_MC) this.openBranch(tag, attrs, scope);
        else this.openItem(tag, attrs);
      } else if (depth === 6 && this.pending?.branch === 'Choice' && tag === 'iconFilter' && namespaceOf(scope, qname) === NS_X14) this.openCriteria(tag, attrs);
      else if (depth === 6 && this.pending?.branch === 'Fallback' && tag === 'customFilters') this.openCriteria(tag, attrs);
      else if (depth === 7 && this.pending?.branch === 'Fallback') this.openItem(tag, attrs);
      else if (depth === 4 && tag === 'sortCondition') this.openCondition(attrs);
    } else if (top === 'sortState' && depth === 3 && tag === 'sortCondition') this.openCondition(attrs);
  }

  private openFilter(attrs: SaxAttrs): void {
    if (this.filterSeen) return;
    this.filterSeen = true;
    const range = rangeOf(attrs.ref);
    if (range === undefined) {
      this.leftOut.invalid++;
      return;
    }
    this.range = range;
  }

  private openColumn(attrs: SaxAttrs): void {
    this.endColumn();
    const range = this.range as SpreadsheetMergedRange;
    const id = intAttr(attrs.colId);
    if (id === undefined || id < 0 || range.startCol + id > range.endCol || range.startCol + id >= MAX_COL) {
      this.leftOut.invalid++;
      this.incomplete = true;
      return;
    }
    this.pending = {
      column: range.startCol + id,
      hiddenButton: xsdBoolAttr(attrs.hiddenButton) === true,
      values: [],
      blank: false,
      dateGroups: [],
      and: false,
      items: [],
      alternates: 0,
      inAlternate: false,
      picked: false,
      invalid: false,
      cut: false,
    };
  }

  /** A `Choice` or `Fallback` of the column's `mc:AlternateContent`: which of them is read (see `open`). */
  private openBranch(tag: 'Choice' | 'Fallback', attrs: SaxAttrs, scope: SaxScope | undefined): void {
    const p = this.pending as Pending;
    if (p.alternates > 1 || p.kind !== undefined) p.branch = 'skip';
    else if (tag === 'Fallback') p.branch = p.picked ? 'skip' : 'Fallback';
    else {
      // a reader that does not know one of the Requires prefixes takes the Fallback
      const understood = !p.picked && requiresX14(attrs.Requires, (r) => resolvePrefix(scope, r));
      if (understood) p.picked = true;
      p.branch = understood ? 'Choice' : 'skip';
    }
  }

  private openCriteria(tag: string, attrs: SaxAttrs): void {
    const p = this.pending as Pending;
    // one criteria element is allowed in a column: the first
    if (p.kind !== undefined) return;
    if (tag === 'filters') {
      p.kind = 'values';
      p.blank = xsdBoolAttr(attrs.blank) === true;
    } else if (tag === 'customFilters') {
      p.kind = 'custom';
      p.and = xsdBoolAttr(attrs.and) === true;
    } else if (tag === 'top10') {
      p.kind = 'top10';
      const value = numAttr(attrs.val);
      if (value === undefined || value <= 0) p.invalid = true;
      else p.criteria = { kind: 'top10', top: xsdBoolAttr(attrs.top) !== false, percent: xsdBoolAttr(attrs.percent) === true, value };
    } else if (tag === 'dynamicFilter') {
      p.kind = 'dynamic';
      const type = attrs.type;
      if (type === undefined || !DYNAMIC_TYPES.has(type)) p.invalid = true;
      else {
        const criteria: SpreadsheetFilterCriteria = { kind: 'dynamic', type };
        const value = numAttr(attrs.val);
        const maxValue = numAttr(attrs.maxVal);
        if (value !== undefined) criteria.value = value;
        if (maxValue !== undefined) criteria.maxValue = maxValue;
        p.criteria = criteria;
      }
    } else if (tag === 'colorFilter') {
      p.kind = 'color';
      const cellColor = xsdBoolAttr(attrs.cellColor) !== false;
      const id = intAttr(attrs.dxfId);
      const color = id === undefined ? undefined : this.dxfColour(id, cellColor ? 'fill' : 'font');
      p.criteria = { kind: 'color', cellColor, ...(color === undefined ? {} : { color }) };
    } else if (tag === 'iconFilter') {
      p.kind = 'icon';
      const id = intAttr(attrs.iconId);
      if (attrs.iconSet === undefined || !ICON_SETS.has(attrs.iconSet) || id === undefined || id < 0 || id > MAX_ICON_ID) p.invalid = true;
      // (a `NoIcons` record is kept as an inert record with the one id it may have, 0: the editor never takes it for a filter, and the writer re-emits it without a Fallback)
      else p.criteria = { kind: 'icon', iconSet: attrs.iconSet, iconId: attrs.iconSet === 'NoIcons' ? 0 : id };
    }
  }

  private openItem(tag: string, attrs: SaxAttrs): void {
    const p = this.pending as Pending;
    if (p.kind === 'values' && tag === 'filter') {
      const val = attrs.val;
      // (a text over the limit is not copied: only its length is looked at)
      if (val === undefined || val.length > MAX_FILTER_TEXT) {
        this.leftOut.invalid++;
        p.invalid = true;
      } else if (this.take()) p.values.push(flat(val));
      else p.cut = true;
    } else if (p.kind === 'values' && tag === 'dateGroupItem') {
      const group = dateGroupOf(attrs);
      if (group === undefined) {
        this.leftOut.invalid++;
        p.invalid = true;
      } else if (this.take()) p.dateGroups.push(group);
      else p.cut = true;
    } else if (p.kind === 'custom' && tag === 'customFilter') {
      const operator = attrs.operator ?? 'equal';
      const val = attrs.val ?? '';
      if (!OPERATORS.has(operator) || val.length > MAX_FILTER_TEXT || p.items.length >= 2) {
        this.leftOut.invalid++;
        p.invalid = true;
      } else if (this.take()) p.items.push({ operator: operator as SpreadsheetFilterOperator, value: flat(val) });
      else p.cut = true;
    }
  }

  private openSort(owner: 'inner' | 'sheet', attrs: SaxAttrs): void {
    this.sortCurrent = undefined;
    if (this.sortSeen.has(owner)) return;
    this.sortSeen.add(owner);
    const range = rangeOf(attrs.ref);
    if (range === undefined) {
      this.leftOut.invalid++;
      return;
    }
    const state: SpreadsheetSortState = { range, conditions: [] };
    if (xsdBoolAttr(attrs.columnSort) === true) state.columnSort = true;
    if (xsdBoolAttr(attrs.caseSensitive) === true) state.caseSensitive = true;
    this.sorts[owner] = state;
    this.sortCurrent = state;
  }

  private openCondition(attrs: SaxAttrs): void {
    const state = this.sortCurrent;
    if (state === undefined) return;
    const range = rangeOf(attrs.ref);
    const sortBy = attrs.sortBy ?? 'value';
    if (range === undefined || range.startCol !== range.endCol || !SORT_BY.has(sortBy) || (attrs.customList ?? '').length > MAX_FILTER_TEXT || state.conditions.length >= MAX_SORT_CONDITIONS) {
      this.leftOut.invalid++;
      return;
    }
    if (!this.take()) return;
    const condition: SpreadsheetSortCondition = { column: range.startCol };
    if (xsdBoolAttr(attrs.descending) === true) condition.descending = true;
    if (sortBy !== 'value') condition.sortBy = sortBy as 'cellColor' | 'fontColor' | 'icon';
    if (sortBy === 'cellColor' || sortBy === 'fontColor') {
      const id = intAttr(attrs.dxfId);
      const color = id === undefined ? undefined : this.dxfColour(id, sortBy === 'cellColor' ? 'fill' : 'font');
      if (color !== undefined) condition.color = color;
    }
    if (sortBy === 'icon') {
      const id = intAttr(attrs.iconId);
      if (attrs.iconSet !== undefined && ICON_SETS.has(attrs.iconSet) && id !== undefined && id >= 0 && id <= (maxIconId(attrs.iconSet) as number)) {
        condition.iconSet = attrs.iconSet;
        condition.iconId = id;
      }
    }
    if (attrs.customList !== undefined && attrs.customList !== '') condition.customList = flat(attrs.customList);
    state.conditions.push(condition);
  }

  private endColumn(): void {
    const p = this.pending;
    this.pending = undefined;
    if (p === undefined) return;
    let criteria: SpreadsheetFilterCriteria | undefined = p.criteria;
    if (p.kind === 'values') criteria = { kind: 'values', values: p.values, ...(p.blank ? { blank: true as const } : {}), ...(p.dateGroups.length > 0 ? { dateGroups: p.dateGroups } : {}) };
    else if (p.kind === 'custom' && p.items.length > 0) criteria = { kind: 'custom', ...(p.and ? { and: true as const } : {}), items: p.items };
    // a column whose criteria were cut or invalid (or that names a kind with nothing in it) cannot be evaluated: the rows the file hid stay hidden
    // (as is one whose `mc:AlternateContent` gave nothing: a shape this reader does not read, such as the x14 `customFilters` or `filters`, or one nested)
    if (p.invalid || p.cut || (p.kind !== undefined && criteria === undefined) || (p.alternates > 0 && p.kind === undefined)) {
      this.incomplete = true;
      return;
    }
    // (a column with no criteria, only a button state, filters nothing)
    if (criteria === undefined) return;
    if (this.columns.has(p.column)) {
      this.leftOut.invalid++;
      return;
    }
    const column: SpreadsheetFilterColumn = { column: p.column, criteria };
    if (p.hiddenButton) column.hiddenButton = true;
    this.columns.set(p.column, column);
  }

  /** What was read: call once, after the last event. */
  finish(): { autoFilter?: SpreadsheetAutoFilter; sortState?: SpreadsheetSortState } {
    this.endColumn();
    const out: { autoFilter?: SpreadsheetAutoFilter; sortState?: SpreadsheetSortState } = {};
    if (this.range !== undefined) {
      const autoFilter: SpreadsheetAutoFilter = { range: this.range, columns: [...this.columns.values()].sort((a, b) => a.column - b.column) };
      if (this.incomplete) autoFilter.incomplete = true;
      out.autoFilter = autoFilter;
    }
    // the sort of the filter is the one that goes with it
    const sort = this.range !== undefined ? this.sorts.inner ?? this.sorts.sheet : this.sorts.sheet;
    if (sort !== undefined && sort.conditions.length > 0) out.sortState = sort;
    return out;
  }
}

function dateGroupOf(attrs: SaxAttrs): SpreadsheetDateGroup | undefined {
  const grouping = attrs.dateTimeGrouping;
  const year = intAttr(attrs.year);
  if (grouping === undefined || !GROUPINGS.has(grouping) || year === undefined || year < 1 || year > 9999) return undefined;
  const group: SpreadsheetDateGroup = { year, grouping: grouping as SpreadsheetDateGroup['grouping'] };
  const fields: Array<['month' | 'day' | 'hour' | 'minute' | 'second', number, number]> = [['month', 1, 12], ['day', 1, 31], ['hour', 0, 23], ['minute', 0, 59], ['second', 0, 59]];
  const order = ['year', 'month', 'day', 'hour', 'minute', 'second'];
  const upTo = order.indexOf(grouping);
  for (const [name, min, max] of fields) {
    if (order.indexOf(name) > upTo) break;
    const n = intAttr(attrs[name]);
    if (n === undefined || n < min || n > max) return undefined;
    group[name] = n;
  }
  return group;
}
