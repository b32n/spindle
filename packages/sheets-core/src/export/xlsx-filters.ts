import type { SpreadsheetAutoFilter, SpreadsheetFilterCriteria, SpreadsheetMergedRange, SpreadsheetSheet, SpreadsheetSortState } from '@b32nio/spindle-shared/export/xlsx';
import { FilterManager, filterDisplayText, filterRowLimit, filterRowsPast, type FilterDisplay } from '../features/filter';
import { formatValue, type DateSystem } from '../number-format';
import { criteriaFromSpec, isInertFilter, sanitizeSortExtra, specFromCriteria } from '../filters';
import { fromExcelNumberFormatCode } from './xlsx-number-format';
import { MAX_SORT_KEYS } from '../sheet-properties';
import type { ColumnFilter, Range, Sheet, SortExtra, SortOrder } from '../types';

// ---------------------------------------------------------------------------
// The filter, the sort and the rows a filter hides, between a file's sheet and the editor's (S10).
//   In:  the file's filter columns become the editor's column filters (criteria it cannot evaluate are kept as extras); the filter's range
//        and the sort's are set once the sheet exists. Rows the file hid that the filters explain are not hidden by hand: the filters
//        hide them (so clearing a filter shows them). When some criteria are extras, or the filter is incomplete, the file's hidden rows
//        stay hidden by hand (the editor cannot recompute them). The x14 `NoIcons` record is neither a filter nor an extra (`isInertFilter`): it is
//        kept, inert, and written back, and the rows the file hid stay as the file says unless another filter explains them.
//   Out: the filter columns, the sort and the rows the filters hide (as hidden rows: that is how a file stores a filtered sheet).
// ---------------------------------------------------------------------------

/** Most cells whose number formats are read to decide whether a list of values can be matched (the same bound as one pass of the editor's filter). */
const MAX_EXPLAIN = 5_000_000;

export interface FiltersIn {
  filters?: Array<[number, ColumnFilter]>;
  /** The filter's range, clamped to the sheet. */
  range?: Range;
  incomplete?: true;
  /** Filter columns kept as extras. */
  extras: number;
  /** Data rows of the filter past the editor's limit of checks (`filterRowLimit`): not filtered, and the rows the file hid among them stay hidden by hand. */
  rowsPast: number;
  /** The rows the file hid, less the ones the filters hide: the same set when nothing could be explained. */
  hiddenRows: Set<number> | undefined;
  sortOrder?: SortOrder[];
  sortRegion?: Range;
  /** A sort by colour, icon or a custom list: not run by the editor, kept whole over `sortRegion` and written back. */
  sortExtra?: SortExtra;
  /** Sort conditions the editor does not keep (a sort across columns): none of the sort is kept then. */
  sortDropped: number;
}

const clamp = (r: SpreadsheetMergedRange, rows: number, cols: number): Range | undefined =>
  r.startRow >= rows || r.startCol >= cols ? undefined : { startRow: r.startRow, startCol: r.startCol, endRow: Math.min(r.endRow, rows - 1), endCol: Math.min(r.endCol, cols - 1) };

export function filtersIn(sheet: SpreadsheetSheet, rowCount: number, colCount: number, dateSystem?: DateSystem): FiltersIn {
  const out: FiltersIn = { extras: 0, hiddenRows: sheet.hiddenRows, rowsPast: 0, sortDropped: 0 };
  const af = sheet.autoFilter;
  const range = af && clamp(af.range, rowCount, colCount);
  if (af && range) {
    out.range = range;
    if (af.incomplete) out.incomplete = true;
    const filters: Array<[number, ColumnFilter]> = [];
    for (const { column, criteria } of af.columns) {
      if (column > range.endCol) continue;
      const mapped = criteria.kind === 'values' && !formatsKnown(sheet, range, column, dateSystem) ? undefined : criteriaFromSpec(criteria);
      if (mapped) filters.push([column, { column, type: mapped.type, criteria: mapped.criteria }]);
      else {
        const extra: ColumnFilter = { column, type: 'text', criteria: { type: 'extra', spec: criteria } };
        // (the `NoIcons` record is preserved, inert data: not an extra, and nothing the filter explains)
        if (!isInertFilter(extra)) out.extras++;
        filters.push([column, extra]);
      }
    }
    if (filters.length > 0) out.filters = filters;
    const active = filters.filter(([, f]) => !isInertFilter(f));
    if (active.length > 0) out.rowsPast = filterRowsPast(range.endRow - range.startRow, active.filter(([column]) => column >= range.startCol).length);
    if (active.length > 0 && out.extras === 0 && !af.incomplete && sheet.hiddenRows && sheet.hiddenRows.size > 0) out.hiddenRows = withoutExplained(sheet, range, active, dateSystem);
  }
  const sort = sheet.sortState;
  if (sort) {
    const plain = !sort.columnSort && sort.conditions.every((c) => c.sortBy === undefined && c.customList === undefined);
    const region = clamp(sort.range, rowCount, colCount);
    if (sort.columnSort) out.sortDropped = Math.max(sort.conditions.length, 1);
    else if (region) {
      if (plain) {
        const order: SortOrder[] = sort.conditions.slice(0, MAX_SORT_KEYS).map((c) => ({ column: c.column, direction: c.descending ? 'desc' : 'asc' }));
        if (order.length > 0) {
          out.sortOrder = order;
          out.sortRegion = region;
        }
      } else {
        // (a sort by colour, icon or a custom list is not run by the editor: it is kept whole, over its range, and written back)
        const extra = sanitizeSortExtra({ conditions: sort.conditions, ...(sort.caseSensitive ? { caseSensitive: true } : {}) });
        if (extra) {
          out.sortExtra = extra;
          out.sortRegion = region;
        }
      }
    }
  }
  return out;
}

/**
 * Whether every number format code of the cells under a list of values compiles (a code the engine cannot read shows its numbers in General, and
 * the text the file's list names may be what another reading of the code shows: that list is kept as an extra, and the file's hidden rows stay).
 * Past `MAX_EXPLAIN` cells the answer is no.
 */
function formatsKnown(sheet: SpreadsheetSheet, range: Range, column: number, dateSystem?: DateSystem): boolean {
  const seen = new Map<string, boolean>();
  let budget = MAX_EXPLAIN;
  for (let row = range.startRow + 1; row <= range.endRow; row++) {
    if (--budget < 0) return false;
    const code = sheet.cells.get(`${row}:${column}`)?.numberFormat?.code;
    if (code === undefined) continue;
    let known = seen.get(code);
    if (known === undefined) {
      known = formatValue(1, code, { dateSystem }).invalid !== true;
      seen.set(code, known);
    }
    if (!known) return false;
  }
  return true;
}

/** The file's hidden rows less the data rows of the filter's range that its criteria hide (a list of values is matched against what the cell shows, as the editor will after the import). */
function withoutExplained(sheet: SpreadsheetSheet, range: Range, filters: Array<[number, ColumnFilter]>, dateSystem?: DateSystem): Set<number> {
  const kept = new Set<number>();
  // (a row past the limit of the editor's pass is not hidden by its filters, so the file's hiding of it is not explained: it stays hidden by hand; the checks here are bounded by the same limit, rows times columns)
  const lastChecked = range.startRow + filterRowLimit(filters.filter(([column]) => column >= range.startCol).length);
  for (const row of sheet.hiddenRows as Set<number>) {
    let explained = false;
    if (row > range.startRow && row <= Math.min(range.endRow, lastChecked)) {
      for (const [column, filter] of filters) {
        const cell = sheet.cells.get(`${row}:${column}`);
        const shown = filter.criteria.type === 'custom' ? filterDisplayText(cell?.value, cell?.numberFormat ? formatOfCode(cell.numberFormat.code) : undefined, dateSystem) : undefined;
        if (!FilterManager.matchesFilter(cell?.value ?? null, filter.criteria, shown)) {
          explained = true;
          break;
        }
      }
    }
    if (!explained) kept.add(row);
  }
  return kept;
}

/** The model's format for a file's number format code (none for General), as `StyleImport.format` makes it. */
const formatOfCode = (code: string) => {
  const format = fromExcelNumberFormatCode(code);
  return format.type ? format : undefined;
};

/** What the file gets of a sheet's filter and sort: the `autoFilter`, the `sortState` and the rows the filters hide. */
export function filtersOut(sheet: Sheet, display?: FilterDisplay): { autoFilter?: SpreadsheetAutoFilter; sortState?: SpreadsheetSortState; filterHidden: Set<number> } {
  const filters = sheet.getFilters();
  const region = sheet.getAutoFilter();
  const out: { autoFilter?: SpreadsheetAutoFilter; sortState?: SpreadsheetSortState; filterHidden: Set<number> } = { filterHidden: FilterManager.getHiddenRows(sheet, filters, display) };
  let range: Range | undefined = region?.range;
  if (!range && filters.size > 0) {
    // filters of a sheet that has no range of its own: the rows they apply to, headed by the row above them, and the columns up to the last that has a filter
    const { startRow, endRow } = FilterManager.legacyDataRows(sheet);
    if (endRow >= startRow) range = { startRow: startRow - 1, endRow, startCol: 0, endCol: Math.max(...filters.keys()) };
  }
  if (range) {
    const columns: Array<{ column: number; criteria: SpreadsheetFilterCriteria }> = [...filters]
      .filter(([column]) => column >= (range as Range).startCol && column <= (range as Range).endCol)
      .sort((a, b) => a[0] - b[0])
      .map(([column, f]) => ({ column, criteria: specFromCriteria(f.criteria) }));
    // the preserved `NoIcons` records go back as the file had them (they are not filters, so they are not in `getFilters`)
    for (const [column, f] of sheet.getInertFilters()) if (column >= range.startCol && column <= range.endCol) columns.push({ column, criteria: specFromCriteria(f.criteria) });
    columns.sort((a, b) => a.column - b.column);
    out.autoFilter = { range: { ...range }, columns, ...(region?.incomplete ? { incomplete: true as const } : {}) };
  }
  const order = sheet.getSortOrder();
  // the sort of a sheet that never recorded its region is the filter's data rows: a file's `sortState ref` leaves the header row out (`A2:D6` under `A1:D6`)
  const sortRange = sheet.getSortRegion() ?? (range && range.endRow > range.startRow ? { ...range, startRow: range.startRow + 1 } : undefined);
  const extra = sheet.getSortExtra();
  const extraRange = sheet.getSortRegion();
  if (order.length > 0 && sortRange) {
    out.sortState = { range: { ...sortRange }, conditions: order.map((o) => ({ column: o.column, ...(o.direction === 'desc' ? { descending: true as const } : {}) })) };
  } else if (extra && extraRange) {
    out.sortState = { range: { ...extraRange }, ...(extra.caseSensitive ? { caseSensitive: true as const } : {}), conditions: extra.conditions.map((c) => ({ ...c })) };
  }
  return out;
}
