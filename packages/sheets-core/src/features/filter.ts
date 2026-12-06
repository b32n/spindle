// Filter functionality for spreadsheet sheets

import type { CellFormat, CellValue, ColumnFilter, FilterCriteria, Sheet } from '../types';
import type { DateSystem } from '../number-format';
import { formatNumber } from '../utils/format-utils';

/** What a cell shows is its value in the cell's number format, in the workbook's date system: the formats of the workbook's pool and its date system. */
export interface FilterDisplay {
  formats: { get(formatId: string): CellFormat | undefined };
  dateSystem?: DateSystem;
}

/**
 * The text a cell shows (what the grid paints), which is what a file's `<filter val>` and a filter dropdown list hold: `1.50` for 1.5 in `0.00`,
 * `15%`, `$1,234.00`, `31/12/2024`, `TRUE`. Numbers go through the number-format engine (locale independent, as the rest of the engine, and the
 * 1904 date system when the workbook has it); text, booleans and errors are shown as they are; no value is empty text.
 */
export function filterDisplayText(value: CellValue | undefined, format: CellFormat | undefined, dateSystem?: DateSystem): string {
  if (value === null || value === undefined) return '';
  // (a whole number in General is its digits: no need to go through the engine for the commonest cell)
  if (typeof value === 'number') return (format === undefined || format.type === undefined) && Number.isSafeInteger(value) && Math.abs(value) < 1e10 ? String(value) : formatNumber(value, format ?? {}, { dateSystem });
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
  return String(value);
}

/**
 * Most criteria checks of one pass over a filter range, counted as rows times filtered columns (a hostile range of a million rows with thousands of
 * filtered columns must not freeze the editor): a pass over a million rows and one filtered column takes about 1 to 1.5 s, five columns about 4.5 s (the reads of the cells cost most: a memo of the answers per value measured no faster), and a pass is
 * made once per change of the sheet (`cachedHiddenRows`). The count does not depend on the data (a row that the first column hides costs the same as one
 * that passes), so the limit is a number of rows that a file and the editor agree on and can report: `filterRowLimit`. Rows past it are not checked and
 * stay visible (and a row the file hid there stays hidden by hand), and the import report and the editor's filter status say so.
 */
export const MAX_FILTER_EVALUATIONS = 5_000_000;

/** The data rows a filter of that many filtered columns checks: `MAX_FILTER_EVALUATIONS` divided by the columns (a filter with no column checks nothing). */
export function filterRowLimit(columns: number): number {
  return columns < 1 ? 0 : Math.floor(MAX_FILTER_EVALUATIONS / columns);
}

/** The data rows past the limit of a filter range of `rows` data rows and `columns` filtered columns: they are not filtered. */
export function filterRowsPast(rows: number, columns: number): number {
  return columns < 1 ? 0 : Math.max(0, rows - filterRowLimit(columns));
}

/**
 * What the editor tells a person when a filter has more rows than it checks (`filterRowLimit`), or `undefined` when every row is checked. Shown as a
 * status line next to the grid, so the rows that stay visible are not mistaken for rows that passed the filter.
 */
export function filterLimitNotice(sheet: Sheet): string | undefined {
  const past = FilterManager.rowsPastLimit(sheet, sheet.getFilters());
  if (past === 0) return undefined;
  const region = sheet.getAutoFilter?.() as { range: { startRow: number; endRow: number } };
  const rows = region.range.endRow - region.range.startRow;
  return `The filter checks ${(rows - past).toLocaleString('en-US')} of ${rows.toLocaleString('en-US')} rows (at most ${MAX_FILTER_EVALUATIONS.toLocaleString('en-US')} cells: rows times filtered columns). The last ${past.toLocaleString('en-US')} rows are not filtered and stay visible.`;
}

/** Text of plain ASCII only. */
// eslint-disable-next-line no-control-regex
const ASCII_ONLY = /^[\x00-\x7f]*$/;

/**
 * The key two texts are compared by in a filter: invariant upper-casing per code point, the fold the engine uses for sheet names (`foldSheetName`) except for
 * the letters that expand. Not locale-dependent, so every peer and every file folds alike. It is upper-casing and not `toLowerCase()` because the
 * lower-casing is not a case-insensitive key: `ΟΔΟΣ` lower-cases to `οδος` (final sigma) while `οδοσ` stays, and `İ` lower-cases to two code points; upper-casing
 * makes `Σ` `σ` `ς` one letter and keeps `İ` one letter. A code point is upper-cased only when the result is one code point and, for a letter outside ASCII, not an ASCII letter:
 * `ß` upper-cases to `SS` (two code points), `ı` (dotless) to `I` and `ſ` (long s) to `S` (one code point each, but across the ASCII boundary), and a compare that
 * ignores case letter by letter (Excel's ordinal ignore-case, as read here) keeps `ß` apart from `SS` and `ı` apart from `i` and `I`, so they stay as they are
 * (a column holding `Straße` and `STRASSE`, or `ı` and `i`, lists two entries and a choice selects only its own rows). The same holds for every letter whose
 * full upper-casing is longer (`ŉ`, `ǰ`, ligatures such as `ﬁ`, ...). Supplementary-plane letters (`𐐨` to `𐐀`) are one code point
 * and fold; combining marks have no case and stay. What Excel itself folds with for a filter has not been compared with this (D8): it may change which rows show.
 * Every comparison of a filter's text goes through here.
 */
export function foldFilterText(text: string): string {
  // (plain ASCII is the common case and upper-cases letter by letter with no expansion: one native call instead of a loop, 4 times faster over a million cells)
  if (ASCII_ONLY.test(text)) return text.toUpperCase();
  let out = '';
  for (const ch of text) {
    const up = ch.toUpperCase();
    out += [...up].length === 1 && !(ch > '\x7f' && up < '\x80') ? up : ch;
  }
  return out;
}

/**
 * The values of a multi-select filter as folded text (`foldFilterText`), once per Set (a pass over a million rows must not scan the values for each row).
 * The Sets of a filter are never changed after they are made: `frozenValues` makes a copy a filter keeps, whose mutators throw, so the cache
 * cannot go stale (a Set that is not frozen is read again when its size changed, which a delete plus an add would not show: do not mutate).
 */
const FOLDED = new WeakMap<Set<string | number>, { size: number; folded: Set<string> }>();
function foldedValues(values: Set<string | number>): Set<string> {
  let entry = FOLDED.get(values);
  if (entry === undefined || entry.size !== values.size) {
    const folded = new Set<string>();
    for (const v of values) folded.add(foldFilterText(String(v)));
    entry = { size: values.size, folded };
    FOLDED.set(values, entry);
  }
  return entry.folded;
}

/** A copy of the values of a multi-select filter that cannot be changed (its `add`, `delete` and `clear` throw), so a filter's folded cache stays right. */
export function frozenValues(values: Iterable<string | number>): Set<string | number> {
  const copy = new Set<string | number>(values);
  const refuse = (): never => {
    throw new TypeError('the values of a filter are not changed: make a new filter');
  };
  copy.add = refuse;
  copy.delete = refuse;
  copy.clear = refuse;
  return Object.freeze(copy);
}

/**
 * The rows a sheet's filters hide, kept until something that decides them changes: the cells, the order of rows and columns, the filters and the
 * filter range (the sheet's `getContentVersion`, which every edit, insert, delete, sort, undo and remote change moves), the date system and the
 * number formats. A scroll, a selection or a repaint then costs nothing: a pass over a big range (up to `MAX_FILTER_EVALUATIONS` checks) is made
 * once per change, not once per frame. A sheet that has no `getContentVersion` is never cached. The set returned is shared: do not change it.
 */
const HIDDEN = new WeakMap<object, { version: number; dateSystem: DateSystem | undefined; formats: object | undefined; hidden: Set<number> }>();
export function cachedHiddenRows(sheet: Sheet, filters: Map<number, ColumnFilter>, display?: FilterDisplay): ReadonlySet<number> {
  const version = sheet.getContentVersion?.();
  if (version === undefined) return FilterManager.getHiddenRows(sheet, filters, display);
  const hit = HIDDEN.get(sheet);
  if (hit !== undefined && hit.version === version && hit.dateSystem === display?.dateSystem && hit.formats === display?.formats) return hit.hidden;
  const hidden = FilterManager.getHiddenRows(sheet, filters, display);
  HIDDEN.set(sheet, { version, dateSystem: display?.dateSystem, formats: display?.formats, hidden });
  return hidden;
}

/**
 * The rows the sheet's filters hide, for a workbook (`cachedHiddenRows` with the number formats and the date system the workbook has): what the grid draws hidden and the file writes hidden. The
 * objects over the grid, the import and the export all ask here, so they agree on it.
 */
export function filterHiddenRowsOf(sheet: Sheet, workbook: { date1904: boolean; getFormatPool(): FilterDisplay['formats'] }): ReadonlySet<number> {
  return cachedHiddenRows(sheet, sheet.getFilters(), { formats: workbook.getFormatPool(), dateSystem: workbook.date1904 ? 1904 : 1900 });
}

/**
 * Manages filtering operations for a spreadsheet sheet
 */
export class FilterManager {
  /**
   * Apply filters to get visible row indices
   * @param sheet The sheet to filter
   * @param filters Map of column filters
   * @param dataRange Optional range to filter, defaults to data rows (starting from row 1, assuming row 0 is header)
   * @returns Set of visible row indices
   */
  static getFilteredRows(
    sheet: Sheet,
    filters: Map<number, ColumnFilter>,
    dataRange?: { startRow: number; endRow: number }
  ): Set<number> {
    if (filters.size === 0) {
      // No filters, all rows visible (including header row 0)
      const visibleRows = new Set<number>();
      const startRow = dataRange?.startRow ?? 0;
      const endRow = dataRange?.endRow ?? sheet.rowCount - 1;
      for (let row = startRow; row <= endRow; row++) {
        visibleRows.add(row);
      }
      return visibleRows;
    }

    // Determine data range to filter (default to row 1+, assuming row 0 is header)
    const startRow = dataRange?.startRow ?? Math.max(1, this.detectDataStartRow(sheet));
    const endRow = dataRange?.endRow ?? this.detectDataEndRow(sheet);

    const visibleRows = new Set<number>();

    // Always include the header row (row 0) if we're starting from row 0 or earlier
    if (dataRange?.startRow === undefined || dataRange.startRow <= 0) {
      visibleRows.add(0);
    }

    // Check each data row against all filters
    for (let row = startRow; row <= endRow; row++) {
      let isVisible = true;

      for (const [, filter] of filters) {
        const cell = sheet.getCell(row, filter.column);
        const cellValue = cell?.value ?? null;

        if (!this.matchesFilter(cellValue, filter.criteria)) {
          isVisible = false;
          break;
        }
      }

      if (isVisible) {
        visibleRows.add(row);
      }
    }

    return visibleRows;
  }

  /** The data rows the filters of a sheet without a filter range apply to (from row 1, or the first row with data, to the last row with data). */
  static legacyDataRows(sheet: Sheet): { startRow: number; endRow: number } {
    return { startRow: Math.max(1, this.detectDataStartRow(sheet)), endRow: this.detectDataEndRow(sheet) };
  }

  /**
   * The rows the filters hide (S10). With the sheet's filter range (`autoFilter`) those are the data rows of the range (its header row never);
   * without one, the data rows as `getFilteredRows` takes them (from row 1, or the first row with data, to the last). Only the filters of a
   * column inside the range apply. Rows outside the range, and rows a user or a file hid by hand, are not in the set. With `display` a list of
   * values is matched against what the cells show (see `filterDisplayText`).
   */
  static getHiddenRows(sheet: Sheet, filters: Map<number, ColumnFilter>, display?: FilterDisplay): Set<number> {
    const hidden = new Set<number>();
    if (filters.size === 0) return hidden;
    const region = sheet.getAutoFilter?.();
    const startRow = region ? region.range.startRow + 1 : Math.max(1, this.detectDataStartRow(sheet));
    const endRow = region ? region.range.endRow : this.detectDataEndRow(sheet);
    const active: ColumnFilter[] = [];
    for (const [column, filter] of filters) {
      if (region && (column < region.range.startCol || column > region.range.endCol)) continue;
      active.push({ ...filter, column });
    }
    if (active.length === 0) return hidden;
    // (a filter range is as big as a file says: the checks of one pass are bounded, rows times columns, and the rows past `filterRowLimit` stay visible)
    // the cheap criteria first: a row that one of them hides never has its display text made for a list
    active.sort((x, y) => Number(x.criteria.type === 'custom') - Number(y.criteria.type === 'custom'));
    const lastRow = Math.min(endRow, startRow + filterRowLimit(active.length) - 1);
    for (let row = startRow; row <= lastRow; row++) {
      for (const filter of active) {
        const cell = sheet.getCell(row, filter.column);
        const shown = display && filter.criteria.type === 'custom' ? filterDisplayText(cell?.value, cell?.formatId ? display.formats.get(cell.formatId) : undefined, display.dateSystem) : undefined;
        if (!this.matchesFilter(cell?.value ?? null, filter.criteria, shown)) {
          hidden.add(row);
          break;
        }
      }
    }
    return hidden;
  }

  /**
   * How many data rows of the sheet's filter are past the limit of one pass (`filterRowLimit`) and so not filtered: 0 for a sheet with no filter range
   * or no filter inside it. Arithmetic only: no pass over the rows.
   */
  static rowsPastLimit(sheet: Sheet, filters: Map<number, ColumnFilter>): number {
    const region = sheet.getAutoFilter?.();
    if (!region) return 0;
    let columns = 0;
    for (const column of filters.keys()) if (column >= region.range.startCol && column <= region.range.endCol) columns++;
    return filterRowsPast(region.range.endRow - region.range.startRow, columns);
  }

  /**
   * Check if a cell value matches a filter criteria. Texts compare without regard to case, as in Excel; a blank cell matches a list that has
   * the blank entry (`''`), `equals ''`, and the negative criteria; criteria the editor keeps without evaluating (`extra`) match every value.
   * A list of values is the texts cells show (a file's `<filter val>` holds `1.50` for 1.5 in `0.00`): with `shown` (the text the cell shows, see
   * `filterDisplayText`) the list is matched against that, and the raw value is not looked at; without it, against the value as text. The
   * folding is `foldFilterText` of both sides (upper-casing per code point, as for sheet names, except where it expands: `ß` and `SS` are two texts), the same for a list, `equals`, `contains`, `startsWith`
   * and `endsWith` (the file's leading and trailing `*`).
   * @param cellValue The cell value to check
   * @param criteria The filter criteria
   * @param shown The text the cell shows, for a list of values
   * @returns true if the value matches the filter
   */
  static matchesFilter(cellValue: unknown, criteria: FilterCriteria, shown?: string): boolean {
    if (criteria.type === 'extra') return true;
    // Handle null/undefined values
    if (cellValue === null || cellValue === undefined) {
      switch (criteria.type) {
        case 'equals':
          return criteria.value === '';
        case 'notEquals':
          return criteria.value !== '';
        case 'notContains':
          return true;
        case 'custom':
          return criteria.values.has('');
        default:
          return false;
      }
    }

    // Convert cell value to string for text operations
    const strValue = String(cellValue) as string;
    const folded = foldFilterText(strValue);

    switch (criteria.type) {
      case 'equals':
        return typeof criteria.value === 'number' && typeof cellValue === 'number' ? cellValue === criteria.value : folded === foldFilterText(String(criteria.value));

      case 'notEquals':
        return typeof criteria.value === 'number' && typeof cellValue === 'number' ? cellValue !== criteria.value : folded !== foldFilterText(String(criteria.value));

      case 'contains':
        return folded.includes(foldFilterText(criteria.value));

      case 'notContains':
        return !folded.includes(foldFilterText(criteria.value));

      case 'startsWith':
        return folded.startsWith(foldFilterText(criteria.value));

      case 'endsWith':
        return folded.endsWith(foldFilterText(criteria.value));

      case 'greaterThan': {
        const numValue = typeof cellValue === 'number' ? cellValue : NaN;
        return numValue > criteria.value;
      }

      case 'lessThan': {
        const numValue = typeof cellValue === 'number' ? cellValue : NaN;
        return numValue < criteria.value;
      }

      case 'greaterThanOrEqual': {
        const numValue = typeof cellValue === 'number' ? cellValue : NaN;
        return numValue >= criteria.value;
      }

      case 'lessThanOrEqual': {
        const numValue = typeof cellValue === 'number' ? cellValue : NaN;
        return numValue <= criteria.value;
      }

      case 'between': {
        const numValue = typeof cellValue === 'number' ? cellValue : NaN;
        return numValue >= criteria.min && numValue <= criteria.max;
      }

      case 'custom':
        return shown === undefined ? criteria.values.has(cellValue as string | number) || foldedValues(criteria.values).has(folded) : foldedValues(criteria.values).has(foldFilterText(shown));

      default:
        return true; // Unknown criteria type, show the row
    }
  }

  /**
   * Get unique values in a column for filter dropdowns
   * @param sheet The sheet to analyze
   * @param column Column index
   * @param dataRange Optional range to analyze, defaults to data rows (starting from row 1, assuming row 0 is header)
   * @param display With it the values are the texts the cells show (what a list filter matches, and what a file's filter holds)
   * @returns Set of unique values in the column
   */
  static getUniqueColumnValues(
    sheet: Sheet,
    column: number,
    dataRange?: { startRow: number; endRow: number },
    display?: FilterDisplay
  ): Set<string | number> {
    const uniqueValues = new Set<string | number>();

    // Default to data rows only (skip header row 0), unless explicitly specified
    const startRow = dataRange?.startRow ?? Math.max(1, this.detectDataStartRow(sheet));
    const endRow = dataRange?.endRow ?? this.detectDataEndRow(sheet);

    for (let row = startRow; row <= endRow; row++) {
      const cell = sheet.getCell(row, column);
      if (cell?.value !== null && cell?.value !== undefined) {
        uniqueValues.add(display ? filterDisplayText(cell.value, cell.formatId ? display.formats.get(cell.formatId) : undefined, display.dateSystem) : (cell.value as string | number));
      }
    }

    return uniqueValues;
  }

  /**
   * Detect the first row that contains data (skip empty rows at the top)
   */
  private static detectDataStartRow(sheet: Sheet): number {
    for (let row = 0; row < sheet.rowCount; row++) {
      for (let col = 0; col < sheet.colCount; col++) {
        const cell = sheet.getCell(row, col);
        if (cell && (cell.value !== null || cell.formula)) {
          return row;
        }
      }
    }
    return 0;
  }

  /**
   * Detect the last row that contains data (skip empty rows at the bottom)
   */
  private static detectDataEndRow(sheet: Sheet): number {
    for (let row = sheet.rowCount - 1; row >= 0; row--) {
      for (let col = 0; col < sheet.colCount; col++) {
        const cell = sheet.getCell(row, col);
        if (cell && (cell.value !== null || cell.formula)) {
          return row;
        }
      }
    }
    return Math.max(0, sheet.rowCount - 1);
  }

  /**
   * Check if a column has an active filter
   * @param column Column index
   * @param filters Current filters map
   * @returns true if column has a filter
   */
  static hasFilter(column: number, filters: Map<number, ColumnFilter>): boolean {
    return filters.has(column);
  }

  /**
   * Get filter type based on column data
   * @param sheet The sheet to analyze
   * @param column Column index
   * @returns 'text', 'number', or 'date' based on data analysis
   */
  static detectColumnType(sheet: Sheet, column: number): 'text' | 'number' | 'date' {
    const uniqueValues = this.getUniqueColumnValues(sheet, column);
    let hasNumbers = false;
    let hasDates = false;

    for (const value of uniqueValues) {
      if (typeof value === 'number') {
        hasNumbers = true;
      } else if (typeof value === 'string') {
        // Check if string looks like a date
        const date = new Date(value);
        if (!isNaN(date.getTime()) && value.match(/\d{1,2}[-/]\d{1,2}[-/]\d{4}|\d{4}[-/]\d{1,2}[-/]\d{1,2}/)) {
          hasDates = true;
        }
      }
    }

    if (hasDates) return 'date';
    if (hasNumbers) return 'number';
    return 'text';
  }
}
