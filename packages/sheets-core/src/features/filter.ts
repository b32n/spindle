// Filter functionality for spreadsheet sheets

import type { ColumnFilter, FilterCriteria, Sheet } from '../types';

/** Most criteria checks of one pass over a filter range (a hostile range of a million rows with thousands of filtered columns must not freeze the editor). */
export const MAX_FILTER_EVALUATIONS = 20_000_000;

/** The values of a multi-select filter as lower-case text, once per Set (a pass over a million rows must not scan the values for each row). A Set whose size changed is made again. */
const LOWERED = new WeakMap<Set<string | number>, { size: number; lowered: Set<string> }>();
function loweredValues(values: Set<string | number>): Set<string> {
  let entry = LOWERED.get(values);
  if (entry === undefined || entry.size !== values.size) {
    const lowered = new Set<string>();
    for (const v of values) lowered.add(String(v).toLowerCase());
    entry = { size: values.size, lowered };
    LOWERED.set(values, entry);
  }
  return entry.lowered;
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
   * column inside the range apply. Rows outside the range, and rows a user or a file hid by hand, are not in the set.
   */
  static getHiddenRows(sheet: Sheet, filters: Map<number, ColumnFilter>): Set<number> {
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
    // (a filter range is as big as a file says: the evaluations of one pass are bounded, and the rows past the budget stay visible)
    let budget = MAX_FILTER_EVALUATIONS;
    for (let row = startRow; row <= endRow && budget > 0; row++) {
      for (const filter of active) {
        budget--;
        if (!this.matchesFilter(sheet.getCell(row, filter.column)?.value ?? null, filter.criteria)) {
          hidden.add(row);
          break;
        }
      }
    }
    return hidden;
  }

  /**
   * Check if a cell value matches a filter criteria. Texts compare without regard to case, as in Excel; a blank cell matches a list that has
   * the blank entry (`''`), `equals ''`, and the negative criteria; criteria the editor keeps without evaluating (`extra`) match every value.
   * @param cellValue The cell value to check
   * @param criteria The filter criteria
   * @returns true if the value matches the filter
   */
  static matchesFilter(cellValue: unknown, criteria: FilterCriteria): boolean {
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
    const lower = strValue.toLowerCase();

    switch (criteria.type) {
      case 'equals':
        return typeof criteria.value === 'number' && typeof cellValue === 'number' ? cellValue === criteria.value : lower === String(criteria.value).toLowerCase();

      case 'notEquals':
        return typeof criteria.value === 'number' && typeof cellValue === 'number' ? cellValue !== criteria.value : lower !== String(criteria.value).toLowerCase();

      case 'contains':
        return lower.includes(criteria.value.toLowerCase());

      case 'notContains':
        return !lower.includes(criteria.value.toLowerCase());

      case 'startsWith':
        return lower.startsWith(criteria.value.toLowerCase());

      case 'endsWith':
        return lower.endsWith(criteria.value.toLowerCase());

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
        return criteria.values.has(cellValue as string | number) || loweredValues(criteria.values).has(lower);

      default:
        return true; // Unknown criteria type, show the row
    }
  }

  /**
   * Get unique values in a column for filter dropdowns
   * @param sheet The sheet to analyze
   * @param column Column index
   * @param dataRange Optional range to analyze, defaults to data rows (starting from row 1, assuming row 0 is header)
   * @returns Set of unique values in the column
   */
  static getUniqueColumnValues(
    sheet: Sheet,
    column: number,
    dataRange?: { startRow: number; endRow: number }
  ): Set<string | number> {
    const uniqueValues = new Set<string | number>();

    // Default to data rows only (skip header row 0), unless explicitly specified
    const startRow = dataRange?.startRow ?? Math.max(1, this.detectDataStartRow(sheet));
    const endRow = dataRange?.endRow ?? this.detectDataEndRow(sheet);

    for (let row = startRow; row <= endRow; row++) {
      const cell = sheet.getCell(row, column);
      if (cell?.value !== null && cell?.value !== undefined) {
        uniqueValues.add(cell.value as string | number);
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
