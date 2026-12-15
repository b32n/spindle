// Sheet model with sparse cell storage keyed by stable row/column IDs.
//
// Storage invariants:
//   - `cells` is keyed by `${rowId}:${colId}` (stable IDs from utils/id).
//   - `rowOrder`/`colOrder` are sparse: only touched indices have an entry.
//   - Untouched indices are "virtual"; getCell returns undefined for them.
//   - insertRows/deleteRows/insertCols/deleteCols only mutate the order maps.
//     Cells stay attached to their stable IDs across inserts and sorts; the
//     numeric index a cell appears at changes, but its identity does not.

import { BlockedMap } from '@b32nio/spindle-shared';
import { isInertFilter } from './filters';
import { sanitizeLineFormat } from './line-format';
import type { Sheet, SheetConfig, Cell, Range, SortOrder, SortExtra, MergedRegion, LineFormat, SheetVisibility } from './types';
import { sanitizeSize, sanitizeTabColor, sanitizeVisibility, sanitizeZoom } from './sheet-properties';
import { CommentStore } from './comments';
import type { SheetOpaqueData } from './opaque';
import { stampOf } from './stamp';
import { resolveCfRules, type CfRule, type ResolvedCfRule } from './conditional-format';
import { resolveDvRules, type DvRule, type DvSettings, type ResolvedDvRule } from './data-validation';
import { resolveObjects, type ObjectLines, type ResolvedObject, type SheetObject } from './objects';
import { getStableCellKey, parseStableCellKey } from './utils/cell-key';
import { generateId } from './utils/id';
import { getRangeCells } from './utils/range';
import type { StructuralEdit } from './formula-parser/ref-shift';
import { coveredBeyondAnchor, laterOverlaps, normalized, overlapsAny } from './merge-regions';

/** Whether two normalized numeric ranges (inclusive bounds) overlap. */
function rangesIntersect(a: Range, b: Range): boolean {
  return (
    a.startRow <= b.endRow &&
    a.endRow >= b.startRow &&
    a.startCol <= b.endCol &&
    a.endCol >= b.startCol
  );
}

/**
 * The cell store, remembering whether a formula or a cached-only formula may be in it: set on every write that carries one and
 * cleared only by a caller that has scanned every cell, so the flags are never stale-low and a structural edit can skip the scan of
 * a sheet with none. "Clear flag means no formula or cached-only cell" holds for the cells reachable through `entries()` and the
 * order maps: an orphan cell whose ids left the order maps can sit in the store with a clear flag (also before this flag existed);
 * nothing scans such a cell.
 */
/** How many of the last changed cells a `CellMap` can tell (`changedSince`). */
export const CELL_LOG_SIZE = 512;

export class CellMap extends BlockedMap<Cell> {
  maybeFormulas = false;
  maybeCachedOnly = false;
  /** Told when the store first takes a formula (the workbook keeps the list of sheets that hold any, so it need not look at the others). */
  onFirstFormula: (() => void) | undefined;
  /** Counts every change of the store (a cell set, deleted, or all cleared), so what is computed from the cells can tell when it is out of date. */
  version = 0;
  /**
   * The keys of the last cells that changed, one for each step of `version` (a key more than once when it changed more than once): what is computed from the cells of a region asks which cells changed since the version it
   * was made at (`changedSince`), so an edit elsewhere does not make it again. At most `CELL_LOG_SIZE` keys are held (the oldest go first), and a clear empties the log (all the cells changed).
   */
  private log: string[] = [];

  /** The keys of the cells that changed since `version` was the store's, oldest first; `undefined` when the log no longer reaches back to it (or the store was cleared since). */
  changedSince(version: number): string[] | undefined {
    const n = this.version - version;
    if (n < 0 || n > this.log.length) return undefined;
    return n === 0 ? [] : this.log.slice(this.log.length - n);
  }

  private note(key: string): void {
    this.log.push(key);
    // (cut in blocks: the log is a slice of its end, so it is never longer than twice its size, and a push is O(1) on average)
    if (this.log.length >= 2 * CELL_LOG_SIZE) this.log.splice(0, CELL_LOG_SIZE);
  }

  override delete(key: string): boolean {
    this.version++;
    this.note(key);
    return super.delete(key);
  }

  override clear(): void {
    this.version++;
    this.log.length = 0;
    super.clear();
  }

  override set(key: string, cell: Cell): this {
    this.version++;
    this.note(key);
    if (cell.formula !== undefined || cell.formulaAst !== undefined) {
      if (!this.maybeFormulas) this.onFirstFormula?.();
      this.maybeFormulas = true;
    }
    if (cell.cachedOnly) this.maybeCachedOnly = true;
    return super.set(key, cell);
  }
}

/** No rows: what a sheet without filters gives. */
const NO_ROWS: ReadonlySet<number> = new Set();

export class SheetImpl implements Sheet {
  id: string;
  /** The name formulas and tabs use (the effective name): `rawName`, made unique among the sheets by the workbook. */
  name: string;
  /** The name as the user typed it (and as it is stored in a shared document); `name` is derived from it. */
  rawName: string;
  cells: CellMap = new CellMap(); // key: "rowId:colId"
  config: SheetConfig;
  rowCount: number;
  colCount: number;
  /** Comment threads anchored to cells in this sheet. */
  comments: CommentStore = new CommentStore();

  // Sparse index → stable ID maps. Only filled for indices that have been
  // explicitly touched (cell set, row/col operation, etc.).
  protected rowOrder: Map<number, string> = new Map();
  protected colOrder: Map<number, string> = new Map();
  // Reverse maps for O(1) stable→index lookup. Kept in sync with the
  // forward maps.
  protected rowIdToIndex: Map<string, number> = new Map();
  protected colIdToIndex: Map<string, number> = new Map();

  // Fired after any structural mutation (insert/delete row/col, height/
  // width, hide/show, freeze, filter, sort). The collab binding wires
  // this on attachCollab to mirror the sheet's metadata + order maps
  // into the Y.Doc. No-op when collab is detached.
  protected structureChangeListener: ((affectsFormulas: boolean, edit?: StructuralEdit) => void) | undefined;

  // Called with the edit before a delete drops its row/column ids, while they still resolve (the workbook moves the range corners that
  // sit in the deleted rows/columns onto the nearest survivors).
  protected beforeDeleteListener: ((edit: StructuralEdit) => void) | undefined;

  /** @internal Used by the workbook (range corners of formulas, before a delete). */
  __setBeforeDeleteListener(listener: ((edit: StructuralEdit) => void) | undefined): void {
    this.beforeDeleteListener = listener;
  }

  // Called after a sort with the ids that moved: for each id that sat at a place of the sorted rows, the id that sits there now (the workbook keeps the places of
  // the ranges of kept content: a range is where it was, not the rows that were there).
  protected rowsPermutedListener: ((rows: ReadonlyMap<string, string>) => void) | undefined;

  /** @internal Used by the workbook (the ranges of kept content stay at their places when rows are sorted). */
  __setRowsPermutedListener(listener: ((rows: ReadonlyMap<string, string>) => void) | undefined): void {
    this.rowsPermutedListener = listener;
  }

  /** @internal Used by the sort: the ids of the rows at these places were exchanged (`before` and `after` give the id at each place of the rows that were sorted). */
  notifyRowsPermuted(before: ReadonlyMap<number, string>, after: ReadonlyMap<number, string>): void {
    if (this.rowsPermutedListener === undefined) return;
    const moved = new Map<string, string>();
    for (const [place, id] of before) {
      const now = after.get(place);
      if (now !== undefined && now !== id) moved.set(id, now);
    }
    if (moved.size > 0) this.rowsPermutedListener(moved);
  }

  /** @internal Used by the workbook (recalc + collab mirror). */
  __setStructureChangeListener(listener: ((affectsFormulas: boolean, edit?: StructuralEdit) => void) | undefined): void {
    this.structureChangeListener = listener;
  }

  /**
   * Notify a structural change. `affectsFormulas` is true only for edits that
   * shift cell references (insert/delete row/col) — cosmetic changes like column
   * width, row height, hide, and freeze pass false so they don't trigger a
   * full-workbook recalc (which would fire on every mousemove of a resize drag).
   * An insert/delete also passes the `edit`, for the text of formulas that hold no stable references.
   */
  /** Counts the structural changes (rows and columns inserted, deleted or permuted, the filter, the sort and the sheet's other settings). */
  private structureVersion = 0;
  /** Moves with every change of the order of the rows or columns (an insert, a delete, the order maps replaced), and not with the settings of the sheet (a width, a height, a freeze): what a rule's ranges are read from. */
  private orderVersion = 0;

  /**
   * A number that is different after any change to the cells, the order of rows and columns, or the settings of the sheet (the filter among them):
   * what is computed from them (the rows a filter hides) is still right while it is the same.
   */
  getContentVersion(): number {
    return this.cells.version + this.structureVersion;
  }

  /** The clock of `getCellChangesSince`: it moves with every change of a stored cell. */
  getCellsVersion(): number {
    return this.cells.version;
  }

  /** The cells whose stored content changed since `getCellsVersion()` was `version` (see `Sheet.getCellChangesSince`). */
  getCellChangesSince(version: number): Array<[number, number]> | undefined {
    const keys = this.cells.changedSince(version);
    if (keys === undefined) return undefined;
    const out: Array<[number, number]> = [];
    for (const key of keys) {
      const at = this.stableKeyToIndices(key);
      if (at !== undefined) out.push([at.row, at.col]);
    }
    return out;
  }

  /** A number that is different after any change to the order of rows and columns or the settings of the sheet, and not after an edit of a cell (what the kept ranges are resolved from). */
  getStructureVersion(): number {
    return this.structureVersion;
  }

  protected notifyStructureChange(affectsFormulas = false, edit?: StructuralEdit): void {
    this.structureVersion++;
    this.structureChangeListener?.(affectsFormulas, edit);
  }

  constructor(id: string, name: string, config: Partial<SheetConfig> = {}) {
    this.id = id;
    this.name = name;
    this.rawName = name;
    this.config = {
      defaultRowHeight: 20,
      defaultColWidth: 100,
      showGridLines: true,
      ...config,
    };
    this.rowCount = 1000;
    this.colCount = 100;
  }

  // ============================================
  // Stable ID helpers
  // ============================================

  /** @internal The editor's open built the cells of this sheet as they came, in a sheet of its own: its cells and the ids of its rows and columns are this sheet's now (the other's are not used again). */
  adoptCells(from: SheetImpl): void {
    this.cells = from.cells;
    this.rowOrder = from.rowOrder;
    this.colOrder = from.colOrder;
    this.rowIdToIndex = from.rowIdToIndex;
    this.colIdToIndex = from.colIdToIndex;
  }

  getRowId(row: number): string | undefined {
    return this.rowOrder.get(row);
  }

  getColId(col: number): string | undefined {
    return this.colOrder.get(col);
  }

  ensureRowId(row: number): string {
    let id = this.rowOrder.get(row);
    if (!id) {
      id = generateId();
      this.rowOrder.set(row, id);
      this.rowIdToIndex.set(id, row);
    }
    return id;
  }

  ensureColId(col: number): string {
    let id = this.colOrder.get(col);
    if (!id) {
      id = generateId();
      this.colOrder.set(col, id);
      this.colIdToIndex.set(id, col);
    }
    return id;
  }

  getRowIndex(rowId: string): number | undefined {
    return this.rowIdToIndex.get(rowId);
  }

  getColIndex(colId: string): number | undefined {
    return this.colIdToIndex.get(colId);
  }

  /** Translate a stable cell key into (row, col) indices, if both halves are known. */
  stableKeyToIndices(key: string): { row: number; col: number } | undefined {
    const { rowId, colId } = parseStableCellKey(key);
    const row = this.rowIdToIndex.get(rowId);
    const col = this.colIdToIndex.get(colId);
    if (row === undefined || col === undefined) return undefined;
    return { row, col };
  }

  // ============================================
  // Cell access (public API stays index-based)
  // ============================================

  getCell(row: number, col: number): Cell | undefined {
    const rowId = this.rowOrder.get(row);
    const colId = this.colOrder.get(col);
    if (!rowId || !colId) return undefined;
    return this.cells.get(getStableCellKey(rowId, colId));
  }

  setCell(row: number, col: number, cell: Partial<Cell>): void {
    const rowId = this.ensureRowId(row);
    const colId = this.ensureColId(col);
    const key = getStableCellKey(rowId, colId);
    const existing = this.cells.get(key);

    if (existing) {
      this.cells.set(key, { ...existing, ...cell });
    } else {
      // a cell typed into a formatted row or column starts with that format (the row's wins), unless the caller says its own
      // only its two fields are taken, whatever else the stored format may hold
      const line = 'styleId' in cell || 'formatId' in cell ? undefined : this.config.rowStyles?.get(rowId) ?? this.config.colStyles?.get(colId);
      const inherited = sanitizeLineFormat(line);
      this.cells.set(key, { value: cell.value ?? null, ...inherited, ...cell });
    }
  }

  deleteCell(row: number, col: number): void {
    const rowId = this.rowOrder.get(row);
    const colId = this.colOrder.get(col);
    if (!rowId || !colId) return;
    this.cells.delete(getStableCellKey(rowId, colId));
  }

  getCellValue(row: number, col: number): unknown {
    const cell = this.getCell(row, col);
    return cell?.value ?? null;
  }

  setCellValue(row: number, col: number, value: unknown): void {
    this.setCell(row, col, { value: value as string | number | boolean | null });
  }

  getRange(range: Range): Map<string, Cell> {
    const result = new Map<string, Cell>();
    const cells = getRangeCells(range);

    for (const { row, col } of cells) {
      const cell = this.getCell(row, col);
      if (cell) {
        const rowId = this.rowOrder.get(row);
        const colId = this.colOrder.get(col);
        if (rowId && colId) {
          result.set(getStableCellKey(rowId, colId), cell);
        }
      }
    }

    return result;
  }

  setRange(range: Range, cells: Map<string, Cell> | Cell[][]): void {
    if (cells instanceof Map) {
      // Keys here are stable; translate back to indices via this sheet's reverse maps.
      for (const [key, cell] of cells) {
        const indices = this.stableKeyToIndices(key);
        if (indices) {
          this.setCell(indices.row, indices.col, cell);
        }
      }
    } else {
      const rangeCells = getRangeCells(range);
      const flat = cells.flat();
      for (let i = 0; i < rangeCells.length && i < flat.length; i++) {
        const { row, col } = rangeCells[i];
        const cell = flat[i];
        if (cell) {
          this.setCell(row, col, cell);
        }
      }
    }
  }

  clearRange(range: Range): void {
    const cells = getRangeCells(range);
    for (const { row, col } of cells) {
      this.deleteCell(row, col);
    }
  }

  /**
   * Iterate non-empty cells as (row, col, cell) triples, using current
   * row/column indices. Cells whose stable IDs are no longer in the order
   * maps (e.g. after deleteRows) are skipped.
   */
  *entries(): IterableIterator<[number, number, Cell]> {
    for (const [key, cell] of this.cells) {
      const indices = this.stableKeyToIndices(key);
      if (!indices) continue;
      yield [indices.row, indices.col, cell];
    }
  }

  getRowHeight(row: number): number {
    const rowId = this.rowOrder.get(row);
    const height = rowId ? this.config.rowHeights?.get(rowId) : undefined;
    return height ?? this.config.defaultRowHeight ?? 20;
  }

  /** Sets a row height; the bounds are those the reader applies (finite, above 0, at most `MAX_LINE_SIZE`), so a peer and a reload see what this model keeps. A value outside them changes nothing. */
  setRowHeight(row: number, height: number): void {
    const size = sanitizeSize(height);
    if (size === undefined) return;
    if (!this.config.rowHeights) {
      this.config.rowHeights = new Map();
    }
    this.config.rowHeights.set(this.ensureRowId(row), size);
    this.notifyStructureChange();
  }

  getColWidth(col: number): number {
    const colId = this.colOrder.get(col);
    const width = colId ? this.config.colWidths?.get(colId) : undefined;
    return width ?? this.config.defaultColWidth ?? 100;
  }

  /** Sets a column width, within the same bounds as {@link setRowHeight}. */
  setColWidth(col: number, width: number): void {
    const size = sanitizeSize(width);
    if (size === undefined) return;
    if (!this.config.colWidths) {
      this.config.colWidths = new Map();
    }
    this.config.colWidths.set(this.ensureColId(col), size);
    this.notifyStructureChange();
  }

  /** The default format of a column, or `undefined` (a new cell in it starts unformatted). */
  getColFormat(col: number): LineFormat | undefined {
    const colId = this.colOrder.get(col);
    return colId ? this.config.colStyles?.get(colId) : undefined;
  }

  setColFormat(col: number, format: LineFormat | undefined): void {
    const clean = sanitizeLineFormat(format);
    if (!clean) {
      const colId = this.colOrder.get(col);
      if (colId) this.config.colStyles?.delete(colId);
    } else {
      if (!this.config.colStyles) this.config.colStyles = new Map();
      this.config.colStyles.set(this.ensureColId(col), clean);
    }
    this.notifyStructureChange();
  }

  /** The default format of a row, or `undefined`. */
  getRowFormat(row: number): LineFormat | undefined {
    const rowId = this.rowOrder.get(row);
    return rowId ? this.config.rowStyles?.get(rowId) : undefined;
  }

  setRowFormat(row: number, format: LineFormat | undefined): void {
    const clean = sanitizeLineFormat(format);
    if (!clean) {
      const rowId = this.rowOrder.get(row);
      if (rowId) this.config.rowStyles?.delete(rowId);
    } else {
      if (!this.config.rowStyles) this.config.rowStyles = new Map();
      this.config.rowStyles.set(this.ensureRowId(row), clean);
    }
    this.notifyStructureChange();
  }

  // ============================================
  // Insert / delete (mutate order maps only)
  // ============================================

  insertRows(startRow: number, count: number): void {
    this.orderVersion++;
    this.shiftOrder(this.rowOrder, this.rowIdToIndex, startRow, count);
    this.rowCount += count;
    this.noteStructuralEdit();
    this.notifyStructureChange(true, { axis: 'row', kind: 'insert', start: startRow, count });
  }

  deleteRows(startRow: number, count: number): void {
    this.beforeDeleteListener?.({ axis: 'row', kind: 'delete', start: startRow, count });
    this.orderVersion++;
    this.removeOrderRange(this.rowOrder, this.rowIdToIndex, startRow, count, /*isRow*/ true);
    this.shiftOrder(this.rowOrder, this.rowIdToIndex, startRow + count, -count, startRow);
    this.rowCount = Math.max(0, this.rowCount - count);
    this.noteStructuralEdit();
    this.notifyStructureChange(true, { axis: 'row', kind: 'delete', start: startRow, count });
  }

  insertCols(startCol: number, count: number): void {
    this.orderVersion++;
    this.shiftOrder(this.colOrder, this.colIdToIndex, startCol, count);
    this.colCount += count;
    this.noteStructuralEdit();
    this.notifyStructureChange(true, { axis: 'col', kind: 'insert', start: startCol, count });
  }

  deleteCols(startCol: number, count: number): void {
    this.beforeDeleteListener?.({ axis: 'col', kind: 'delete', start: startCol, count });
    this.orderVersion++;
    this.removeOrderRange(this.colOrder, this.colIdToIndex, startCol, count, /*isRow*/ false);
    this.shiftOrder(this.colOrder, this.colIdToIndex, startCol + count, -count, startCol);
    this.colCount = Math.max(0, this.colCount - count);
    this.noteStructuralEdit();
    this.notifyStructureChange(true, { axis: 'col', kind: 'delete', start: startCol, count });
  }

  /** Shift every order entry with index >= threshold by `delta`. */
  private shiftOrder(
    order: Map<number, string>,
    reverse: Map<string, number>,
    threshold: number,
    delta: number,
    /** When shifting down (delta<0), only entries strictly >= floor move. */
    floor: number = threshold,
  ): void {
    if (delta === 0) return;
    const toMove: Array<[number, string]> = [];
    for (const [idx, id] of order) {
      if (idx >= threshold) toMove.push([idx, id]);
    }
    // Sort to avoid clobbering: shifting up → descending; shifting down → ascending.
    toMove.sort(([a], [b]) => (delta > 0 ? b - a : a - b));
    for (const [idx, id] of toMove) {
      order.delete(idx);
      reverse.delete(id);
    }
    for (const [idx, id] of toMove) {
      const newIdx = idx + delta;
      if (newIdx < floor) continue; // shouldn't happen, but guard
      order.set(newIdx, id);
      reverse.set(id, newIdx);
    }
  }

  /**
   * Drop order entries in [start, start+count) and any cells attached to
   * those IDs. Also drop matching config entries (height/width/hidden).
   */
  private removeOrderRange(
    order: Map<number, string>,
    reverse: Map<string, number>,
    start: number,
    count: number,
    isRow: boolean,
  ): void {
    const removedIds = new Set<string>();
    for (const [idx, id] of order) {
      if (idx >= start && idx < start + count) {
        removedIds.add(id);
      }
    }
    if (removedIds.size > 0) {
      // Delete cells whose row half (or col half) is in removedIds.
      for (const key of [...this.cells.keys()]) {
        const { rowId, colId } = parseStableCellKey(key);
        if (isRow ? removedIds.has(rowId) : removedIds.has(colId)) {
          this.cells.delete(key);
        }
      }

      for (const id of removedIds) {
        const idx = reverse.get(id);
        if (idx !== undefined) order.delete(idx);
        reverse.delete(id);
      }
    }

    this.dropConfigForIds(removedIds, isRow);
  }

  /** Drop stable-ID-keyed config entries for the given row or column IDs. */
  private dropConfigForIds(ids: Set<string>, isRow: boolean): void {
    if (ids.size === 0) return;
    if (isRow) {
      if (this.config.rowHeights) for (const id of ids) this.config.rowHeights.delete(id);
      if (this.config.rowStyles) for (const id of ids) this.config.rowStyles.delete(id);
      if (this.config.hiddenRows) for (const id of ids) this.config.hiddenRows.delete(id);
    } else {
      if (this.config.colWidths) for (const id of ids) this.config.colWidths.delete(id);
      if (this.config.colStyles) for (const id of ids) this.config.colStyles.delete(id);
      if (this.config.hiddenCols) for (const id of ids) this.config.hiddenCols.delete(id);
      if (this.config.filters) for (const id of ids) this.config.filters.delete(id);
    }
    // The range of the filter and of the sort go with a corner that is deleted (a filter over fewer rows than it had is not kept: its
    // anchors are ids, and the row that held one is gone).
    for (const key of ['autoFilter', 'sortRegion'] as const) {
      const region = this.config[key];
      if (region && (isRow ? ids.has(region.startRowId) || ids.has(region.endRowId) : ids.has(region.startColId) || ids.has(region.endColId))) this.config[key] = undefined;
    }
    if (this.config.sortRegion === undefined) this.config.sortExtra = undefined;
    // Drop merged regions whose removed corner row/col no longer exists.
    if (this.config.mergedRegions) {
      this.config.mergedRegions = this.config.mergedRegions.filter((region) =>
        isRow
          ? !ids.has(region.startRowId) && !ids.has(region.endRowId)
          : !ids.has(region.startColId) && !ids.has(region.endColId)
      );
    }
  }

  isRowHidden(row: number): boolean {
    const rowId = this.rowOrder.get(row);
    return rowId ? (this.config.hiddenRows?.has(rowId) ?? false) : false;
  }

  hideRow(row: number): void {
    if (!this.config.hiddenRows) {
      this.config.hiddenRows = new Set();
    }
    this.config.hiddenRows.add(this.ensureRowId(row));
    this.notifyStructureChange();
  }

  showRow(row: number): void {
    const rowId = this.rowOrder.get(row);
    if (rowId) {
      this.config.hiddenRows?.delete(rowId);
      this.notifyStructureChange();
    }
  }

  isColHidden(col: number): boolean {
    const colId = this.colOrder.get(col);
    return colId ? (this.config.hiddenCols?.has(colId) ?? false) : false;
  }

  hideCol(col: number): void {
    if (!this.config.hiddenCols) {
      this.config.hiddenCols = new Set();
    }
    this.config.hiddenCols.add(this.ensureColId(col));
    this.notifyStructureChange();
  }

  showCol(col: number): void {
    const colId = this.colOrder.get(col);
    if (colId) {
      this.config.hiddenCols?.delete(colId);
      this.notifyStructureChange();
    }
  }

  // Find hidden columns adjacent to a given column (before and after)
  getHiddenColsAdjacent(col: number): { before: number[]; after: number[] } {
    if (!this.config.hiddenCols || this.config.hiddenCols.size === 0) {
      return { before: [], after: [] };
    }

    const before: number[] = [];
    const after: number[] = [];

    for (let c = col - 1; c >= 0; c--) {
      if (this.isColHidden(c)) before.push(c);
      else break;
    }

    for (let c = col + 1; c < this.colCount; c++) {
      if (this.isColHidden(c)) after.push(c);
      else break;
    }

    return { before, after };
  }

  getHiddenRowsAdjacent(row: number): { above: number[]; below: number[] } {
    if (!this.config.hiddenRows || this.config.hiddenRows.size === 0) {
      return { above: [], below: [] };
    }

    const above: number[] = [];
    const below: number[] = [];

    for (let r = row - 1; r >= 0; r--) {
      if (this.isRowHidden(r)) above.push(r);
      else break;
    }

    for (let r = row + 1; r < this.rowCount; r++) {
      if (this.isRowHidden(r)) below.push(r);
      else break;
    }

    return { above, below };
  }

  showColsInRange(startCol: number, endCol: number): void {
    if (!this.config.hiddenCols) return;
    const minCol = Math.min(startCol, endCol);
    const maxCol = Math.max(startCol, endCol);
    for (let c = minCol; c <= maxCol; c++) {
      const colId = this.colOrder.get(c);
      if (colId) this.config.hiddenCols.delete(colId);
    }
    this.notifyStructureChange();
  }

  showRowsInRange(startRow: number, endRow: number): void {
    if (!this.config.hiddenRows) return;
    const minRow = Math.min(startRow, endRow);
    const maxRow = Math.max(startRow, endRow);
    for (let r = minRow; r <= maxRow; r++) {
      const rowId = this.rowOrder.get(r);
      if (rowId) this.config.hiddenRows.delete(rowId);
    }
    this.notifyStructureChange();
  }

  // ============================================
  // Freeze Panes Methods
  // ============================================

  getFrozenRows(): number {
    return this.config.frozenRows ?? 0;
  }

  setFrozenRows(count: number): void {
    if (count < 0) {
      throw new Error('Frozen row count cannot be negative');
    }
    if (count >= this.rowCount) {
      throw new Error('Cannot freeze all rows');
    }
    this.config.frozenRows = count > 0 ? count : undefined;
    this.notifyStructureChange();
  }

  getFrozenCols(): number {
    return this.config.frozenCols ?? 0;
  }

  setFrozenCols(count: number): void {
    if (count < 0) {
      throw new Error('Frozen column count cannot be negative');
    }
    if (count >= this.colCount) {
      throw new Error('Cannot freeze all columns');
    }
    this.config.frozenCols = count > 0 ? count : undefined;
    this.notifyStructureChange();
  }

  setFreeze(rows: number, cols: number): void {
    this.setFrozenRows(rows);
    this.setFrozenCols(cols);
  }

  clearFreeze(): void {
    this.config.frozenRows = undefined;
    this.config.frozenCols = undefined;
    this.notifyStructureChange();
  }

  hasFrozenPanes(): boolean {
    return (this.config.frozenRows ?? 0) > 0 || (this.config.frozenCols ?? 0) > 0;
  }

  // ============================================
  // Sheet properties: visibility, tab colour, zoom, gridlines, right-to-left
  // ============================================

  getVisibility(): SheetVisibility {
    return this.config.visibility ?? 'visible';
  }

  /** Show, hide or very-hide the sheet's tab. (Keeping one sheet visible is the workbook's rule: see `WorkbookImpl.setSheetVisibility`.) Anything but the three states is ignored. */
  setVisibility(visibility: SheetVisibility): void {
    const clean = sanitizeVisibility(visibility);
    if (clean === undefined) return;
    this.config.visibility = clean === 'visible' ? undefined : clean;
    this.notifyStructureChange();
  }

  getTabColor(): string | undefined {
    return this.config.tabColor;
  }

  /** `#rrggbb`, or `undefined` to clear it; anything else is ignored. */
  setTabColor(color: string | undefined): void {
    const clean = color === undefined ? undefined : sanitizeTabColor(color);
    if (color !== undefined && clean === undefined) return;
    this.config.tabColor = clean;
    this.notifyStructureChange();
  }

  /** Percent (100 when none is set). */
  getZoom(): number {
    return this.config.zoom ?? 100;
  }

  /** A whole percent from 10 to 400 (100 clears it); anything else is ignored. */
  setZoom(percent: number): void {
    const clean = sanitizeZoom(percent);
    if (clean === undefined) return;
    this.config.zoom = clean === 100 ? undefined : clean;
    this.notifyStructureChange();
  }

  getShowGridLines(): boolean {
    return this.config.showGridLines !== false;
  }

  setShowGridLines(show: boolean): void {
    this.config.showGridLines = show;
    this.notifyStructureChange();
  }

  isRtl(): boolean {
    return this.config.rtl === true;
  }

  setRtl(rtl: boolean): void {
    this.config.rtl = rtl ? true : undefined;
    this.notifyStructureChange();
  }

  // ============================================
  // Sorting Methods
  // ============================================

  setSortOrder(sortOrder: SortOrder[]): void {
    this.config.sortOrder = [...sortOrder];
    // (a new order is not the sort the file recorded a range for: the filter's data rows, or the rows the next sort runs over, are its range; nor is it the sort by colour the file recorded)
    this.config.sortRegion = undefined;
    this.config.sortExtra = undefined;
    this.notifyStructureChange();
  }

  getSortOrder(): SortOrder[] {
    return this.config.sortOrder ?? [];
  }

  clearSort(): void {
    this.config.sortOrder = undefined;
    this.config.sortRegion = undefined;
    this.config.sortExtra = undefined;
    this.notifyStructureChange();
  }

  /** The range of the sheet's filter (header row first) and whether its criteria are complete, or `undefined` when the sheet has none (or a corner of it is gone). */
  getAutoFilter(): { range: Range; incomplete?: true } | undefined {
    const region = this.config.autoFilter;
    const range = region && this.regionToRange(region);
    return region && range ? { range, ...(region.incomplete === true ? { incomplete: true as const } : {}) } : undefined;
  }

  /** Set (or with `undefined` clear) the range of the filter. */
  setAutoFilter(range: Range | undefined, incomplete?: true): void {
    this.config.autoFilter = range === undefined ? undefined : { ...this.regionOf(range), ...(incomplete === true ? { incomplete: true as const } : {}) };
    this.notifyStructureChange();
  }

  /** The range the sort order was applied to, when it is known. */
  getSortRegion(): Range | undefined {
    const region = this.config.sortRegion;
    return (region && this.regionToRange(region)) || undefined;
  }

  /** The sort the file recorded that the editor cannot apply (by colour, icon or a custom list), kept to be written back; over `getSortRegion`. */
  getSortExtra(): SortExtra | undefined {
    return this.config.sortExtra;
  }

  setSortExtra(extra: SortExtra | undefined): void {
    this.config.sortExtra = extra;
    this.notifyStructureChange();
  }

  setSortRegion(range: Range | undefined): void {
    this.config.sortRegion = range === undefined ? undefined : this.regionOf(range);
    this.notifyStructureChange();
  }

  /** Set what the sheet keeps as written (S15; `undefined` clears it). Not an edit: the content is only ever replaced whole, when a file is opened. */
  setOpaque(data: SheetOpaqueData | undefined): void {
    this.config.opaque = data;
    this.notifyStructureChange();
  }

  /**
   * Set the objects of the sheet's kept drawing and how many of its anchors are not among them (S16; `undefined` clears them). Not an edit: they are only ever replaced whole, when a
   * file is opened.
   */
  setObjects(objects: readonly SheetObject[] | undefined, rest?: number): void {
    this.config.objects = objects === undefined || objects.length === 0 ? undefined : [...objects];
    this.config.objectsRest = rest;
    this.notifyStructureChange();
  }

  /** The objects of the sheet's kept drawing, as the file anchored them (to ids; `getResolvedObjects` has them where they are now). */
  getObjects(): readonly SheetObject[] {
    return this.config.objects ?? [];
  }

  /**
   * The sizes of the rows and columns the objects' distances are made of (S16): a line has the sheet's default size unless it has one of its own or is hidden, and a row that a filter hides
   * (`filtered`, the rows `filterHiddenRows` gives: the file writes them hidden, and the grid draws them so) is as hidden as one the sheet hides: size 0. The lines that can differ from the default
   * are listed, so a distance down a long sheet costs those lines and not every line.
   */
  objectLines(filtered: ReadonlySet<number> = NO_ROWS): ObjectLines {
    const rows = new Set<number>(filtered);
    for (const id of [...(this.config.rowHeights?.keys() ?? []), ...(this.config.hiddenRows ?? [])]) {
      const row = this.getRowIndex(id);
      if (row !== undefined) rows.add(row);
    }
    const cols = new Set<number>();
    for (const id of [...(this.config.colWidths?.keys() ?? []), ...(this.config.hiddenCols ?? [])]) {
      const col = this.getColIndex(id);
      if (col !== undefined) cols.add(col);
    }
    return {
      ensureRowId: (row) => this.ensureRowId(row),
      ensureColId: (col) => this.ensureColId(col),
      rows: { base: this.config.defaultRowHeight ?? 20, odd: rows, size: (i) => (filtered.has(i) || this.isRowHidden(i) ? 0 : this.getRowHeight(i)) },
      cols: { base: this.config.defaultColWidth ?? 100, odd: cols, size: (i) => (this.isColHidden(i) ? 0 : this.getColWidth(i)) },
    };
  }

  private resolvedObjects: { key: string; filtered: ReadonlySet<number>; list: ResolvedObject[] } | undefined;

  /**
   * The objects where their cells are now, read from the order maps and the heirs of deleted corners (so every peer of a room has the same): kept while the structure of the sheet (the order of
   * its rows and columns, their sizes and visibility), the objects and the rows the filters hide (`filtered`: the same set while the cells and filters are the same, as `filterHiddenRows` and
   * `filterHiddenRowsOf` give it) are the same, so a canvas that asks on every render pays for it once per change. The editor, the export and the import all pass the rows the filters hide, so an
   * object is where the grid draws it and where the file puts it.
   */
  getResolvedObjects(rows: ReadonlySet<number> = NO_ROWS): readonly ResolvedObject[] {
    const objects = this.config.objects;
    if (objects === undefined) return [];
    // (no rows is one set, so a sheet without a filter keeps its list when its cells change)
    const filtered = rows.size === 0 ? NO_ROWS : rows;
    const key = `${this.structureVersion}|${stampOf(this.config.keptHeirs)}|${stampOf(objects)}`;
    if (this.resolvedObjects?.key !== key || this.resolvedObjects.filtered !== filtered) {
      const lines = this.objectLines(filtered);
      this.resolvedObjects = { key, filtered, list: resolveObjects({ getRowIndex: (id) => this.getRowIndex(id), getColIndex: (id) => this.getColIndex(id), rows: lines.rows, cols: lines.cols, keptHeirs: this.config.keptHeirs }, objects) };
    }
    return this.resolvedObjects.list;
  }

  /**
   * Set the sheet's conditional format rules (S17; `undefined` or an empty list clears them), as they are (the caller has made them valid: `sanitizeCfRules`). Not an edit, and so no history step: the rules are
   * not editable in the UI, they are replaced whole, when a file is opened (`WorkbookImpl.setConditionalFormats` is the call that also tells a room).
   */
  setConditionalFormats(rules: readonly CfRule[] | undefined): void {
    this.config.cfRules = rules === undefined || rules.length === 0 ? undefined : [...rules];
  }

  /** The conditional format rules of the sheet, as the file gave them (ranges in stable ids; `getConditionalFormats` has them where they are now). */
  getCfRules(): readonly CfRule[] {
    return this.config.cfRules ?? [];
  }

  /** A string that is different after any change of the rules, the order of the rows and columns or the heirs of deleted corners (what `getConditionalFormats` is made of), and not after a width, a height or a freeze. */
  getCfVersion(): string {
    return `${this.orderVersion}|${stampOf(this.config.keptHeirs)}|${stampOf(this.config.cfRules)}`;
  }

  private resolvedCf: { key: string; list: ResolvedCfRule[] } | undefined;

  /**
   * The rules that have a range left, where their ranges are now: read from the order maps and the heirs of deleted corners (so every peer of a room has the same), a rule whose ranges were all deleted is not
   * in it (an undo of the delete brings it back). Kept while the structure of the sheet, the heirs and the rules are the same (`getCfVersion`), so a canvas that asks on every render pays for it once per change.
   */
  getConditionalFormats(): readonly ResolvedCfRule[] {
    const rules = this.config.cfRules;
    if (rules === undefined) return [];
    const key = this.getCfVersion();
    if (this.resolvedCf?.key !== key) {
      this.resolvedCf = { key, list: resolveCfRules({ getRowIndex: (id) => this.getRowIndex(id), getColIndex: (id) => this.getColIndex(id), keptHeirs: this.config.keptHeirs }, rules) };
    }
    return this.resolvedCf.list;
  }

  /**
   * Set the sheet's data validation rules and the attributes of its `dataValidations` element (S18; `undefined` or an empty list clears the rules), as they are (the caller has made them valid: `sanitizeDvRules`). Not an
   * edit, and so no history step: the rules are not editable in the UI, they are replaced whole, when a file is opened (`WorkbookImpl.setDataValidations` is the call that also tells a room).
   */
  setDataValidations(rules: readonly DvRule[] | undefined, settings?: DvSettings): void {
    this.config.dvRules = rules === undefined || rules.length === 0 ? undefined : [...rules];
    this.config.dvSettings = settings;
  }

  /** The data validation rules of the sheet, as the file gave them (ranges in stable ids; `getDataValidations` has them where they are now). */
  getDvRules(): readonly DvRule[] {
    return this.config.dvRules ?? [];
  }

  getDvSettings(): DvSettings | undefined {
    return this.config.dvSettings;
  }

  /** A string that is different after any change of the rules, the order of the rows and columns or the heirs of deleted corners (what `getDataValidations` is made of), and not after a width, a height or a freeze. */
  getDvVersion(): string {
    return `${this.orderVersion}|${stampOf(this.config.keptHeirs)}|${stampOf(this.config.dvRules)}`;
  }

  private resolvedDv: { key: string; list: ResolvedDvRule[] } | undefined;

  /** The rules that have a range left, where their ranges are now (see `Sheet.getDataValidations`). Kept while the structure of the sheet, the heirs and the rules are the same (`getDvVersion`). */
  getDataValidations(): readonly ResolvedDvRule[] {
    const rules = this.config.dvRules;
    if (rules === undefined) return [];
    const key = this.getDvVersion();
    if (this.resolvedDv?.key !== key) {
      this.resolvedDv = { key, list: resolveDvRules({ getRowIndex: (id) => this.getRowIndex(id), getColIndex: (id) => this.getColIndex(id), keptHeirs: this.config.keptHeirs }, rules) };
    }
    return this.resolvedDv.list;
  }

  /**
   * Rows or columns were inserted or deleted while the sheet keeps content: counted in the kept content itself (the snapshot an undo restores holds the count it had,
   * and the shared document holds it as a flat key of the sheet's meta), so what the export and the indicator say about kept content that stayed where the file had
   * it comes from state every peer has. A new object each time: the old one may be in a snapshot.
   */
  private noteStructuralEdit(): void {
    const kept = this.config.opaque;
    if (kept !== undefined) this.config.opaque = { ...kept, edits: (kept.edits ?? 0) + 1 };
  }

  private regionOf(range: Range): MergedRegion {
    return {
      startRowId: this.ensureRowId(range.startRow),
      startColId: this.ensureColId(range.startCol),
      endRowId: this.ensureRowId(range.endRow),
      endColId: this.ensureColId(range.endCol),
    };
  }

  /** The ranges of the filter and the sort region now, to be anchored again after rows were permuted (`anchorRegions`): a sort moves the ids of the rows, not the rows' places. */
  regionRanges(): { autoFilter?: Range; sortRegion?: Range } {
    const out: { autoFilter?: Range; sortRegion?: Range } = {};
    const filter = this.getAutoFilter();
    if (filter) out.autoFilter = filter.range;
    const sort = this.getSortRegion();
    if (sort) out.sortRegion = sort;
    return out;
  }

  /** Anchor the filter and the sort region to the rows now at `ranges` (after a sort). */
  anchorRegions(ranges: { autoFilter?: Range; sortRegion?: Range }): void {
    if (ranges.autoFilter) this.config.autoFilter = { ...this.regionOf(ranges.autoFilter), ...(this.config.autoFilter?.incomplete === true ? { incomplete: true as const } : {}) };
    if (ranges.sortRegion) this.config.sortRegion = this.regionOf(ranges.sortRegion);
    // (the new ids reach the shared document, which the permutation of the rows has already been written to)
    if (ranges.autoFilter || ranges.sortRegion) this.notifyStructureChange();
  }

  hasSort(): boolean {
    return (this.config.sortOrder?.length ?? 0) > 0;
  }

  // ============================================
  // Filtering Methods
  // ============================================

  setFilter(column: number, filter: import('./types').ColumnFilter): void {
    if (!this.config.filters) {
      this.config.filters = new Map();
    }
    this.config.filters.set(this.ensureColId(column), filter);
    this.notifyStructureChange();
  }

  clearFilter(column: number): void {
    const colId = this.colOrder.get(column);
    if (colId) {
      this.config.filters?.delete(colId);
      this.notifyStructureChange();
    }
  }

  /**
   * Return filters as a Map keyed by current numeric column index, translating
   * stable colIds back through colOrder. The numeric `column` field inside each
   * ColumnFilter is overwritten to match its current index so downstream
   * consumers don't have to re-translate.
   */
  getFilters(): Map<number, import('./types').ColumnFilter> {
    return this.filtersWhere(false);
  }

  /** The preserved, inert records (`isInertFilter`: the x14 `NoIcons` icon filter of a file) by column index: not filters, kept to be written back. */
  getInertFilters(): Map<number, import('./types').ColumnFilter> {
    return this.filtersWhere(true);
  }

  private filtersWhere(inert: boolean): Map<number, import('./types').ColumnFilter> {
    const out = new Map<number, import('./types').ColumnFilter>();
    for (const [colId, filter] of this.config.filters ?? []) {
      const col = this.colIdToIndex.get(colId);
      if (col === undefined || isInertFilter(filter) !== inert) continue;
      out.set(col, { ...filter, column: col });
    }
    return out;
  }

  hasFilter(column: number): boolean {
    const colId = this.colOrder.get(column);
    const filter = colId ? this.config.filters?.get(colId) : undefined;
    return filter !== undefined && !isInertFilter(filter);
  }

  clearAllFilters(): void {
    this.config.filters = undefined;
    this.notifyStructureChange();
  }

  // ============================================
  // Merged cells
  // ============================================

  /** Resolve a stored region to a normalized numeric range, or null if orphaned. */
  private regionToRange(region: MergedRegion): Range | null {
    const r0 = this.rowIdToIndex.get(region.startRowId);
    const c0 = this.colIdToIndex.get(region.startColId);
    const r1 = this.rowIdToIndex.get(region.endRowId);
    const c1 = this.colIdToIndex.get(region.endColId);
    if (r0 === undefined || c0 === undefined || r1 === undefined || c1 === undefined) {
      return null;
    }
    return {
      startRow: Math.min(r0, r1),
      endRow: Math.max(r0, r1),
      startCol: Math.min(c0, c1),
      endCol: Math.max(c0, c1),
    };
  }

  getMergedRegions(): Range[] {
    const regions = this.config.mergedRegions;
    if (!regions) return [];
    const out: Range[] = [];
    for (const region of regions) {
      const span = this.regionToRange(region);
      if (span) out.push(span);
    }
    return out;
  }

  getMergeAt(row: number, col: number): Range | undefined {
    for (const span of this.getMergedRegions()) {
      if (
        row >= span.startRow && row <= span.endRow &&
        col >= span.startCol && col <= span.endCol
      ) {
        return span;
      }
    }
    return undefined;
  }

  mergeCells(range: Range): void {
    const target: Range = {
      startRow: Math.min(range.startRow, range.endRow),
      endRow: Math.max(range.startRow, range.endRow),
      startCol: Math.min(range.startCol, range.endCol),
      endCol: Math.max(range.startCol, range.endCol),
    };
    // A single cell cannot be merged.
    if (target.startRow === target.endRow && target.startCol === target.endCol) return;

    // Drop any existing region that overlaps the new one (and any orphans).
    const kept = (this.config.mergedRegions ?? []).filter((region) => {
      const span = this.regionToRange(region);
      return span !== null && !rangesIntersect(span, target);
    });
    // Clear the covered (non-anchor) cells — only the anchor keeps its content.
    for (let r = target.startRow; r <= target.endRow; r++) {
      for (let c = target.startCol; c <= target.endCol; c++) {
        if (r === target.startRow && c === target.startCol) continue;
        this.deleteCell(r, c);
      }
    }
    kept.push({
      startRowId: this.ensureRowId(target.startRow),
      startColId: this.ensureColId(target.startCol),
      endRowId: this.ensureRowId(target.endRow),
      endColId: this.ensureColId(target.endCol),
    });
    this.config.mergedRegions = kept;
    this.notifyStructureChange();
  }

  /**
   * Merge many ranges as if by `mergeCells`, one after the other in this order, with one notification at the end and in O(n log^2 n)
   * (`mergeCells` repeated is quadratic in the merges, for each looks at all the others). The result is the same, for any ranges and any
   * regions already there (those that overlap each other too): the same regions in the same order, the same cells cleared. A region
   * that is there stays unless a range overlaps it; a range stays unless a later one overlaps it.
   */
  mergeCellsBulk(ranges: readonly Range[]): void {
    // a single cell cannot be merged
    const targets = ranges.map(normalized).filter((t) => t.startRow !== t.endRow || t.startCol !== t.endCol);
    if (targets.length === 0) return;
    // what is there already (without the orphans, which a merge drops)
    const existing: Array<{ region: MergedRegion; span: Range }> = [];
    for (const region of this.config.mergedRegions ?? []) {
      const span = this.regionToRange(region);
      if (span !== null) existing.push({ region, span });
    }
    const overlapped = overlapsAny(existing.map((e) => e.span), targets);
    const dropped = laterOverlaps(targets);

    this.clearCovered(targets);
    const kept: MergedRegion[] = [];
    existing.forEach((e, k) => {
      if (!overlapped[k]) kept.push(e.region);
    });
    targets.forEach((t, k) => {
      // the ids of every merge are made, those of a merge a later one drops too, as `mergeCells` makes them
      const region = {
        startRowId: this.ensureRowId(t.startRow),
        startColId: this.ensureColId(t.startCol),
        endRowId: this.ensureRowId(t.endRow),
        endColId: this.ensureColId(t.endCol),
      };
      if (!dropped[k]) kept.push(region);
    });
    this.config.mergedRegions = kept;
    this.notifyStructureChange();
  }

  /** Clear the cells the merges cover but their first cells (what `mergeCells` does for each), by the cells of the area where that is fewer, or by one sweep over the cells. */
  private clearCovered(merges: readonly Range[]): void {
    if (this.cells.size === 0) return;
    let area = 0;
    for (const t of merges) area += (t.endRow - t.startRow + 1) * (t.endCol - t.startCol + 1);
    if (area <= this.cells.size) {
      for (const t of merges) {
        for (let r = t.startRow; r <= t.endRow; r++) {
          for (let c = t.startCol; c <= t.endCol; c++) {
            if (r !== t.startRow || c !== t.startCol) this.deleteCell(r, c);
          }
        }
      }
      return;
    }
    const keys: string[] = [];
    const at: Array<[number, number]> = [];
    for (const key of this.cells.keys()) {
      const pos = this.stableKeyToIndices(key);
      if (pos === undefined) continue;
      keys.push(key);
      at.push([pos.row, pos.col]);
    }
    for (const i of coveredBeyondAnchor(at, merges)) this.cells.delete(keys[i]);
  }

  unmergeCells(range: Range): void {
    const regions = this.config.mergedRegions;
    if (!regions || regions.length === 0) return;
    const target: Range = {
      startRow: Math.min(range.startRow, range.endRow),
      endRow: Math.max(range.startRow, range.endRow),
      startCol: Math.min(range.startCol, range.endCol),
      endCol: Math.max(range.startCol, range.endCol),
    };
    const kept = regions.filter((region) => {
      const span = this.regionToRange(region);
      return span !== null && !rangesIntersect(span, target);
    });
    if (kept.length === regions.length) return; // nothing changed
    this.config.mergedRegions = kept;
    this.notifyStructureChange();
  }

  // ============================================
  // Permute / replace order (used by sort and history restore)
  // ============================================

  /** Replace rowOrder/colOrder + reverse maps wholesale. Cells are untouched. */
  replaceOrderMaps(
    rowOrder: Map<number, string>,
    colOrder: Map<number, string>,
  ): void {
    this.rowOrder = new Map(rowOrder);
    this.colOrder = new Map(colOrder);
    this.rowIdToIndex = new Map();
    this.colIdToIndex = new Map();
    for (const [idx, id] of this.rowOrder) this.rowIdToIndex.set(id, idx);
    for (const [idx, id] of this.colOrder) this.colIdToIndex.set(id, idx);
    this.orderVersion++;
    this.notifyStructureChange();
  }

  /** Snapshot the current order maps (for history). */
  snapshotOrderMaps(): { rowOrder: Map<number, string>; colOrder: Map<number, string> } {
    return {
      rowOrder: new Map(this.rowOrder),
      colOrder: new Map(this.colOrder),
    };
  }
}
