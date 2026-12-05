import type { SpreadsheetMergedRange } from '@b32nio/spindle-shared/export/xlsx';
import { MAX_COL, MAX_ROW } from '../read/cell-ref';

// ---------------------------------------------------------------------------
// Ranges that must not overlap (merged cells, the extents of array formulas: the file format does not allow two of either to meet) are kept
// apart with a sweep over the rows: O(n log n) in the number of ranges, whatever their size.
// ---------------------------------------------------------------------------

/** Whether `n` is an integer from `min` to `max`. */
export const int = (n: unknown, min: number, max: number): n is number => typeof n === 'number' && Number.isInteger(n) && n >= min && n <= max;

/** Whether `r` is a range inside the sheet's limits with its corners in order. */
export function validRange(r: unknown): r is SpreadsheetMergedRange {
  if (typeof r !== 'object' || r === null) return false;
  const { startRow, startCol, endRow, endCol } = r as SpreadsheetMergedRange;
  return int(startRow, 0, MAX_ROW - 1) && int(endRow, 0, MAX_ROW - 1) && int(startCol, 0, MAX_COL - 1) && int(endCol, 0, MAX_COL - 1) && startRow <= endRow && startCol <= endCol;
}

/**
 * Which of `ranges` can be kept so that no two of the kept ones overlap: `true` for a range kept. A range is kept unless it overlaps one
 * kept before it in the sweep (top row first, then the order given), so the answer does not depend on the order of the rows' columns.
 * The ranges must be valid (`validRange`).
 */
export function disjoint(ranges: readonly SpreadsheetMergedRange[]): boolean[] {
  const kept = new Array<boolean>(ranges.length).fill(false);
  // events: a range is added at its first row and removed after its last; removals come first at a row, then additions in the order given
  const events: Array<[row: number, add: 0 | 1, index: number]> = [];
  ranges.forEach((r, i) => {
    events.push([r.startRow, 1, i], [r.endRow + 1, 0, i]);
  });
  events.sort((a, b) => a[0] - b[0] || a[1] - b[1] || a[2] - b[2]);
  // the ranges in the sweep, disjoint and so in order of their first column
  const active: number[] = [];
  const firstAtOrAfter = (col: number): number => {
    let lo = 0;
    let hi = active.length;
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if (ranges[active[mid]].startCol < col) lo = mid + 1;
      else hi = mid;
    }
    return lo;
  };
  for (const [, add, index] of events) {
    const r = ranges[index];
    const at = firstAtOrAfter(r.startCol);
    if (add === 0) {
      if (kept[index]) active.splice(at, 1);
      continue;
    }
    const before = at > 0 ? ranges[active[at - 1]] : undefined;
    const after = at < active.length ? ranges[active[at]] : undefined;
    if ((before !== undefined && before.endCol >= r.startCol) || (after !== undefined && after.startCol <= r.endCol)) continue;
    kept[index] = true;
    active.splice(at, 0, index);
  }
  return kept;
}
