import type { SpreadsheetMergedRange } from '@b32nio/spindle-shared/export/xlsx';
import { disjoint, validRange } from './overlap';

// Ranges that must not overlap (S14): validity, and the sweep that keeps a set of ranges apart.

const r = (startRow: number, startCol: number, endRow: number, endCol: number): SpreadsheetMergedRange => ({ startRow, startCol, endRow, endCol });

describe('validRange', () => {
  it('accepts ranges inside the sheet with the corners in order, including one cell and the whole sheet', () => {
    expect(validRange(r(0, 0, 0, 0))).toBe(true);
    expect(validRange(r(1, 2, 3, 4))).toBe(true);
    expect(validRange(r(0, 0, 1_048_575, 16_383))).toBe(true);
    expect(validRange(r(1_048_575, 16_383, 1_048_575, 16_383))).toBe(true);
  });
  it('refuses a corner outside the sheet (row 1,048,576 and column 16,384 do not exist), or negative', () => {
    expect(validRange(r(0, 0, 1_048_576, 0))).toBe(false);
    expect(validRange(r(1_048_576, 0, 1_048_576, 0))).toBe(false);
    expect(validRange(r(0, 0, 0, 16_384))).toBe(false);
    expect(validRange(r(0, 16_384, 0, 16_384))).toBe(false);
    expect(validRange(r(-1, 0, 0, 0))).toBe(false);
    expect(validRange(r(0, -1, 0, 0))).toBe(false);
    expect(validRange(r(0, 0, -1, 0))).toBe(false);
    expect(validRange(r(0, 0, 0, -1))).toBe(false);
  });
  it('refuses corners out of order', () => {
    expect(validRange(r(2, 0, 1, 0))).toBe(false);
    expect(validRange(r(0, 2, 0, 1))).toBe(false);
  });
  it('refuses numbers that are not whole or not finite, and values that are not numbers', () => {
    for (const bad of [NaN, Infinity, -Infinity, 1.5, '1', null, undefined, {}, [], 1n, true]) {
      for (const key of ['startRow', 'startCol', 'endRow', 'endCol'] as const) {
        expect(validRange({ ...r(1, 1, 2, 2), [key]: bad })).toBe(false);
      }
    }
  });
  it('refuses what is not an object, and an object with missing corners', () => {
    for (const bad of [undefined, null, 0, 'A1:B2', true, 5n, Symbol('x')]) expect(validRange(bad)).toBe(false);
    expect(validRange({})).toBe(false);
    expect(validRange({ startRow: 0, startCol: 0, endRow: 0 })).toBe(false);
    expect(validRange([])).toBe(false);
  });
  it('reads only own-looking fields, so a hostile key name does not matter', () => {
    expect(validRange({ ...r(0, 0, 1, 1), __proto__: { startRow: 9 }, constructor: 1, toString: 2 })).toBe(true);
    expect(validRange(Object.assign(Object.create({ startRow: 0, startCol: 0, endRow: 1, endCol: 1 }), {}))).toBe(true);
  });
});

/** Every pair of kept ranges is apart, by the definition and not by the sweep. */
const overlaps = (a: SpreadsheetMergedRange, b: SpreadsheetMergedRange): boolean => a.startRow <= b.endRow && b.startRow <= a.endRow && a.startCol <= b.endCol && b.startCol <= a.endCol;

/** The same answer as the definition says: a range is kept unless it meets one kept before it, in the order of the sweep (top row, then the order given). */
const reference = (ranges: readonly SpreadsheetMergedRange[]): boolean[] => {
  const order = ranges.map((_, i) => i).sort((a, b) => ranges[a].startRow - ranges[b].startRow || a - b);
  const kept = new Array<boolean>(ranges.length).fill(false);
  const keptList: number[] = [];
  for (const i of order) {
    if (keptList.every((k) => !overlaps(ranges[k], ranges[i]))) {
      kept[i] = true;
      keptList.push(i);
    }
  }
  return kept;
};

describe('disjoint', () => {
  it('keeps everything for no ranges, one range, and ranges apart', () => {
    expect(disjoint([])).toEqual([]);
    expect(disjoint([r(0, 0, 5, 5)])).toEqual([true]);
    expect(disjoint([r(0, 0, 1, 1), r(0, 2, 1, 3), r(2, 0, 3, 1)])).toEqual([true, true, true]);
  });
  it('keeps the first of two that meet, in the order given when they start on one row', () => {
    expect(disjoint([r(0, 0, 2, 2), r(1, 1, 3, 3)])).toEqual([true, false]);
    expect(disjoint([r(1, 1, 3, 3), r(0, 0, 2, 2)])).toEqual([false, true]);
    expect(disjoint([r(0, 0, 1, 1), r(0, 1, 1, 2)])).toEqual([true, false]);
    expect(disjoint([r(0, 1, 1, 2), r(0, 0, 1, 1)])).toEqual([true, false]);
  });
  it('treats ranges that touch at an edge or a corner without sharing a cell as apart', () => {
    expect(disjoint([r(0, 0, 1, 1), r(0, 2, 1, 2)])).toEqual([true, true]);
    expect(disjoint([r(0, 0, 1, 1), r(2, 0, 2, 1)])).toEqual([true, true]);
    expect(disjoint([r(0, 0, 1, 1), r(2, 2, 3, 3)])).toEqual([true, true]);
  });
  it('treats a shared single cell as overlap, and identical ranges as overlap (the first stays)', () => {
    expect(disjoint([r(0, 0, 1, 1), r(1, 1, 2, 2)])).toEqual([true, false]);
    expect(disjoint([r(3, 3, 3, 3), r(3, 3, 3, 3), r(3, 3, 3, 3)])).toEqual([true, false, false]);
  });
  it('a range inside another, a range across another, and a range around two', () => {
    expect(disjoint([r(0, 0, 9, 9), r(2, 2, 3, 3)])).toEqual([true, false]);
    expect(disjoint([r(0, 0, 9, 0), r(0, 0, 0, 9)])).toEqual([true, false]);
    // (the sweep goes by the top row, so the one that starts highest is met first, whatever the order given)
    expect(disjoint([r(1, 1, 1, 1), r(1, 3, 1, 3), r(0, 0, 2, 4)])).toEqual([false, false, true]);
    expect(disjoint([r(0, 0, 2, 4), r(1, 1, 1, 1), r(1, 3, 1, 3)])).toEqual([true, false, false]);
  });
  it('a range removed after its last row lets a later one take its place; a dropped range frees nothing', () => {
    expect(disjoint([r(0, 0, 1, 1), r(2, 0, 3, 1)])).toEqual([true, true]);
    expect(disjoint([r(0, 0, 5, 5), r(1, 0, 1, 0), r(6, 0, 6, 0)])).toEqual([true, false, true]);
    // the dropped middle range must not be taken out of the sweep when its last row passes
    expect(disjoint([r(0, 0, 0, 0), r(0, 0, 0, 0), r(1, 0, 1, 0)])).toEqual([true, false, true]);
  });
  it('removes before it adds at one row (a range that ended on the row above makes room)', () => {
    expect(disjoint([r(5, 0, 5, 9), r(6, 0, 6, 9)])).toEqual([true, true]);
    expect(disjoint([r(6, 0, 6, 9), r(5, 0, 5, 9)])).toEqual([true, true]);
  });
  it('handles the sheet limits: the whole sheet and the corner cells', () => {
    expect(disjoint([r(0, 0, 1_048_575, 16_383), r(1_048_575, 16_383, 1_048_575, 16_383)])).toEqual([true, false]);
    expect(disjoint([r(0, 0, 0, 0), r(1_048_575, 16_383, 1_048_575, 16_383)])).toEqual([true, true]);
  });
  it('does not depend on the size of the ranges: a million rows tall costs no more than one row', () => {
    const tall = Array.from({ length: 2000 }, (_, i) => r(0, i * 2, 1_000_000, i * 2));
    expect(disjoint(tall).every(Boolean)).toBe(true);
    const wide = Array.from({ length: 2000 }, (_, i) => r(i * 2, 0, i * 2, 16_383));
    expect(disjoint(wide).every(Boolean)).toBe(true);
  });
  it('is O(n log n): 100,000 ranges, half of them overlapping, finish at once', () => {
    const ranges: SpreadsheetMergedRange[] = [];
    for (let i = 0; i < 50_000; i++) ranges.push(r(i * 2, 0, i * 2 + 1, 1), r(i * 2, 1, i * 2, 1));
    const started = Date.now();
    const kept = disjoint(ranges);
    expect(Date.now() - started).toBeLessThan(5000);
    expect(kept.filter(Boolean)).toHaveLength(50_000);
    expect(kept.filter((_, i) => i % 2 === 1).some(Boolean)).toBe(false);
  });
  it('does not change the ranges it is given', () => {
    const ranges = [r(0, 0, 2, 2), r(1, 1, 3, 3)];
    const copy = JSON.parse(JSON.stringify(ranges));
    disjoint(ranges);
    expect(ranges).toEqual(copy);
  });
  it('agrees with the definition on 300 random sets (no kept pair meets; every dropped range meets a kept one)', () => {
    let seed = 12345;
    const next = (n: number): number => {
      seed = (Math.imul(seed, 1103515245) + 12345) >>> 0;
      return (seed >>> 8) % n;
    };
    for (let round = 0; round < 300; round++) {
      const ranges: SpreadsheetMergedRange[] = [];
      const count = 1 + next(25);
      for (let i = 0; i < count; i++) {
        const row = next(12);
        const col = next(12);
        ranges.push(r(row, col, row + next(5), col + next(5)));
      }
      const kept = disjoint(ranges);
      expect(kept).toEqual(reference(ranges));
      const keptList = ranges.filter((_, i) => kept[i]);
      for (let i = 0; i < keptList.length; i++) for (let j = i + 1; j < keptList.length; j++) expect(overlaps(keptList[i], keptList[j])).toBe(false);
      ranges.forEach((range, i) => {
        if (!kept[i]) expect(keptList.some((k) => overlaps(k, range))).toBe(true);
      });
    }
  });
});
