import { BLOCKED_MAP_THRESHOLD } from '@b32nio/spindle-shared';
import { benchStore, type BenchSheet } from './bench-store';
import { SheetImpl } from './sheet';

// The measurement of the cell store (`scripts/xlsx-fidelity/bench-store.mts`): what it reports, not how long anything takes.

const READINGS = ['setNew', 'getCell', 'getSeq', 'getHot', 'hasHot', 'getRawHot', 'has', 'setExisting', 'entries', 'delete'];

function sheetOf(): { sheet: SheetImpl; Store: new () => Map<string, unknown> } {
  const sheet = new SheetImpl('s', 'Sheet');
  return { sheet, Store: sheet.cells.constructor as new () => Map<string, unknown> };
}

describe('benchStore', () => {
  it('reads every cell of a sheet past the threshold, in every reading, and reports the runs', () => {
    const { sheet, Store } = sheetOf();
    // (a last row that is not full, and more cells than the threshold, so the store has split)
    const cells = BLOCKED_MAP_THRESHOLD + 1_105;
    const report = benchStore(sheet as unknown as BenchSheet, Store, { cells, columns: 100, pool: 50, hotCalls: 2_000, runs: 3, growthRuns: 2 });
    for (const name of READINGS) {
      expect(report.runs[name]).toHaveLength(3);
      expect(Number.isInteger((report as unknown as Record<string, number>)[name])).toBe(true);
    }
    expect(Object.keys(report.runs)).toEqual(READINGS);
    // every call that was made found its cell: the three sweeps and the walk of every run, and the three hot loops
    expect(report.checksum).toBeGreaterThan(3 * (3 * cells + 3 * 2_000));
    expect(report.growthStepMs).toBeGreaterThanOrEqual(0);
    expect(report.longestSetMs).toBeGreaterThanOrEqual(report.growthStepMs);
    // (the store of the last run is whole, then emptied by the delete reading)
    expect(sheet.cells.size).toBe(0);
  });

  it('visits every cell once when the size of the sheet is a multiple of the stride, and takes a pool larger than the sheet', () => {
    const { sheet, Store } = sheetOf();
    // 15,838 = 2 * 7,919: the first stride divides it, so the next odd one is used
    const cells = 2 * 7919;
    const report = benchStore(sheet as unknown as BenchSheet, Store, { cells, columns: 1000, pool: 100_000, hotCalls: 500, runs: 1, growthRuns: 1 });
    // (one run: the three sweeps each found every cell, so the sum is at least three sheets)
    expect(report.checksum).toBeGreaterThanOrEqual(3 * cells);
    expect(report.runs.getCell).toHaveLength(1);
  });

  it('measures a bare Map as well', () => {
    const { sheet } = sheetOf();
    const report = benchStore(sheet as unknown as BenchSheet, Map as unknown as new () => Map<string, unknown>, { cells: 3_000, columns: 30, pool: 10, hotCalls: 100, runs: 1, growthRuns: 1 });
    expect(report.getCell).toBeGreaterThanOrEqual(0);
    expect(sheet.cells).toBeInstanceOf(Map);
  });
});
