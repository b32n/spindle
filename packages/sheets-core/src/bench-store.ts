// What `scripts/xlsx-fidelity/bench-store.mts` measures of the editor's cell store on a big sheet (L10c), as a function that jest runs: the lookups (`getRawHot` is a bare `get` over prebuilt keys, with no key to build), the edits, a walk of the cells, `delete`, and the longest single
// `set` while a table grows. The script is the glue (which checkout's store, a bare `Map` or the blocked store, the report printed as one line of JSON); the measuring is here so that it is tested.

/** The part of a sheet the measurement uses. */
export interface BenchSheet {
  cells: Map<string, unknown>;
  setCell(row: number, col: number, cell: { value: number }): void;
  getCell(row: number, col: number): unknown;
}

export interface StoreBenchOptions {
  /** The cells of the sheet. */
  cells: number;
  /** The columns of the sheet (a row is `columns` cells). */
  columns: number;
  /** How many cells the hot loops read over and over. */
  pool: number;
  /** How many calls each hot loop makes. */
  hotCalls: number;
  /** The runs of each reading (the report has the median), and the runs of the growth step (each set read at its fastest). */
  runs: number;
  growthRuns: number;
}

export interface StoreBenchReport {
  /** Milliseconds for the whole sheet (the hot loops: for `hotCalls` calls), the median of the runs. */
  setNew: number;
  getCell: number;
  getSeq: number;
  getHot: number;
  hasHot: number;
  getRawHot: number;
  has: number;
  setExisting: number;
  entries: number;
  delete: number;
  /** The longest single `set` into a table that grows from empty, each set read at its fastest over the runs: the step a table's growth costs (a collection lands in a different set each run, so it is left out). */
  growthStepMs: number;
  /** The longest single `set` of a run, the collector's pauses included (the median of the runs). */
  longestSetMs: number;
  /** The raw milliseconds of every run of each reading. */
  runs: Record<string, number[]>;
  /** Sums what the loops read, so that nothing is left out as unused. */
  checksum: number;
}

const ALPHABET = '0123456789ABCDEFGHJKMNPQRSTVWXYZ';

const median = (values: number[]): number => Math.round([...values].sort((a, b) => a - b)[Math.floor(values.length / 2)]);

const time = (work: () => void): number => {
  const start = performance.now();
  work();
  return performance.now() - start;
};

const id = (): string => {
  let out = '';
  for (let i = 0; i < 12; i++) out += ALPHABET[Math.floor(Math.random() * 32)];
  return out;
};

/** A stride that is prime to the size of the sheet (7,919 or the next odd number that does not divide it), so that `(i * stride) % cells` visits every cell once and jumps over the sheet. */
function strideFor(cells: number): number {
  let stride = 7919;
  while (cells % stride === 0) stride += 2;
  return stride;
}

/** Measures `Store` (a `Map`, or the editor's `CellMap`) as the cell store of `sheet`: every reading is the median of `options.runs` runs, each on a store of its own. */
export function benchStore(sheet: BenchSheet, Store: new () => Map<string, unknown>, options: StoreBenchOptions): StoreBenchReport {
  const { cells, columns, pool, hotCalls, runs: runCount, growthRuns } = options;
  const rows = Math.ceil(cells / columns);
  const stride = strideFor(cells);
  const at = (i: number): number => (i * stride) % cells;
  const row = (n: number): number => Math.floor(n / columns);
  let checksum = 0;

  const runs: Record<string, number[]> = { setNew: [], getCell: [], getSeq: [], getHot: [], hasHot: [], getRawHot: [], has: [], setExisting: [], entries: [], delete: [] };
  for (let run = 0; run < runCount; run++) {
    const store = new Store();
    sheet.cells = store;
    runs.setNew.push(
      time(() => {
        for (let r = 0; r < rows; r++) for (let c = 0; c < columns && r * columns + c < cells; c++) sheet.setCell(r, c, { value: c });
      })
    );
    runs.getCell.push(time(() => { for (let i = 0; i < cells; i++) if (sheet.getCell(row(at(i)), at(i) % columns)) checksum++; }));
    runs.getSeq.push(time(() => { for (let i = 0; i < cells; i++) if (sheet.getCell(row(i), i % columns)) checksum++; }));
    // (the keys in the order the cells were set: the cell `n` of the sheet is the `n`th key)
    const keys = [...store.keys()];
    const chosen = Array.from({ length: Math.min(pool, cells) }, () => Math.floor(Math.random() * cells));
    const chosenKeys = chosen.map((n) => keys[n]);
    runs.getHot.push(time(() => { for (let i = 0; i < hotCalls; i++) { const n = chosen[i % chosen.length]; if (sheet.getCell(row(n), n % columns)) checksum++; } }));
    runs.hasHot.push(time(() => { for (let i = 0; i < hotCalls; i++) if (store.has(chosenKeys[i % chosenKeys.length])) checksum++; }));
    runs.getRawHot.push(time(() => { for (let i = 0; i < hotCalls; i++) if (store.get(chosenKeys[i % chosenKeys.length])) checksum++; }));
    runs.has.push(time(() => { for (let i = 0; i < cells; i++) if (store.has(keys[at(i)])) checksum++; }));
    runs.setExisting.push(time(() => { for (let i = 0; i < cells; i++) sheet.setCell(row(at(i)), at(i) % columns, { value: i }); }));
    runs.entries.push(time(() => { for (const [, cell] of store.entries()) checksum += (cell as { value: number }).value; }));
    runs.delete.push(time(() => { for (let i = 0; i < cells; i++) store.delete(keys[at(i)]); }));
  }

  // The growth of a table of ids from empty (a table of its own, outside the editor; the keys are built beforehand and every set puts the same value, so what is timed is the table).
  const rowIds = Array.from({ length: rows }, id);
  const colIds = Array.from({ length: columns }, id);
  const ids: string[] = [];
  for (let n = 0; n < cells; n++) ids.push(`${rowIds[row(n)]}:${colIds[n % columns]}`);
  const same = { value: 1 };
  const fastest = new Float64Array(cells).fill(Infinity);
  const longest: number[] = [];
  for (let run = 0; run < growthRuns; run++) {
    const store = new Store();
    let worst = 0;
    for (let i = 0; i < cells; i++) {
      const start = performance.now();
      store.set(ids[i], same);
      const took = performance.now() - start;
      if (took > worst) worst = took;
      if (took < fastest[i]) fastest[i] = took;
    }
    longest.push(worst);
  }

  const readings = Object.fromEntries(Object.entries(runs).map(([name, values]) => [name, median(values)])) as Record<string, number>;
  return {
    ...readings,
    growthStepMs: Number(fastest.reduce((most, took) => (took > most ? took : most), 0).toFixed(2)),
    longestSetMs: Number([...longest].sort((a, b) => a - b)[Math.floor(longest.length / 2)].toFixed(2)),
    runs,
    checksum,
  } as StoreBenchReport;
}
