// Time of the editor's cell store on a big sheet (L10c): the lookups, the edits, a walk of the cells, and the longest single `set` while a table grows.
//
//   node --import tsx scripts/xlsx-fidelity/bench-store.mts <plain|blocked> [cells=1000000] [columns=1000] [pool=4096]
//
// `blocked` is the store as the editor has it (`CellMap`, kept in blocks past 8,192 cells). `plain` is the same `CellMap` on a bare `Map` (its prototype chain pointed at `Map.prototype`), which is what the editor had before
// the cells were kept in blocks: the two are measured in a process of their own each, so that neither leaves the engine's optimizations in the other's way; run them one after the other on a quiet machine and read the
// ratios, never a figure from another machine. To measure another checkout's store with this script (an older commit), give its source in `SPINDLE_STORE_ROOT` (the checkout's root: `packages/sheets-core/src/index.ts` is
// loaded from it, and `@b32nio/spindle-shared` has to resolve to the same checkout, for instance through a tsconfig `paths` entry in `TSX_TSCONFIG_PATH`).
// Prints one line of JSON: milliseconds for the sheet's whole range, each the median of three runs, and the longest single `set` (milliseconds) while the table grows from empty to the sheet's size, on a table of its own:
//   setNew       `setCell` of every cell of a new sheet, row by row
//   getCell      `getCell` of every cell, in an order that jumps over the sheet (a prime stride)
//   getSeq       `getCell` of every cell in row order
//   getHot       `getCell` of a pool of `pool` cells chosen at random, over and over (a million calls): the lookups of a grid that paints the same screen, which the machine's caches hold
//   hasHot       `cells.has` of the same pool's keys
//   has          `cells.has` of every cell's key, the keys read from the store beforehand, in the same jumping order
//   setExisting  `setCell` of every cell again, in the jumping order
//   entries      a walk of `cells.entries()`
//   delete       `cells.delete` of every key, in the jumping order, from a store that is then empty
//   growthStepMs the longest single `set` into a table that goes from empty to the sheet's size, each set read at its fastest of five runs (the step a table's growth costs)
//   longestSetMs the longest single `set` of a run of those, the collector's pauses included (median of five)
import { resolve } from 'node:path';

const kind = process.argv[2];
if (kind !== 'plain' && kind !== 'blocked') throw new Error('usage: bench-store.mts <plain|blocked> [cells] [columns]');
const cells = Number(process.argv[3] ?? 1_000_000);
const columns = Number(process.argv[4] ?? 1000);
const pool = Number(process.argv[5] ?? 4096);
const rows = Math.ceil(cells / columns);
const root = process.env.SPINDLE_STORE_ROOT ?? resolve(import.meta.dirname, '../..');
const core = await import(`${root}/packages/sheets-core/src/index.ts`);
const sheet = [...new core.WorkbookImpl('bench', 'Bench').sheets.values()][0];
const CellMap = sheet.cells.constructor as new () => Map<string, unknown>;
if (kind === 'plain') Object.setPrototypeOf(CellMap.prototype, Map.prototype);

const median = (values: number[]): number => Math.round([...values].sort((a, b) => a - b)[Math.floor(values.length / 2)]);
const time = (work: () => void): number => {
  const start = performance.now();
  work();
  return performance.now() - start;
};
const stride = ((): number => {
  // a prime that does not divide the size, so the order visits every cell once
  let p = 7919;
  while (cells % p === 0) p += 2;
  return p;
})();
const at = (i: number): number => (i * stride) % cells;
const fresh = (): Map<string, unknown> => {
  const store = new CellMap();
  sheet.cells = store;
  return store;
};

const runs: Record<string, number[]> = { setNew: [], getCell: [], getSeq: [], getHot: [], hasHot: [], has: [], setExisting: [], entries: [], delete: [] };
let sink = 0;
for (let run = 0; run < 3; run++) {
  const store = fresh();
  runs.setNew.push(time(() => { for (let r = 0; r < rows; r++) for (let c = 0; c < columns && r * columns + c < cells; c++) sheet.setCell(r, c, { value: c }); }));
  runs.getCell.push(time(() => { for (let i = 0; i < cells; i++) if (sheet.getCell(Math.floor(at(i) / columns), at(i) % columns)) sink++; }));
  runs.getSeq.push(time(() => { for (let i = 0; i < cells; i++) if (sheet.getCell(Math.floor(i / columns), i % columns)) sink++; }));
  const keys = [...store.keys()];
  const chosen = Array.from({ length: Math.min(pool, cells) }, () => Math.floor(Math.random() * cells));
  runs.getHot.push(time(() => { for (let i = 0; i < 1_000_000; i++) { const n = chosen[i % chosen.length]; if (sheet.getCell(Math.floor(n / columns), n % columns)) sink++; } }));
  const chosenKeys = chosen.map((n) => keys[n]);
  runs.hasHot.push(time(() => { for (let i = 0; i < 1_000_000; i++) if (store.has(chosenKeys[i % chosenKeys.length])) sink++; }));
  runs.has.push(time(() => { for (let i = 0; i < cells; i++) if (store.has(keys[at(i)])) sink++; }));
  runs.setExisting.push(time(() => { for (let i = 0; i < cells; i++) sheet.setCell(Math.floor(at(i) / columns), at(i) % columns, { value: i }); }));
  runs.entries.push(time(() => { for (const [, cell] of store.entries()) sink += (cell as { value: number }).value; }));
  runs.delete.push(time(() => { for (let i = 0; i < cells; i++) store.delete(keys[at(i)]); }));
}

// the longest single set while a table of ids grows from empty (a table of its own, outside the editor; the keys are built beforehand and every set puts the same value, so what is timed is the table).
// A collection of the engine's lands in some set or other, and in a different one each run, where a table's growth step is in the same set every run (the keys, and so the tables, are the same): the growth step is
// the longest of the sets when each is read at its fastest over five runs (`growthStepMs`), the longest set of a run, collections included, is `longestSetMs` (the median of the five).
const alphabet = '0123456789ABCDEFGHJKMNPQRSTVWXYZ';
const id = (): string => { let s = ''; for (let i = 0; i < 12; i++) s += alphabet[Math.floor(Math.random() * 32)]; return s; };
const rowIds = Array.from({ length: rows }, id);
const colIds = Array.from({ length: columns }, id);
const ids: string[] = [];
for (let r = 0; r < rows; r++) for (let c = 0; c < columns && r * columns + c < cells; c++) ids.push(`${rowIds[r]}:${colIds[c]}`);
const same = { value: 1 };
const fastest = new Float64Array(cells).fill(Infinity);
const longest: number[] = [];
for (let run = 0; run < 5; run++) {
  const store = new CellMap();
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

const report: Record<string, unknown> = { kind, cells, columns, node: process.version, sink: sink > 0 };
for (const [name, values] of Object.entries(runs)) report[name] = median(values);
report.growthStepMs = Number(fastest.reduce((most, took) => (took > most ? took : most), 0).toFixed(2));
report.longestSetMs = Number([...longest].sort((a, b) => a - b)[2].toFixed(2));
report.runs = runs;
console.log(JSON.stringify(report));
