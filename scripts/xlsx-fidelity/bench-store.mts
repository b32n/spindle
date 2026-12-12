// Time of the editor's cell store on a big sheet (L10c): the lookups, the edits, a walk of the cells, and the longest single `set` while a table grows. The measuring is `benchStore` of sheets-core (`bench-store.ts`, which jest runs); this file is the glue only.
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
//   getRawHot    `cells.get` of the same pool's keys (a bare `get`, nothing built: the loop of the TODO's "up to about twice a Map's")
//   has          `cells.has` of every cell's key, the keys read from the store beforehand, in the same jumping order
//   setExisting  `setCell` of every cell again, in the jumping order
//   entries      a walk of `cells.entries()`
//   delete       `cells.delete` of every key, in the jumping order, from a store that is then empty
//   growthStepMs the longest single `set` into a table that goes from empty to the sheet's size, each set read at its fastest of five runs (the step a table's growth costs)
//   longestSetMs the longest single `set` of a run of those, the collector's pauses included (median of five)
import { resolve } from 'node:path';

const kind = process.argv[2];
if (kind !== 'plain' && kind !== 'blocked') throw new Error('usage: bench-store.mts <plain|blocked> [cells] [columns] [pool]');
const root = process.env.SPINDLE_STORE_ROOT || resolve(import.meta.dirname, '../..');
const core = await import(`${root}/packages/sheets-core/src/index.ts`);
const { benchStore } = await import(`${resolve(import.meta.dirname, '../..')}/packages/sheets-core/src/bench-store.ts`);
const sheet = [...new core.WorkbookImpl('bench', 'Bench').sheets.values()][0];
const CellMap = sheet.cells.constructor as new () => Map<string, unknown>;
if (kind === 'plain') Object.setPrototypeOf(CellMap.prototype, Map.prototype);

const options = { cells: Number(process.argv[3] ?? 1_000_000), columns: Number(process.argv[4] ?? 1000), pool: Number(process.argv[5] ?? 4096), hotCalls: 1_000_000, runs: 3, growthRuns: 5 };
const { checksum, ...report } = benchStore(sheet, CellMap, options);
console.log(JSON.stringify({ kind, cells: options.cells, columns: options.columns, node: process.version, sink: checksum > 0, ...report }));
