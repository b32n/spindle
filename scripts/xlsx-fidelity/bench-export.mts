// Time and memory of `exportXlsx` on a workbook of N cells (default 1,000,000, ten columns; text, numbers, formulas with cached results and
// booleans) with S distinct looks (default 20), in this process. Used to compare the package writer with the `exceljs` writer it replaced
// (S14: measured on master before the replacement and on the branch after, same machine, same script) and to see what a change costs.
//
//   npm run build && npx tsx --max-old-space-size=6000 scripts/xlsx-fidelity/bench-export.mts [cells] [looks]
//
// Prints one line of JSON: `ms` of the export alone, `bytes` of the file, `rssMB` the peak resident size of the process (the model itself included).
// Numbers depend on the machine and on the Node version: compare two runs of the same script on the same box, never against a number from another.
//
// This file is the glue only (it reads the arguments, times the call into the BUILT package and prints): the model it measures is `benchModel` of
// `packages/io/src/xlsx/write/hostile/shapes.ts` (the shape `cells-1m` is the same model), which jest runs and measures (`probe-run.test.ts`).
import { benchModel } from '../../packages/io/src/xlsx/write/hostile/shapes';

const { exportXlsx } = await import('../../packages/io/dist/xlsx/index.esm.js');
const n = Number(process.argv[2] ?? 1_000_000);
const looks = Number(process.argv[3] ?? 20);
const model = benchModel(n, looks);
const start = performance.now();
const bytes: Uint8Array = await exportXlsx(model);
console.log(JSON.stringify({ cells: n, looks, ms: Math.round(performance.now() - start), bytes: bytes.length, rssMB: Math.round(process.resourceUsage().maxRSS / 1024) }));
