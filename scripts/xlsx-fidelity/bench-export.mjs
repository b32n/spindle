// Time and memory of `exportXlsx` on a workbook of N cells (default 1,000,000, ten columns; text, numbers, formulas with cached results and
// booleans) with S distinct looks (default 20), in this process. Used to compare the package writer with the `exceljs` writer it replaced
// (S14: measured on master before the replacement and on the branch after, same machine, same script) and to see what a change costs.
//
//   npm run build && node --max-old-space-size=6000 scripts/xlsx-fidelity/bench-export.mjs [cells] [looks]
//
// Prints one line of JSON: `ms` of the export alone, `bytes` of the file, `rssMB` the peak resident size of the process (the model itself included).
// Numbers depend on the machine and on the Node version: compare two runs of the same script on the same box, never against a number from another.
const { exportXlsx } = await import('../../packages/io/dist/xlsx/index.esm.js');
const n = Number(process.argv[2] ?? 1_000_000);
const looks = Number(process.argv[3] ?? 20);
const cols = 10;
const cells = new Map();
for (let i = 0; i < n; i++) {
  const row = Math.floor(i / cols);
  const col = i % cols;
  const kind = i % 4;
  const cell = kind === 0 ? { value: i } : kind === 1 ? { value: `text ${i % 5000}` } : kind === 2 ? { value: i * 1.5, formula: `A${row + 1}*1.5` } : { value: i % 2 === 0 };
  if (looks > 0) cell.style = { bold: i % looks === 0, fontSize: 8 + (i % looks), backgroundColor: `#${(0x100000 + (i % looks) * 997).toString(16).slice(0, 6).padStart(6, '0')}` };
  cells.set(`${row}:${col}`, cell);
}
const start = performance.now();
const bytes = await exportXlsx({ sheets: [{ name: 'Big', cells }] });
console.log(JSON.stringify({ cells: n, looks, ms: Math.round(performance.now() - start), bytes: bytes.length, rssMB: Math.round(process.resourceUsage().maxRSS / 1024) }));
