import { BlockedMap } from '../blocked-map';

// Run by `blocked-map-hostile.test.ts` in a child process with a heap limit: `count` keys (argv[3]) of one family (argv[2]) are set into a store (argv[4]: `blocked`, or `plain` for a bare `Map`), five times from empty.
// Prints one JSON line: the longest single `set` with each set read at its fastest of the five runs (the step a table's growth costs; a collection lands in a different set each run, so it is left out), the longest
// single `set` of a run with the collector's pauses included (the median of the runs), and the heap in use at the end. The families are the cell keys of the editor (ids of twelve characters) and keys that a peer could choose.
const [family, count, kind] = [process.argv[2], Number(process.argv[3]), process.argv[4] ?? 'blocked'];
const ALPHABET = '0123456789ABCDEFGHJKMNPQRSTVWXYZ';
const id = (): string => Array.from({ length: 12 }, () => ALPHABET[Math.floor(Math.random() * 32)]).join('');

// (a seeded generator for the wide sheet, so that its ids, and with them the tables that spill, are the same on every run)
const seeded = ((seed0: number): ((n: number) => number) => {
  let a = seed0;
  return (n) => {
    a = (a + 0x6d2b79f5) | 0;
    let t = Math.imul(a ^ (a >>> 15), 1 | a);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return Math.floor(((t ^ (t >>> 14)) >>> 0) / 4294967296 * n);
  };
})(2);
const seededId = (): string => Array.from({ length: 12 }, () => ALPHABET[seeded(32)]).join('');
const WIDE = 16384;
const wideRows = family === 'wide' ? Array.from({ length: Math.ceil(count / WIDE) }, seededId) : [];
const wideCols = family === 'wide' ? Array.from({ length: WIDE }, seededId) : [];

const rowIds = Array.from({ length: Math.ceil(count / 1000) }, id);
const colIds = Array.from({ length: 1000 }, id);
const make: Record<string, (i: number) => string> = {
  // the editor's cell keys
  cells: (i) => `${rowIds[Math.floor(i / 1000)]}:${colIds[i % 1000]}`,
  // a sheet of the model's full width (16,384 columns): the cells of a row share a table, so some tables pass their size and spill
  wide: (i) => `${wideRows[Math.floor(i / WIDE)]}:${wideCols[i % WIDE]}`,
  // the four characters the table is picked from (the first, the fourth, the seventh and the twelfth) are the same in every key
  agree: (i) => {
    const d = String(i).padStart(16, '0');
    return `a${d.slice(0, 2)}b${d.slice(2, 4)}c${d.slice(4, 9)}d${d.slice(9)}`;
  },
  // the same first twelve characters, and the keys differ after
  tail: (i) => `sheet-1/cell-${i}`,
  // keys of 64 and 65 characters, on either side of `LONG_KEY` (a table hashes the first and keeps the second in a `Map`): they differ in one place, and agree in the characters the table is picked from, so one table fills and spills
  edge64: (i) => `${'k'.repeat(30)}${String(i).padStart(6, '0')}${'z'.repeat(28)}`,
  edge65: (i) => `${'k'.repeat(30)}${String(i).padStart(6, '0')}${'z'.repeat(29)}`,
  // long keys that differ in one place only
  long: (i) => `${'k'.repeat(200)}${i}${'z'.repeat(200)}`,
};

const keys = Array.from({ length: count }, (_, i) => make[family](i));
const value = { value: 1 };
const fastest = new Float64Array(count).fill(Infinity);
const longest: number[] = [];
let lastStore: Map<string, unknown> = new Map();
for (let run = 0; run < 5; run++) {
  const store: Map<string, unknown> = kind === 'plain' ? new Map() : new BlockedMap();
  let worst = 0;
  for (let i = 0; i < count; i++) {
    const start = performance.now();
    store.set(keys[i], value);
    const took = performance.now() - start;
    if (took > worst) worst = took;
    if (took < fastest[i]) fastest[i] = took;
  }
  longest.push(worst);
  lastStore = store;
}
const growthStepMs = fastest.reduce((most, took) => (took > most ? took : most), 0);
console.log(JSON.stringify({ family, count, kind, growthStepMs, longestSetMs: [...longest].sort((a, b) => a - b)[2], spilledTables: kind === 'plain' ? 0 : (lastStore as BlockedMap<unknown>).spilledTables(), heapMb: Math.round(process.memoryUsage().heapUsed / 1048576) }));
