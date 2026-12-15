// `bench-open.mts` without the tsx loader: the three TypeScript files of the bench (the glue, `bench.ts`, `node-adapter.ts`) are compiled to a temporary directory and run there with plain `node`
// against the built `dist/` of the packages, so the process's memory is the product's and not the loader's (tooling, not product: the shipped code is what `npm run build` made).
//
//   npm run build && node --max-old-space-size=6000 scripts/xlsx-fidelity/bench-open-compiled.mjs <file.xlsx> <main|worker|legacy> [chunkCells]
//
// `SPINDLE_BENCH_ROOT=<another checkout>` measures that checkout's built `dist/` with this checkout's bench files (to put a control beside a change, from one set of tooling).
// Prints the one line of JSON `bench-open.mts` prints, with `"compiled":true`. Run the tsx command on the same file too and give both figures.
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { spawnSync } from 'node:child_process';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import ts from 'typescript';

const sources = resolve(import.meta.dirname, '../..');
const root = process.env.SPINDLE_BENCH_ROOT === undefined ? sources : resolve(process.env.SPINDLE_BENCH_ROOT);
const out = mkdtempSync(join(tmpdir(), 'spindle-bench-'));
try {
  const files = [
    ['scripts/xlsx-fidelity/bench-open.mts', 'bench-open.mjs'],
    ['packages/io/src/xlsx/worker/bench.ts', 'bench.mjs'],
    ['packages/io/src/xlsx/worker/node-adapter.ts', 'node-adapter.mjs'],
  ];
  for (const [from, to] of files) {
    const { outputText } = ts.transpileModule(readFileSync(join(sources, from), 'utf8'), { compilerOptions: { module: ts.ModuleKind.ES2022, target: ts.ScriptTarget.ES2022 }, fileName: from });
    writeFileSync(join(out, to), outputText);
  }
  // (the process is node itself, with the flags this one was given, so the bench measures a process of its own)
  const run = spawnSync(process.execPath, [...process.execArgv, join(out, 'bench-open.mjs'), ...process.argv.slice(2)], {
    env: { ...process.env, SPINDLE_BENCH_COMPILED: out, SPINDLE_BENCH_ROOT: root },
    stdio: ['inherit', 'pipe', 'inherit'],
    encoding: 'utf8',
    maxBuffer: 1 << 26,
  });
  const line = run.stdout.trim().split('\n').pop() ?? '';
  console.log(run.status === 0 ? JSON.stringify({ ...JSON.parse(line), compiled: true }) : line);
  process.exitCode = run.status ?? 1;
} finally {
  rmSync(out, { recursive: true, force: true });
}
