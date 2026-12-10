import typescript from '@rollup/plugin-typescript';
import { defineConfig } from 'rollup';

// Entry points:
//   .        → everything (xlsx + docx + csv re-exports)
//   ./xlsx   → XLSX only (needs jszip, fast-xml-parser)
//   ./docx   → DOCX only (needs docx, jszip, fast-xml-parser)
//   ./chart  → read-only chart part reader (X11; fast-xml-parser)
//   ./xlsx/import-worker → the XLSX import worker script (ESM only; see documentation/import-worker.md)
//   ./pptx   → PPTX loss detector only (needs jszip, fast-xml-parser; no importer yet)
// Every bare import (docx, jszip, @b32nio/spindle-shared, …) stays external;
// only our own source is bundled. Hosts and core packages import the subpaths
// so a consumer that needs one format never loads the other format's libraries.

const ts = () =>
  typescript({
    tsconfig: './tsconfig.json',
    declaration: true,
    declarationDir: './dist',
    rootDir: './src',
    outputToFilesystem: true,
  });

const external = (id) => !/^[./]/.test(id);

const entry = (input, dir) => ({
  input,
  output: [
    { file: `dist/${dir}index.js`, format: 'cjs', sourcemap: true },
    { file: `dist/${dir}index.esm.js`, format: 'esm', sourcemap: true },
  ],
  external,
  plugins: [ts()],
});

// The import worker script (S20): one ES module a host passes to `new Worker(url, { type: 'module' })` (a bundler resolves its bare imports as it does
// for every other entry; nothing is inlined, nothing is fetched). Not part of `./xlsx`: a host that does not use a worker never loads it.
const worker = {
  input: 'src/xlsx/worker/entry.ts',
  output: [{ file: 'dist/xlsx/import-worker.js', format: 'esm', sourcemap: true }],
  external,
  plugins: [ts()],
};

export default defineConfig([
  entry('src/index.ts', ''),
  entry('src/xlsx/index.ts', 'xlsx/'),
  entry('src/docx/index.ts', 'docx/'),
  entry('src/pptx/index.ts', 'pptx/'),
  entry('src/chart/index.ts', 'chart/'),
  worker,
]);
