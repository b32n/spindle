import typescript from '@rollup/plugin-typescript';
import { defineConfig } from 'rollup';

// Entry points:
//   .            → framework-agnostic utilities (EventEmitter, collaboration, …)
//   ./react      → React UI helpers (ResponsiveToolbar). React stays external, and
//                  the subpath keeps React out of the pure `.` entry so non-React
//                  consumers (the *-core packages) never pull it in.
//   ./export/csv   → CSV read/write (no dependencies).
//   ./export/xlsx  → types + deprecated async shims that lazy-load the optional
//   ./export/docx    @b32nio/spindle-io peer, where the implementations moved.
//   ./export/pptx  → types only (no PPTX reader/writer exists yet).
//   ./chart        → read-only chart model, scale and SVG renderer (X11).
//   ./opaque       → content-addressed store for parts kept byte for byte (X5).

const tsMain = typescript({
  tsconfig: './tsconfig.json',
  declaration: true,
  declarationDir: './dist',
  rootDir: './src',
  outputToFilesystem: true,
});
const tsReact = typescript({
  tsconfig: './tsconfig.json',
  declaration: true,
  declarationDir: './dist',
  rootDir: './src',
  outputToFilesystem: true,
});
const tsExportCsv = typescript({
  tsconfig: './tsconfig.json',
  declaration: true,
  declarationDir: './dist',
  rootDir: './src',
  outputToFilesystem: true,
});
const tsExportXlsx = typescript({
  tsconfig: './tsconfig.json',
  declaration: true,
  declarationDir: './dist',
  rootDir: './src',
  outputToFilesystem: true,
});
const tsExportDocx = typescript({
  tsconfig: './tsconfig.json',
  declaration: true,
  declarationDir: './dist',
  rootDir: './src',
  outputToFilesystem: true,
});
const tsExportPptx = typescript({
  tsconfig: './tsconfig.json',
  declaration: true,
  declarationDir: './dist',
  rootDir: './src',
  outputToFilesystem: true,
});
const tsChart = typescript({
  tsconfig: './tsconfig.json',
  declaration: true,
  declarationDir: './dist',
  rootDir: './src',
  outputToFilesystem: true,
});
const tsOpaque = typescript({
  tsconfig: './tsconfig.json',
  declaration: true,
  declarationDir: './dist',
  rootDir: './src',
  outputToFilesystem: true,
});

export default defineConfig([
  {
    input: 'src/index.ts',
    output: [
      { file: 'dist/index.js', format: 'cjs', sourcemap: true, dynamicImportInCjs: false },
      { file: 'dist/index.esm.js', format: 'esm', sourcemap: true },
    ],
    external: [],
    plugins: [tsMain],
  },
  {
    input: 'src/react/index.ts',
    output: [
      { file: 'dist/react/index.js', format: 'cjs', sourcemap: true, dynamicImportInCjs: false },
      { file: 'dist/react/index.esm.js', format: 'esm', sourcemap: true },
    ],
    // Externalize every bare import (react / react-dom); bundle only our source.
    external: (id) => !/^[./]/.test(id),
    plugins: [tsReact],
  },
  {
    input: 'src/export/csv/index.ts',
    output: [
      { file: 'dist/export/csv/index.js', format: 'cjs', sourcemap: true, dynamicImportInCjs: false },
      { file: 'dist/export/csv/index.esm.js', format: 'esm', sourcemap: true },
    ],
    external: [],
    plugins: [tsExportCsv],
  },
  {
    input: 'src/export/xlsx/index.ts',
    output: [
      { file: 'dist/export/xlsx/index.js', format: 'cjs', sourcemap: true, dynamicImportInCjs: false },
      { file: 'dist/export/xlsx/index.esm.js', format: 'esm', sourcemap: true },
    ],
    external: ['@b32nio/spindle-io/xlsx', '@b32nio/spindle-io/docx', '@b32nio/spindle-io/pptx'],
    plugins: [tsExportXlsx],
  },
  {
    input: 'src/export/docx/index.ts',
    output: [
      { file: 'dist/export/docx/index.js', format: 'cjs', sourcemap: true, dynamicImportInCjs: false },
      { file: 'dist/export/docx/index.esm.js', format: 'esm', sourcemap: true },
    ],
    external: ['@b32nio/spindle-io/xlsx', '@b32nio/spindle-io/docx', '@b32nio/spindle-io/pptx'],
    plugins: [tsExportDocx],
  },
  {
    input: 'src/export/pptx/index.ts',
    output: [
      { file: 'dist/export/pptx/index.js', format: 'cjs', sourcemap: true, dynamicImportInCjs: false },
      { file: 'dist/export/pptx/index.esm.js', format: 'esm', sourcemap: true },
    ],
    external: [],
    plugins: [tsExportPptx],
  },
  {
    input: 'src/opaque/index.ts',
    output: [
      { file: 'dist/opaque/index.js', format: 'cjs', sourcemap: true, dynamicImportInCjs: false },
      { file: 'dist/opaque/index.esm.js', format: 'esm', sourcemap: true },
    ],
    external: [],
    plugins: [tsOpaque],
  },
  {
    input: 'src/chart/index.ts',
    output: [
      { file: 'dist/chart/index.js', format: 'cjs', sourcemap: true, dynamicImportInCjs: false },
      { file: 'dist/chart/index.esm.js', format: 'esm', sourcemap: true },
    ],
    external: [],
    plugins: [tsChart],
  },
]);
