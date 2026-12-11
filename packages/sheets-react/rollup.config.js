import typescript from '@rollup/plugin-typescript';
import { defineConfig } from 'rollup';

// Externalize every bare import (all deps/peerDeps); bundle only our own
// relative/absolute source. Keeps the list from drifting as deps change.
const external = (id) => !/^[./]/.test(id);

export default defineConfig([
  {
    input: 'src/index.ts',
    output: [
      {
        file: 'dist/index.js',
        format: 'cjs',
        sourcemap: true,
      },
      {
        file: 'dist/index.esm.js',
        format: 'esm',
        sourcemap: true,
      },
    ],
    external,
    plugins: [
      typescript({
        tsconfig: './tsconfig.json',
        declaration: true,
        declarationDir: './dist',
        rootDir: './src',
        outputToFilesystem: true,
      }),
    ],
  },
  // The worker script the editor starts when the host gives none (`src/defaultWorkerGlue.ts` names it by URL): ESM only, its one import left for the host's bundler.
  {
    input: 'src/import-worker.ts',
    output: [{ file: 'dist/import-worker.js', format: 'esm', sourcemap: true }],
    external,
    plugins: [typescript({ tsconfig: './tsconfig.json', declaration: false, declarationMap: false, composite: false, outputToFilesystem: true })],
  },
]);
