import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';
import path from 'node:path';

export default defineConfig({
  plugins: [react()],
  resolve: {
    alias: [
      { find: '@b32nio/spindle-sheets-core', replacement: path.resolve(import.meta.dirname, '../../packages/sheets-core/src') },
      { find: '@b32nio/spindle-sheets-react', replacement: path.resolve(import.meta.dirname, '../../packages/sheets-react/src') },
      { find: '@b32nio/spindle-shared', replacement: path.resolve(import.meta.dirname, '../../packages/shared/src') },
      // the worker script of the import (S20): a host takes it from the package's `@b32nio/spindle-io/xlsx/import-worker` export; here it is the source (matched before the package's own alias, with or without the `?worker` suffix)
      { find: /^@b32nio\/spindle-io\/xlsx\/import-worker(?=\?|$)/, replacement: path.resolve(import.meta.dirname, '../../packages/io/src/xlsx/worker/entry.ts') },
      { find: '@b32nio/spindle-io', replacement: path.resolve(import.meta.dirname, '../../packages/io/src') },
      { find: '@b32nio/spindle-transport-websocket', replacement: path.resolve(import.meta.dirname, '../../packages/transport-websocket/src') },
    ],
  },
  server: {
    port: 5175,
  },
});
