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
      { find: '@b32nio/spindle-io', replacement: path.resolve(import.meta.dirname, '../../packages/io/src') },
      { find: '@b32nio/spindle-transport-websocket', replacement: path.resolve(import.meta.dirname, '../../packages/transport-websocket/src') },
    ],
  },
  server: {
    port: 5175,
  },
});
