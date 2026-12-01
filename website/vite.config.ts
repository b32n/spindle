import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';

// Small React SPA for spindle.b32n.io, deployed to Cloudflare Pages.
export default defineConfig({
  plugins: [react()],
  base: '/',
  resolve: {
    // The spindle packages are `file:` deps (symlinks into ../packages/*), so
    // their dist's `import 'react'` resolves from the repo-root node_modules
    // while the app resolves website/node_modules: two React copies in the
    // bundle, and hooks in the editors crash with "useState of null". Force
    // every import of React (including subpaths) onto the one copy.
    dedupe: ['react', 'react-dom'],
  },
  server: {
    // Docs content lives in the repo-root `documentation/` folder, one level
    // above this Vite root — allow the dev server to read it.
    fs: { allow: ['..'] },
  },
  build: {
    outDir: 'dist',
    target: 'es2020',
  },
});
