import type { ImportWorker } from '@b32nio/spindle-io/xlsx';

// The one expression that needs `import.meta`, in a file of its own: Jest runs the sources as CommonJS, where `import.meta` does not parse, so the tests map this module to a stand-in
// (`test-support/defaultWorkerGlue.ts`) and the e2e specs of the sheets demo run the real one in the three engines. A bundler that understands `new Worker(new URL(..., import.meta.url))`
// (Vite, webpack 5, Parcel, Rollup with a plugin) makes `import-worker.js` of this package a worker chunk, with its imports, itself.
export const createDefaultImportWorker = (): ImportWorker => new Worker(new URL('./import-worker.js', import.meta.url), { type: 'module' });
