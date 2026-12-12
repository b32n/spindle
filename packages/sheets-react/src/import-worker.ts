// The editor's import worker as this package ships it (`dist/import-worker.js`): the script of `@b32nio/spindle-sheets-core` (io's reader and the loss scan with the editor's formula engine).
// `defaultWorkerGlue.ts` starts it by URL, so a bundler follows this import and builds the worker with everything it needs.
import '@b32nio/spindle-sheets-core/import-worker';
