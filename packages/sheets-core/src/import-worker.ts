import * as io from '@b32nio/spindle-io/xlsx';
import { importWorkerHooks } from './export/xlsx-import-worker';

// The editor's import worker (`dist/import-worker.js`, the `@b32nio/spindle-sheets-core/import-worker` export): io's reader and chunk protocol, plus the loss scan with the
// editor's formula engine, so a big file's scan and read both run off the page's thread. Nothing here runs unless the file is loaded as a worker (or, in the tests, with a stand-in for `self`).
io.serveImport(self as unknown as io.WorkerPort, importWorkerHooks(io));
