import { serveImport, type WorkerPort } from './serve';

// The worker script (`dist/xlsx/import-worker.js`, the `@b32nio/spindle-io/xlsx/import-worker` export): serves import requests on the worker's own scope.
// Nothing here runs unless the file is loaded as a worker (or, in the tests, with a stand-in for `self`).
serveImport(self as unknown as WorkerPort);
