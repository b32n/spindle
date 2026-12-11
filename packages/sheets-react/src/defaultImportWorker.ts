import type { ImportWorker } from '@b32nio/spindle-io/xlsx';
import { createDefaultImportWorker } from './defaultWorkerGlue';

/** What a host gives for the import worker: a factory, `null` to read on the page's thread, or nothing for the editor's own worker. */
export type ImportWorkerOption = (() => ImportWorker) | null | undefined;

/**
 * The factory of the worker the editor makes by itself (`dist/import-worker.js` of this package: the editor's reader and loss scan, found by the bundler through the `new URL(..., import.meta.url)`
 * form of `defaultWorkerGlue.ts`), or `undefined` where there is no `Worker` to make (a server render, a test): the file is then read on the calling thread. A page that cannot start the
 * worker (a script that does not load, a policy that forbids it) falls back to the calling thread by itself, with the same result (documentation/import-worker.md).
 */
export function defaultImportWorker(): (() => ImportWorker) | undefined {
  return typeof Worker === 'function' ? createDefaultImportWorker : undefined;
}

/** The factory an open uses for what the host gave: its own factory as it is, none for `null` (the opt-out), the editor's worker when nothing was given. */
export function resolveImportWorker(option: ImportWorkerOption): (() => ImportWorker) | undefined {
  if (option === null) return undefined;
  return option ?? defaultImportWorker();
}
