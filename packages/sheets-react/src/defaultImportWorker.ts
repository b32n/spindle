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

let warmed = false;

/**
 * Starts the editor's own worker once, when the toolbar offers Open, and stops it as soon as it says it is ready (or fails, or `timeoutMs` pass): the first time a page loads the worker's script a
 * browser can hold the page's thread for a hundred milliseconds or more (WebKit takes the script's modules through the page's loader; a worker started from a blob costs nothing), and the
 * next start of the same script costs the page nothing, so the cost is paid while the page is idle and not in the middle of the first Open of a big file. Only the editor's own worker is
 * started this way: a host's factory (`createImportWorker`) is the host's to call, and none is made where there is no `Worker` or after the opt-out (`null`). Once a page; never throws.
 */
export function warmImportWorker(option: ImportWorkerOption, timeoutMs = 10_000): void {
  if (warmed || option !== undefined) return;
  const create = defaultImportWorker();
  if (create === undefined) return;
  warmed = true;
  let worker: ImportWorker | undefined;
  const stop = (): void => {
    clearTimeout(timer);
    worker?.terminate();
  };
  try {
    worker = create();
  } catch {
    return;
  }
  worker.onmessage = stop;
  worker.onerror = stop;
  worker.onmessageerror = stop;
  const timer = setTimeout(stop, timeoutMs);
}

/** For the tests: lets `warmImportWorker` start again. */
export function resetWarmImportWorker(): void {
  warmed = false;
}
