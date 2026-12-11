import type { ServeHooks } from '@b32nio/spindle-io/xlsx';
import { lossOptionsFor } from './xlsx-loss-options';

/** The part of the io package's xlsx entry the worker script uses (the script passes the module itself; a test passes a stand-in). */
export interface ImportWorkerIo {
  detectXlsxLoss: typeof import('@b32nio/spindle-io/xlsx').detectXlsxLoss;
  fromFileFormula: (formula: string) => string;
}

/**
 * What the editor's import worker adds to io's reader: the loss scan, with the editor's own answers about formulas, number formats and names (`lossOptionsFor`, the list the page's scan uses, so
 * the two reports are the same), run before the read in the worker's thread. The scan tells its progress after each sheet.
 */
export function importWorkerHooks(io: ImportWorkerIo): ServeHooks {
  return { scan: (bytes, progress) => io.detectXlsxLoss(bytes, { ...lossOptionsFor(io.fromFileFormula), onSheet: progress }) };
}
