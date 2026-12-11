import { ImportError } from '../../../common/import-error';
import { importXlsx } from '../../reader';
import { importXlsxInWorker, type ImportWorker } from '../client';
import { channelWorker, digestOf } from '../test-support';

// The logic of `diff-probe.ts` (which only reads its arguments and prints), here so that jest runs and measures it: the outcome of an import as one comparable string, and the comparison of the
// calling thread's import of a package with the worker's.

/** The outcome of an import as one string: the whole result as one digest, or the refusal's code and message (anything else thrown is told as such, so it is never equal to a result). */
export async function outcome(run: () => Promise<unknown>): Promise<string> {
  try {
    return `ok ${digestOf(await run())}`;
  } catch (e) {
    return e instanceof ImportError ? `error ${e.code} ${e.message}` : `threw ${String(e)}`;
  }
}

export interface ShapeResult {
  name: string;
  same: boolean;
  outcome: string;
  ms: number;
  peakRssMb: number;
}

export interface DiffDeps {
  /** The package of a shape. */
  buildShape: (name: string) => Promise<Uint8Array>;
  /** The names of all the shapes (for an empty list). */
  all: () => string[];
  /** Collects garbage between the two imports of a shape, so the child holds one result at a time, not two. */
  gc?: () => void;
  /** The worker of one import (default: a `MessageChannel` with the real chunk protocol, structured clone of every message). */
  makeWorker?: () => ImportWorker & { terminated: number };
  now?: () => number;
  peakRssMb?: () => number;
}

/** For each shape (all of them for `[]`): the package imported on the calling thread and through a worker, and whether the two outcomes are the same and the worker was terminated once. */
export async function compareShapes(names: readonly string[], chunkCells: number | undefined, deps: DiffDeps): Promise<ShapeResult[]> {
  const now = deps.now ?? Date.now;
  const peak = deps.peakRssMb ?? ((): number => Math.round(process.resourceUsage().maxRSS / 1024));
  const make = deps.makeWorker ?? channelWorker;
  const results: ShapeResult[] = [];
  for (const name of names.length > 0 ? names : deps.all()) {
    const bytes = await deps.buildShape(name);
    const started = now();
    const direct = await outcome(() => importXlsx(bytes));
    deps.gc?.();
    const worker = make();
    const viaWorker = await outcome(() => importXlsxInWorker(bytes, { createWorker: () => worker, chunkCells }));
    deps.gc?.();
    results.push({ name, same: direct === viaWorker && worker.terminated === 1, outcome: direct.slice(0, 120), ms: now() - started, peakRssMb: peak() });
  }
  return results;
}
