import { resolve } from 'node:path';
import { ImportError } from '../../../common/import-error';
import { importXlsx } from '../../reader';
import type { ShapeName } from '../../read/hostile/shapes';
import { importXlsxInWorker } from '../client';
import { channelWorker, digestOf } from '../test-support';

// (the shapes build on `read/test-support.ts`, which is written for jest and names its directory with `__dirname`: under `tsx` as an ES module the child gives it that name
// before the shapes are loaded)
Object.assign(globalThis, { __dirname: resolve(process.argv[1], '..', '..', '..', 'read') });

// Run by `diff-hostile.test.ts` in a child process with a limited heap: for each hostile shape named in argv[2] (a JSON list; `[]` means all of them),
// imports it on the calling thread and through a worker (the chunk protocol over a real `MessageChannel`, so every chunk is structured-cloned) and
// prints, as one JSON line, whether the two outcomes (the whole result as one digest, or the refusal's code and message) are the same.
const names = JSON.parse(process.argv[2] ?? '[]') as ShapeName[];
// (argv[3]: the `chunkCells` for the worker, absent for its default)
const chunkCells = process.argv[3] === undefined ? undefined : Number(process.argv[3]);

const outcome = async (run: () => Promise<unknown>): Promise<string> => {
  try {
    return `ok ${digestOf(await run())}`;
  } catch (e) {
    return e instanceof ImportError ? `error ${e.code} ${e.message}` : `threw ${String(e)}`;
  }
};

// (`--expose-gc`: each import's result is let go before the next one is made, so the child holds one result at a time, not two)
const gc = (globalThis as { gc?: () => void }).gc;

async function main(): Promise<void> {
  const { buildShape, SHAPES } = await import('../../read/hostile/shapes');
  const shapes = names.length > 0 ? names : (Object.keys(SHAPES) as ShapeName[]);
  const results: Array<{ name: string; same: boolean; outcome: string; ms: number; peakRssMb: number }> = [];
  for (const name of shapes) {
    const bytes = await buildShape(name);
    const started = Date.now();
    const direct = await outcome(() => importXlsx(bytes));
    gc?.();
    const worker = channelWorker();
    const viaWorker = await outcome(() => importXlsxInWorker(bytes, { createWorker: () => worker, chunkCells }));
    gc?.();
    results.push({ name, same: direct === viaWorker && worker.terminated === 1, outcome: direct.slice(0, 120), ms: Date.now() - started, peakRssMb: Math.round(process.resourceUsage().maxRSS / 1024) });
  }
  console.log(JSON.stringify({ results }));
}

void main();
