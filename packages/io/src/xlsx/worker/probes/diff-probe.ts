import { resolve } from 'node:path';
import { compareShapes } from './diff-logic';

// Run by `diff-hostile.test.ts` in a child process with a limited heap (and by `probes.test.ts`, in process, for one small shape): for each hostile shape named in argv[2] (a JSON list; `[]` means all of them),
// imports it on the calling thread and through a worker (the chunk protocol over a real `MessageChannel`, so every chunk is structured-cloned) and prints, as one JSON line, whether the two outcomes are the
// same (`diff-logic.ts`, which jest runs and measures). argv[3] is the `chunkCells` for the worker, absent for its default.
// (the shapes build on `read/test-support.ts`, which is written for jest and names its directory with `__dirname`: under `tsx` as an ES module the child gives it that name before the shapes are loaded)
Object.assign(globalThis, { __dirname: resolve(process.argv[1], '..', '..', '..', 'read') });

export const done = (async (): Promise<void> => {
  const { buildShape, SHAPES } = await import('../../read/hostile/shapes');
  const results = await compareShapes(JSON.parse(process.argv[2] ?? '[]') as string[], process.argv[3] === undefined ? undefined : Number(process.argv[3]), {
    buildShape: (name) => buildShape(name as Parameters<typeof buildShape>[0]),
    all: () => Object.keys(SHAPES),
    // (`--expose-gc`)
    gc: (globalThis as { gc?: () => void }).gc,
  });
  console.log(JSON.stringify({ results }));
})();
