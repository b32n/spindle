import { readdirSync, readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { ImportError } from '../../common/import-error';
import { importXlsx } from '../reader';
import { importXlsxInWorker } from './client';
import { channelWorker, digestOf, wireProblem } from './test-support';

// ---------------------------------------------------------------------------
// The worker's result against the calling thread's (S20): for every file of the corpus, the e2e files and the oracle files, `importXlsxInWorker` over a worker
// (a real structured clone, chunks of 3 cells and of the default size) gives the very result `importXlsx` gives: one digest over the canonical form of the
// whole result (every cell, style, warning and loss item, in key order and map order). Files that are refused are refused with the same code and message.
// What the workers sent is checked to be plain, structured-cloneable data (no function, no class instance). The hostile corpus runs in a child
// process (`probes/diff-probe.ts`, `diff-hostile.test.ts`).
// ---------------------------------------------------------------------------

const ROOT = resolve(__dirname, '../../../../..');
const DIRS = ['fixtures/xlsx', 'e2e/fixtures', 'packages/io/src/xlsx/oracle'];
const FILES = DIRS.flatMap((dir) =>
  readdirSync(resolve(ROOT, dir))
    .filter((name) => name.endsWith('.xlsx'))
    .map((name) => [`${dir}/${name}`, resolve(ROOT, dir, name)] as const)
);

const outcome = async (run: () => Promise<unknown>): Promise<string> => {
  try {
    return `ok ${digestOf(await run())}`;
  } catch (e) {
    expect(e).toBeInstanceOf(ImportError);
    return `error ${(e as ImportError).code} ${(e as ImportError).message}`;
  }
};

describe('the worker gives the result of the calling thread', () => {
  it('has a corpus to compare over', () => {
    expect(FILES.length).toBeGreaterThanOrEqual(60);
  });

  it.each(FILES)('%s', async (_name, file) => {
    const bytes = new Uint8Array(readFileSync(file));
    const direct = await outcome(() => importXlsx(bytes));
    for (const chunkCells of [3, undefined]) {
      const worker = channelWorker();
      const viaWorker = await outcome(() => importXlsxInWorker(bytes, { createWorker: () => worker, chunkCells }));
      expect(viaWorker).toBe(direct);
      expect(worker.terminated).toBe(1);
      for (const message of worker.received) expect(wireProblem(message)).toBeUndefined();
    }
    // the same on the calling thread
    expect(await outcome(() => importXlsxInWorker(bytes))).toBe(direct);
  });

  it('gives the same result under limits that cut the file (a small cell limit, one sheet) and a memory budget, loss items included', async () => {
    const withCuts = [{ limits: { maxTotalCells: 20, maxSheets: 1 } }, { memoryBudget: 512 * 15 }, { limits: { maxRanges: 0, maxRows: 0, maxColumns: 0 } }];
    for (const [name, file] of FILES.filter(([n]) => /cell-types|multisheet|styled|core|merge/.test(n))) {
      const bytes = new Uint8Array(readFileSync(file));
      for (const options of withCuts) {
        const direct = await outcome(() => importXlsx(bytes, options));
        const viaWorker = await outcome(() => importXlsxInWorker(bytes, { ...options, createWorker: () => channelWorker(), chunkCells: 4 }));
        expect({ name, options, outcome: viaWorker }).toEqual({ name, options, outcome: direct });
      }
    }
  });
});
