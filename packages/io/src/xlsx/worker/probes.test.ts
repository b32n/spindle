import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { importXlsxInWorker } from './client';
import { channelWorker, digestOf } from './test-support';
import { compareShapes, outcome } from './probes/diff-logic';
import { compareThread } from './probes/thread-logic';
import { smallBook } from './test-books';
import { ImportError } from '../../common/import-error';

// The probes of the worker tests (`probes/diff-probe.ts`, `probes/thread-probe.ts`: the glue of a child process) and the logic they run: jest runs both, so every line of them is measured. The probes run here in process, on one small
// input each (the heavy runs, with a limited heap, are `diff-hostile.test.ts` and `thread.test.ts`).

const PROBES = resolve(__dirname, 'probes');

/** Runs a probe as the child does (its `argv`, its one line of output) and gives what it printed. */
async function runProbe<T>(script: string, args: string[]): Promise<T> {
  const argv = process.argv;
  const lines: string[] = [];
  const log = jest.spyOn(console, 'log').mockImplementation((line: string) => void lines.push(line));
  process.argv = [argv[0], join(PROBES, script), ...args];
  try {
    await jest.isolateModulesAsync(async () => {
      await ((await import(join(PROBES, script))) as { done: Promise<void> }).done;
    });
  } finally {
    process.argv = argv;
    log.mockRestore();
  }
  return JSON.parse(lines[lines.length - 1]) as T;
}

describe('outcome', () => {
  it('is the digest of a result, the code and message of a refusal, and the text of anything else thrown', async () => {
    expect(await outcome(async () => ({ a: 1 }))).toBe(`ok ${digestOf({ a: 1 })}`);
    expect(await outcome(async () => Promise.reject(new ImportError('corrupt', 'bad')))).toBe('error corrupt bad');
    expect(await outcome(async () => Promise.reject('plain'))).toBe('threw plain');
  });
});

describe('compareShapes', () => {
  const book = smallBook(1, 3);

  it('says each shape is the same through the worker, with the time and the peak, builds all of them for an empty list and collects garbage twice for each', async () => {
    const gc = jest.fn();
    const built: string[] = [];
    let clock = 0;
    const results = await compareShapes([], undefined, {
      buildShape: async (name) => (built.push(name), book),
      all: () => ['one', 'two'],
      gc,
      now: () => (clock += 10),
      peakRssMb: () => 77,
    });
    expect(built).toEqual(['one', 'two']);
    expect(results.map((r) => [r.name, r.same, r.ms, r.peakRssMb, r.outcome.slice(0, 2)])).toEqual([
      ['one', true, 10, 77, 'ok'],
      ['two', true, 10, 77, 'ok'],
    ]);
    expect(gc).toHaveBeenCalledTimes(4);
  });

  it('says a shape is not the same when the two outcomes differ or the worker was not terminated once, takes named shapes only and works without a collector', async () => {
    const bytes = await book;
    const broken = await compareShapes(['x'], 4, { buildShape: async () => bytes, all: () => [], makeWorker: () => Object.assign(channelWorker(), { terminate: () => undefined }) });
    expect(broken[0].same).toBe(false);
    const refused = await compareShapes(['bad'], undefined, { buildShape: async () => new Uint8Array([1, 2, 3, 4]), all: () => [] });
    expect(refused[0]).toMatchObject({ name: 'bad', same: true });
    expect(refused[0].outcome).toContain('error not-a-package');
    expect(refused[0].ms).toBeGreaterThanOrEqual(0);
  });
});

describe('compareThread', () => {
  it('says the worker\'s result is the calling thread\'s, how long it took and the longest the calling thread was kept from its event loop', async () => {
    let clock = 0;
    let tick: () => void = () => undefined;
    const stopped: unknown[] = [];
    const out = await compareThread(await smallBook(2, 4), 5, {
      makeWorker: () => channelWorker(),
      now: () => (clock += 3),
      every: (fn) => {
        tick = fn;
        return 5 as unknown as ReturnType<typeof setInterval>;
      },
      stop: (timer) => void stopped.push(timer),
    });
    tick();
    expect(out).toMatchObject({ same: true, cells: 24 });
    expect(out.ms).toBeGreaterThan(0);
    expect(stopped).toEqual([5]);
  });

  it('uses the real clock and timers by default', async () => {
    const out = await compareThread(await smallBook(1, 2), undefined, { makeWorker: () => channelWorker() });
    expect(out).toMatchObject({ same: true, cells: 6 });
    expect(out.stallMs).toBeGreaterThanOrEqual(0);
    await expect(importXlsxInWorker(await smallBook(1, 1), { createWorker: () => channelWorker() })).resolves.toBeDefined();
  });
});

describe('the probes, run as a child process runs them', () => {
  it('diff-probe compares the shapes it is given (one small one, and the default chunk or a chunk of 7) and prints one line', async () => {
    const out = await runProbe<{ results: Array<{ name: string; same: boolean; outcome: string }> }>('diff-probe.ts', [JSON.stringify(['dv-deep-formula']), '7']);
    expect(out.results.map((r) => [r.name, r.same, r.outcome.slice(0, 2)])).toEqual([['dv-deep-formula', true, 'ok']]);
    const second = await runProbe<{ results: unknown[] }>('diff-probe.ts', [JSON.stringify(['dv-deep-formula'])]);
    expect(second.results).toHaveLength(1);
  });

  it('diff-probe with no names takes every shape the corpus has (here a corpus of two small ones)', async () => {
    const bytes = await smallBook(1, 3);
    jest.doMock('../read/hostile/shapes', () => ({ SHAPES: { first: 1, second: 2 }, buildShape: async () => bytes }));
    try {
      const out = await runProbe<{ results: Array<{ name: string; same: boolean }> }>('diff-probe.ts', []);
      expect(out.results.map((r) => [r.name, r.same])).toEqual([['first', true], ['second', true]]);
    } finally {
      jest.dontMock('../read/hostile/shapes');
    }
  });

  it('thread-probe reads a file in a real worker thread and says it is the same as the calling thread\'s', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'spindle-probe-'));
    try {
      const file = join(dir, 'book.xlsx');
      writeFileSync(file, await smallBook(1, 20));
      const out = await runProbe<{ same: boolean; cells: number }>('thread-probe.ts', [file, '7']);
      expect(out).toMatchObject({ same: true, cells: 60 });
      expect(await runProbe<{ same: boolean }>('thread-probe.ts', [file])).toMatchObject({ same: true });
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  }, 120_000);
});
