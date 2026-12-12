import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { SLICE_CELLS, SLICE_MS, openPace, pauseTask, runPaced, runToEnd, type Pace, type Steps } from './slices';

/** A generator of `n` steps that records how far it got and whether it was closed early. */
function counting(n: number, log: { done: number; closed: boolean }): Steps<string> {
  return (function* () {
    try {
      for (let i = 0; i < n; i++) {
        log.done = i + 1;
        yield;
      }
      return 'end';
    } finally {
      log.closed = true;
    }
  })();
}

/** A pace on a clock the test moves: each step of the work costs `cost` ms, a pause costs nothing. */
function clock(cost: number, sliceMs: number, resumed?: () => void): { pace: Pace; pauses: () => number; step: () => void } {
  let now = 0;
  let pauses = 0;
  return {
    pace: { sliceMs, now: () => now, pause: async () => void pauses++, resumed },
    pauses: () => pauses,
    step: () => void (now += cost),
  };
}

describe('runToEnd', () => {
  it('runs the steps to the end without pausing and gives their result', () => {
    const log = { done: 0, closed: false };
    expect(runToEnd(counting(5000, log))).toBe('end');
    expect(log).toEqual({ done: 5000, closed: true });
  });
});

describe('runPaced', () => {
  it('pauses when a slice has used its time, once per slice, and gives the result', async () => {
    const log = { done: 0, closed: false };
    const t = clock(0, 10);
    const steps = (function* (): Steps<string> {
      for (let i = 0; i < 100; i++) {
        t.step();
        yield;
      }
      log.done = 100;
      return 'end';
    })();
    // (the clock moves 1 ms a step: a slice of 10 ms is ten steps)
    const timed = clock(1, 10);
    const run = (function* (): Steps<string> {
      for (let i = 0; i < 100; i++) {
        timed.step();
        yield;
      }
      return 'end';
    })();
    expect(await runPaced(run, timed.pace)).toBe('end');
    expect(timed.pauses()).toBe(10);
    // a pace whose clock never moves never pauses
    expect(await runPaced(steps, t.pace)).toBe('end');
    expect(t.pauses()).toBe(0);
    expect(log.done).toBe(100);
  });

  it('calls `resumed` after each pause, and a throw from it stops the work there, closes the steps and is the error', async () => {
    const log = { done: 0, closed: false };
    const seen: number[] = [];
    const t = clock(1, 3, () => {
      seen.push(log.done);
      if (seen.length === 2) throw new Error('cancelled');
    });
    const steps = (function* (): Steps<string> {
      try {
        for (let i = 0; i < 50; i++) {
          log.done = i + 1;
          t.step();
          yield;
        }
        return 'end';
      } finally {
        log.closed = true;
      }
    })();
    await expect(runPaced(steps, t.pace)).rejects.toThrow('cancelled');
    expect(seen).toEqual([3, 6]);
    expect(log).toEqual({ done: 6, closed: true });
  });

  it('works without a `resumed`', async () => {
    const t = clock(5, 1);
    const log = { done: 0, closed: false };
    const steps = (function* (): Steps<string> {
      for (let i = 0; i < 4; i++) {
        t.step();
        yield;
      }
      log.done = 4;
      return 'end';
    })();
    expect(await runPaced(steps, t.pace)).toBe('end');
    expect(t.pauses()).toBe(4);
  });
});

describe('pauseTask and openPace', () => {
  it('pauseTask settles in a later task, by a MessageChannel', async () => {
    const order: string[] = [];
    const paused = pauseTask().then(() => order.push('pause'));
    await Promise.resolve();
    order.push('microtask');
    await paused;
    expect(order).toEqual(['microtask', 'pause']);
  });

  it('pauseTask falls back to a timer where there is no MessageChannel', async () => {
    const real = globalThis.MessageChannel;
    (globalThis as { MessageChannel?: unknown }).MessageChannel = undefined;
    try {
      await pauseTask();
    } finally {
      globalThis.MessageChannel = real;
    }
  });

  it('openPace is the slice length on the real clock, with the pause and the callback it was given', async () => {
    const resumed = jest.fn();
    const pace = openPace(resumed);
    expect(pace.sliceMs).toBe(SLICE_MS);
    expect(pace.pause).toBe(pauseTask);
    expect(pace.resumed).toBe(resumed);
    const first = pace.now();
    expect(pace.now()).toBeGreaterThanOrEqual(first);
    expect(openPace(undefined, 3).sliceMs).toBe(3);
    expect(SLICE_CELLS).toBe(1024);
  });
});

describe('documentation/import-worker.md quotes the slices', () => {
  const DOC = readFileSync(resolve(__dirname, '../../../documentation/import-worker.md'), 'utf8');
  it('has the length of a slice, how often it is checked, and the `sliceMs` default', () => {
    expect(DOC).toContain(`after ${SLICE_MS} ms of work the loop returns to the event loop`);
    expect(DOC).toContain(`every ${SLICE_CELLS.toLocaleString('en-US')} cells`);
    expect(DOC).toContain(`(default ${SLICE_MS}; a negative or non-finite value is the default)`);
    expect(DOC).toContain(`the work stops for the event loop when a slice has used ${SLICE_MS} ms`);
  });
});
