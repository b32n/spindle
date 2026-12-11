import { LagMeter, parseMode, runBench } from './bench';
import { smallBook } from './test-books';
import { importXlsx } from '../reader';

describe('LagMeter', () => {
  it('reports the largest gap between its ticks, and the time since the last one at the end', () => {
    let clock = 0;
    let tick: () => void = () => undefined;
    const stopped: unknown[] = [];
    const meter = new LagMeter(
      () => clock,
      (fn) => {
        tick = fn;
        return 7 as unknown as ReturnType<typeof setInterval>;
      },
      (t) => void stopped.push(t)
    );
    meter.start();
    clock = 2;
    tick();
    clock = 50;
    tick();
    clock = 52;
    tick();
    clock = 60;
    expect(meter.finish()).toBe(48);
    expect(stopped).toEqual([7]);
    // a block that ends the run counts
    const m2 = new LagMeter(() => clock, () => 1 as unknown as ReturnType<typeof setInterval>, () => undefined);
    m2.start();
    clock = 500;
    expect(m2.finish()).toBe(440);
  });

  it('can be finished without being started, and uses the real clock and timers by default', async () => {
    expect(new LagMeter(() => 5, setInterval, clearInterval).finish()).toBe(0);
    const real = new LagMeter();
    real.start();
    await new Promise((resolve) => setTimeout(resolve, 20));
    expect(real.finish()).toBeGreaterThan(0);
  });
});

describe('runBench', () => {
  it('reports the cells, sheets, size, time, longest task and peak size of an import', async () => {
    const bytes = await smallBook(2, 5);
    let clock = 100;
    const report = await runBench({
      mode: 'worker',
      file: 'x.xlsx',
      bytes,
      run: async (b) => {
        clock += 250;
        return importXlsx(b);
      },
      now: () => clock,
      meter: { start: () => undefined, finish: () => 31.4 } as never,
      maxRssKb: () => 204_800,
      heapBytes: () => 50 * 1048576,
    });
    expect(report).toEqual({ mode: 'worker', file: 'x.xlsx', bytes: bytes.length, cells: 30, sheets: 2, ms: 250, longestTaskMs: 31, peakRssMb: 200, peakHeapMb: 50 });
  });

  it('reports the peak of the calling thread\'s heap as it is sampled while the run goes (and once more at the end), with the timers it is given', async () => {
    const sizes = [10, 40, 90, 30, 70];
    let at = 0;
    let tick: () => void = () => undefined;
    const stopped: unknown[] = [];
    const report = await runBench({
      mode: 'main',
      file: 'h.xlsx',
      bytes: new Uint8Array(1),
      run: async () => {
        tick();
        tick();
        tick();
        return {};
      },
      count: () => ({ cells: 7, sheets: 1 }),
      meter: { start: () => undefined, finish: () => 1 } as never,
      maxRssKb: () => 1024,
      heapBytes: () => sizes[Math.min(at++, sizes.length - 1)] * 1048576,
      heapEveryMs: 3,
      every: (fn, ms) => {
        expect(ms).toBe(3);
        tick = fn;
        return 9 as unknown as ReturnType<typeof setInterval>;
      },
      stop: (timer) => void stopped.push(timer),
    });
    // (the start, three ticks, the end: 10, 40, 90, 30, then 70)
    expect(report).toMatchObject({ cells: 7, sheets: 1, peakHeapMb: 90 });
    expect(stopped).toEqual([9]);
  });

  it('reads the heap after a forced collection at the start, at each checkpoint the run calls and at the end, and reports the largest as the retained peak', async () => {
    const live = [10, 55, 20, 35];
    let collected = 0;
    let read = 0;
    const report = await runBench({
      mode: 'legacy',
      file: 'r.xlsx',
      bytes: new Uint8Array(1),
      run: async (_bytes, checkpoint) => {
        checkpoint();
        checkpoint();
        return {};
      },
      count: () => ({ cells: 1, sheets: 1 }),
      meter: { start: () => undefined, finish: () => 1 } as never,
      maxRssKb: () => 1024,
      // (the sampler's own reads are not the checkpoints': a read follows each collection, so the checkpoints see 10, 55, 20, 35 in turn)
      heapBytes: () => (collected > read ? live[read++] : 999) * 1048576,
      settle: () => void collected++,
      every: () => 1 as unknown as ReturnType<typeof setInterval>,
      stop: () => undefined,
    });
    expect(report.peakRetainedMb).toBe(55);
    expect(collected).toBe(4);
    expect(report.peakHeapMb).toBe(999);
  });

  it('measures with its own clock and meter when it is given none', async () => {
    const bytes = await smallBook(1, 2);
    const report = await runBench({ mode: 'main', file: 'y.xlsx', bytes, run: (b) => importXlsx(b), maxRssKb: () => 1024 });
    expect(report).toMatchObject({ mode: 'main', cells: 6, sheets: 1, peakRssMb: 1 });
    expect(report.ms).toBeGreaterThanOrEqual(0);
    // (the real process's own heap: some megabytes)
    expect(report.peakHeapMb).toBeGreaterThan(0);
  });
});

describe('parseMode', () => {
  it('takes main and worker and refuses anything else with the usage', () => {
    expect(parseMode('main')).toBe('main');
    expect(parseMode('worker')).toBe('worker');
    expect(() => parseMode('thread')).toThrow(/usage/);
    expect(() => parseMode(undefined)).toThrow(/usage/);
    expect(() => parseMode('legacy')).toThrow(/usage: <file.xlsx> <main\|worker>/);
    expect(parseMode('legacy', ['main', 'worker', 'legacy'])).toBe('legacy');
    expect(() => parseMode('thread', ['legacy'])).toThrow(/<legacy>/);
  });
});
