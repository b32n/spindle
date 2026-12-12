import { installGapMeter, type GapWindow } from './gap-meter';

/** A page whose clock the test moves and whose timers it runs by hand. */
function fakePage(): { win: GapWindow; advance: (ms: number) => void; fire: () => void; change: (type?: string | null) => void; pending: () => number; cleared: () => number } {
  let now = 1000;
  let nextId = 1;
  let cleared = 0;
  const timers = new Map<number, () => void>();
  let onChange: ((event: { target?: { type?: string } | null }) => void) | undefined;
  const win: GapWindow = {
    setTimeout: (handler) => (timers.set(nextId, handler), nextId++),
    clearTimeout: (id) => {
      cleared++;
      timers.delete(id as number);
    },
    performance: { now: () => now },
    addEventListener: (_type, listener) => void (onChange = listener),
  };
  return {
    win,
    advance: (ms) => void (now += ms),
    fire: () => {
      const [id, handler] = [...timers.entries()][0];
      timers.delete(id);
      handler();
    },
    change: (type) => onChange?.({ target: type === null ? null : { type } }),
    pending: () => timers.size,
    cleared: () => cleared,
  };
}

describe('installGapMeter', () => {
  it('installs window.__gapMeter, which starts when a file is chosen and not for any other change', () => {
    const page = fakePage();
    installGapMeter(page.win);
    expect(page.win.__gapMeter).toBeDefined();
    page.change('text');
    page.change(null);
    page.change(undefined);
    expect(page.pending()).toBe(0);
    page.change('file');
    expect(page.pending()).toBe(1);
  });

  it('reads the longest time between two turns of its timer, when it ended and how many turns there were', () => {
    const page = fakePage();
    installGapMeter(page.win);
    const meter = page.win.__gapMeter!;
    meter.start();
    page.advance(4);
    page.fire();
    page.advance(130);
    page.fire();
    page.advance(5);
    page.fire();
    page.advance(3);
    expect(meter.stop()).toEqual({ maxGapMs: 130, atMs: 134, ticks: 3, durationMs: 142 });
    expect(page.pending()).toBe(0);
  });

  it('counts the block that ends the run: the time from the last turn to stop', () => {
    const page = fakePage();
    installGapMeter(page.win);
    const meter = page.win.__gapMeter!;
    meter.start();
    page.advance(2);
    page.fire();
    page.advance(95.5);
    expect(meter.stop()).toEqual({ maxGapMs: 95.5, atMs: 98, ticks: 1, durationMs: 98 });
  });

  it('starts again from nothing, and a stop with no start reads zero', () => {
    const page = fakePage();
    installGapMeter(page.win);
    const meter = page.win.__gapMeter!;
    expect(meter.stop()).toMatchObject({ maxGapMs: 0, ticks: 0 });
    meter.start();
    page.advance(500);
    page.fire();
    expect(meter.stop().maxGapMs).toBe(500);
    meter.start();
    page.advance(3);
    page.fire();
    expect(meter.stop()).toMatchObject({ maxGapMs: 3, ticks: 1 });
    // a second start while running does not leave two timers
    meter.start();
    meter.start();
    expect(page.pending()).toBe(1);
    expect(page.cleared()).toBeGreaterThan(2);
  });

  it('works on the real globals when it is given no window (as the page runs it)', () => {
    const globals = globalThis as unknown as Record<string, unknown>;
    const saved = { addEventListener: globals.addEventListener, __gapMeter: globals.__gapMeter };
    const listeners: Array<[string, unknown, boolean]> = [];
    globals.addEventListener = (type: string, listener: unknown, capture: boolean) => void listeners.push([type, listener, capture]);
    try {
      installGapMeter();
      expect(listeners.map(([type, , capture]) => [type, capture])).toEqual([['change', true]]);
      const meter = (globals.__gapMeter as { stop(): { ticks: number } }) ?? undefined;
      expect(meter.stop().ticks).toBe(0);
    } finally {
      globals.addEventListener = saved.addEventListener;
      globals.__gapMeter = saved.__gapMeter;
    }
  });
});
