// The meter of main-thread responsiveness the e2e specs use while a big file opens (L10, "longest main-thread task <= 200 ms"): it is a function the spec hands to `page.addInitScript`, so it
// runs in the page of each engine (Chromium, Firefox, WebKit) and uses nothing but timers and `performance.now`. The Long Tasks API is not used: WebKit does not have it.
//
// What it measures: a timer that asks for the next turn of the event loop at once (`setTimeout(tick, 0)`, which a browser clamps to about 1 ms, and to about 4 ms once it nests) and records the
// longest time between two of its calls. A task that holds the thread for T ms keeps the timer from running for T ms, so the gap is at least the task's length; it is at most the task plus a turn of
// the timer plus the tasks that were already queued ahead of it, so it is an upper bound of the longest task, by a few milliseconds when the page is idle between tasks. `stop` also counts the time
// from the last tick to the moment it is called, so a block that ends the run is not lost. Its resolution is the period of the timer (1 to 4 ms) and its noise is that of the box: the specs
// calibrate it (an idle page, and a busy loop of a known length) before they trust a reading.
//
// It starts when a file is chosen in the page (the `change` event of a file input, in the capture phase), not at the click on Open: the test harness delivers the bytes of a file it is given by decoding
// them in the page (a task of hundreds of milliseconds for a big file that is the harness's, not the editor's), and that happens before the event.
//
// The function is serialised by the test runner, so it takes nothing from the module around it.

export interface GapReading {
  /** The longest time, in milliseconds, between two turns of the timer (or from the last turn to `stop`). */
  maxGapMs: number;
  /** When, in milliseconds since `start`, the longest gap ended. */
  atMs: number;
  /** How many times the timer ran. */
  ticks: number;
  /** How long the meter ran. */
  durationMs: number;
}

export interface GapMeter {
  start(): void;
  stop(): GapReading;
}

/** The part of `window` the meter uses (a fake one in the tests). */
export interface GapWindow {
  setTimeout(handler: () => void, ms?: number): unknown;
  clearTimeout(timer: unknown): void;
  performance: { now(): number };
  addEventListener(type: 'change', listener: (event: { target?: { type?: string } | null }) => void, capture: boolean): void;
  __gapMeter?: GapMeter;
}

/** Installs `window.__gapMeter` (`start`, `stop`) and starts it when a file is chosen. Idempotent per page. */
export function installGapMeter(win: GapWindow = globalThis as unknown as GapWindow): void {
  let timer: unknown;
  let running = false;
  let startedAt = 0;
  let last = 0;
  let max = 0;
  let longestEnd = 0;
  let ticks = 0;
  const gap = (now: number): void => {
    if (now - last > max) {
      max = now - last;
      longestEnd = now - startedAt;
    }
    last = now;
  };
  const tick = (): void => {
    gap(win.performance.now());
    ticks++;
    timer = win.setTimeout(tick, 0);
  };
  const meter: GapMeter = {
    start() {
      win.clearTimeout(timer);
      startedAt = last = win.performance.now();
      max = longestEnd = ticks = 0;
      running = true;
      timer = win.setTimeout(tick, 0);
    },
    stop() {
      const now = win.performance.now();
      if (running) gap(now);
      running = false;
      win.clearTimeout(timer);
      return { maxGapMs: Math.round(max * 10) / 10, atMs: Math.round(longestEnd), ticks, durationMs: Math.round(now - startedAt) };
    },
  };
  win.__gapMeter = meter;
  win.addEventListener('change', (event) => event.target?.type === 'file' && meter.start(), true);
}
