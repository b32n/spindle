// Work that is cut into slices so a big load never holds the page's thread for long (L10): the loops of the load (`toWorkbookData`, `WorkbookImpl.setData`) are written once, as generators
// that `yield` where they may be cut; a synchronous caller drains them (`runToEnd`: the same code, never pausing), and the editor's open runs them paced (`runPaced`): when a slice has
// used its time it returns to the event loop, so painting, input and the progress notice get their turn, and stops there when the person has cancelled.

/** Work that may be cut: a generator that yields at the places where it can pause. */
export type Steps<T = void> = Generator<void, T, void>;

/** How many cells (or loop turns of about that weight) a loop does between two `yield`s: the time of a slice is checked at each, so the slice overshoots by at most this much work. */
export const SLICE_CELLS = 1024;

/** Runs `steps` to the end without ever pausing: what a synchronous caller wants. */
export function runToEnd<T>(steps: Steps<T>): T {
  for (;;) {
    const next = steps.next();
    if (next.done) return next.value;
  }
}

export interface Pace {
  /** The time, in milliseconds, a slice may take before the work pauses. */
  sliceMs: number;
  now(): number;
  /** Returns to the event loop: settles in a task of its own, so what the page has queued (input, painting) runs first. */
  pause(): Promise<void>;
  /** Called each time the work has paused and is about to go on: throws to stop it (the person's Cancel), and tells the host how far it has got. */
  resumed?(): void;
}

/** Runs `steps` in slices of at most `pace.sliceMs` (plus the work between two `yield`s). A throw from `pace.resumed` ends it there; nothing the steps built is kept. */
export async function runPaced<T>(steps: Steps<T>, pace: Pace): Promise<T> {
  let started = pace.now();
  for (;;) {
    const next = steps.next();
    if (next.done) return next.value;
    if (pace.now() - started < pace.sliceMs) continue;
    await pace.pause();
    try {
      pace.resumed?.();
    } catch (e) {
      steps.return(undefined as never);
      throw e;
    }
    started = pace.now();
  }
}

/** The length of a slice of the editor's open, in milliseconds: with the work between two checks it keeps every task of the open far below 200 ms (the launch bar), and the pauses cost a few percent. */
export const SLICE_MS = 12;

/** A task of its own: a `MessageChannel` message where there is one (no timer clamp, unlike a nested `setTimeout`), a timer without it. */
export function pauseTask(): Promise<void> {
  if (typeof MessageChannel !== 'function') return new Promise((resolve) => setTimeout(resolve, 0));
  return new Promise((resolve) => {
    const { port1, port2 } = new MessageChannel();
    port1.onmessage = () => {
      port1.close();
      resolve();
    };
    port2.postMessage(null);
  });
}

/** The pace of the editor's open: slices of `sliceMs` (default `SLICE_MS`) on the real clock, each pause a task of its own. */
export function openPace(resumed?: () => void, sliceMs: number = SLICE_MS): Pace {
  return { sliceMs, now: () => performance.now(), pause: pauseTask, resumed };
}
