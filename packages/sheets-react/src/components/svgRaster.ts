import { MAX_SVG_RASTER_PX } from '@b32nio/spindle-shared';

// An SVG as the page draws it (S16): painted once into a bitmap, and the bitmap drawn. A browser paints an `<img>` of an SVG at the size it is shown at and again at each change of its container, so an SVG with
// thousands of elements costs seconds at each scroll; here the SVG is an image source only (the safe `<img>` data URL, never markup in the page), drawn into a canvas once for each (picture, size), and the canvas's
// PNG, a bitmap, is what the overlay shows, so a move, a scroll or another object that names the same part paints no SVG. The size is bounded by the view and by `MAX_SVG_RASTER_PX`, by halves, and its longer side is
// taken to a bucket (`rasterSize`); the cache is least-recently-used by the bytes it retains and never evicts what the render in hand shows, so a view larger than the cache is taken down to a smaller size together
// (`fitSteps`) and painted once; the paint is a queue that rasterizes a few at a time (the rest wait, as placeholders, and a wait for a size that is no longer asked for is dropped), so the page answers between two.

/** The size an SVG is painted at, whole (`w` x `h`, the size of the box it fills before a crop) and the power of two it is scaled down by (`step`: 0 is the box as it is). */
export interface RasterSize {
  w: number;
  h: number;
  step: number;
}

/** The longest side of a bitmap is one of a few sizes (a sixteenth of an octave apart, 4.4% from one to the next, below 16 px as it is), so that a drag of a column or a zoom asks for a handful of sizes and not one for each pixel. */
const bucketOf = (n: number): number => (n < 16 ? Math.max(1, Math.round(n)) : Math.floor(2 ** (Math.floor(Math.log2(n) * 16 + 1e-9) / 16)));

/** `w` x `h` with the longer side at its bucket (never more than the size given, so the bounds the size was taken within still hold) and the aspect kept. */
function bucketed(w: number, h: number, step: number): RasterSize {
  const longest = Math.max(w, h);
  const side = bucketOf(longest);
  return { w: Math.max(1, Math.round((w * side) / longest)), h: Math.max(1, Math.round((h * side) / longest)), step };
}

/**
 * The size of the bitmap of an SVG whose box is `boxW` x `boxH` px, shown in a view of `viewW` x `viewH`: the box itself when its pixels are within the view and `MAX_SVG_RASTER_PX`, else the box
 * halved (each side) until they are, so a box much larger than the view is a bitmap of the view's size, scaled up by the page. The longer side is then taken down to its bucket (`bucketOf`), the aspect kept.
 */
export function rasterSize(boxW: number, boxH: number, viewW: number, viewH: number, max: number = MAX_SVG_RASTER_PX): RasterSize {
  const limit = Math.max(1, Math.min(max, viewW * viewH));
  let step = 0;
  while (boxW * boxH > limit * 4 ** step && step < 64) step++;
  const scale = 2 ** -step;
  return bucketed(Math.max(1, boxW * scale), Math.max(1, boxH * scale), step);
}

/** A box (px) taken to its bucket, each side, the aspect kept: the size a chart is drawn at, so that a drag of a column asks for a handful of drawings and not one for each pixel. */
export const boxBucket = (boxW: number, boxH: number): { w: number; h: number } => {
  const { w, h } = bucketed(Math.max(1, boxW), Math.max(1, boxH), 0);
  return { w, h };
};

/** `size` taken down by `extra` halvings of each side (a bucket again, the aspect kept); `extra` 0 is `size`. */
export const scaledSize = (size: RasterSize, extra: number): RasterSize => (extra === 0 ? size : bucketed(size.w / 2 ** extra, size.h / 2 ** extra, size.step + extra));

/** The bytes a bitmap of `size` may take decoded, which is what a plan counts before the bitmap is painted (once painted, the entry is charged what it holds). */
const decoded = (size: RasterSize): number => size.w * size.h * 4;

/** Paints an SVG (its safe data URL) at `w` x `h` and gives the bitmap as a data URL, or `undefined` when it cannot be painted. */
export type Rasterize = (src: string, w: number, h: number) => Promise<string | undefined>;

/** The browser's: the SVG is loaded as an image, decoded, and drawn once into a canvas of the size, whose PNG is the bitmap. */
export const browserRasterize: Rasterize = async (src, w, h) => {
  try {
    const img = new Image();
    img.src = src;
    await img.decode();
    const canvas = document.createElement('canvas');
    canvas.width = w;
    canvas.height = h;
    const ctx = canvas.getContext('2d');
    if (ctx === null) return undefined;
    ctx.drawImage(img, 0, 0, w, h);
    return canvas.toDataURL('image/png');
  } catch {
    return undefined;
  }
};

/** The longest the warm-up holds the queue, in ms (a design constant: a healthy warm-up of one picture is short, so it does not reach this; a picture that does not settle must not stop every chart on the page). */
export const WARM_UP_TIMEOUT_MS = 400;

/** The bitmap the warm-up paints, in px: half the largest chart box (800 x 500), where the browser's first paint of a long arc, of a clip and of a polyline is paid (a 16 px picture, or one of 100 x 62, does not pay it). */
export const WARM_UP_SIZE = { w: 400, h: 250 } as const;

/** A picture of the content of a chart (800 x 500 units), painted at half the chart size (`WARM_UP_SIZE`, 400 x 250 px), with what a browser pays for the first time it paints it: long arcs (a pie's slices), a clip of one path (a plot area) and a polyline of many points (a line series). It is admitted at that raster size (its paint cost is under the budget at 400 x 250, over it at 800 x 500). */
export const WARM_UP_SVG =
  'data:image/svg+xml;charset=utf-8,' +
  encodeURIComponent(
    '<svg xmlns="http://www.w3.org/2000/svg" width="800" height="500" viewBox="0 0 800 500">' +
      '<defs><clipPath id="a"><path d="M8 8L760 120L120 480L700 20L40 300L790 400L300 10L480 490Z"/></clipPath>' +
      '<clipPath id="b"><circle cx="200" cy="150" r="240"/><circle cx="500" cy="350" r="240"/><circle cx="650" cy="150" r="240"/></clipPath></defs>' +
      '<rect clip-path="url(#a)" width="800" height="500" fill="#369"/><rect clip-path="url(#b)" width="800" height="500" fill="#963"/>' +
      '<path d="M300 261L300 36A225 225 0 0 1 495 148Z" fill="#c00"/><path d="M300 261L495 148A225 225 0 0 1 200 460Z" fill="#06c" stroke="#fff" stroke-width="1"/>' +
      `<polyline points="${Array.from({ length: 107 }, (_, i) => `${i * 7},${(i * 137) % 500}`).join(' ')}" fill="none" stroke="#06c" stroke-width="2"/></svg>`
  );

/** Runs `fn` when the page is idle (a timer where there is no idle callback), so that it never sits in front of a paint the page is waiting for. */
export const whenIdle = (fn: () => void): void => {
  const w = globalThis as { requestIdleCallback?: (cb: () => void, opts?: { timeout: number }) => number };
  if (typeof w.requestIdleCallback === 'function') w.requestIdleCallback(fn, { timeout: 1000 });
  else setTimeout(fn, 0);
};

/** What the cache holds in bytes: the data URL of each bitmap (what is retained) and a fixed charge for the entry itself, so an entry that failed is not free. A plan counts a bitmap not painted yet as its decoded size, at four bytes a pixel. */
export const MAX_RASTER_CACHE_BYTES = 64 * 1024 * 1024;

/** What an entry costs besides its data URL (its key, its record and its place in the maps). */
export const ENTRY_OVERHEAD = 256;

/** The most SVGs painted at once (the others wait in the queue). */
export const MAX_CONCURRENT_RASTERS = 2;

/** What a lookup finds: the bitmap (`stale`: of another size, shown until the one asked for is painted), or that it is being painted, or that it cannot be. */
export type RasterState = { state: 'ready'; url: string; stale: boolean } | { state: 'pending' } | { state: 'failed' };

interface Entry {
  url: string | undefined;
  bytes: number;
  hash: string;
}

interface Job {
  src: string;
  size: RasterSize;
  hash: string;
}

/** What an SVG in view asks of the cache: the part's hash and the size of the bitmap of its box. */
export interface Want {
  hash: string;
  size: RasterSize;
}

export const keyOf = (hash: string, size: RasterSize): string => `${hash}:${size.w}x${size.h}`;

/** The most halvings of every bitmap that a plan takes: past it a bitmap is 1 x 1 whatever it was. */
const MAX_EXTRA_STEPS = 16;

/**
 * The halvings (of each side, the same for all) that bring what `wants` need, each distinct (hash, size) once at its decoded size, within `limit` bytes: 0 when they fit as they are. Deterministic: the same
 * view gives the same sizes at every render, so a view that does not fit is painted once at the smaller size and then left alone, never painted again to make room for itself.
 */
export function fitSteps(wants: readonly Want[], limit: number): number {
  for (let extra = 0; extra < MAX_EXTRA_STEPS; extra++) {
    const keys = new Map<string, number>();
    for (const w of wants) {
      const size = scaledSize(w.size, extra);
      keys.set(keyOf(w.hash, size), decoded(size));
    }
    let total = 0;
    for (const bytes of keys.values()) total += bytes;
    if (total <= limit) return extra;
  }
  return MAX_EXTRA_STEPS;
}

/**
 * The bitmaps of the SVGs, by (content hash, size), painted by `rasterize` through a queue. It is a least-recently-used cache that holds `limit` bytes of what it retains, with two rules that keep it from painting
 * the same bitmap again and again: an entry that the render in hand shows (`plan`) is never evicted for another, so a view larger than the cache stays put (the plan has already taken its bitmaps down to a size that
 * fits), and what is not shown goes first. A job for a size that is no longer asked for is dropped from the queue, and the bitmap of another size of the same part is found by hash, not by a scan.
 */
export class SvgRasters {
  private readonly entries = new Map<string, Entry>();
  private readonly latest = new Map<string, string>();
  private readonly waiting = new Map<string, Job>();
  private readonly listeners = new Set<() => void>();
  private readonly inflight = new Set<string>();
  private shown: ReadonlySet<string> = new Set();
  private warmUpAsked = false;
  private warmUpDone: (() => void) | undefined;
  private warming = false;
  private bytes = 0;
  /** How many SVGs have been painted (a bitmap made, whatever happened to it after): what a test counts to see that a move, or a view that settled, paints none. */
  painted = 0;

  constructor(
    private readonly rasterize: Rasterize = browserRasterize,
    private readonly limit: number = MAX_RASTER_CACHE_BYTES,
    private readonly concurrent: number = MAX_CONCURRENT_RASTERS
  ) {}

  /** Calls `fn` when a bitmap is ready or has failed (the overlay draws again); returns what stops it. */
  on(fn: () => void): () => void {
    this.listeners.add(fn);
    return () => this.listeners.delete(fn);
  }

  /**
   * What a render shows: the halvings its bitmaps are taken down by to fit the cache (`fitSteps`; apply them with `scaledSize` before `lookup`). The entries it will show are kept from eviction, and a job
   * waiting for any other size (an obsolete one after a resize, an object that left the view) is dropped.
   */
  plan(wants: readonly Want[]): number {
    const extra = fitSteps(wants, this.limit);
    this.shown = new Set(wants.map((w) => keyOf(w.hash, scaledSize(w.size, extra))));
    for (const key of this.waiting.keys()) if (!this.shown.has(key)) this.waiting.delete(key);
    return extra;
  }

  /** The bitmap of the SVG `hash` (its data URL `src`) at `size`; one not painted yet is queued, and the bitmap of another size is shown meanwhile when there is one. */
  lookup(hash: string, src: string, size: RasterSize): RasterState {
    const key = keyOf(hash, size);
    const known = this.entries.get(key);
    if (known !== undefined) {
      // (most recently used last)
      this.entries.delete(key);
      this.entries.set(key, known);
      return known.url === undefined ? { state: 'failed' } : { state: 'ready', url: known.url, stale: false };
    }
    if (!this.waiting.has(key) && !this.inflight.has(key)) {
      this.waiting.set(key, { src, size, hash });
      this.pump();
    }
    const other = this.entries.get(this.latest.get(hash) ?? '')?.url;
    return other === undefined ? { state: 'pending' } : { state: 'ready', url: other, stale: true };
  }

  get size(): number {
    return this.entries.size;
  }

  get cached(): number {
    return this.bytes;
  }

  /**
   * The first paint of an arc, of a clip and of a long polyline in a browser, at the size of a chart, is slower than the ones after it, which a first chart would pay inside its own paint. This paints one picture with them (`WARM_UP_SVG`, at `WARM_UP_SIZE`), once for this rasteriser, when
   * the page is idle (`schedule`), through the queue: it starts when a place is free under the cap, and while it runs it excludes every other paint (nothing else is dispatched, it does not take one place among
   * them), so a paint asked for meanwhile waits for it (that wait is inside the paint's own time), no longer than `WARM_UP_TIMEOUT_MS`: a picture that never settles is given up then and the queue goes on, and
   * its late settle is ignored. Its bitmap is dropped, it is not counted in `painted`, it never throws, and the promise settles when it is done.
   */
  warmUp(schedule: (fn: () => void) => void = whenIdle): Promise<void> {
    if (this.warmUpAsked) return Promise.resolve();
    this.warmUpAsked = true;
    return new Promise((resolve) => {
      schedule(() => {
        this.warmUpDone = resolve;
        this.pump();
      });
    });
  }

  private pump(): void {
    if (this.warming) return;
    if (this.warmUpDone !== undefined && this.inflight.size < this.concurrent) {
      const done = this.warmUpDone;
      this.warmUpDone = undefined;
      this.warming = true;
      const timer = setTimeout(() => finish(), WARM_UP_TIMEOUT_MS);
      const finish = (): void => {
        clearTimeout(timer);
        this.warming = false;
        done();
        this.pump();
      };
      try {
        this.rasterize(WARM_UP_SVG, WARM_UP_SIZE.w, WARM_UP_SIZE.h).then(finish, finish);
      } catch {
        finish();
      }
      return;
    }
    while (this.inflight.size < this.concurrent && this.waiting.size > 0) {
      const [key, job] = this.waiting.entries().next().value as [string, Job];
      this.waiting.delete(key);
      this.inflight.add(key);
      this.painted++;
      void this.rasterize(job.src, job.size.w, job.size.h)
        .catch(() => undefined)
        .then((url) => {
          this.inflight.delete(key);
          this.store(key, job.hash, url);
          this.pump();
          for (const fn of this.listeners) fn();
        });
    }
  }

  private store(key: string, hash: string, url: string | undefined): void {
    const bytes = ENTRY_OVERHEAD + (url?.length ?? 0);
    this.entries.set(key, { url, bytes, hash });
    this.bytes += bytes;
    if (url !== undefined) this.latest.set(hash, key);
    // (the least recently used go first, but not what the render in hand shows, nor the bitmap just made: past that the cache holds more than its limit rather than paint a bitmap to lose it)
    for (const [k, e] of this.entries) {
      if (this.bytes <= this.limit) break;
      if (k === key || this.shown.has(k)) continue;
      this.entries.delete(k);
      this.bytes -= e.bytes;
      if (this.latest.get(e.hash) === k) this.latest.delete(e.hash);
    }
  }
}
