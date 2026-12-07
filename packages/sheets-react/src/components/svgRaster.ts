import { MAX_SVG_RASTER_PX } from '@b32nio/spindle-shared';

// An SVG as the page draws it (S16): painted once into a bitmap, and the bitmap drawn. A browser paints an `<img>` of an SVG at the size it is shown at and again at each change of its container, so an SVG with
// thousands of elements costs seconds at each scroll; here the SVG is an image source only (the safe `<img>` data URL, never markup in the page), drawn into a canvas once for each (picture, size), and the canvas's
// PNG, a bitmap, is what the overlay shows, so a move, a scroll or another object that names the same part paints no SVG. The size is bounded by the view and by `MAX_SVG_RASTER_PX`, in powers of two
// (`rasterSize`), the cache by bytes, and the paint by a queue that rasterizes a few at a time (the rest wait, as placeholders), so the page answers between two.

/** The size an SVG is painted at, whole (`w` x `h`, the size of the box it fills before a crop) and the power of two it is scaled down by (`step`: 0 is the box as it is). */
export interface RasterSize {
  w: number;
  h: number;
  step: number;
}

/**
 * The size of the bitmap of an SVG whose box is `boxW` x `boxH` px, shown in a view of `viewW` x `viewH`: the box itself when its pixels are within the view and `MAX_SVG_RASTER_PX`, else the box
 * halved (each side) until they are, so a box much larger than the view is a bitmap of the view's size, scaled up by the page. The box is never taken as more than a bitmap needs: at least 1 x 1.
 */
export function rasterSize(boxW: number, boxH: number, viewW: number, viewH: number, max: number = MAX_SVG_RASTER_PX): RasterSize {
  const limit = Math.max(1, Math.min(max, viewW * viewH));
  let step = 0;
  while (boxW * boxH > limit * 4 ** step && step < 64) step++;
  const scale = 2 ** -step;
  return { w: Math.max(1, Math.round(boxW * scale)), h: Math.max(1, Math.round(boxH * scale)), step };
}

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

/** What the cache holds in bytes (the pixels of each bitmap at four bytes, and its data URL): about two views of the largest size. */
export const MAX_RASTER_CACHE_BYTES = 64 * 1024 * 1024;

/** The most SVGs painted at once (the others wait in the queue). */
export const MAX_CONCURRENT_RASTERS = 2;

/** The most SVGs waiting to be painted: past it the oldest wait is dropped, and asked again by the next render if it is still in view. */
export const MAX_QUEUED_RASTERS = 32;

/** What a lookup finds: the bitmap (`stale`: of another size, shown until the one asked for is painted), or that it is being painted, or that it cannot be. */
export type RasterState = { state: 'ready'; url: string; stale: boolean } | { state: 'pending' } | { state: 'failed' };

interface Entry {
  url: string | undefined;
  bytes: number;
  hash: string;
}

const keyOf = (hash: string, size: RasterSize): string => `${hash}:${size.w}x${size.h}`;

/** The bitmaps of the SVGs, by (content hash, size), painted by `rasterize` through a queue, the least recently used dropped past `limit` bytes. */
export class SvgRasters {
  private readonly entries = new Map<string, Entry>();
  private readonly waiting = new Map<string, { src: string; size: RasterSize; hash: string }>();
  private readonly listeners = new Set<() => void>();
  private readonly inflight = new Set<string>();
  private bytes = 0;
  /** How many SVGs have been painted (a bitmap made, whatever happened to it after): what a test counts to see that a move paints none. */
  painted = 0;

  constructor(
    private readonly rasterize: Rasterize = browserRasterize,
    private readonly limit: number = MAX_RASTER_CACHE_BYTES,
    private readonly concurrent: number = MAX_CONCURRENT_RASTERS,
    private readonly queued: number = MAX_QUEUED_RASTERS
  ) {}

  /** Calls `fn` when a bitmap is ready or has failed (the overlay draws again); returns what stops it. */
  on(fn: () => void): () => void {
    this.listeners.add(fn);
    return () => this.listeners.delete(fn);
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
      // (past the bound the oldest wait goes: the render that still shows it asks again)
      if (this.waiting.size > this.queued) this.waiting.delete(this.waiting.keys().next().value as string);
      this.pump();
    }
    let other: string | undefined;
    for (const e of this.entries.values()) if (e.hash === hash && e.url !== undefined) other = e.url;
    return other === undefined ? { state: 'pending' } : { state: 'ready', url: other, stale: true };
  }

  get size(): number {
    return this.entries.size;
  }

  get cached(): number {
    return this.bytes;
  }

  private pump(): void {
    while (this.inflight.size < this.concurrent && this.waiting.size > 0) {
      const [key, job] = this.waiting.entries().next().value as [string, { src: string; size: RasterSize; hash: string }];
      this.waiting.delete(key);
      this.inflight.add(key);
      this.painted++;
      void this.rasterize(job.src, job.size.w, job.size.h)
        .catch(() => undefined)
        .then((url) => {
          this.inflight.delete(key);
          this.store(key, job.hash, job.size, url);
          this.pump();
          for (const fn of this.listeners) fn();
        });
    }
  }

  private store(key: string, hash: string, size: RasterSize, url: string | undefined): void {
    const bytes = size.w * size.h * 4 + (url?.length ?? 0);
    this.entries.set(key, { url, bytes, hash });
    this.bytes += bytes;
    // (the least recently used go first; the bitmap just made stays whatever its size)
    for (const [k, e] of this.entries) {
      if (this.bytes <= this.limit || k === key) break;
      this.entries.delete(k);
      this.bytes -= e.bytes;
    }
  }
}
