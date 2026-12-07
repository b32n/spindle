import { MAX_SVG_RASTER_PX } from '@b32nio/spindle-shared';
import { MAX_CONCURRENT_RASTERS, MAX_QUEUED_RASTERS, MAX_RASTER_CACHE_BYTES, SvgRasters, browserRasterize, rasterSize, type RasterSize, type Rasterize } from './svgRaster';

/** A rasterizer whose results the test releases one at a time (`release`), and that records what it was asked. */
function manual() {
  const asked: Array<[string, number, number]> = [];
  const pending: Array<(url: string | undefined) => void> = [];
  const rasterize: Rasterize = (src, w, h) => {
    asked.push([src, w, h]);
    return new Promise((resolve) => pending.push(resolve));
  };
  const release = async (url: string | null = 'data:image/png;base64,AA=='): Promise<void> => {
    (pending.shift() as (u: string | undefined) => void)(url ?? undefined);
    await new Promise((r) => setTimeout(r, 0));
  };
  return { asked, pending, rasterize, release };
}
const size = (w: number, h: number, step = 0): RasterSize => ({ w, h, step });

describe('rasterSize: the bitmap an SVG is painted into, in powers of two, never more than the view or the bound', () => {
  it('is the box itself while its pixels are within the view and the bound', () => {
    expect(rasterSize(300, 200, 1200, 800)).toEqual({ w: 300, h: 200, step: 0 });
    expect(rasterSize(1200, 800, 1200, 800)).toEqual({ w: 1200, h: 800, step: 0 });
    expect(MAX_SVG_RASTER_PX).toBe(1_500_000);
    expect(rasterSize(1500, 1000, 3000, 2000)).toEqual({ w: 1500, h: 1000, step: 0 });
  });

  it('halves each side until the pixels fit the view: a box much larger than the view is a bitmap the size of the view or less', () => {
    expect(rasterSize(2400, 1600, 1200, 800)).toEqual({ w: 1200, h: 800, step: 1 });
    expect(rasterSize(2401, 1600, 1200, 800)).toEqual({ w: 600, h: 400, step: 2 });
    expect(rasterSize(30_000_000, 30_000_000, 1200, 800)).toMatchObject({ step: 15 });
    expect(rasterSize(4000, 3000, 4000, 3000)).toEqual({ w: 1000, h: 750, step: 2 });
    // the bound applies in a view larger than it, and is an argument
    expect(rasterSize(4000, 3000, 8000, 6000)).toEqual({ w: 1000, h: 750, step: 2 });
    expect(rasterSize(100, 100, 8000, 6000, 2500)).toEqual({ w: 50, h: 50, step: 1 });
  });

  it('is at least one pixel each way, and ends for a box or a view that is not a number', () => {
    expect(rasterSize(0.2, 0.3, 1200, 800)).toEqual({ w: 1, h: 1, step: 0 });
    expect(rasterSize(500, 500, 0, 0)).toMatchObject({ w: 1, h: 1 });
    expect(rasterSize(Infinity, 1, 1200, 800).step).toBe(64);
    expect(rasterSize(Number.NaN, 1, 1200, 800)).toMatchObject({ step: 0 });
  });

  it('is deterministic over seeded large boxes: the pixels are within the limit, the aspect is kept, and the step is the smallest that fits', () => {
    let seed = 20_261_207;
    const next = (): number => ((seed = (Math.imul(seed, 1_103_515_245) + 12_345) >>> 0) / 2 ** 32);
    for (let i = 0; i < 400; i++) {
      const w = Math.floor(next() * 30_000_000) + 1;
      const h = Math.floor(next() * 30_000_000) + 1;
      const vw = Math.floor(next() * 3000) + 100;
      const vh = Math.floor(next() * 2000) + 100;
      const r = rasterSize(w, h, vw, vh);
      const limit = Math.min(MAX_SVG_RASTER_PX, vw * vh);
      expect(r.w * r.h).toBeLessThanOrEqual(limit * 1.01 + r.w + r.h);
      expect(w * h * 4 ** -r.step).toBeLessThanOrEqual(limit);
      if (r.step > 0) expect(w * h * 4 ** -(r.step - 1)).toBeGreaterThan(limit);
      expect(rasterSize(w, h, vw, vh)).toEqual(r);
    }
  });
});

describe('SvgRasters: each SVG is painted once for each picture and size, then drawn from the bitmap', () => {
  it('queues the first lookup, shows a placeholder state until the bitmap is made, and tells its listeners; the second lookup of the same picture and size paints nothing', async () => {
    const m = manual();
    const rasters = new SvgRasters(m.rasterize);
    const told = jest.fn();
    const off = rasters.on(told);
    expect(rasters.lookup('h1', 'data:svg1', size(300, 200))).toEqual({ state: 'pending' });
    expect(rasters.lookup('h1', 'data:svg1', size(300, 200))).toEqual({ state: 'pending' });
    expect(m.asked).toEqual([['data:svg1', 300, 200]]);
    await m.release('data:image/png;base64,QQ==');
    expect(told).toHaveBeenCalledTimes(1);
    expect(rasters.lookup('h1', 'data:svg1', size(300, 200))).toEqual({ state: 'ready', url: 'data:image/png;base64,QQ==', stale: false });
    // scrolling, or a move, or a hundred more objects that name the part, all look it up again: nothing is painted
    for (let i = 0; i < 100; i++) rasters.lookup('h1', 'data:svg1', size(300, 200));
    expect(rasters.painted).toBe(1);
    expect(m.asked).toHaveLength(1);
    expect(rasters.size).toBe(1);
    off();
    await (async () => {
      rasters.lookup('h2', 'data:svg2', size(10, 10));
      await m.release();
    })();
    expect(told).toHaveBeenCalledTimes(1);
  });

  it('paints again, once, when the size (the power of two the box falls in) changes, and shows the bitmap of the old size until the new one is made', async () => {
    const m = manual();
    const rasters = new SvgRasters(m.rasterize);
    rasters.lookup('h', 's', size(300, 200));
    await m.release('data:A');
    expect(rasters.lookup('h', 's', size(150, 100, 1))).toEqual({ state: 'ready', url: 'data:A', stale: true });
    expect(rasters.lookup('h', 's', size(150, 100, 1))).toEqual({ state: 'ready', url: 'data:A', stale: true });
    expect(m.asked).toEqual([['s', 300, 200], ['s', 150, 100]]);
    await m.release('data:B');
    expect(rasters.lookup('h', 's', size(150, 100, 1))).toEqual({ state: 'ready', url: 'data:B', stale: false });
    expect(rasters.lookup('h', 's', size(300, 200))).toEqual({ state: 'ready', url: 'data:A', stale: false });
    expect(rasters.painted).toBe(2);
    // another picture has no stale bitmap of this one's
    expect(rasters.lookup('other', 's2', size(150, 100, 1))).toEqual({ state: 'pending' });
  });

  it('paints at most two at a time (the cap is an argument) and keeps the rest waiting, in order, as placeholders', async () => {
    const m = manual();
    expect(MAX_CONCURRENT_RASTERS).toBe(2);
    const rasters = new SvgRasters(m.rasterize);
    for (let i = 0; i < 5; i++) expect(rasters.lookup(`h${i}`, `s${i}`, size(10, 10))).toEqual({ state: 'pending' });
    expect(m.asked.map((a) => a[0])).toEqual(['s0', 's1']);
    await m.release();
    expect(m.asked.map((a) => a[0])).toEqual(['s0', 's1', 's2']);
    await m.release();
    await m.release();
    expect(m.asked.map((a) => a[0])).toEqual(['s0', 's1', 's2', 's3', 's4']);
    expect(m.pending.length).toBeLessThanOrEqual(MAX_CONCURRENT_RASTERS);
    const one = manual();
    const single = new SvgRasters(one.rasterize, MAX_RASTER_CACHE_BYTES, 1);
    single.lookup('a', 'sa', size(1, 1));
    single.lookup('b', 'sb', size(1, 1));
    expect(one.asked).toHaveLength(1);
  });

  it('drops the oldest wait past the queue bound, and paints it when a later render asks for it again', async () => {
    const m = manual();
    expect(MAX_QUEUED_RASTERS).toBe(32);
    const rasters = new SvgRasters(m.rasterize, MAX_RASTER_CACHE_BYTES, 1, 3);
    for (let i = 0; i < 6; i++) rasters.lookup(`h${i}`, `s${i}`, size(10, 10));
    // (s0 is being painted; s1 was dropped by s4 and s2 by s5: s3, s4, s5 wait)
    expect(m.asked.map((a) => a[0])).toEqual(['s0']);
    await m.release();
    expect(m.asked.map((a) => a[0])).toEqual(['s0', 's3']);
    await m.release();
    await m.release();
    await m.release();
    expect(m.asked.map((a) => a[0])).toEqual(['s0', 's3', 's4', 's5']);
    expect(rasters.lookup('h1', 's1', size(10, 10))).toEqual({ state: 'pending' });
    expect(m.asked.map((a) => a[0])).toEqual(['s0', 's3', 's4', 's5', 's1']);
  });

  it('keeps what could not be painted as failed (a rasterizer that gives nothing or throws), and does not paint it again', async () => {
    const m = manual();
    const rasters = new SvgRasters(m.rasterize);
    rasters.lookup('h', 's', size(10, 10));
    await m.release(null);
    expect(rasters.lookup('h', 's', size(10, 10))).toEqual({ state: 'failed' });
    const throwing = new SvgRasters(() => Promise.reject(new Error('no canvas')));
    throwing.lookup('h', 's', size(10, 10));
    await new Promise((r) => setTimeout(r, 0));
    expect(throwing.lookup('h', 's', size(10, 10))).toEqual({ state: 'failed' });
    expect(throwing.painted).toBe(1);
    // a failure is no stale bitmap for another size
    expect(throwing.lookup('h', 's', size(5, 5, 1))).toEqual({ state: 'pending' });
  });

  it('is bounded by bytes: the least recently used bitmap goes first, a lookup keeps one, and the bitmap just made stays whatever its size', async () => {
    const m = manual();
    // each bitmap of 10 x 10 is 400 bytes of pixels and 3 of its URL
    const rasters = new SvgRasters(m.rasterize, 1000, 1);
    for (const h of ['a', 'b']) {
      rasters.lookup(h, `s${h}`, size(10, 10));
      await m.release('abc');
    }
    expect(rasters.size).toBe(2);
    expect(rasters.cached).toBe(806);
    // 'a' is used again, so 'b' is the oldest when 'c' arrives
    expect(rasters.lookup('a', 'sa', size(10, 10))).toMatchObject({ state: 'ready' });
    rasters.lookup('c', 'sc', size(10, 10));
    await m.release('abc');
    expect(rasters.size).toBe(2);
    expect(rasters.lookup('b', 'sb', size(10, 10))).toEqual({ state: 'pending' });
    await m.release('abc');
    // (b made again is the newest, and the oldest, a, goes)
    expect(rasters.lookup('c', 'sc', size(10, 10))).toMatchObject({ state: 'ready', stale: false });
    expect(rasters.lookup('b', 'sb', size(10, 10))).toMatchObject({ state: 'ready', stale: false });
    expect(rasters.size).toBe(2);
    // one bitmap over the bound by itself stays, alone
    const big = new SvgRasters(m.rasterize, 100, 1);
    big.lookup('x', 'sx', size(100, 100));
    await m.release('abc');
    expect(big.size).toBe(1);
    expect(big.cached).toBe(40_003);
    expect(MAX_RASTER_CACHE_BYTES).toBe(64 * 1024 * 1024);
  });
});

describe('browserRasterize: the SVG is an image source, drawn once into a canvas', () => {
  const realImage = (globalThis as { Image?: unknown }).Image;
  const realDocument = (globalThis as { document?: unknown }).document;
  afterEach(() => {
    (globalThis as { Image?: unknown }).Image = realImage;
    (globalThis as { document?: unknown }).document = realDocument;
  });

  function fake(over: { decode?: () => Promise<void>; ctx?: unknown } = {}) {
    const calls: unknown[][] = [];
    const canvas = { width: 0, height: 0, getContext: () => (over.ctx === undefined ? { drawImage: (...a: unknown[]) => calls.push(a) } : over.ctx), toDataURL: (type: string) => `data:${type};base64,UE5H` };
    const images: Array<{ src: string }> = [];
    (globalThis as { Image?: unknown }).Image = class {
      src = '';
      constructor() {
        images.push(this);
      }
      decode = over.decode ?? (() => Promise.resolve());
    };
    (globalThis as { document?: unknown }).document = { createElement: (tag: string) => (tag === 'canvas' ? canvas : undefined) };
    return { calls, canvas, images };
  }

  it('loads the data URL as an image, decodes it, and draws it at the size into a canvas of that size; the PNG of the canvas is the bitmap', async () => {
    const f = fake();
    await expect(browserRasterize('data:image/svg+xml;base64,AAAA', 120, 80)).resolves.toBe('data:image/png;base64,UE5H');
    expect(f.images.map((i) => i.src)).toEqual(['data:image/svg+xml;base64,AAAA']);
    expect([f.canvas.width, f.canvas.height]).toEqual([120, 80]);
    expect(f.calls[0].slice(1)).toEqual([0, 0, 120, 80]);
  });

  it('is nothing when the image cannot be decoded or the canvas has no 2D context', async () => {
    fake({ decode: () => Promise.reject(new Error('bad image')) });
    await expect(browserRasterize('data:x', 1, 1)).resolves.toBeUndefined();
    fake({ ctx: null });
    await expect(browserRasterize('data:x', 1, 1)).resolves.toBeUndefined();
  });
});
