import { MAX_SVG_RASTER_PX, svgIsDrawable, svgOverBudget } from '@b32nio/spindle-shared';
import { ENTRY_OVERHEAD, fitSteps, keyOf, MAX_CONCURRENT_RASTERS, MAX_RASTER_CACHE_BYTES, scaledSize, SvgRasters, browserRasterize, rasterSize, whenIdle, WARM_UP_SIZE, WARM_UP_SVG, WARM_UP_TIMEOUT_MS, type RasterSize, type Rasterize, type Want } from './svgRaster';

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

describe('rasterSize: the bitmap an SVG is painted into, never more than the view or the bound, its longer side at a bucket', () => {
  it('is the box itself while it is under 16 px, and while its pixels are within the view and the bound its longer side is the bucket at or under it (4.4% apart), the aspect kept', () => {
    expect(rasterSize(10, 6, 1200, 800)).toEqual({ w: 10, h: 6, step: 0 });
    expect(rasterSize(15.4, 3, 1200, 800)).toEqual({ w: 15, h: 3, step: 0 });
    expect(rasterSize(16, 16, 1200, 800)).toEqual({ w: 16, h: 16, step: 0 });
    expect(rasterSize(300, 200, 1200, 800)).toEqual({ w: 291, h: 194, step: 0 });
    expect(rasterSize(600, 400, 1200, 800)).toEqual({ w: 583, h: 389, step: 0 });
    expect(MAX_SVG_RASTER_PX).toBe(400_000);
    // a box over the bound (0.4 MP) is halved: 1200 x 800 and 1500 x 1000 are bitmaps of a quarter of their pixels, shown scaled up
    expect(rasterSize(1200, 800, 1200, 800)).toEqual({ w: 583, h: 389, step: 1 });
    expect(rasterSize(1500, 1000, 3000, 2000)).toEqual({ w: 724, h: 483, step: 1 });
    expect(rasterSize(800, 500, 1200, 800)).toEqual({ w: 789, h: 493, step: 0 });
  });

  it('halves each side until the pixels fit the view: a box much larger than the view is a bitmap the size of the view or less', () => {
    expect(rasterSize(2400, 1600, 1200, 800)).toEqual({ w: 583, h: 389, step: 2 });
    expect(rasterSize(2401, 1600, 1200, 800)).toEqual({ w: 583, h: 389, step: 2 });
    expect(rasterSize(30_000_000, 30_000_000, 1200, 800)).toMatchObject({ step: 16 });
    expect(rasterSize(4000, 3000, 4000, 3000)).toEqual({ w: 490, h: 368, step: 3 });
    // the bound applies in a view larger than it, and is an argument
    expect(rasterSize(4000, 3000, 8000, 6000)).toEqual({ w: 490, h: 368, step: 3 });
    expect(rasterSize(100, 100, 8000, 6000, 2500)).toEqual({ w: 49, h: 49, step: 1 });
  });

  it('is at least one pixel each way, and ends for a box or a view that is not a number', () => {
    expect(rasterSize(0.2, 0.3, 1200, 800)).toEqual({ w: 1, h: 1, step: 0 });
    expect(rasterSize(500, 500, 0, 0)).toMatchObject({ w: 1, h: 1 });
    expect(rasterSize(Infinity, 1, 1200, 800).step).toBe(64);
    expect(rasterSize(Number.NaN, 1, 1200, 800)).toMatchObject({ step: 0 });
  });

  it('gives a drag a handful of sizes and not one for each pixel: the widths of 600 to 660 px (a box within the bound) fall in at most three buckets', () => {
    const widths = new Set<number>();
    for (let w = 600; w <= 660; w++) widths.add(rasterSize(w, w * 0.6, 3000, 2000).w);
    expect(widths.size).toBeLessThanOrEqual(3);
    expect([...widths].every((w) => w <= 660 && w >= 600 * 0.95)).toBe(true);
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

describe('scaledSize and fitSteps: a view that does not fit the cache is taken down together, to the same sizes at every render', () => {
  const want = (hash: string, w: number, h: number): Want => ({ hash, size: size(w, h) });

  it('is the size itself for no halving, and halves each side (the longer at its bucket, the aspect kept, the steps counted) for more, down to one pixel', () => {
    const base = size(291, 194);
    expect(scaledSize(base, 0)).toBe(base);
    expect(scaledSize(base, 1)).toEqual({ w: 139, h: 93, step: 1 });
    expect(scaledSize(base, 3)).toEqual({ w: 34, h: 23, step: 3 });
    expect(scaledSize(size(2, 1), 5)).toEqual({ w: 1, h: 1, step: 5 });
  });

  it('is 0 while what the view needs, each distinct picture and size once at four bytes a pixel, is within the limit', () => {
    expect(fitSteps([], 0)).toBe(0);
    expect(fitSteps([want('a', 100, 100), want('a', 100, 100), want('a', 100, 100)], 40_000)).toBe(0);
    // a second size of the same picture, or another picture, is another bitmap
    expect(fitSteps([want('a', 100, 100), want('a', 90, 90)], 40_000)).toBe(1);
    expect(fitSteps([want('a', 100, 100), want('b', 100, 100)], 40_000)).toBe(1);
  });

  it('is the smallest halving that fits, the same for every picture, and at most 16 for a limit nothing fits', () => {
    const wants = Array.from({ length: 64 }, (_, i) => want(`h${i}`, 1000, 600));
    // 64 bitmaps of 1000 x 600 are 153.6 MB: halved once 38.4 MB, twice 9.6 MB
    expect(fitSteps(wants, MAX_RASTER_CACHE_BYTES)).toBe(1);
    expect(fitSteps(wants, 10_000_000)).toBe(2);
    expect(fitSteps(wants, 1000)).toBe(9);
    expect(fitSteps(wants, 0)).toBe(16);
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

  it('paints again, once, when the size (the bucket the box falls in) changes, and shows the bitmap of the old size until the new one is made', async () => {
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
    // and it costs what an entry costs, not a bitmap
    expect(throwing.cached).toBe(ENTRY_OVERHEAD);
  });

  it('charges what an entry retains (its data URL and the fixed overhead, not a decoded bitmap), and drops the least recently used first, never the bitmap just made', async () => {
    const m = manual();
    // each entry is 3 characters of URL and the overhead
    const entry = ENTRY_OVERHEAD + 3;
    const rasters = new SvgRasters(m.rasterize, entry * 2, 1);
    for (const h of ['a', 'b']) {
      rasters.lookup(h, `s${h}`, size(1000, 1000));
      await m.release('abc');
    }
    expect(rasters.size).toBe(2);
    expect(rasters.cached).toBe(entry * 2);
    // 'a' is used again, so 'b' is the oldest when 'c' arrives
    expect(rasters.lookup('a', 'sa', size(1000, 1000))).toMatchObject({ state: 'ready' });
    rasters.lookup('c', 'sc', size(1000, 1000));
    await m.release('abc');
    expect(rasters.size).toBe(2);
    expect(rasters.lookup('b', 'sb', size(1000, 1000))).toEqual({ state: 'pending' });
    await m.release('abc');
    // (b made again is the newest, and the oldest, a, goes)
    expect(rasters.lookup('c', 'sc', size(1000, 1000))).toMatchObject({ state: 'ready', stale: false });
    expect(rasters.lookup('b', 'sb', size(1000, 1000))).toMatchObject({ state: 'ready', stale: false });
    expect(rasters.size).toBe(2);
    // one bitmap over the bound by itself stays, alone
    const big = new SvgRasters(m.rasterize, 100, 1);
    big.lookup('x', 'sx', size(100, 100));
    await m.release('abc');
    expect(big.size).toBe(1);
    expect(big.cached).toBe(entry);
    expect(MAX_RASTER_CACHE_BYTES).toBe(64 * 1024 * 1024);
  });

  it('drops the bitmap of another size that is shown meanwhile when it is evicted: no stale bitmap of an entry that is gone', async () => {
    const m = manual();
    const entry = ENTRY_OVERHEAD + 3;
    const rasters = new SvgRasters(m.rasterize, entry, 1);
    rasters.lookup('h', 's', size(100, 100));
    await m.release('abc');
    expect(rasters.lookup('h', 's', size(50, 50, 1))).toMatchObject({ state: 'ready', stale: true });
    await m.release('def');
    // (the bitmap of 50 x 50 is made and the one of 100 x 100, the oldest, goes: the newest is the one found by hash)
    expect(rasters.lookup('h', 's', size(25, 25, 2))).toEqual({ state: 'ready', url: 'def', stale: true });
    rasters.lookup('g', 'sg', size(10, 10));
    // (the bitmap of 25 x 25 that was asked for is made, then g's: each leaves only the newest, and h has none now)
    await m.release('ghi');
    expect(rasters.lookup('h', 's', size(25, 25, 2))).toEqual({ state: 'ready', url: 'ghi', stale: false });
    await m.release('jkl');
    expect(rasters.lookup('h', 's', size(7, 7, 3))).toEqual({ state: 'pending' });
  });
});

/** A rasterizer that gives a bitmap of the size asked for at once (a data URL that says what it is), counting each. */
function instant() {
  let made = 0;
  const rasterize: Rasterize = (src, w, h) => {
    made++;
    return Promise.resolve(`data:png;${src}:${w}x${h}`);
  };
  return { rasterize, made: () => made };
}
const settle = (): Promise<void> => new Promise((r) => setTimeout(r, 0));

/** One render of an overlay that shows `wants`: the plan, then the lookups at the planned sizes (what `ObjectOverlay` does). Returns what each shows. */
function render(rasters: SvgRasters, wants: readonly Want[]): string[] {
  const extra = rasters.plan(wants);
  return wants.map((w) => {
    const found = rasters.lookup(w.hash, `src-${w.hash}`, scaledSize(w.size, extra));
    return found.state === 'ready' ? (found.stale ? 'stale' : 'ready') : found.state;
  });
}

describe('SvgRasters: a view larger than the cache settles, and a view that changes drops what it no longer shows', () => {
  it.each([64, 200])('paints each of %i distinct pictures in view exactly once however many times the view is drawn, at a size that fits the cache, and then paints nothing', async (n) => {
    const m = instant();
    const rasters = new SvgRasters(m.rasterize);
    // each is 1000 x 600 px: 2.4 MB decoded; the 64 are 153 MB and the 200 are 480 MB, past the 64 MiB the cache holds
    const wants = Array.from({ length: n }, (_, i) => ({ hash: `h${i}`, size: size(1000, 600) }));
    const painted: number[] = [];
    for (let r = 0; r < 60; r++) {
      render(rasters, wants);
      await settle();
      painted.push(rasters.painted);
    }
    expect(rasters.painted).toBe(n);
    expect(m.made()).toBe(n);
    // (all the paints are made in the first renders and none after)
    expect(painted[painted.length - 1]).toBe(n);
    expect(painted.filter((p) => p !== n).length).toBeLessThan(n);
    expect(render(rasters, wants).every((s) => s === 'ready')).toBe(true);
    expect(rasters.size).toBe(n);
    const extra = rasters.plan(wants);
    expect(extra).toBeGreaterThan(0);
    // the sizes are the planned ones, the same every render
    expect(rasters.lookup('h0', 'x', scaledSize(wants[0].size, extra))).toMatchObject({ state: 'ready', stale: false });
    for (let r = 0; r < 500; r++) render(rasters, wants);
    await settle();
    expect(rasters.painted).toBe(n);
  });

  it('paints each once even when the bitmaps made are far past the limit (one entry is already over it): what the render shows is never evicted for another', async () => {
    const m = instant();
    const rasters = new SvgRasters(m.rasterize, 1000);
    const wants = Array.from({ length: 64 }, (_, i) => ({ hash: `h${i}`, size: size(1000, 600) }));
    for (let r = 0; r < 200; r++) {
      render(rasters, wants);
      await settle();
    }
    expect(rasters.painted).toBe(64);
    expect(rasters.size).toBe(64);
    expect(rasters.cached).toBeGreaterThan(1000);
    expect(render(rasters, wants).every((s) => s === 'ready')).toBe(true);
  });

  it('evicts what the render does not show before anything it shows: pictures that scrolled out go first', async () => {
    const m = instant();
    const entry = (w: number, h: number): number => ENTRY_OVERHEAD + `data:png;src-hX:${w}x${h}`.length - 1;
    // room for three bitmaps
    const rasters = new SvgRasters(m.rasterize, entry(10, 10) * 3 + 10);
    const view = (...names: string[]): Want[] => names.map((hash) => ({ hash, size: size(10, 10) }));
    render(rasters, view('a', 'b', 'c'));
    await settle();
    expect(rasters.size).toBe(3);
    // a and b scroll out, d and e scroll in: a and b go, c stays
    render(rasters, view('c', 'd', 'e'));
    await settle();
    expect(rasters.size).toBe(3);
    expect(render(rasters, view('c', 'd', 'e'))).toEqual(['ready', 'ready', 'ready']);
    expect(render(rasters, view('a'))).toEqual(['pending']);
    await settle();
    expect(rasters.painted).toBe(6);
  });

  it('drops the jobs that wait for a size no longer asked for: a drag that asks for five sizes paints the one it ends at, with the two in flight', async () => {
    const m = manual();
    const rasters = new SvgRasters(m.rasterize, MAX_RASTER_CACHE_BYTES, 2);
    for (const w of [100, 110, 120, 130, 140]) {
      rasters.plan([{ hash: 'h', size: size(w, w) }]);
      rasters.lookup('h', 's', size(w, w));
    }
    // (100 and 110 are in flight, and 120, 130 were dropped by the plans that followed them; 140 waits)
    expect(m.asked.map((a) => a[1])).toEqual([100, 110]);
    await m.release();
    expect(m.asked.map((a) => a[1])).toEqual([100, 110, 140]);
    await m.release();
    await m.release();
    expect(rasters.painted).toBe(3);
    expect(rasters.lookup('h', 's', size(140, 140))).toMatchObject({ state: 'ready', stale: false });
  });

  it('drops the jobs of objects that left the view, and keeps those of two sizes of one picture when both are shown', async () => {
    const m = manual();
    const rasters = new SvgRasters(m.rasterize, MAX_RASTER_CACHE_BYTES, 1);
    const wants = [{ hash: 'a', size: size(10, 10) }, { hash: 'b', size: size(20, 20) }, { hash: 'b', size: size(30, 30) }];
    rasters.plan(wants);
    for (const w of wants) rasters.lookup(w.hash, `s${w.hash}`, w.size);
    expect(m.asked.map((a) => [a[1]])).toEqual([[10]]);
    // the view scrolls: only b at 30 stays
    rasters.plan([wants[2]]);
    await m.release();
    expect(m.asked.map((a) => a[1])).toEqual([10, 30]);
    await m.release();
    expect(rasters.painted).toBe(2);
    expect(keyOf('b', size(30, 30))).toBe('b:30x30');
  });

  it('finds the bitmap of another size by its part, not by a scan of the cache: 200 objects on a cache of 3,000 entries iterate none of it', async () => {
    const m = instant();
    const rasters = new SvgRasters(m.rasterize, Number.MAX_SAFE_INTEGER, 2);
    for (let i = 0; i < 3000; i++) rasters.lookup(`h${i % 300}`, 's', size(10 + Math.floor(i / 300), 10));
    await settle();
    expect(rasters.size).toBe(3000);
    const entries = (rasters as unknown as { entries: Map<string, unknown> }).entries;
    const spies = [jest.spyOn(entries, 'values'), jest.spyOn(entries, 'keys'), jest.spyOn(entries, 'entries'), jest.spyOn(entries, 'forEach'), jest.spyOn(entries, Symbol.iterator)];
    let stale = 0;
    let ready = 0;
    for (let i = 0; i < 200; i++) {
      // a size the cache does not hold of a picture it holds, and a size it does hold
      if ((rasters.lookup(`h${i}`, 's', size(999, 9)) as { stale?: boolean }).stale === true) stale++;
      if (rasters.lookup(`h${i}`, 's', size(10, 10)).state === 'ready') ready++;
    }
    expect([stale, ready]).toEqual([200, 200]);
    expect(spies.map((spy) => spy.mock.calls.length)).toEqual([0, 0, 0, 0, 0]);
    spies.forEach((spy) => spy.mockRestore());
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

describe('SvgRasters.warmUp: one picture of the size of a chart with long arcs, a clip and a polyline, painted once through the queue when the page is idle', () => {
  const later = () => new Promise((r) => setTimeout(r, 0));
  const idle = () => {
    let run: (() => void) | undefined;
    return { schedule: (fn: () => void) => void (run = fn), fire: () => (run as () => void)() };
  };

  it('paints the picture (arcs, a clip of one path, a polyline) once at `WARM_UP_SIZE` when the schedule runs it, not before, is not counted as a painted SVG, and settles', async () => {
    const m = manual();
    const rasters = new SvgRasters(m.rasterize);
    const when = idle();
    const done = rasters.warmUp(when.schedule);
    expect(m.asked).toEqual([]);
    when.fire();
    expect(m.asked).toEqual([[WARM_UP_SVG, WARM_UP_SIZE.w, WARM_UP_SIZE.h]]);
    await m.release();
    await done;
    expect(rasters.painted).toBe(0);
    expect(rasters.size).toBe(0);
    const svg = decodeURIComponent(WARM_UP_SVG.split(',')[1]);
    expect(svg).toMatch(/<clipPath[^>]*><path /);
    expect(svg).toMatch(/A225 225 /);
    expect(svg).toMatch(/<polyline points="(\d+,\d+ ){106}\d+,\d+"/);
  });

  it('pins the fix: 400 x 250 px painted from an 800 x 500 picture of two long arcs, a clip of one path, a clip of circles and a polyline of 107 points', () => {
    expect(WARM_UP_SIZE).toEqual({ w: 400, h: 250 });
    const svg = decodeURIComponent(WARM_UP_SVG.split(',')[1]);
    expect(svg).toContain('viewBox="0 0 800 500"');
    expect(svg.match(/A225 225 0 0 1 /g)).toHaveLength(2);
    expect(svg.match(/<clipPath[^>]*><path [^>]*\/><\/clipPath>/g)).toHaveLength(1);
    expect(svg.match(/<clipPath[^>]*>(<circle [^>]*\/>)+<\/clipPath>/g)).toHaveLength(1);
    expect(svg.match(/<polyline points="([^"]*)"/)?.[1].split(' ')).toHaveLength(107);
  });

  it('is drawable and not over the paint budget at its own raster size, so a change of the weights that refuses it fails here', () => {
    const svg = decodeURIComponent(WARM_UP_SVG.split(',')[1]);
    const stats = { elements: 0, weight: 0 };
    expect(svgIsDrawable(svg, {}, stats)).toBe(true);
    expect(stats.elements).toBe(13);
    expect(stats.weight).toBeCloseTo(170.475, 3);
    expect(svgOverBudget(stats.weight, WARM_UP_SIZE.w * WARM_UP_SIZE.h)).toBe(false);
  });

  it('is once for a rasteriser: a second ask schedules nothing', async () => {
    const rasters = new SvgRasters(() => Promise.resolve(undefined));
    let scheduled = 0;
    await Promise.all([rasters.warmUp((fn) => (scheduled++, fn())), rasters.warmUp((fn) => (scheduled++, fn()))]);
    expect(scheduled).toBe(1);
  });

  it('a paint asked for while it runs waits for it, and starts when it is done', async () => {
    const m = manual();
    const rasters = new SvgRasters(m.rasterize);
    const when = idle();
    void rasters.warmUp(when.schedule);
    when.fire();
    expect(rasters.lookup('a', 'src-a', size(40, 30))).toEqual({ state: 'pending' });
    expect(m.asked.map((a) => a[0])).toEqual([WARM_UP_SVG]);
    await m.release();
    expect(m.asked.map((a) => a[0])).toEqual([WARM_UP_SVG, 'src-a']);
    expect(rasters.painted).toBe(1);
  });

  it('counts against the cap: it waits for a place when the paints in flight fill it, and no other paint starts while it runs', async () => {
    const m = manual();
    const rasters = new SvgRasters(m.rasterize, undefined, 2);
    rasters.lookup('a', 'src-a', size(40, 30));
    rasters.lookup('b', 'src-b', size(40, 30));
    const when = idle();
    void rasters.warmUp(when.schedule);
    when.fire();
    expect(m.asked.map((a) => a[0])).toEqual(['src-a', 'src-b']);
    await m.release();
    // a place is free: the warm-up takes it before the paint that waits
    rasters.lookup('c', 'src-c', size(40, 30));
    expect(m.asked.map((a) => a[0])).toEqual(['src-a', 'src-b', WARM_UP_SVG]);
    // (b finishes, and c still waits: the warm-up has the queue)
    await m.release();
    expect(m.asked.map((a) => a[0])).toEqual(['src-a', 'src-b', WARM_UP_SVG]);
    await m.release();
    expect(m.asked.map((a) => a[0])).toEqual(['src-a', 'src-b', WARM_UP_SVG, 'src-c']);
  });

  it('settles, and never blocks a later paint, when the paint fails, is refused or throws', async () => {
    for (const rasterize of [() => Promise.reject(new Error('no canvas')), () => Promise.resolve(undefined), () => { throw new Error('sync'); }] as Rasterize[]) {
      const painted: string[] = [];
      const rasters = new SvgRasters((src, w, h) => (src === WARM_UP_SVG ? rasterize(src, w, h) : (painted.push(src), Promise.resolve('data:image/png;base64,AA=='))));
      const when = idle();
      const done = rasters.warmUp(when.schedule);
      when.fire();
      rasters.lookup('a', 'src-a', size(40, 30));
      await expect(done).resolves.toBeUndefined();
      await later();
      expect(painted).toEqual(['src-a']);
      expect(rasters.lookup('a', 'src-a', size(40, 30)).state).toBe('ready');
    }
  });

  describe('a warm-up that never settles is given up after WARM_UP_TIMEOUT_MS', () => {
    it('the bound is a short design constant: a stuck picture holds the paints of the page for at most a second', () => {
      expect(WARM_UP_TIMEOUT_MS).toBeGreaterThan(0);
      expect(WARM_UP_TIMEOUT_MS).toBeLessThanOrEqual(1000);
    });
    beforeEach(() => jest.useFakeTimers());
    afterEach(() => jest.useRealTimers());
    const flush = async () => {
      for (let i = 0; i < 4; i++) await Promise.resolve();
    };
    const hung = (settle: { late?: () => void }) =>
      ((src) =>
        src === WARM_UP_SVG
          ? new Promise<string | undefined>((resolve) => (settle.late = () => resolve(undefined)))
          : Promise.resolve('data:image/png;base64,AA==')) as Rasterize;

    it('real paints wait until the bound and then proceed, and the promise settles', async () => {
      const settle: { late?: () => void } = {};
      const rasters = new SvgRasters(hung(settle));
      const done = rasters.warmUp((fn) => fn());
      expect(rasters.lookup('a', 'src-a', size(40, 30)).state).toBe('pending');
      jest.advanceTimersByTime(WARM_UP_TIMEOUT_MS - 1);
      await flush();
      expect(rasters.painted).toBe(0);
      jest.advanceTimersByTime(1);
      await expect(done).resolves.toBeUndefined();
      await flush();
      expect(rasters.painted).toBe(1);
      expect(rasters.lookup('a', 'src-a', size(40, 30)).state).toBe('ready');
    });

    it('a late settle after the bound is harmless: it starts nothing and does not hold the queue again', async () => {
      const settle: { late?: () => void } = {};
      const rasters = new SvgRasters(hung(settle));
      void rasters.warmUp((fn) => fn());
      rasters.lookup('a', 'src-a', size(40, 30));
      jest.advanceTimersByTime(WARM_UP_TIMEOUT_MS);
      await flush();
      expect(rasters.painted).toBe(1);
      settle.late?.();
      await flush();
      rasters.lookup('b', 'src-b', size(40, 30));
      await flush();
      expect(rasters.painted).toBe(2);
      expect(rasters.lookup('b', 'src-b', size(40, 30)).state).toBe('ready');
    });

    it('the timer is cleared when the warm-up settles first', async () => {
      const rasters = new SvgRasters(() => Promise.resolve(undefined));
      await rasters.warmUp((fn) => fn());
      expect(jest.getTimerCount()).toBe(0);
    });
  });

  it('whenIdle runs the function at an idle callback where the page has one, else after a timer', async () => {
    const g = globalThis as { requestIdleCallback?: unknown };
    const real = g.requestIdleCallback;
    try {
      const seen: unknown[] = [];
      g.requestIdleCallback = (cb: () => void, opts: unknown) => {
        seen.push(opts);
        cb();
        return 1;
      };
      let ran = 0;
      whenIdle(() => ran++);
      expect(ran).toBe(1);
      expect(seen).toEqual([{ timeout: 1000 }]);
      delete g.requestIdleCallback;
      whenIdle(() => ran++);
      expect(ran).toBe(1);
      await new Promise((r) => setTimeout(r, 5));
      expect(ran).toBe(2);
    } finally {
      g.requestIdleCallback = real;
    }
  });
});
