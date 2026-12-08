import { DEFAULT_DRAW_LIMITS, ImageCache, MAX_CACHE_CHARS, MAX_DRAW_BYTES, MAX_DRAW_CHART_BOXES, MAX_DRAW_LABELS, MAX_DRAW_PIXELS, MAX_DRAW_SVG_BYTES, MAX_DRAW_SVG_COST, MAX_DRAW_TOTAL, MAX_DRAW_TOTAL_PIXELS, drawBudget, imageSourceOf } from './objectImages';

const be32 = (n: number): number[] => [(n >>> 24) & 255, (n >>> 16) & 255, (n >>> 8) & 255, n & 255];
const png = (w: number, h: number): Uint8Array => Uint8Array.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, ...be32(13), 0x49, 0x48, 0x44, 0x52, ...be32(w), ...be32(h), 8, 6, 0, 0, 0, 0, 0, 0, 0]);
const text = (s: string): Uint8Array => new TextEncoder().encode(s);

describe('imageSourceOf: a picture as the page draws it', () => {
  it('is a data URL of the bytes with the type their signature gives, whatever anyone called it, and what it costs the browser to decode: its pixels, and 1,000,000 for an SVG', () => {
    const bytes = png(2, 3);
    expect(imageSourceOf(bytes)).toEqual({ src: `data:image/png;base64,${Buffer.from(bytes).toString('base64')}`, pixels: 6 });
    const svg = text('<svg xmlns="http://www.w3.org/2000/svg"><rect width="1" height="1"/></svg>');
    expect(imageSourceOf(svg)).toEqual({ src: `data:image/svg+xml;base64,${Buffer.from(svg).toString('base64')}`, pixels: 1_000_000, weight: 0.3 });
  });

  it('does not draw an SVG that holds a script, another image (a data URL with a PNG of 60,000 x 60,000), a use, a foreignObject or an address outside it, or one over the byte cap (256 KiB; the limit is an argument): it is unsafe, not size', () => {
    const wrap = (inner: string): Uint8Array => text(`<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink">${inner}</svg>`);
    const nested = `<image width="60000" height="60000" href="data:image/png;base64,${Buffer.from(png(60_000, 60_000)).toString('base64')}"/>`;
    for (const inner of ['<script>window.ran = true</script>', nested, '<use href="#a"/>', '<foreignObject/>', '<a xlink:href="https://example.com/x"/>', '<rect fill="url(https://example.com/x)"/>']) expect(imageSourceOf(wrap(inner))).toEqual({ why: 'unsafe' });
    const big = wrap(`<rect width="1" height="1"/>${' '.repeat(MAX_DRAW_SVG_BYTES)}`);
    expect(MAX_DRAW_SVG_BYTES).toBe(256 * 1024);
    expect(imageSourceOf(big)).toEqual({ why: 'unsafe' });
    expect(imageSourceOf(big, { ...DEFAULT_DRAW_LIMITS, svgBytes: big.length })).toMatchObject({ src: expect.stringMatching(/^data:image\/svg\+xml/) });
    expect(imageSourceOf(wrap('<rect/>'), { ...DEFAULT_DRAW_LIMITS, svgBytes: 10 })).toEqual({ why: 'unsafe' });
  });

  it('takes the limits of one picture as an argument: bytes and pixels', () => {
    expect(imageSourceOf(png(100, 100), { ...DEFAULT_DRAW_LIMITS, pixels: 9_999 })).toEqual({ why: 'size' });
    expect(imageSourceOf(png(100, 100), { ...DEFAULT_DRAW_LIMITS, pixels: 10_000 })).toMatchObject({ pixels: 10_000 });
    expect(imageSourceOf(png(100, 100), { ...DEFAULT_DRAW_LIMITS, bytes: 10 })).toEqual({ why: 'bytes' });
    expect(MAX_DRAW_PIXELS).toBe(36_000_000);
    expect(DEFAULT_DRAW_LIMITS).toEqual({ bytes: MAX_DRAW_BYTES, pixels: MAX_DRAW_PIXELS, svgBytes: MAX_DRAW_SVG_BYTES });
  });

  it('has a budget for one render: the characters and the pixels it may spend (one view holds 32 Mi characters, about 24 MiB of picture bytes, and decodes 64 million pixels), and the pictures already paid for', () => {
    expect(MAX_DRAW_TOTAL).toBe(32 * 1024 * 1024);
    expect(MAX_DRAW_TOTAL_PIXELS).toBe(64_000_000);
    expect(drawBudget()).toEqual({ left: MAX_DRAW_TOTAL, pixels: MAX_DRAW_TOTAL_PIXELS, svg: MAX_DRAW_SVG_COST, labels: MAX_DRAW_LABELS, boxes: MAX_DRAW_CHART_BOXES, charged: new Set() });
    expect(drawBudget(5, 6)).toEqual({ left: 5, pixels: 6, svg: MAX_DRAW_SVG_COST, labels: MAX_DRAW_LABELS, boxes: MAX_DRAW_CHART_BOXES, charged: new Set() });
    expect(drawBudget(5, 6, 7, 8, new Set(['h']))).toEqual({ left: 5, pixels: 6, svg: 7, labels: 8, boxes: MAX_DRAW_CHART_BOXES, readable: new Set(['h']), charged: new Set() });
    expect(MAX_DRAW_LABELS).toBe(4000);
    expect(MAX_DRAW_SVG_COST).toBe(600);
  });

  it('encodes a picture of many chunks whole', () => {
    const big = new Uint8Array(100_000);
    big.set(png(1, 1));
    expect('src' in imageSourceOf(big) && imageSourceOf(big)).toMatchObject({ src: expect.stringMatching(/^data:image\/png;base64,/) });
    expect(Buffer.from((imageSourceOf(big) as { src: string }).src.split(',')[1], 'base64').equals(Buffer.from(big))).toBe(true);
  });

  it('is not drawn when the part is missing, the format is one no browser draws (a metafile, markup that is not an SVG, anything), it is over the bytes, or its header says too many pixels or none', () => {
    expect(imageSourceOf(undefined)).toEqual({ why: 'missing' });
    expect(imageSourceOf(text('<html><body/></html>'))).toEqual({ why: 'format' });
    expect(imageSourceOf(new Uint8Array(10))).toEqual({ why: 'format' });
    expect(imageSourceOf(new Uint8Array(MAX_DRAW_BYTES + 1))).toEqual({ why: 'bytes' });
    expect(imageSourceOf(png(100_000, 100_000))).toEqual({ why: 'size' });
    expect(imageSourceOf(png(0, 10))).toEqual({ why: 'size' });
    expect(imageSourceOf(png(10, 0))).toEqual({ why: 'size' });
  });

  it('is not drawn when the header gives no pixels to bound: the padded JPEG whose frame header a decoder finds past the padding, and a cut header of each raster format', () => {
    const be16 = (n: number): number[] => [(n >>> 8) & 255, n & 255];
    const le32 = (n: number): number[] => [n & 255, (n >>> 8) & 255, (n >>> 16) & 255, (n >>> 24) & 255];
    const ascii = (t: string): number[] => [...t].map((c) => c.charCodeAt(0));
    const sof = (w: number, h: number): number[] => [0xff, 0xc0, ...be16(11), 8, ...be16(h), ...be16(w), 3, 0, 0, 0];
    // (16000 x 16000 is 256 million pixels in a few bytes: the scan reads it past the padding, so it is over the bound)
    expect(imageSourceOf(Uint8Array.from([0xff, 0xd8, 0xff, 0xdb, ...be16(4), 1, 2, 0x4f, 0x4f, ...sof(16000, 16000)]))).toEqual({ why: 'size' });
    expect(imageSourceOf(Uint8Array.from([0xff, 0xd8, 0xff, 0xdb, ...be16(4), 1, 2, 0x4f, 0x4f, ...sof(8, 8)]))).toMatchObject({ src: expect.stringMatching(/^data:image\/jpeg;base64,/) });
    const cut = [
      Uint8Array.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, ...be32(13), ...ascii('IDAT'), ...be32(1), ...be32(1), 0, 0, 0, 0, 0]),
      Uint8Array.from([0xff, 0xd8, 0xff, 0xe0, ...be16(2), 0x4f]),
      Uint8Array.from([...ascii('GIF89a'), 3, 0]),
      Uint8Array.from([...ascii('RIFF'), ...le32(4), ...ascii('WEBPVP8X'), ...le32(10), 0, 0]),
      Uint8Array.from([...ascii('BM'), ...le32(100), 0, 0, 0, 0, ...le32(26), ...le32(13), 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]),
    ];
    for (const bytes of cut) expect(imageSourceOf(bytes)).toEqual({ why: 'size' });
  });
});

describe('ImageCache', () => {
  // (the weight of an entry is its key and its data URL: a 1 by 1 PNG of 29 bytes is 'data:image/png;base64,' and 40 characters)
  const weight = (hash: string, n: number): number => hash.length + (imageSourceOf(png(n, n)) as { src: string }).src.length;

  it('turns each picture into a data URL once, and drops the oldest past its limit in characters (a use makes one the newest)', () => {
    const cache = new ImageCache(weight('a', 1) + weight('b', 2) + 5);
    let reads = 0;
    const read = (n: number) => () => (reads++, png(n, n));
    const a = cache.get('a', read(1));
    expect(cache.get('a', read(9))).toBe(a);
    cache.get('b', read(2));
    cache.get('a', read(1));
    cache.get('c', read(3));
    // b was the oldest: a and c stay
    expect(cache.size).toBe(2);
    const before = reads;
    cache.get('a', read(1));
    expect(reads).toBe(before);
    cache.get('b', read(2));
    expect(reads).toBe(before + 1);
  });

  it('is bounded by bytes, not by how many pictures: hundreds of small ones stay, and large ones past the bound push the oldest out, never the one just made', () => {
    const cache = new ImageCache();
    for (let i = 0; i < 300; i++) cache.get(`h${i}`, () => png(1, 1));
    expect(cache.size).toBe(300);
    let reads = 0;
    cache.get('h0', () => (reads++, png(1, 1)));
    expect(reads).toBe(0);
    expect(MAX_CACHE_CHARS).toBe(2 * MAX_DRAW_TOTAL);
    // a limit smaller than one picture still holds that picture
    const tiny = new ImageCache(10);
    expect(tiny.get('x', () => png(1, 1))).toMatchObject({ src: expect.stringMatching(/^data:/) });
    expect(tiny.size).toBe(1);
    expect(tiny.get('y', () => png(1, 1))).toMatchObject({ src: expect.stringMatching(/^data:/) });
    expect(tiny.size).toBe(1);
    // placeholders weigh their key only, so a thousand of them do not push a picture out of a roomy cache
    const mixed = new ImageCache(weight('p', 1) + 2000);
    mixed.get('p', () => png(1, 1));
    for (let i = 0; i < 20; i++) mixed.get(`n${String(i).padStart(2, '0')}`, () => new Uint8Array(10));
    expect(mixed.size).toBe(21);
  });

  it('remembers a picture whose bytes are not drawn', () => {
    const cache = new ImageCache();
    expect(cache.get('x', () => new Uint8Array(10))).toEqual({ why: 'format' });
    expect(cache.get('x', () => png(1, 1))).toEqual({ why: 'format' });
  });

  it('does not remember a part that is not here: a joining peer has the objects before the parts, and the bytes drawn at the next call', () => {
    const cache = new ImageCache();
    expect(cache.get('x', () => undefined)).toEqual({ why: 'missing' });
    expect(cache.size).toBe(0);
    expect(cache.get('x', () => png(1, 1))).toMatchObject({ src: expect.stringMatching(/^data:image\/png;base64,/) });
    expect(cache.size).toBe(1);
    // (a miss does not push a known picture out either)
    for (let i = 0; i < 100; i++) cache.get(`m${i}`, () => undefined);
    expect(cache.size).toBe(1);
  });
});
