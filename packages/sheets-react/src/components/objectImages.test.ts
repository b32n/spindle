import { ImageCache, MAX_DRAW_BYTES, imageSourceOf } from './objectImages';

const be32 = (n: number): number[] => [(n >>> 24) & 255, (n >>> 16) & 255, (n >>> 8) & 255, n & 255];
const png = (w: number, h: number): Uint8Array => Uint8Array.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, ...be32(13), 0x49, 0x48, 0x44, 0x52, ...be32(w), ...be32(h), 8, 6, 0, 0, 0, 0, 0, 0, 0]);
const text = (s: string): Uint8Array => new TextEncoder().encode(s);

describe('imageSourceOf: a picture as the page draws it', () => {
  it('is a data URL of the bytes with the type their signature gives, whatever anyone called it', () => {
    const bytes = png(2, 3);
    expect(imageSourceOf(bytes)).toEqual({ src: `data:image/png;base64,${Buffer.from(bytes).toString('base64')}` });
    const svg = text('<svg xmlns="http://www.w3.org/2000/svg"><script>window.ran = true</script></svg>');
    expect(imageSourceOf(svg)).toEqual({ src: `data:image/svg+xml;base64,${Buffer.from(svg).toString('base64')}` });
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
  it('turns each picture into a data URL once, and drops the oldest past its limit (a use makes one the newest)', () => {
    const cache = new ImageCache(2);
    let reads = 0;
    const read = (n: number) => () => (reads++, png(n, n));
    const a = cache.get('a', read(1));
    expect(cache.get('a', read(9))).toBe(a);
    cache.get('b', read(2));
    cache.get('a', read(1));
    cache.get('c', read(3));
    expect(cache.size).toBe(2);
    const before = reads;
    cache.get('a', read(1));
    expect(reads).toBe(before);
    cache.get('b', read(2));
    expect(reads).toBe(before + 1);
  });

  it('remembers a picture whose bytes are not drawn, and has a default limit', () => {
    const cache = new ImageCache();
    expect(cache.get('x', () => new Uint8Array(10))).toEqual({ why: 'format' });
    expect(cache.get('x', () => png(1, 1))).toEqual({ why: 'format' });
    for (let i = 0; i < 100; i++) cache.get(`h${i}`, () => new Uint8Array(10));
    expect(cache.size).toBe(64);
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
