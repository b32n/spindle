import { SVG_WEIGHTS } from './svg-allowlist';
import { drawnPixels, imageMime, isDrawnFormat, MAX_SVG_BYTES, MAX_SVG_PAINT_COST, MAX_SVG_RASTER_PX, MIN_SVG_COST_PX, pixelsKnown, SVG_PIXELS, sniffImage, svgOverBudget, svgOverBudgetAt, svgPaintCost, withinPixels } from './image-sniff';

const bytes = (...parts: Array<number[] | string>): Uint8Array => Uint8Array.from(parts.flatMap((p) => (typeof p === 'string' ? [...p].map((c) => c.charCodeAt(0)) : p)));
const be32 = (n: number): number[] => [(n >>> 24) & 255, (n >>> 16) & 255, (n >>> 8) & 255, n & 255];
const le32 = (n: number): number[] => [n & 255, (n >>> 8) & 255, (n >>> 16) & 255, (n >>> 24) & 255];
const le16 = (n: number): number[] => [n & 255, (n >>> 8) & 255];
const be16 = (n: number): number[] => [(n >>> 8) & 255, n & 255];
const PNG_SIG = [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a];
const zeros = (n: number): number[] => new Array<number>(n).fill(0);

const png = (w: number, h: number): Uint8Array => bytes(PNG_SIG, be32(13), 'IHDR', be32(w), be32(h), zeros(5));

describe('sniffImage: raster formats by signature, with the pixels the header gives', () => {
  it('reads a PNG header', () => {
    expect(sniffImage(png(24, 16))).toEqual({ format: 'png', width: 24, height: 16 });
  });

  it('knows a PNG whose first chunk is not IHDR or that is cut short, without pixels', () => {
    expect(sniffImage(bytes(PNG_SIG, be32(13), 'IDAT', be32(1), be32(1), zeros(5)))).toEqual({ format: 'png' });
    expect(sniffImage(bytes(PNG_SIG))).toEqual({ format: 'png' });
    expect(sniffImage(bytes(PNG_SIG, be32(12), 'IHDR', be32(1), be32(1), zeros(5)))).toEqual({ format: 'png' });
  });

  it('does not take a lookalike signature for a PNG', () => {
    expect(sniffImage(bytes([0x89], 'PNG', [0, 0, 0, 0]))).toEqual({ format: 'unknown' });
  });

  it('reads the frame header of a JPEG, after the segments before it', () => {
    const app0 = [0xff, 0xe0, ...be16(4), 1, 2];
    expect(sniffImage(bytes([0xff, 0xd8], app0, [0xff, 0xc0], be16(11), [8], be16(7), be16(9), [3, 0, 0, 0]))).toEqual({ format: 'jpeg', width: 9, height: 7 });
  });

  it('steps over fill bytes and markers that stand alone, and stops at the scan or a bad length', () => {
    expect(sniffImage(bytes([0xff, 0xd8, 0xff, 0xff, 0xd8, 0xff, 0x01, 0xff, 0xd3, 0xff, 0xc2], be16(11), [8], be16(5), be16(6), [3, 0, 0, 0]))).toEqual({ format: 'jpeg', width: 6, height: 5 });
    expect(sniffImage(bytes([0xff, 0xd8, 0xff, 0xda], be16(8), zeros(10)))).toEqual({ format: 'jpeg' });
    expect(sniffImage(bytes([0xff, 0xd8, 0xff, 0xd9, 0, 0]))).toEqual({ format: 'jpeg' });
    expect(sniffImage(bytes([0xff, 0xd8, 0xff, 0xe0], be16(1), zeros(4)))).toEqual({ format: 'jpeg' });
    expect(sniffImage(bytes([0xff, 0xd8, 0xff, 0xe0], be16(4), [0, 0, 0, 0, 0, 0]))).toEqual({ format: 'jpeg' });
    expect(sniffImage(bytes([0xff, 0xd8, 0xff]))).toEqual({ format: 'jpeg' });
  });

  it('skips bytes that are not markers between segments, as libjpeg does (the padded JPEG of fixtures/xlsx/grid-objects.xlsx), and still stops at the scan', () => {
    const sof = (w: number, h: number): number[] => [0xff, 0xc0, ...be16(11), 8, ...be16(h), ...be16(w), 3, 0, 0, 0];
    const dqt = [0xff, 0xdb, ...be16(4), 1, 2];
    expect(sniffImage(bytes([0xff, 0xd8], dqt, [0x4f, 0x4f, 0x4f], sof(16000, 16000)))).toEqual({ format: 'jpeg', width: 16000, height: 16000 });
    // (padding before the first marker, after a fill byte, and a zero after 0xFF that is no marker)
    expect(sniffImage(bytes([0xff, 0xd8, 0xff, 0x00, 0x11], [0xff, 0xff, 0x00], [0x22], [0xff, 0x01, 0xff, 0xd3, 0xff, 0xd8], sof(7, 5)))).toEqual({ format: 'jpeg', width: 7, height: 5 });
    // (no frame header before the scan, whatever the padding)
    expect(sniffImage(bytes([0xff, 0xd8, 0xff, 0xda], be16(2), [0x4f, 0x4f], sof(9, 9)))).toEqual({ format: 'jpeg' });
    // (padding to the end, and a marker whose length is cut off)
    expect(sniffImage(bytes([0xff, 0xd8, 0xff, 0xe0, 0, 4, 0, 0, 0x4f, 0x4f, 0x4f]))).toEqual({ format: 'jpeg' });
    expect(sniffImage(bytes([0xff, 0xd8, 0xff, 0xe0, 0]))).toEqual({ format: 'jpeg' });
  });

  it('knows a JPEG whose frame header is cut short', () => {
    expect(sniffImage(bytes([0xff, 0xd8, 0xff, 0xc0], be16(11), [8]))).toEqual({ format: 'jpeg' });
  });

  it('reads both GIF versions, and a GIF cut short', () => {
    expect(sniffImage(bytes('GIF89a', le16(3), le16(4), [0, 0, 0]))).toEqual({ format: 'gif', width: 3, height: 4 });
    expect(sniffImage(bytes('GIF87a', le16(1), le16(2), [0, 0, 0]))).toEqual({ format: 'gif', width: 1, height: 2 });
    expect(sniffImage(bytes('GIF87a', le16(1), le16(2)))).toEqual({ format: 'gif' });
    expect(sniffImage(bytes('GIF89a', [1, 0]))).toEqual({ format: 'gif' });
    expect(sniffImage(bytes('GIF8'))).toEqual({ format: 'unknown' });
  });

  it('reads a GIF frame larger than its logical screen (a decoder draws the larger size), through the blocks before and after it', () => {
    const header = (flags: number): number[] => bytes('GIF89a', le16(1), le16(1), [flags, 0, 0]) as unknown as number[];
    const ext = [0x21, 0xf9, 4, 0, 0, 0, 0, 0];
    const frame = (left: number, top: number, w: number, h: number, flags = 0): number[] => [0x2c, ...le16(left), ...le16(top), ...le16(w), ...le16(h), flags];
    const data = [2, 3, 1, 2, 3, 0];
    // a global colour table of 2 entries (flags 0x80), an extension, a frame at an offset, a second frame with a local table
    const gct = [0, 0, 0, 1, 1, 1];
    const lct = [0, 0, 0, 1, 1, 1, 2, 2, 2, 3, 3, 3];
    const file = Uint8Array.from([...header(0x80), ...gct, ...ext, ...frame(100, 10, 5000, 6000), ...data, ...frame(0, 0, 3, 3, 0x81), ...lct, ...data, 0x3b]);
    expect(sniffImage(file)).toEqual({ format: 'gif', width: 5100, height: 6010 });
    // (a frame inside the screen changes nothing; no colour table; a trailer ends the walk; a descriptor that is cut short, or a block that is none, is the end)
    expect(sniffImage(Uint8Array.from([...header(0), ...frame(0, 0, 1, 1), ...data, 0x3b, ...frame(0, 0, 9, 9), ...data]))).toEqual({ format: 'gif', width: 1, height: 1 });
    expect(sniffImage(Uint8Array.from([...header(0), 0x2c, 0, 0]))).toEqual({ format: 'gif', width: 1, height: 1 });
    expect(sniffImage(Uint8Array.from([...header(0), 7, ...frame(0, 0, 9, 9), ...data]))).toEqual({ format: 'gif', width: 1, height: 1 });
    // (data that runs past the end of the file)
    expect(sniffImage(Uint8Array.from([...header(0), ...ext.slice(0, 3), 200, 1]))).toEqual({ format: 'gif', width: 1, height: 1 });
  });

  it('reads the three WebP encodings', () => {
    const riff = (chunk: string, rest: number[]): Uint8Array => bytes('RIFF', le32(100), 'WEBP', chunk, le32(10), rest);
    const w = 300 - 1;
    const h = 200 - 1;
    expect(sniffImage(riff('VP8X', [0, 0, 0, 0, w & 255, w >> 8, 0, h & 255, h >> 8, 0]))).toEqual({ format: 'webp', width: 300, height: 200 });
    const bits = (63 | (31 << 14)) >>> 0;
    expect(sniffImage(riff('VP8L', [0x2f, ...le32(bits)]))).toEqual({ format: 'webp', width: 64, height: 32 });
    expect(sniffImage(riff('VP8 ', [0, 0, 0, 0x9d, 0x01, 0x2a, ...le16(40), ...le16(30), 0, 0]))).toEqual({ format: 'webp', width: 40, height: 30 });
  });

  it('knows a WebP it cannot read the size of', () => {
    expect(sniffImage(bytes('RIFF', le32(4), 'WEBP', 'VP8X', le32(10), [0, 0]))).toEqual({ format: 'webp' });
    expect(sniffImage(bytes('RIFF', le32(4), 'WEBP', 'VP8L', le32(10), [0x2e, 0, 0, 0, 0]))).toEqual({ format: 'webp' });
    expect(sniffImage(bytes('RIFF', le32(4), 'WEBP', 'VP8 ', le32(10), zeros(12)))).toEqual({ format: 'webp' });
    expect(sniffImage(bytes('RIFF', le32(4), 'WEBP', 'ABCD'))).toEqual({ format: 'webp' });
  });

  it('reads a BMP with the core header (16-bit sizes) and with the info header (32-bit, height may be negative)', () => {
    expect(sniffImage(bytes('BM', le32(100), [0, 0, 0, 0], le32(26), le32(12), le16(5), le16(6), le16(1), le16(24)))).toEqual({ format: 'bmp', width: 5, height: 6 });
    expect(sniffImage(bytes('BM', le32(100), [0, 0, 0, 0], le32(54), le32(40), le32(7), le32(-8 >>> 0), zeros(30)))).toEqual({ format: 'bmp', width: 7, height: 8 });
  });

  it('reads the longer BMP headers (the OS/2 form of 16 bytes to version 5), and knows one of an odd length without pixels', () => {
    for (const size of [16, 52, 64, 108, 124]) expect(sniffImage(bytes('BM', le32(100), [0, 0, 0, 0], le32(14 + size), le32(size), le32(70000), le32(2), zeros(size)))).toEqual({ format: 'bmp', width: 70000, height: 2 });
    expect(sniffImage(bytes('BM', le32(100), [0, 0, 0, 0], le32(40), le32(14), le32(7), le32(7), zeros(30)))).toEqual({ format: 'bmp' });
  });

  it('knows a BMP whose header it cannot read, and does not take other text starting with BM for one', () => {
    expect(sniffImage(bytes('BM', le32(100), [0, 0, 0, 0], le32(26), le32(14), zeros(10)))).toEqual({ format: 'bmp' });
    expect(sniffImage(bytes('BM', le32(100), [0, 0, 0, 0], le32(26), le32(12), [1, 0]))).toEqual({ format: 'unknown' });
    expect(sniffImage(bytes('BM', le32(100), [1, 0, 0, 0], le32(26), le32(12), zeros(10)))).toEqual({ format: 'unknown' });
    expect(sniffImage(bytes('BM', le32(100), [0, 0, 0, 0], le32(54), le32(40), le32(7), [1, 0]))).toEqual({ format: 'unknown' });
  });
});

describe('sniffImage: vector, metafile and unknown content', () => {
  const emf = (): Uint8Array => bytes(le32(1), le32(88), zeros(32), ' EMF', zeros(8));

  it('knows an EMF by the signature at byte 40, and a placeable or plain WMF, and TIFF of both orders', () => {
    expect(sniffImage(emf())).toEqual({ format: 'emf' });
    expect(sniffImage(bytes([0xd7, 0xcd, 0xc6, 0x9a, 0, 0]))).toEqual({ format: 'wmf' });
    expect(sniffImage(bytes([0x01, 0x00, 0x09, 0x00, 0, 0]))).toEqual({ format: 'wmf' });
    expect(sniffImage(bytes([0x02, 0x00, 0x09, 0x00, 0, 0]))).toEqual({ format: 'wmf' });
    expect(sniffImage(bytes('II', [0x2a, 0x00, 1, 0]))).toEqual({ format: 'tiff' });
    expect(sniffImage(bytes('MM', [0x00, 0x2a, 1, 0]))).toEqual({ format: 'tiff' });
  });

  it('does not take a record type 1 without the signature for an EMF', () => {
    expect(sniffImage(bytes(le32(1), zeros(60)))).toEqual({ format: 'unknown' });
  });

  it('knows an SVG: plain, after a byte order mark, a declaration, comments, a document type, and with a prefix', () => {
    expect(sniffImage(bytes('<svg xmlns="http://www.w3.org/2000/svg"/>'))).toEqual({ format: 'svg', elements: 1, weight: 0 });
    // (an SVG with no namespace, or cut short, is an SVG by its root but is not drawn: a browser does not draw it either)
    expect(sniffImage(bytes('<svg>'))).toEqual({ format: 'svg', refused: 'active' });
    expect(sniffImage(bytes([0xef, 0xbb, 0xbf], '<?xml version="1.0"?>\n<!-- c --><svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1 1"/>'))).toEqual({ format: 'svg', elements: 1, weight: 0 });
    // (a document type before the root is still an SVG, which is then not drawn)
    expect(sniffImage(bytes('<?xml version="1.0"?><!DOCTYPE svg><svg viewBox="0 0 1 1"/>'))).toEqual({ format: 'svg', refused: 'active' });
    expect(sniffImage(bytes('<s:svg xmlns:s="http://www.w3.org/2000/svg"/>'))).toEqual({ format: 'svg', elements: 1, weight: 0 });
    expect(sniffImage(bytes('<svg'))).toEqual({ format: 'svg', refused: 'active' });
  });

  it('is not fooled by markup that merely contains or starts like an SVG', () => {
    expect(sniffImage(bytes('<html><svg/></html>'))).toEqual({ format: 'unknown' });
    expect(sniffImage(bytes('<svgx/>'))).toEqual({ format: 'unknown' });
    expect(sniffImage(bytes('<?xml version="1.0"'))).toEqual({ format: 'unknown' });
    expect(sniffImage(bytes('<!-- never closed'))).toEqual({ format: 'unknown' });
    expect(sniffImage(bytes('<!DOCTYPE never closed'))).toEqual({ format: 'unknown' });
    expect(sniffImage(bytes('   just text'))).toEqual({ format: 'unknown' });
    expect(sniffImage(bytes('<1/>'))).toEqual({ format: 'unknown' });
    expect(sniffImage(bytes(''))).toEqual({ format: 'unknown' });
  });

  it('is not fooled by a megabyte of markup that is nothing but comments (a prefix of 4 KiB is read; the time it takes is measured in a child process, in reader-objects-hostile.test.ts)', () => {
    expect(sniffImage(bytes('<!--'.repeat(300_000)))).toEqual({ format: 'unknown' });
  });
});

describe('format helpers', () => {
  it('draws only the formats a browser decodes, and gives each its media type', () => {
    for (const f of ['png', 'jpeg', 'gif', 'webp', 'bmp', 'svg'] as const) {
      expect(isDrawnFormat(f)).toBe(true);
      expect(imageMime(f)).toMatch(/^image\//);
    }
    for (const f of ['emf', 'wmf', 'tiff', 'unknown'] as const) {
      expect(isDrawnFormat(f)).toBe(false);
      expect(imageMime(f)).toBeUndefined();
    }
    expect(imageMime('svg')).toBe('image/svg+xml');
  });
});

describe('pixels: a raster image must give them', () => {
  it('has pixels for every raster format that is read, and none for an SVG or a header that cannot be read', () => {
    expect(pixelsKnown({ format: 'png', width: 1, height: 1 })).toBe(true);
    expect(pixelsKnown({ format: 'svg' })).toBe(true);
    expect(pixelsKnown({ format: 'png' })).toBe(false);
    expect(pixelsKnown({ format: 'jpeg', width: 5 })).toBe(false);
    expect(pixelsKnown({ format: 'jpeg', height: 5 })).toBe(false);
  });

  it('is within a limit only with pixels that are not zero and not more than it; an SVG always is', () => {
    expect(withinPixels({ format: 'png', width: 10, height: 10 }, 100)).toBe(true);
    expect(withinPixels({ format: 'png', width: 11, height: 10 }, 100)).toBe(false);
    expect(withinPixels({ format: 'png', width: 0, height: 10 }, 100)).toBe(false);
    expect(withinPixels({ format: 'png', width: 10, height: 0 }, 100)).toBe(false);
    expect(withinPixels({ format: 'webp' }, 100)).toBe(false);
    expect(withinPixels({ format: 'gif', width: 3 }, 100)).toBe(false);
    expect(withinPixels({ format: 'svg' }, 100)).toBe(true);
  });

  it('gives none for the truncated header of each raster format', () => {
    const cut = [
      bytes(PNG_SIG, be32(13), 'IDAT', be32(1), be32(1), zeros(5)),
      bytes([0xff, 0xd8, 0xff, 0xe0], be16(2), [0x4f]),
      bytes('GIF89a', le16(3)),
      bytes('RIFF', le32(4), 'WEBP', 'VP8X', le32(10), [0, 0]),
      bytes('BM', le32(100), [0, 0, 0, 0], le32(26), le32(13), zeros(10)),
    ];
    for (const b of cut) expect(pixelsKnown(sniffImage(b))).toBe(false);
  });
});

describe('an SVG is drawn only when it passes the allow-list parse, and is small', () => {
  const svg = (inner: string, attrs = ''): Uint8Array => bytes(`<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink"${attrs}>${inner}</svg>`);

  it('refuses an SVG over the byte cap (256 KiB by default, an argument to change it), whatever it holds', () => {
    const big = svg(`<rect width="1" height="1"/>${' '.repeat(MAX_SVG_BYTES)}`);
    expect(MAX_SVG_BYTES).toBe(262_144);
    expect(sniffImage(big)).toEqual({ format: 'svg', refused: 'bytes' });
    expect(sniffImage(big, big.length)).toEqual({ format: 'svg', elements: 2, weight: SVG_WEIGHTS.element });
    expect(sniffImage(svg('<rect/>'), 10)).toEqual({ format: 'svg', refused: 'bytes' });
    expect(withinPixels({ format: 'svg', refused: 'bytes' }, 100)).toBe(false);
  });

  it('takes the element and depth limits as an argument', () => {
    expect(sniffImage(svg('<g><rect/></g>'), MAX_SVG_BYTES, { elements: 3, depth: 3 })).toEqual({ format: 'svg', elements: 3, weight: SVG_WEIGHTS.element });
    expect(sniffImage(svg('<g><rect/></g>'), MAX_SVG_BYTES, { elements: 2, depth: 3 })).toEqual({ format: 'svg', refused: 'active' });
    expect(withinPixels(sniffImage(svg('<g><rect/></g>'), MAX_SVG_BYTES, { elements: 3, depth: 1 }), 1)).toBe(false);
  });

  it('counts an SVG as SVG_PIXELS and a raster image as its pixels, and nothing for a header that gives none', () => {
    expect(drawnPixels({ format: 'svg' })).toBe(SVG_PIXELS);
    expect(drawnPixels({ format: 'png', width: 6000, height: 6000 })).toBe(36_000_000);
    expect(drawnPixels({ format: 'png' })).toBeUndefined();
    expect(drawnPixels({ format: 'png', width: 3 })).toBeUndefined();
  });
});

describe('the paint cost of an SVG: the weight of its geometry times the pixels it is painted at', () => {
  it('gives the elements and the paint weight of an SVG that is drawn, and none for one that is refused', () => {
    const svg = (inner: string): Uint8Array => bytes(`<svg xmlns="http://www.w3.org/2000/svg">${inner}</svg>`);
    const info = sniffImage(svg('<rect/>'.repeat(40)));
    expect(info).toMatchObject({ format: 'svg', elements: 41 });
    expect(info.weight).toBeCloseTo(40 * SVG_WEIGHTS.element, 9);
    expect(sniffImage(svg('<script/>'))).toEqual({ format: 'svg', refused: 'active' });
  });

  it('is in weight and megapixels, the pixels taken as at least a quarter of a megapixel and never more than those of the bitmap an SVG is painted into', () => {
    expect(svgPaintCost(100, 300_000)).toBe(30);
    expect(svgPaintCost(1800, 960_000)).toBeCloseTo(720, 6);
    expect(svgPaintCost(10, 50_000_000)).toBe((10 * MAX_SVG_RASTER_PX) / 1_000_000);
    expect(svgPaintCost(100, 3072)).toBe(25);
    expect(svgPaintCost(100, MIN_SVG_COST_PX)).toBe(25);
    expect([MAX_SVG_RASTER_PX, MIN_SVG_COST_PX]).toEqual([400_000, 250_000]);
  });

  it('is over the budget of a picture past 60 units, exactly, at any box: a small box is charged a quarter of a megapixel, a large one the bound of the bitmap', () => {
    expect(MAX_SVG_PAINT_COST).toBe(60);
    expect(svgOverBudget(150, 1_000_000)).toBe(false);
    expect(svgOverBudget(150.1, 1_000_000)).toBe(true);
    // at a quarter of a megapixel and under (a small logo, a thumbnail) 240 is the most, and at 0.4 MP and over 150 (the bound of the bitmap)
    expect(svgOverBudget(240, 1)).toBe(false);
    expect(svgOverBudget(240.1, 1)).toBe(true);
    expect(svgOverBudget(150, 30_000_000)).toBe(false);
    expect(svgOverBudget(150.1, 30_000_000)).toBe(true);
    // the payloads of review 7 (1,800 polylines of an inherited gradient, 4,800 rects) at 1200x800 are over, as one of 100 plain elements is not at any box
    expect(svgOverBudget(1800 * 2, 960_000)).toBe(true);
    expect(svgOverBudget(100 * SVG_WEIGHTS.element, 30_000_000)).toBe(false);
  });

  it('is told of a part at the extent the file gives its object, in EMU: a weight of 200 at 1200x800 px is over, at 100x100 px or with no extent (96x32) it is not', () => {
    expect(svgOverBudgetAt(200, { cx: 1200 * 9525, cy: 800 * 9525 })).toBe(true);
    expect(svgOverBudgetAt(200, { cx: 100 * 9525, cy: 100 * 9525 })).toBe(false);
    expect(svgOverBudgetAt(200)).toBe(false);
    expect(svgOverBudgetAt(90_000)).toBe(true);
    // the same decision as the editor's for a box of that size
    expect(svgOverBudgetAt(150.1, { cx: 2_000_000 * 9525, cy: 9525 })).toBe(true);
    expect(svgOverBudgetAt(150, { cx: 2_000_000 * 9525, cy: 9525 })).toBe(false);
  });

  it('refuses the payload of review 8 at the size it froze the page at and at every other, and a plain fill of the same path at that size too', () => {
    // one path of 99 KB of random segments, evenodd, a stroke of 40, round joins, 50% opacity (7.1 s in a canvas of 1200 x 800), and the same with a plain fill (1.1 s in the review)
    let seed = 7;
    const digit = (): number => (seed = (Math.imul(seed, 1103515245) + 12345) >>> 0) % 10;
    let d = 'M1 1 L';
    while (d.length < 99_000) d += `${digit()} ${digit()} `;
    const heavy = sniffImage(bytes(`<svg xmlns="http://www.w3.org/2000/svg"><path fill="#369" fill-rule="evenodd" stroke="#000" stroke-width="40" stroke-linejoin="round" opacity=".5" d="${d}"/></svg>`));
    expect(heavy).toMatchObject({ format: 'svg', elements: 2 });
    const big = { cx: 1200 * 9525, cy: 800 * 9525 };
    expect(svgOverBudgetAt(heavy.weight as number, big)).toBe(true);
    // (it is over at every box: a quarter of a megapixel is the least a paint is charged for)
    expect(svgOverBudgetAt(heavy.weight as number, { cx: 10 * 9525, cy: 10 * 9525 })).toBe(true);
    expect(svgOverBudgetAt(heavy.weight as number)).toBe(true);
    const plain = sniffImage(bytes(`<svg xmlns="http://www.w3.org/2000/svg"><path fill="#369" d="${d}"/></svg>`));
    expect(svgOverBudgetAt(plain.weight as number, big)).toBe(true);
  });
});
