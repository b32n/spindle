import { imageMime, isDrawnFormat, sniffImage } from './image-sniff';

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

  it('knows a JPEG whose frame header is cut short', () => {
    expect(sniffImage(bytes([0xff, 0xd8, 0xff, 0xc0], be16(11), [8]))).toEqual({ format: 'jpeg' });
  });

  it('reads both GIF versions, and a GIF cut short', () => {
    expect(sniffImage(bytes('GIF89a', le16(3), le16(4), [0, 0, 0]))).toEqual({ format: 'gif', width: 3, height: 4 });
    expect(sniffImage(bytes('GIF87a', le16(1), le16(2)))).toEqual({ format: 'gif', width: 1, height: 2 });
    expect(sniffImage(bytes('GIF89a', [1, 0]))).toEqual({ format: 'gif' });
    expect(sniffImage(bytes('GIF8'))).toEqual({ format: 'unknown' });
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

  it('knows a BMP whose header it cannot read, and does not take other text starting with BM for one', () => {
    expect(sniffImage(bytes('BM', le32(100), [0, 0, 0, 0], le32(26), le32(20), zeros(10)))).toEqual({ format: 'bmp' });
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
    expect(sniffImage(bytes('<svg xmlns="http://www.w3.org/2000/svg"/>'))).toEqual({ format: 'svg' });
    expect(sniffImage(bytes('<svg>'))).toEqual({ format: 'svg' });
    expect(sniffImage(bytes([0xef, 0xbb, 0xbf], '\n <?xml version="1.0"?><!-- c --><!DOCTYPE svg><svg viewBox="0 0 1 1"/>'))).toEqual({ format: 'svg' });
    expect(sniffImage(bytes('<s:svg xmlns:s="http://www.w3.org/2000/svg"/>'))).toEqual({ format: 'svg' });
    expect(sniffImage(bytes('<svg'))).toEqual({ format: 'svg' });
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

  it('answers in time for a megabyte of markup that is nothing but comments (a prefix of 4 KiB is read)', () => {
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
