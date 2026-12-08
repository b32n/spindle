import { readFileSync } from 'fs';
import { join } from 'path';
import JSZip from 'jszip';
import { sniffImage } from '@b32nio/spindle-shared';
import { judgeImage, type ImageUse } from './images';
import { DEFAULT_IMPORT_LIMITS } from '../../common/safe-zip';

const L = { ...DEFAULT_IMPORT_LIMITS, maxImages: 2, maxImageBytes: 1000, maxImageTotalBytes: 1500, maxImagePixels: 10_000 };

describe('which pictures are drawn', () => {
  it('draws a format a browser decodes that is within the limits, and counts what it takes', () => {
    const used = { count: 0, bytes: 0 };
    expect(judgeImage({ format: 'png', width: 100, height: 100 }, 400, used, L)).toEqual({ format: 'png', width: 100, height: 100, shown: true });
    expect(judgeImage({ format: 'svg' }, 100, used, L)).toEqual({ format: 'svg', shown: true });
    expect(used).toEqual({ count: 2, bytes: 500, pixels: 1_010_000 });
  });

  it('is a placeholder for a part that is missing and for a format no browser draws', () => {
    const used = { count: 0, bytes: 0 };
    expect(judgeImage(undefined, 0, used, L)).toEqual({ format: 'unknown', shown: false, why: 'missing' });
    expect(judgeImage({ format: 'emf' }, 10, used, L)).toEqual({ format: 'emf', shown: false, why: 'format' });
    expect(judgeImage({ format: 'tiff' }, 10, used, L)).toMatchObject({ shown: false, why: 'format' });
    expect(used).toEqual({ count: 0, bytes: 0 });
  });

  it('is a placeholder for a header that says no pixels or more than the limit, however small the file', () => {
    const used = { count: 0, bytes: 0 };
    expect(judgeImage({ format: 'png', width: 0, height: 5 }, 10, used, L)).toMatchObject({ shown: false, why: 'size' });
    expect(judgeImage({ format: 'png', width: 5, height: 0 }, 10, used, L)).toMatchObject({ shown: false, why: 'size' });
    expect(judgeImage({ format: 'png', width: 101, height: 100 }, 10, used, L)).toMatchObject({ shown: false, why: 'size', width: 101, height: 100 });
    expect(judgeImage({ format: 'png', width: 100, height: 100 }, 10, used, L)).toMatchObject({ shown: true });
    expect(judgeImage({ format: 'jpeg', width: 4_000_000_000, height: 4_000_000_000 }, 10, used, L)).toMatchObject({ shown: false, why: 'size' });
  });

  it('is a placeholder for a raster picture whose header gives no pixels (a decoder reads past what the sniffer could not, so there is no bound), and still draws an SVG, which has none', () => {
    const used = { count: 0, bytes: 0 };
    for (const format of ['png', 'jpeg', 'gif', 'webp', 'bmp'] as const) expect(judgeImage({ format }, 10, used, L)).toEqual({ format, shown: false, why: 'size' });
    expect(judgeImage({ format: 'jpeg', width: 7 }, 10, used, L)).toMatchObject({ shown: false, why: 'size' });
    expect(judgeImage({ format: 'jpeg', height: 7 }, 10, used, L)).toMatchObject({ shown: false, why: 'size' });
    expect(judgeImage({ format: 'svg' }, 10, used, L)).toMatchObject({ shown: true });
    expect(used).toEqual({ count: 1, bytes: 10, pixels: 1_000_000 });
  });

  it('is a placeholder for a picture over the byte limit, one that takes the total past it, and the one past the count', () => {
    const used = { count: 0, bytes: 0 };
    expect(judgeImage({ format: 'gif', width: 1, height: 1 }, 1001, used, L)).toMatchObject({ shown: false, why: 'bytes' });
    expect(judgeImage({ format: 'gif', width: 1, height: 1 }, 1000, used, L)).toMatchObject({ shown: true });
    expect(judgeImage({ format: 'gif', width: 1, height: 1 }, 600, used, L)).toMatchObject({ shown: false, why: 'bytes' });
    expect(judgeImage({ format: 'gif', width: 1, height: 1 }, 400, used, L)).toMatchObject({ shown: true });
    expect(judgeImage({ format: 'gif', width: 1, height: 1 }, 1, used, L)).toMatchObject({ shown: false, why: 'count' });
    expect(used).toEqual({ count: 2, bytes: 1400, pixels: 2 });
  });

  it('is a placeholder for an SVG that is refused (it loads other content, or is over the byte cap): it has no pixels to bound, so what it may hold is the bound, and nothing is taken from the budgets', () => {
    const used = { count: 0, bytes: 0 };
    expect(judgeImage({ format: 'svg', refused: 'active' }, 10, used, L)).toEqual({ format: 'svg', shown: false, why: 'unsafe' });
    expect(judgeImage({ format: 'svg', refused: 'bytes' }, 10, used, L)).toEqual({ format: 'svg', shown: false, why: 'unsafe' });
    expect(used).toEqual({ count: 0, bytes: 0 });
  });

  it('bounds the pixels of all the pictures together: a part counts once however many anchors name it, an SVG counts as 1,000,000, and a picture that would pass the total is a placeholder', () => {
    const total = { ...L, maxImages: 100, maxImageBytes: 1e9, maxImageTotalBytes: 1e9, maxImageTotalPixels: 25_000, maxImagePixels: 10_000 };
    const used: ImageUse = { count: 0, bytes: 0 };
    const big = { format: 'png', width: 100, height: 100 } as const;
    expect(judgeImage(big, 1, used, total, 'a')).toMatchObject({ shown: true });
    expect(judgeImage(big, 1, used, total, 'a')).toMatchObject({ shown: true });
    expect(judgeImage(big, 1, used, total, 'b')).toMatchObject({ shown: true });
    expect(judgeImage(big, 1, used, total, 'c')).toEqual({ format: 'png', width: 100, height: 100, shown: false, why: 'size' });
    // (the part that did not fit took nothing: a smaller one still does)
    expect(judgeImage({ format: 'png', width: 50, height: 100 }, 1, used, total, 'd')).toMatchObject({ shown: true });
    expect(used).toMatchObject({ count: 4, pixels: 25_000 });
    expect([...(used.parts ?? [])]).toEqual(['a', 'b', 'd']);
    const svgs = { ...total, maxImageTotalPixels: 1_500_000 };
    const u2 = { count: 0, bytes: 0 };
    expect(judgeImage({ format: 'svg' }, 5, u2, svgs, 'x')).toMatchObject({ shown: true });
    expect(judgeImage({ format: 'svg' }, 5, u2, svgs, 'y')).toMatchObject({ shown: false, why: 'size' });
  });

  it('reads the size of the padded JPEG of fixtures/xlsx/grid-objects.xlsx (4F bytes between its tables and its frame), and bounds the same file with a frame patched to 16000 x 16000', async () => {
    const zip = await JSZip.loadAsync(readFileSync(join(__dirname, '../../../../../fixtures/xlsx/grid-objects.xlsx')));
    const jpeg = await (zip.file('xl/media/image2.jpg') as JSZip.JSZipObject).async('uint8array');
    const info = sniffImage(jpeg);
    expect(info).toMatchObject({ format: 'jpeg', width: expect.any(Number), height: expect.any(Number) });
    expect(judgeImage(info, jpeg.length, { count: 0, bytes: 0 }, L)).toMatchObject({ shown: true });
    // (the frame header: marker 0xFFC0, length, precision, height, width)
    // (found by walking the segments from the start, past the padding, as a decoder does: the bytes FF C0 may also be inside a table)
    const frame = (): number => {
      let i = 2;
      while (i + 3 < jpeg.length) {
        if (jpeg[i] !== 0xff) i++;
        else if (jpeg[i + 1] === 0xc0) return i;
        else i += 2 + ((jpeg[i + 2] << 8) | jpeg[i + 3]);
      }
      throw new Error('no frame header');
    };
    const at = frame();
    const patched = Uint8Array.from(jpeg);
    patched.set([16000 >> 8, 16000 & 255, 16000 >> 8, 16000 & 255], at + 5);
    expect(sniffImage(patched)).toMatchObject({ width: 16000, height: 16000 });
    expect(judgeImage(sniffImage(patched), patched.length, { count: 0, bytes: 0 }, L)).toMatchObject({ shown: false, why: 'size', width: 16000, height: 16000 });
  });
});
