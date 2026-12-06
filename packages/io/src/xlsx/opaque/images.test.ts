import { judgeImage } from './images';
import { DEFAULT_IMPORT_LIMITS } from '../../common/safe-zip';

const L = { ...DEFAULT_IMPORT_LIMITS, maxImages: 2, maxImageBytes: 1000, maxImageTotalBytes: 1500, maxImagePixels: 10_000 };

describe('which pictures are drawn', () => {
  it('draws a format a browser decodes that is within the limits, and counts what it takes', () => {
    const used = { count: 0, bytes: 0 };
    expect(judgeImage({ format: 'png', width: 100, height: 100 }, 400, used, L)).toEqual({ format: 'png', width: 100, height: 100, shown: true });
    expect(judgeImage({ format: 'svg' }, 100, used, L)).toEqual({ format: 'svg', shown: true });
    expect(used).toEqual({ count: 2, bytes: 500 });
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

  it('draws a picture whose header gives only one of the sizes by the other limits', () => {
    expect(judgeImage({ format: 'jpeg', width: 7 }, 10, { count: 0, bytes: 0 }, L)).toMatchObject({ shown: true });
    expect(judgeImage({ format: 'jpeg', height: 7 }, 10, { count: 0, bytes: 0 }, L)).toMatchObject({ shown: true });
  });

  it('is a placeholder for a picture over the byte limit, one that takes the total past it, and the one past the count', () => {
    const used = { count: 0, bytes: 0 };
    expect(judgeImage({ format: 'gif', width: 1, height: 1 }, 1001, used, L)).toMatchObject({ shown: false, why: 'bytes' });
    expect(judgeImage({ format: 'gif', width: 1, height: 1 }, 1000, used, L)).toMatchObject({ shown: true });
    expect(judgeImage({ format: 'gif', width: 1, height: 1 }, 600, used, L)).toMatchObject({ shown: false, why: 'bytes' });
    expect(judgeImage({ format: 'gif', width: 1, height: 1 }, 400, used, L)).toMatchObject({ shown: true });
    expect(judgeImage({ format: 'gif', width: 1, height: 1 }, 1, used, L)).toMatchObject({ shown: false, why: 'count' });
    expect(used).toEqual({ count: 2, bytes: 1400 });
  });
});
