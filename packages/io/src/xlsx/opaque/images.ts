import { isDrawnFormat, type ImageInfo } from '@b32nio/spindle-shared';
import type { XlsxOpaqueObject } from '@b32nio/spindle-shared/export/xlsx';
import type { ImportLimits } from '../../common/safe-zip';

// ---------------------------------------------------------------------------
// Which pictures are drawn (S16). A picture is drawn when it is a format a browser decodes (by its signature, never its name), within the limits that bound what the
// page holds for it (count, bytes, pixels from its own header). Any other picture is kept as written and shown as a placeholder; a limit that cut one is reported.
// ---------------------------------------------------------------------------

/** What the drawn pictures have used so far (over the workbook). */
export interface ImageUse {
  count: number;
  bytes: number;
}

export type ImageVerdict = NonNullable<XlsxOpaqueObject['image']>;

/** The verdict for a picture of `size` bytes whose signature says `info` (`undefined`: the part it names is not there), drawing on `used` when it is drawn. */
export function judgeImage(info: ImageInfo | undefined, size: number, used: ImageUse, limits: Pick<ImportLimits, 'maxImages' | 'maxImageBytes' | 'maxImageTotalBytes' | 'maxImagePixels'>): ImageVerdict {
  if (info === undefined) return { format: 'unknown', shown: false, why: 'missing' };
  const base = { format: info.format, ...(info.width === undefined || info.height === undefined ? {} : { width: info.width, height: info.height }) };
  if (!isDrawnFormat(info.format)) return { ...base, shown: false, why: 'format' };
  // (a header that says zero pixels, or more than the limit, is not drawn: a small file can decode to far more memory than its size)
  if (info.width !== undefined && info.height !== undefined && (info.width === 0 || info.height === 0 || info.width * info.height > limits.maxImagePixels)) return { ...base, shown: false, why: 'size' };
  if (size > limits.maxImageBytes || used.bytes + size > limits.maxImageTotalBytes) return { ...base, shown: false, why: 'bytes' };
  if (used.count >= limits.maxImages) return { ...base, shown: false, why: 'count' };
  used.count++;
  used.bytes += size;
  return { ...base, shown: true };
}
