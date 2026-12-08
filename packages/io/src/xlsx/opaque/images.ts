import { drawnPixels, isDrawnFormat, withinPixels, type ImageInfo } from '@b32nio/spindle-shared';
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
  /** Pixels of the pictures drawn, each part once (a part many anchors name is decoded once), and the parts already counted. */
  pixels?: number;
  parts?: Set<string>;
}

export type ImageVerdict = NonNullable<XlsxOpaqueObject['image']>;

/**
 * The verdict for a picture of `size` bytes whose signature says `info` (`undefined`: the part it names is not there), drawing on `used` when it is drawn. `part` names the part, so the pixels
 * of one part that many anchors show are counted once.
 */
export function judgeImage(info: ImageInfo | undefined, size: number, used: ImageUse, limits: Pick<ImportLimits, 'maxImages' | 'maxImageBytes' | 'maxImageTotalBytes' | 'maxImagePixels' | 'maxImageTotalPixels'>, part?: string): ImageVerdict {
  if (info === undefined) return { format: 'unknown', shown: false, why: 'missing' };
  const base = { format: info.format, ...(info.width === undefined || info.height === undefined ? {} : { width: info.width, height: info.height }) };
  if (!isDrawnFormat(info.format)) return { ...base, shown: false, why: 'format' };
  // (an SVG that loads other content or is over the byte cap is not drawn: it has no pixels to bound, so what it may hold is the bound)
  if (info.refused !== undefined) return { ...base, shown: false, why: 'unsafe' };
  // (a header that says zero pixels, more than the limit, or none at all that can be read, is not drawn: a small file can decode to far more memory than its size, and a decoder reads past what a sniffer cannot)
  if (!withinPixels(info, limits.maxImagePixels)) return { ...base, shown: false, why: 'size' };
  const counted = part !== undefined && used.parts?.has(part) === true;
  const pixels = counted ? 0 : (drawnPixels(info) as number);
  if ((used.pixels ?? 0) + pixels > limits.maxImageTotalPixels) return { ...base, shown: false, why: 'size' };
  if (size > limits.maxImageBytes || used.bytes + size > limits.maxImageTotalBytes) return { ...base, shown: false, why: 'bytes' };
  if (used.count >= limits.maxImages) return { ...base, shown: false, why: 'count' };
  used.count++;
  used.bytes += size;
  used.pixels = (used.pixels ?? 0) + pixels;
  if (part !== undefined) (used.parts ??= new Set()).add(part);
  return { ...base, shown: true };
}
