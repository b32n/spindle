import { imageMime, sniffImage } from '@b32nio/spindle-shared';

// The pictures of a sheet's drawing, as the page draws them (S16): an `<img>` whose source is a data URL, never markup in the page, so an SVG that holds a script is an image and the script
// cannot run. What a peer wrote is not trusted: the format is read again from the bytes (never from a name, a content type or what the model says), and the pixels the header gives and the
// bytes are bounded, so a small file that decodes to a huge image is a placeholder. Each image is turned into a data URL once.

/** The most bytes of a picture the page holds as a data URL, and the most pixels its header may say (a hard bound whatever limits the import had). */
export const MAX_DRAW_BYTES = 16 * 1024 * 1024;
export const MAX_DRAW_PIXELS = 36_000_000;

export type ImageSource = { src: string } | { why: 'format' | 'size' | 'bytes' | 'missing' };

function base64(bytes: Uint8Array): string {
  let out = '';
  for (let i = 0; i < bytes.length; i += 0x8000) out += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  return btoa(out);
}

/** The source of a picture from its bytes (`undefined`: the part is not here), or why it is not drawn. */
export function imageSourceOf(bytes: Uint8Array | undefined): ImageSource {
  if (bytes === undefined) return { why: 'missing' };
  if (bytes.byteLength > MAX_DRAW_BYTES) return { why: 'bytes' };
  const info = sniffImage(bytes);
  const mime = imageMime(info.format);
  if (mime === undefined) return { why: 'format' };
  if (info.width !== undefined && info.height !== undefined && (info.width === 0 || info.height === 0 || info.width * info.height > MAX_DRAW_PIXELS)) return { why: 'size' };
  return { src: `data:${mime};base64,${base64(bytes)}` };
}

/** Data URLs by the hash of the bytes, the oldest dropped past `limit` pictures (a sheet with hundreds of pictures does not hold them all). */
export class ImageCache {
  private readonly entries = new Map<string, ImageSource>();
  constructor(private readonly limit = 64) {}

  get(hash: string, bytes: () => Uint8Array | undefined): ImageSource {
    const known = this.entries.get(hash);
    if (known !== undefined) {
      // (most recently used last)
      this.entries.delete(hash);
      this.entries.set(hash, known);
      return known;
    }
    const made = imageSourceOf(bytes());
    if (this.entries.size >= this.limit) this.entries.delete(this.entries.keys().next().value as string);
    this.entries.set(hash, made);
    return made;
  }

  get size(): number {
    return this.entries.size;
  }
}
