import { imageMime, sniffImage, withinPixels } from '@b32nio/spindle-shared';

// The pictures of a sheet's drawing, as the page draws them (S16): an `<img>` whose source is a data URL, never markup in the page, so an SVG that holds a script is an image and the script
// cannot run. What a peer wrote is not trusted: the format is read again from the bytes (never from a name, a content type or what the model says), and the pixels the header gives and the
// bytes are bounded, so a small file that decodes to a huge image is a placeholder. Each image is turned into a data URL once.

/** The most bytes of a picture the page holds as a data URL, and the most pixels its header may say (a hard bound whatever limits the import had). */
export const MAX_DRAW_BYTES = 16 * 1024 * 1024;
export const MAX_DRAW_PIXELS = 36_000_000;

/** The most characters of data URLs one render of the overlay holds in all its pictures together (what the import allows in all, so a peer's objects cannot ask for more than a file could). */
export const MAX_DRAW_TOTAL = 32 * 1024 * 1024;

/** What one render of the overlay has left to spend on data URLs. */
export interface DrawBudget {
  left: number;
}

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
  if (!withinPixels(info, MAX_DRAW_PIXELS)) return { why: 'size' };
  return { src: `data:${mime};base64,${base64(bytes)}` };
}

/** What the cache holds in all, in characters (data URLs and the keys of every entry): twice what one render may draw, so the pictures of two views together stay, and the number of pictures does not matter. */
export const MAX_CACHE_CHARS = 2 * MAX_DRAW_TOTAL;

/** Data URLs by the hash of the bytes (a part that is not here is not remembered), the oldest dropped past `limit` characters in all (a sheet with hundreds of small pictures keeps them all; a few large ones do not hold more than the bound). */
export class ImageCache {
  private readonly entries = new Map<string, ImageSource>();
  private chars = 0;
  constructor(private readonly limit = MAX_CACHE_CHARS) {}

  private weight(hash: string, source: ImageSource): number {
    return hash.length + ('src' in source ? source.src.length : 0);
  }

  get(hash: string, bytes: () => Uint8Array | undefined): ImageSource {
    const known = this.entries.get(hash);
    if (known !== undefined) {
      // (most recently used last)
      this.entries.delete(hash);
      this.entries.set(hash, known);
      return known;
    }
    const made = imageSourceOf(bytes());
    // a part that is not here yet may be: a joining peer gets the objects first and the parts after, so a miss is asked again at the next render (what the bytes say is kept)
    if ('why' in made && made.why === 'missing') return made;
    this.entries.set(hash, made);
    this.chars += this.weight(hash, made);
    // (the oldest go first; the picture just made stays whatever its size, as one picture is at most MAX_DRAW_BYTES)
    for (const [key, value] of this.entries) {
      if (this.chars <= this.limit || key === hash) break;
      this.entries.delete(key);
      this.chars -= this.weight(key, value);
    }
    return made;
  }

  get size(): number {
    return this.entries.size;
  }
}
