import { chartImageOf, readChartPart, type ChartData, type ChartDrawing } from '@b32nio/spindle-sheets-core';
import { MAX_SVG_BYTES, drawnPixels, imageMime, sniffImage, withinPixels } from '@b32nio/spindle-shared';

// The pictures of a sheet's drawing, as the page draws them (S16): an `<img>` whose source is a data URL, never markup in the page, so an SVG that holds a script is an image and the script
// cannot run. What a peer wrote is not trusted: the format is read again from the bytes (never from a name, a content type or what the model says), and the pixels the header gives and the
// bytes are bounded, so a small file that decodes to a huge image is a placeholder. Each image is turned into a data URL once.

/** The most bytes of a picture the page holds as a data URL, and the most pixels its header may say (a hard bound whatever limits the import had). */
export const MAX_DRAW_BYTES = 16 * 1024 * 1024;
export const MAX_DRAW_PIXELS = 36_000_000;
/** The most bytes of an SVG the page draws (an SVG is a program for the browser's renderer more than a picture: a logo is a few KB): the one named constant of `sniffImage`'s argument. */
export const MAX_DRAW_SVG_BYTES = MAX_SVG_BYTES;

/**
 * The most characters of data URLs one render of the overlay holds in all its pictures together: 32 Mi characters, which is about 24 MiB of picture bytes (base64 is four characters for three bytes). It is less than
 * what the import allows in all (`maxImageTotalBytes`, 32 MiB of bytes, about 43 Mi characters), so a file at the import's own limit shows a placeholder for the pictures past this one; a part that many anchors name counts once.
 */
export const MAX_DRAW_TOTAL = 32 * 1024 * 1024;

/** The most pixels one render of the overlay has the browser decode in all its pictures together, each picture once, an SVG as `SVG_PIXELS`: a few KB of PNG can be 36 million pixels (144 MB decoded), and 200 of them are not a view. */
export const MAX_DRAW_TOTAL_PIXELS = 64_000_000;

/**
 * The most SVG paint cost (`svgPaintCost`: the paint weight times the megapixels of the bitmap) one render of the overlay may spend in all, summed over the SVGs it draws, each object that shows one counted (an SVG part that
 * 200 objects name is charged 200 times, though it is painted once): 600 units, a little over two pictures at the most one may cost (`MAX_SVG_PAINT_COST`). An SVG past it is a placeholder, whichever order the
 * objects are in (the order of the drawing), the same on every peer and at every render of the same view.
 */
export const MAX_DRAW_SVG_COST = 600;

/** What the page bounds one picture by (the defaults are the constants above; a test or a host can give others). */
export interface DrawLimits {
  bytes: number;
  pixels: number;
  svgBytes: number;
}
export const DEFAULT_DRAW_LIMITS: DrawLimits = { bytes: MAX_DRAW_BYTES, pixels: MAX_DRAW_PIXELS, svgBytes: MAX_DRAW_SVG_BYTES };

/** What one render of the overlay has left to spend: data URL characters (`left`) and pixels, and the pictures already paid for (each picture is charged once, however many objects show it). */
export interface DrawBudget {
  left: number;
  pixels: number;
  /** The SVG paint cost left (`MAX_DRAW_SVG_COST`): charged for each object that draws an SVG. */
  svg: number;
  charged: Set<string>;
}

/** A budget for one render. */
export const drawBudget = (chars: number = MAX_DRAW_TOTAL, pixels: number = MAX_DRAW_TOTAL_PIXELS, svg: number = MAX_DRAW_SVG_COST): DrawBudget => ({ left: chars, pixels, svg, charged: new Set() });

/** A picture ready to draw: its data URL and what it costs the browser to decode (pixels; `weight`: the paint weight of an SVG, which is painted once into a bitmap, `svgRaster.ts`), or why it is not drawn (`unsafe`: an SVG that loads other content or is over its byte cap). */
/** (`chart`: the labels and the name of a chart that `src` is the geometry of, X11c) */
export type ImageSource = { src: string; pixels: number; weight?: number; chart?: ChartDrawing } | { why: 'format' | 'size' | 'bytes' | 'missing' | 'unsafe' };

function base64(bytes: Uint8Array): string {
  let out = '';
  for (let i = 0; i < bytes.length; i += 0x8000) out += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  return btoa(out);
}

/** The source of a picture from its bytes (`undefined`: the part is not here), or why it is not drawn. */
export function imageSourceOf(bytes: Uint8Array | undefined, limits: DrawLimits = DEFAULT_DRAW_LIMITS): ImageSource {
  if (bytes === undefined) return { why: 'missing' };
  if (bytes.byteLength > limits.bytes) return { why: 'bytes' };
  const info = sniffImage(bytes, limits.svgBytes);
  const mime = imageMime(info.format);
  if (mime === undefined) return { why: 'format' };
  // (an SVG that loads other content, or is over its cap, is not drawn: a nested raster image is decoded by the browser at any size)
  if (info.refused !== undefined) return { why: 'unsafe' };
  if (!withinPixels(info, limits.pixels)) return { why: 'size' };
  return { src: `data:${mime};base64,${base64(bytes)}`, pixels: drawnPixels(info) as number, ...(info.weight === undefined ? {} : { weight: info.weight }) };
}

/** The most chart parts whose cached values the page keeps read (a part is read once, whatever sizes it is drawn at). */
export const MAX_CHARTS_READ = 256;

// A chart part's values by the hash of its bytes (a part is content-addressed, so an entry never goes stale); `null` is "not drawn" (a chart type, a cache or a part the reader does not draw, or refuses). The oldest go first.
const read = new Map<string, ChartData | null>();

function chartDataOf(hash: string, bytes: Uint8Array): ChartData | null {
  if (read.has(hash)) return read.get(hash) as ChartData | null;
  const result = readChartPart(bytes);
  const data = result.ok ? result.data : null;
  if (read.size >= MAX_CHARTS_READ) read.delete(read.keys().next().value as string);
  read.set(hash, data);
  return data;
}

/** Forget the chart parts read (tests). */
export const clearChartReads = (): void => read.clear();

/**
 * The source of a chart part drawn at `width` x `height` px (X11c): the geometry as the data URL of an SVG that is checked like any picture's (the allow-list parse and its paint weight, `imageSourceOf`) and the labels of the chart, which the page lays
 * over it as text. `undefined` bytes: the part is not here yet. A chart the reader does not draw is `format`, and one whose SVG the allow-list does not take is `unsafe`.
 */
export function chartSourceOf(hash: string, bytes: Uint8Array | undefined, width: number, height: number): ImageSource {
  if (bytes === undefined) return { why: 'missing' };
  const data = chartDataOf(hash, bytes);
  if (data === null) return { why: 'format' };
  const drawing = chartImageOf(data, width, height);
  const source = imageSourceOf(new TextEncoder().encode(drawing.svg));
  return 'src' in source ? { ...source, chart: drawing } : source;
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

  /** `make` makes the source from the bytes (a picture's by default; a chart's is `chartSourceOf` at a size, under a key of its own). */
  get(hash: string, bytes: () => Uint8Array | undefined, make: (bytes: Uint8Array | undefined) => ImageSource = imageSourceOf): ImageSource {
    const known = this.entries.get(hash);
    if (known !== undefined) {
      // (most recently used last)
      this.entries.delete(hash);
      this.entries.set(hash, known);
      return known;
    }
    const made = make(bytes());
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
