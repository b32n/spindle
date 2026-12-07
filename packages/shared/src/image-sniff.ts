// What an image is, from its first bytes (S16): never from a name or a content type, which a file chooses. Bounded and linear: a few header fields are read, and
// the JPEG segments and the GIF blocks are walked once (each step moves forward by the segment's own length), so a hostile image costs no more than its size.

import { svgIsDrawable, type SvgLimits } from './svg-allowlist';

/** The formats told apart. The first six are drawn (a browser decodes them); the others are kept and shown as a placeholder. */
export type ImageFormat = 'png' | 'jpeg' | 'gif' | 'webp' | 'bmp' | 'svg' | 'emf' | 'wmf' | 'tiff' | 'unknown';

export interface ImageInfo {
  format: ImageFormat;
  /** Pixels, when the header gives them (not for an SVG, a metafile or an unreadable header). */
  width?: number;
  height?: number;
  /** An SVG that is not drawn: over `MAX_SVG_BYTES` (`bytes`), or one that is not purely graphical by the allow-list (`active`: an element, attribute, value or namespace that is not listed, markup that is not plain well-formed XML, or more elements or nesting than the limits). */
  refused?: 'bytes' | 'active';
  /** The elements of an SVG that is drawn. */
  elements?: number;
  /** The paint weight of an SVG that is drawn: its geometry counted by `SVG_WEIGHTS` (what its paint cost is counted from, `svgPaintCost`). */
  weight?: number;
}

/** The most bytes of an SVG that is drawn (an injectable argument of `sniffImage`): a vector picture of a logo or a chart is a few KB, and one past this is a program for the browser's renderer more than a picture. */
export const MAX_SVG_BYTES = 256 * 1024;

/**
 * What the renderer spends on an SVG is the weight of its geometry (`SVG_WEIGHTS`: path segments, polyline points, text runs, gradient, clip and opacity uses, counted in the one bounded tokenize) times the pixels it
 * paints them at (a browser paints an `<img>` of an SVG at the size it is shown at, and any element can cover all of it). One unit is a model millisecond for a megapixel, calibrated on system Chrome 156 (software
 * rendering) so that the model is at least twice the measured time for every shape of the measured families (paths, polylines, rects, gradients that pad, reflect, repeat or have a focal point, strokes, opacity, clips,
 * and text: ASCII and distinct glyphs of colour emoji and symbols at font sizes up to `MAX_SVG_FONT_RATIO` times the picture) at 1500 x 1000, 600 x 400, 500 x 500, 300 x 200 and 150 x 100 px, decode and PNG encode
 * included; the worst admitted payload of each family measured 250 ms or less (the table of shapes and their times is in the pull request, and the families are in `S-FIO-36`). The editor paints an SVG once, into a bitmap of at most `MAX_SVG_RASTER_PX` pixels that it then draws again,
 * so a picture's cost is its weight times the pixels of that bitmap.
 */
export const MAX_SVG_RASTER_PX = 1_500_000;

/** The fewest pixels a paint is charged for: what a path costs to flatten and a clip to apply does not shrink with the bitmap (a path of 8,000 segments took 150 to 320 ms in a bitmap of 200 x 150), so a small box is charged as a quarter of a megapixel. */
export const MIN_SVG_COST_PX = 250_000;

/** The most paint cost (`svgPaintCost`) one SVG may have. Over it the SVG is kept and not drawn (`xlsx.images.svgOverBudget`). It was 125 until WebKit on the CI runner, uncached, measured 150 to 260 ms for the worst shapes of that budget, with 75 to 110 ms of a paint and an encode that any picture costs there: 60 leaves the worst measured shape of each family under 250 ms in WebKit, Firefox and Chrome. */
export const MAX_SVG_PAINT_COST = 60;

/** The paint cost of an SVG of paint `weight` painted into a bitmap of `px` pixels (taken as at least `MIN_SVG_COST_PX` and at most `MAX_SVG_RASTER_PX`), in weight times megapixels. */
export const svgPaintCost = (weight: number, px: number): number => (weight * Math.min(Math.max(px, MIN_SVG_COST_PX), MAX_SVG_RASTER_PX)) / 1_000_000;

/** Whether an SVG of paint `weight` is over the paint budget of one picture when painted into `px` pixels. */
export const svgOverBudget = (weight: number, px: number): boolean => svgPaintCost(weight, px) > MAX_SVG_PAINT_COST;

/**
 * Whether an SVG of paint `weight` is over the paint budget at the extent the file gives its object (`size`, EMU at 9,525 to a pixel; the editor's box of an object that has none is 96 x 32 px): what an import and an
 * export can tell of a part without a view. The editor decides again at the size of the box it is drawn at, which differs for a two-cell object whose rows or columns were resized.
 */
export const svgOverBudgetAt = (weight: number, size?: { cx: number; cy: number }): boolean => svgOverBudget(weight, size === undefined ? 96 * 32 : (size.cx / 9525) * (size.cy / 9525));

/** What an SVG that is drawn counts for in a budget of pixels (its size on screen is the box it is drawn in, which is not known here, and a filter can cost more than its box): the whole picture is charged this much, once. */
export const SVG_PIXELS = 1_000_000;

const DRAWN: ReadonlySet<ImageFormat> = new Set(['png', 'jpeg', 'gif', 'webp', 'bmp', 'svg']);

/** Whether a browser draws the format (as an `<img>`, never as markup in the page). */
export const isDrawnFormat = (format: ImageFormat): boolean => DRAWN.has(format);

const MIME: Readonly<Record<string, string>> = { png: 'image/png', jpeg: 'image/jpeg', gif: 'image/gif', webp: 'image/webp', bmp: 'image/bmp', svg: 'image/svg+xml' };

/** Whether the header gave the pixels, which a raster image must: a decoder reads what a sniffer may not (padding, an odd chunk order), so no pixels means no bound and the image is not drawn. An SVG has none, and is bounded by its bytes and by what it may hold instead (`refused`). */
export const pixelsKnown = (info: ImageInfo): boolean => (info.format === 'svg' ? info.refused === undefined : info.width !== undefined && info.height !== undefined);

/** Whether a drawn image is within `max` pixels by its own header: it must have pixels (see `pixelsKnown`), not zero of them, and not more than `max`. An SVG is within when it is not refused (`SVG_PIXELS` is what it counts for). */
export const withinPixels = (info: ImageInfo, max: number): boolean => (info.format === 'svg' ? info.refused === undefined : pixelsKnown(info) && (info.width as number) > 0 && (info.height as number) > 0 && (info.width as number) * (info.height as number) <= max);

/** What a drawn image counts for in a budget of pixels: width times height from its header, `SVG_PIXELS` for an SVG; `undefined` when it has no pixels to count. */
export const drawnPixels = (info: ImageInfo): number | undefined => (info.format === 'svg' ? SVG_PIXELS : info.width === undefined || info.height === undefined ? undefined : info.width * info.height);

/** The media type a drawn format is given in a data URL, or `undefined` for a format that is not drawn. */
export const imageMime = (format: ImageFormat): string | undefined => (isDrawnFormat(format) ? MIME[format] : undefined);

const ascii = (b: Uint8Array, at: number, text: string): boolean => {
  if (b.length < at + text.length) return false;
  for (let i = 0; i < text.length; i++) if (b[at + i] !== text.charCodeAt(i)) return false;
  return true;
};

const u32be = (b: Uint8Array, at: number): number => ((b[at] << 24) | (b[at + 1] << 16) | (b[at + 2] << 8) | b[at + 3]) >>> 0;
const u16be = (b: Uint8Array, at: number): number => (b[at] << 8) | b[at + 1];
const u16le = (b: Uint8Array, at: number): number => b[at] | (b[at + 1] << 8);
const u32le = (b: Uint8Array, at: number): number => (b[at] | (b[at + 1] << 8) | (b[at + 2] << 16) | (b[at + 3] << 24)) >>> 0;
const i32le = (b: Uint8Array, at: number): number => b[at] | (b[at + 1] << 8) | (b[at + 2] << 16) | (b[at + 3] << 24);

function png(b: Uint8Array): ImageInfo {
  // the signature, then the IHDR chunk: length 13, its name, width and height as 32-bit big-endian numbers
  return b.length >= 24 && u32be(b, 8) === 13 && ascii(b, 12, 'IHDR') ? { format: 'png', width: u32be(b, 16), height: u32be(b, 20) } : { format: 'png' };
}

const SOF = new Set([0xc0, 0xc1, 0xc2, 0xc3, 0xc5, 0xc6, 0xc7, 0xc9, 0xca, 0xcb, 0xcd, 0xce, 0xcf]);

function jpeg(b: Uint8Array): ImageInfo {
  let at = 2;
  for (;;) {
    // libjpeg's next_marker, which Chrome decodes with: bytes that are not 0xFF are skipped up to the next 0xFF (a file may pad between segments, and the decoder reads past it), then
    // the 0xFF fill bytes; a zero after them is no marker. Each step moves forward, so the scan is linear in the size of the image.
    while (at < b.length && b[at] !== 0xff) at++;
    while (at < b.length && b[at] === 0xff) at++;
    if (at >= b.length) break;
    const marker = b[at++];
    // (the markers that stand alone)
    if (marker === 0 || marker === 0xd8 || marker === 0x01 || (marker >= 0xd0 && marker <= 0xd7)) continue;
    if (at + 2 > b.length) break;
    const length = u16be(b, at);
    if (length < 2) break;
    if (SOF.has(marker)) return at + 7 <= b.length ? { format: 'jpeg', height: u16be(b, at + 3), width: u16be(b, at + 5) } : { format: 'jpeg' };
    // the entropy-coded data starts at the scan: no frame header after it
    if (marker === 0xda || marker === 0xd9) break;
    at += length;
  }
  return { format: 'jpeg' };
}

/** The end of the data sub-blocks that start at `at` (each is a length byte and that many bytes; a zero length ends them). */
function gifBlocks(b: Uint8Array, at: number): number {
  while (at < b.length && b[at] !== 0) at += b[at] + 1;
  return at + 1;
}

function gif(b: Uint8Array): ImageInfo {
  // the logical screen descriptor is 7 bytes after the signature; a decoder that meets a frame larger than the screen draws the larger size, so the frames are walked (block by block, forward)
  if (b.length < 13) return { format: 'gif' };
  let width = u16le(b, 6);
  let height = u16le(b, 8);
  let at = 13 + (b[10] & 0x80 ? 3 << ((b[10] & 7) + 1) : 0);
  while (at < b.length) {
    if (b[at] === 0x21) at = gifBlocks(b, at + 2);
    else if (b[at] === 0x2c && at + 10 <= b.length) {
      width = Math.max(width, u16le(b, at + 1) + u16le(b, at + 5));
      height = Math.max(height, u16le(b, at + 3) + u16le(b, at + 7));
      // (the descriptor, a local colour table, the code size, then the data)
      at = gifBlocks(b, at + 11 + (b[at + 9] & 0x80 ? 3 << ((b[at + 9] & 7) + 1) : 0));
    } else break;
  }
  return { format: 'gif', width, height };
}

function webp(b: Uint8Array): ImageInfo {
  if (ascii(b, 12, 'VP8X') && b.length >= 30) return { format: 'webp', width: 1 + (b[24] | (b[25] << 8) | (b[26] << 16)), height: 1 + (b[27] | (b[28] << 8) | (b[29] << 16)) };
  if (ascii(b, 12, 'VP8L') && b.length >= 25 && b[20] === 0x2f) {
    const bits = u32le(b, 21);
    return { format: 'webp', width: 1 + (bits & 0x3fff), height: 1 + ((bits >>> 14) & 0x3fff) };
  }
  if (ascii(b, 12, 'VP8 ') && b.length >= 30 && b[23] === 0x9d && b[24] === 0x01 && b[25] === 0x2a) return { format: 'webp', width: u16le(b, 26) & 0x3fff, height: u16le(b, 28) & 0x3fff };
  return { format: 'webp' };
}

function bmp(b: Uint8Array): ImageInfo {
  const header = u32le(b, 14);
  if (header === 12 && b.length >= 22) return { format: 'bmp', width: u16le(b, 18), height: u16le(b, 20) };
  // (every longer header, from the 16 bytes of the second OS/2 form to the 124 of version 5, has 32-bit sizes at the same place; a length in between is none a decoder reads)
  if (header >= 16 && b.length >= 26) return { format: 'bmp', width: Math.abs(i32le(b, 18)), height: Math.abs(i32le(b, 22)) };
  return { format: 'bmp' };
}

/** Whether `bytes` begin (after a byte order mark, white space, an XML declaration, comments and a document type) with an `<svg` root; at most 4 KiB are read, by a forward scan. */
function isSvg(b: Uint8Array): boolean {
  // (the decoder drops a UTF-8 byte order mark)
  const text = new TextDecoder('utf-8').decode(b.subarray(0, 4096));
  let i = 0;
  const n = text.length;
  for (;;) {
    while (i < n && (text[i] === ' ' || text[i] === '\t' || text[i] === '\n' || text[i] === '\r')) i++;
    if (text.startsWith('<?', i)) {
      const end = text.indexOf('?>', i + 2);
      if (end < 0) return false;
      i = end + 2;
    } else if (text.startsWith('<!--', i)) {
      const end = text.indexOf('-->', i + 4);
      if (end < 0) return false;
      i = end + 3;
    } else if (text.startsWith('<!', i)) {
      const end = text.indexOf('>', i + 2);
      if (end < 0) return false;
      i = end + 1;
    } else break;
  }
  if (!text.startsWith('<', i)) return false;
  const name = /^[A-Za-z][A-Za-z0-9:._-]*/.exec(text.slice(i + 1, i + 40));
  return name !== null && (name[0] === 'svg' || name[0].endsWith(':svg')) && (i + 1 + name[0].length >= n || /[\s/>]/.test(text[i + 1 + name[0].length]));
}

/** What `bytes` are, by their signature (the Windows metafiles by theirs, an SVG by its root element), with the pixels the header gives. An SVG over `maxSvgBytes`, or one that is not purely graphical by the allow-list parse of `svgIsDrawable` (which `limits` bound), is `refused`. */
export function sniffImage(bytes: Uint8Array, maxSvgBytes: number = MAX_SVG_BYTES, limits?: Partial<SvgLimits>): ImageInfo {
  const b = bytes;
  if (b.length >= 8 && b[0] === 0x89 && ascii(b, 1, 'PNG\r\n\x1a\n')) return png(b);
  if (b.length >= 3 && b[0] === 0xff && b[1] === 0xd8 && b[2] === 0xff) return jpeg(b);
  if (ascii(b, 0, 'GIF87a') || ascii(b, 0, 'GIF89a')) return gif(b);
  if (ascii(b, 0, 'RIFF') && ascii(b, 8, 'WEBP')) return webp(b);
  // a BMP file header is 14 bytes then a DIB header of at least 12; the reserved fields (offsets 6 to 9) are zero
  if (ascii(b, 0, 'BM') && b.length >= 26 && b[6] === 0 && b[7] === 0 && b[8] === 0 && b[9] === 0 && b[14] >= 12) return bmp(b);
  // an EMF is record type 1 and its signature, ' EMF', at byte 40 of the header
  if (b.length >= 44 && u32le(b, 0) === 1 && ascii(b, 40, ' EMF')) return { format: 'emf' };
  if ((b.length >= 4 && u32be(b, 0) === 0xd7cdc69a) || (b.length >= 4 && u32be(b, 0) === 0x01000900) || (b.length >= 4 && u32be(b, 0) === 0x02000900)) return { format: 'wmf' };
  if (b.length >= 4 && (u32be(b, 0) === 0x49492a00 || u32be(b, 0) === 0x4d4d002a)) return { format: 'tiff' };
  if (!isSvg(b)) return { format: 'unknown' };
  if (b.length > maxSvgBytes) return { format: 'svg', refused: 'bytes' };
  const stats = { elements: 0, weight: 0 };
  return svgIsDrawable(new TextDecoder('utf-8').decode(b), limits, stats) ? { format: 'svg', elements: stats.elements, weight: stats.weight } : { format: 'svg', refused: 'active' };
}
