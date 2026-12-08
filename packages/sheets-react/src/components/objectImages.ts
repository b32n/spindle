import { admitChartParts, isChartPartType, chartImageOf, clearChartMemo, MAX_CHART_PART_BYTES, pieOver, readChartMemo, type ChartDrawing } from '@b32nio/spindle-sheets-core';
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

/**
 * The most pieces of chart text (DOM nodes) one render of the overlay holds in all its charts together: a chart has at most about 130 of them (the title, 40 category names, 24 legend entries and a count of the rest, the ticks), so the view
 * holds 30 charts of the most text, or hundreds of small ones. A frozen pane that shows an object again shows its text again, so a chart is charged its pieces once for each pane it is drawn in (at most four): 4,000 is the most `<span>`s the
 * overlay holds, whatever the panes. A chart past it is a placeholder (`xlsx.charts.overBudget`), whichever order the objects are in.
 */
export const MAX_DRAW_LABELS = 4000;

/** The most `<img>` elements (each with the data URL of its chart) one render of the overlay holds for charts: a chart is charged once for each pane it is drawn in, as its text is (a view of 200 charts of one pane each, or 100 of two). */
export const MAX_DRAW_CHART_BOXES = 400;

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
  /** The pieces of chart text the view has left to hold as DOM nodes (`MAX_DRAW_LABELS`): charged for each chart object drawn. */
  labels: number;
  /** The `<img>` elements of charts the view has left (`MAX_DRAW_CHART_BOXES`): charged for each pane a chart is drawn in. */
  boxes: number;
  /** The content hashes of the chart parts the workbook is read for (`admitChartParts`); `undefined`: every part (a test). */
  readable?: ReadonlySet<string>;
  charged: Set<string>;
}

/** A budget for one render. */
export const drawBudget = (chars: number = MAX_DRAW_TOTAL, pixels: number = MAX_DRAW_TOTAL_PIXELS, svg: number = MAX_DRAW_SVG_COST, labels: number = MAX_DRAW_LABELS, readable?: ReadonlySet<string>, boxes: number = MAX_DRAW_CHART_BOXES): DrawBudget => ({ left: chars, pixels, svg, labels, boxes, ...(readable === undefined ? {} : { readable }), charged: new Set() });

/** A picture ready to draw: its data URL and what it costs the browser to decode (pixels; `weight`: the paint weight of an SVG, which is painted once into a bitmap, `svgRaster.ts`), or why it is not drawn (`unsafe`: an SVG that loads other content or is over its byte cap). */
/** (`chart`: the labels and the name of a chart that `src` is the geometry of, X11c) */
export type ImageSource = { src: string; pixels: number; weight?: number; chart?: ChartText } | { why: 'format' | 'size' | 'bytes' | 'missing' | 'unsafe' | 'cap' | 'pie' };

/** The accessible name of a chart and its text, as the page holds them (the geometry is the image). */
export type ChartText = Omit<ChartDrawing, 'svg'>;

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

/** The content hashes of the chart parts the workbook is read for (`admitChartParts`); `typed`: the hashes of every part the store holds under a chart content type, admitted or not (a part of another type, an Excel 2016 `cx:chart` for one, is not in the set the budget is about). */
export class ReadableCharts extends Set<string> {
  typed: ReadonlySet<string> = new Set();
}

/** The content hashes of the chart parts the workbook is read for (`admitChartParts`, the same set the import and the export use): from the chart parts its store holds, by content type. */
export function readableCharts(parts: Iterable<{ hash: string; contentType: string; bytes: Uint8Array }>): ReadableCharts {
  const charts: { hash: string; size: number }[] = [];
  for (const p of parts) if (isChartPartType(p.contentType)) charts.push({ hash: p.hash, size: p.bytes.byteLength });
  const out = new ReadableCharts(admitChartParts(charts));
  out.typed = new Set(charts.map((c) => c.hash));
  return out;
}

/** Forget the chart parts read (tests). */
export const clearChartReads = (): void => clearChartMemo();

/** Whether the workbook is read for this chart part: a part beyond the admitted set (`readable`, `admitChartParts`) is not drawn, and a part over the size of a chart takes no share (it is refused as it was). A pure function of the part and the set, never of what the cache holds. */
export const chartOverBudget = (hash: string, bytes: Uint8Array, readable?: ReadonlySet<string>): boolean => readable !== undefined && !readable.has(hash) && bytes.byteLength <= MAX_CHART_PART_BYTES;

/** Whether the part is no chart part by its content type (an Excel 2016 `cx:chart`, a part typed `application/xml`): the workbook is not read for it, it is not in the set the budget is about, and its placeholder is the plain one. A plain `readable` set (a test) holds only chart parts. */
export const notChartPart = (hash: string, readable?: ReadonlySet<string>): boolean => readable instanceof ReadableCharts && !readable.typed.has(hash);

/**
 * The source of a chart part drawn at `width` x `height` px (X11c): the geometry as the data URL of an SVG that is checked like any picture's (the allow-list parse and its paint weight, `imageSourceOf`) and the labels of the chart, which the page lays
 * over it as text. `undefined` bytes: the part is not here yet. A chart the reader does not draw is `format`, and one whose SVG the allow-list does not take is `unsafe`.
 */
export function chartSourceOf(hash: string, bytes: Uint8Array | undefined, width: number, height: number): ImageSource {
  if (bytes === undefined) return { why: 'missing' };
  const read = readChartMemo(hash, bytes);
  if (!read.ok) return { why: read.reason === 'too-large' ? 'cap' : 'format' };
  if (pieOver(read.data)) return { why: 'pie' };
  const { svg, ...chart } = chartImageOf(read.data, width, height);
  const source = imageSourceOf(new TextEncoder().encode(svg));
  return 'src' in source ? { ...source, chart } : source;
}

/** What one label of a chart costs the cache besides its characters: the object, its position, anchor, size and weight, and the span the page makes of it. */
export const LABEL_CHARS = 64;
const chartChars = (chart: ChartText): number => chart.label.length + chart.labels.reduce((n: number, l: { text: string }) => n + l.text.length + LABEL_CHARS, 0);

/** What the cache holds in all, in characters (data URLs and the keys of every entry): twice what one render may draw, so the pictures of two views together stay, and the number of pictures does not matter. */
export const MAX_CACHE_CHARS = 2 * MAX_DRAW_TOTAL;

/** Data URLs by the hash of the bytes (a part that is not here is not remembered), the oldest dropped past `limit` characters in all (a sheet with hundreds of small pictures keeps them all; a few large ones do not hold more than the bound). */
export class ImageCache {
  private readonly entries = new Map<string, ImageSource>();
  private chars = 0;
  constructor(private readonly limit = MAX_CACHE_CHARS) {}

  /** What an entry costs in characters: the key, the data URL, and the text of a chart (each label's characters and `LABEL_CHARS` for its position and style). */
  private weight(hash: string, source: ImageSource): number {
    return hash.length + ('src' in source ? source.src.length + (source.chart === undefined ? 0 : chartChars(source.chart)) : 0);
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
