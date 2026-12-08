import { chartLabel, renderChartImage, type ChartData, type ChartImage, type ChartParseResult } from '@b32nio/spindle-shared/chart';
import { sniffImage } from '@b32nio/spindle-shared';
import { unsafeBytes } from '../xlsx/opaque/closure';
import { decodePart } from '../xlsx/read/package';
import { parseChartXml } from './parse';

// ---------------------------------------------------------------------------
// A kept chart part as a host draws it read only (X11c, sheets): bytes -> ChartData (cached values only), ChartData -> a geometry-only SVG for an `<img>` data URL plus the text to lay over it.
// Pure functions of the bytes and the size; the part is never rewritten. The host decides what a drawing costs (`sniffImage` gives the paint weight of the SVG) and caches by content hash.
// ---------------------------------------------------------------------------

/** The content type S15's content-driven markup check is given for a chart part. */
const CHART_TYPE = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml';

/** The largest chart part read (bytes): a cached chart is a few KB, and parsing is synchronous. */
export const MAX_CHART_PART_BYTES = 2 * 1024 * 1024;

/** The size a chart is drawn at to find its paint weight when the file gives its object none (the renderer's own default). */
export const CHART_DEFAULT_SIZE = { width: 480, height: 320 } as const;

/**
 * A chart part's bytes as a drawable chart, or why not. A part over `MAX_CHART_PART_BYTES`, or with a document type, an entity declaration, a processing instruction
 * other than the XML declaration at the start, or an XML declaration that is not the one the grammar has (S15's rule: `unsafeBytes`), is refused whoever wrote it:
 * a peer's part is not trusted because the file was. Never throws.
 */
export function readChartPart(bytes: Uint8Array): ChartParseResult {
  if (bytes.byteLength > MAX_CHART_PART_BYTES) return { ok: false, reason: 'part-size' };
  if (unsafeBytes(bytes, CHART_TYPE) !== undefined) return { ok: false, reason: 'unsafe' };
  return parseChartXml(decodePart(bytes));
}

/** A chart drawn for a host: the geometry-only SVG and labels (`ChartImage`) and the accessible name of the chart. */
export interface ChartDrawing extends ChartImage {
  label: string;
}

/** The drawing of `data` at `width` x `height` px (the renderer clamps both to 80 .. 8192). */
export function chartImageOf(data: ChartData, width: number, height: number): ChartDrawing {
  return { ...renderChartImage(data, { width, height }), label: chartLabel(data) };
}

/**
 * The paint weight (`SVG_WEIGHTS`) of the chart of a part at the extent the file gives its object (`size`, EMU; the renderer's default when none), or `undefined` when the part is not drawn
 * (a chart the reader does not draw, a part that is refused, an SVG the allow-list does not take or that is over `svgBytes`, the sniffer's own cap by default). What an import and an export can tell of a chart without a view: the editor decides again at
 * the size of the box it is drawn at.
 */
export function chartPaintWeight(bytes: Uint8Array, size?: { cx: number; cy: number }, svgBytes?: number): number | undefined {
  const read = readChartPart(bytes);
  if (!read.ok) return undefined;
  const width = size === undefined ? CHART_DEFAULT_SIZE.width : size.cx / 9525;
  const height = size === undefined ? CHART_DEFAULT_SIZE.height : size.cy / 9525;
  const info = sniffImage(new TextEncoder().encode(chartImageOf(read.data, width, height).svg), svgBytes);
  return info.format === 'svg' && info.refused === undefined ? info.weight : undefined;
}
