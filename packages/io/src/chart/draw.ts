import { chartLabel, chartPaintOver, chartSvgWeight, pieOver, renderChartImage, type ChartData, type ChartImage, type ChartParseResult } from '@b32nio/spindle-shared/chart';
import { unsafeBytes } from '../common/markup-check';
import { decodePart } from '../common/part-text';
import { parseChartXml } from './parse';

// ---------------------------------------------------------------------------
// A kept chart part as a host draws it read only (X11c, sheets): bytes -> ChartData (cached values only), ChartData -> a geometry-only SVG for an `<img>` data URL plus the text to lay over it.
// Pure functions of the bytes and the size; the part is never rewritten. The host decides what a drawing costs (`chartSvgWeight` gives the paint weight of the SVG) and caches by content hash.
// ---------------------------------------------------------------------------

/** The content type S15's content-driven markup check is given for a chart part. */
const CHART_TYPE = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml';

/** Whether a content type is a chart part's: the type ends in `drawingml.chart+xml`, case-sensitive, parameters not accepted (a chartex or an `application/xml` part is not): the one answer the import, the export and the editor use. */
export const isChartPartType = (contentType: string | undefined): boolean => /drawingml\.chart\+xml$/.test(contentType ?? '');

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

/**
 * What one workbook may have read of its chart parts, all paths together (import, export and the editor's render ask the same question of the same set): the most distinct parts and the most bytes of them. A part is parsed synchronously and a
 * 2 MiB one takes long enough to freeze a view, so a file of many large distinct parts would freeze each of the three. The parts read are the first ones by content hash (code units, ascending) that fit, so the choice is the same on every peer, whatever the order of the objects
 * or of the views: the others are kept as written and shown as a placeholder (`xlsx.charts.overBudget`).
 */
export const MAX_CHART_READ_PARTS = 64;
export const MAX_CHART_READ_BYTES = 8 * 1024 * 1024;
export interface ChartReadLimits {
  parts: number;
  bytes: number;
}
export const DEFAULT_CHART_READ_LIMITS: ChartReadLimits = { parts: MAX_CHART_READ_PARTS, bytes: MAX_CHART_READ_BYTES };

/** The hashes of the chart parts a workbook reads, from every chart part it holds (`size` in bytes; a part over `MAX_CHART_PART_BYTES` is never read and takes no share). */
export function admitChartParts(parts: Iterable<{ hash: string; size: number }>, limits: ChartReadLimits = DEFAULT_CHART_READ_LIMITS): Set<string> {
  const distinct = new Map<string, number>();
  for (const p of parts) if (p.size <= MAX_CHART_PART_BYTES) distinct.set(p.hash, p.size);
  const admitted = new Set<string>();
  let bytes = 0;
  for (const hash of [...distinct.keys()].sort((a, b) => (a < b ? -1 : 1))) {
    const size = distinct.get(hash) as number;
    if (admitted.size >= limits.parts || bytes + size > limits.bytes) continue;
    admitted.add(hash);
    bytes += size;
  }
  return admitted;
}

/** What the reads did, for a test or a log: parses made (a part is parsed once for its hash, however many paths ask) and the bytes of them. */
export const chartReadStats = { parses: 0, bytes: 0 };

/** The most parsed charts held (by content hash: an entry never goes stale; the oldest go first). */
export const MAX_CHART_MEMO = 128;
const memo = new Map<string, ChartParseResult>();

/** `readChartPart` once for each content hash, for every path that reads a part (import, export, the editor). */
export function readChartMemo(hash: string, bytes: Uint8Array): ChartParseResult {
  const known = memo.get(hash);
  if (known !== undefined) {
    memo.delete(hash);
    memo.set(hash, known);
    return known;
  }
  chartReadStats.parses++;
  chartReadStats.bytes += bytes.byteLength;
  const result = readChartPart(bytes);
  if (memo.size >= MAX_CHART_MEMO) memo.delete(memo.keys().next().value as string);
  memo.set(hash, result);
  return result;
}

/** Forget what was read and counted (tests). */
export function clearChartMemo(): void {
  memo.clear();
  chartReadStats.parses = 0;
  chartReadStats.bytes = 0;
}

/** Why a chart is a placeholder though the reader could draw it: `budget` (the workbook's chart reads are spent), `cap` (more series or points than the reader draws, or slices of a pie than a sheet draws) or `paint` (over the paint budget at the extent the file gives it). */
export type ChartOver = { reason: 'budget' | 'cap' | 'paint'; weight?: number; worstBox?: true };

/**
 * The box of a chart object that the file gives: its extent when the anchor is a one-cell or absolute one, and none for a two-cell anchor (the usual one of a chart), whose box is where its two cells are now, which the editor works out from the
 * heights and widths of the rows and columns and an import or an export cannot.
 */
export const chartBoxOf = (anchor: 'oneCell' | 'twoCell' | 'absolute', size: { cx: number; cy: number } | undefined): { cx: number; cy: number } | undefined => (anchor === 'twoCell' ? undefined : size);

/**
 * Whether a chart part, shown in a box of `size` (EMU, from `chartBoxOf`), is a placeholder for a cost and why: the one answer the import and the export tell (once for each content hash, `xlsx.charts.overBudget`). A box that is not known
 * (`undefined`) is taken at the largest bitmap the editor paints (`MAX_SVG_RASTER_PX`, 0.4 MP), the worst case, so that every chart the editor could show as a placeholder for its paint is told (the report may tell a chart the editor draws in a
 * smaller box; it never leaves out one the editor does not draw). `undefined`: it is drawn, or it is not drawn for another reason (a type, a cache or a part the reader does not draw: `xlsx.charts`). `weight` caches the weights by part and size.
 */
export function chartOver(hash: string, bytes: Uint8Array, size: { cx: number; cy: number } | undefined, admitted: ReadonlySet<string>, weights: Map<string, number | undefined> = new Map()): ChartOver | undefined {
  if (bytes.byteLength > MAX_CHART_PART_BYTES) return undefined;
  if (!admitted.has(hash)) return { reason: 'budget' };
  const read = readChartMemo(hash, bytes);
  if (!read.ok) return read.reason === 'too-large' ? { reason: 'cap' } : undefined;
  // (a pie of more slices than a sheet draws is the cap's, whatever its weight: a pie of ~2,000 slices has none, the allow-list refuses it)
  if (pieOver(read.data)) return { reason: 'cap' };
  const key = `${hash}|${size?.cx ?? ''}x${size?.cy ?? ''}`;
  if (!weights.has(key)) weights.set(key, chartPaintWeight(read.data, size));
  const weight = weights.get(key);
  if (weight === undefined || !chartPaintOver(weight, size === undefined ? undefined : (size.cx / 9525) * (size.cy / 9525))) return undefined;
  return size === undefined ? { reason: 'paint', weight, worstBox: true } : { reason: 'paint', weight };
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
 * The paint weight (`SVG_WEIGHTS`) of a chart read from a part, at the extent the file gives its object (`size`, EMU; the renderer's default when none), or `undefined` when the part is not drawn
 * (an SVG the allow-list does not take or that is over `svgBytes`, the sniffer's own cap by default). What an import and an export can tell of a chart without a view: the editor decides again at
 * the size of the box it is drawn at.
 */
export function chartPaintWeight(data: ChartData, size?: { cx: number; cy: number }, svgBytes?: number): number | undefined {
  const width = size === undefined ? CHART_DEFAULT_SIZE.width : size.cx / 9525;
  const height = size === undefined ? CHART_DEFAULT_SIZE.height : size.cy / 9525;
  return chartSvgWeight(chartImageOf(data, width, height).svg, svgBytes);
}
