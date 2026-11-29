import { parseChartXml } from '@b32nio/spindle-io/chart';
import { chartLabel, renderChartSvg, type ChartData } from '@b32nio/spindle-shared/chart';
import type { OpaquePart } from '@b32nio/spindle-shared/opaque';

/** A chart drawn read-only from the cached values of its stored part: the `<svg>` markup and its accessible name. */
export interface OpaqueChartDrawing {
  svg: string;
  label: string;
}

/** Entries kept per cache: enough for a 100-chart deck at a few sizes each, small enough to stay bounded. */
const CACHE_CAP = 256;

/** Largest chart part drawn (bytes): a cached chart is a few KB, and parsing is synchronous on the main thread. */
const MAX_PART_BYTES = 2 * 1024 * 1024;

// the renderer's own size bounds, applied before the cache key so out-of-range frames share one entry
const MIN_SIZE = 80;
const MAX_SIZE = 8192;
const clampSize = (n: number): number => Math.min(MAX_SIZE, Math.max(MIN_SIZE, Math.round(n)));

// Parsing is lazy (first draw) and cached per part hash, so a deck of charts does not re-parse on every render. A part is
// content-addressed and immutable, so the entry never goes stale; `null` remembers "not drawable" (the placeholder stays).
const parsed = new Map<string, ChartData | null>();
const drawn = new Map<string, OpaqueChartDrawing>();

function remember<V>(cache: Map<string, V>, key: string, value: V): V {
  if (cache.size >= CACHE_CAP) cache.delete(cache.keys().next().value as string);
  cache.set(key, value);
  return value;
}

function chartData(part: OpaquePart): ChartData | null {
  if (parsed.has(part.hash)) return parsed.get(part.hash) as ChartData | null;
  let data: ChartData | null = null;
  if (part.bytes.byteLength <= MAX_PART_BYTES) {
    try {
      const result = parseChartXml(new TextDecoder('utf-8').decode(part.bytes));
      if (result.ok) data = result.data;
    } catch {
      // never expected (the reader does not throw), but a throw must leave the placeholder, not unmount the stage
    }
  }
  return remember(parsed, part.hash, data);
}

/**
 * The chart of a cached chart part as an SVG sized to the element's frame (width x height), or `undefined` when the part is
 * missing or the chart is not one the reader draws (scatter, area, 3-D, combo, stacked, multi-series pie, empty...): the
 * caller keeps its labelled placeholder. Display only; the part itself is never touched.
 */
export function opaqueChartDrawing(part: OpaquePart | undefined, width: number, height: number): OpaqueChartDrawing | undefined {
  if (!part) return undefined;
  const w = clampSize(width);
  const h = clampSize(height);
  const key = `${part.hash}:${w}x${h}`;
  const hit = drawn.get(key);
  if (hit) return hit;
  const data = chartData(part);
  if (!data) return undefined;
  try {
    return remember(drawn, key, { svg: renderChartSvg(data, { width: w, height: h }), label: chartLabel(data) });
  } catch {
    return undefined;
  }
}

/** Forget everything cached (tests). */
export function clearOpaqueChartCache(): void {
  parsed.clear();
  drawn.clear();
}
