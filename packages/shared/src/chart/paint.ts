import type { ChartData } from './types';
import { MAX_SVG_RASTER_PX, sniffImage, svgPaintCost } from '../image-sniff';

// What a chart's geometry costs the browser to paint, by the weights of the S16 allow-list (`SVG_WEIGHTS`): here so that the chart reader of `@b32nio/spindle-io/chart` reaches the sniffer through this entry and not through
// the whole of `@b32nio/spindle-shared`.

/** The paint weight of a chart's SVG (`ChartImage.svg`), or `undefined` when the allow-list does not take it or it is over `svgBytes` (the sniffer's own cap by default). */
export function chartSvgWeight(svg: string, svgBytes?: number): number | undefined {
  const info = sniffImage(new TextEncoder().encode(svg), svgBytes);
  return info.format === 'svg' && info.refused === undefined ? info.weight : undefined;
}

/**
 * The most paint cost (`svgPaintCost`) one chart may have: 60, the bound of a picture (`MAX_SVG_PAINT_COST`), which is a paint weight of 150 at the largest bitmap (0.4 MP) and 240 at a quarter of a megapixel or less. It is a constant of its own so that charts can be held
 * tighter than pictures without a change to the picture budget. A chart is a tally of many small shapes; what WebKit spends on one is a floor (the bitmap's PNG encode) and a share for the shapes, which the weights count.
 */
export const MAX_CHART_PAINT_COST = 60;

/** Whether a drawing of paint `weight` is over the paint budget of one chart when painted into `px` pixels; `undefined` is the largest bitmap the editor paints (`MAX_SVG_RASTER_PX`), the worst case. */
export const chartPaintOver = (weight: number, px?: number): boolean => svgPaintCost(weight, px ?? MAX_SVG_RASTER_PX) > MAX_CHART_PAINT_COST;

/**
 * The most slices of a pie a sheet draws: 12. A slice is a path with an arc, so the paint weight alone would admit more (a pie of 18 weighs as much as the cost bound allows); the image form of a pie (`renderChartImage`) draws the slice boundaries once, as one
 * filled path of one-unit-wide bars, and not the outline of each slice, which is what a pie costs most to paint on WebKit. A pie of more slices is a placeholder under `xlsx.charts.overBudget` (the cap), whatever its weight. The renderer draws any number (slides draw their pies as they did).
 */
export const MAX_PIE_SLICES = 12;

/** Whether a pie has more points than a sheet draws as slices (`MAX_PIE_SLICES`). */
export const pieOver = (data: ChartData): boolean => data.kind === 'pie' && (data.series[0]?.values.length ?? 0) > MAX_PIE_SLICES;
