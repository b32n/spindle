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
 * The most paint cost (`svgPaintCost`) one chart may have: 40, against the 60 of a picture (`MAX_SVG_PAINT_COST`). A chart is a tally of many small shapes, and the first paint of one in a process is the slow one (a line chart weighing 119 to 150 at 800 x 500 px
 * came within tens of milliseconds of the 250 ms bound on WebKit in CI), so a chart is admitted up to a weight of 100 at the largest bitmap (0.4 MP) and 160 at a quarter of a megapixel or less.
 */
export const MAX_CHART_PAINT_COST = 60;

/** Whether a drawing of paint `weight` is over the paint budget of one chart when painted into `px` pixels; `undefined` is the largest bitmap the editor paints (`MAX_SVG_RASTER_PX`), the worst case. */
export const chartPaintOver = (weight: number, px?: number): boolean => svgPaintCost(weight, px ?? MAX_SVG_RASTER_PX) > MAX_CHART_PAINT_COST;

/**
 * The most slices of a pie a sheet draws. A slice is a path with an arc, and the first paint of a pie in a process is the slow one, whatever its weight (a pie of 24 slices and one of 12 each came to or past the 250 ms bound on WebKit in CI);
 * the cap makes the admitted pie the one of 5 slices, a measured safe size (the shape S-FIO-38 measures; pies of 6 to 11 slices were not measured, so 5 is not claimed to be the most that would pass). A pie of more slices is a placeholder under
 * `xlsx.charts.overBudget` (the cap), whatever its weight. The renderer draws any number (slides draw their pies as they did).
 */
export const MAX_PIE_SLICES = 12;

/** Whether a pie has more points than a sheet draws as slices (`MAX_PIE_SLICES`). */
export const pieOver = (data: ChartData): boolean => data.kind === 'pie' && (data.series[0]?.values.length ?? 0) > MAX_PIE_SLICES;
