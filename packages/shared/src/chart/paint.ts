import type { ChartData } from './types';
import { MAX_SVG_RASTER_PX, sniffImage, svgOverBudget } from '../image-sniff';

// What a chart's geometry costs the browser to paint, by the weights of the S16 allow-list (`SVG_WEIGHTS`): here so that the chart reader of `@b32nio/spindle-io/chart` reaches the sniffer through this entry and not through
// the whole of `@b32nio/spindle-shared`.

/** The paint weight of a chart's SVG (`ChartImage.svg`), or `undefined` when the allow-list does not take it or it is over `svgBytes` (the sniffer's own cap by default). */
export function chartSvgWeight(svg: string, svgBytes?: number): number | undefined {
  const info = sniffImage(new TextEncoder().encode(svg), svgBytes);
  return info.format === 'svg' && info.refused === undefined ? info.weight : undefined;
}

/** Whether a drawing of paint `weight` is over the paint budget of one picture when painted into `px` pixels; `undefined` is the largest bitmap the editor paints (`MAX_SVG_RASTER_PX`), the worst case. */
export const chartPaintOver = (weight: number, px?: number): boolean => svgOverBudget(weight, px ?? MAX_SVG_RASTER_PX);

/**
 * The most slices of a pie a sheet draws. A slice is a path with an arc: the pie of 24 slices weighs 165 (the top of the paint budget's range at 800 x 500 px) and was the one first cold paint over 250 ms in CI on WebKit (259 ms, S-FIO-38 at 2c8e1554, once;
 * the other paints of it 70 to 131 ms); the pie of 12 slices is the shape the data shows at 84 to 104 ms median and at most 149 ms. A pie of more slices is a placeholder under `xlsx.charts.overBudget` (the cap), whatever its weight, so what the budget admits of a pie is the
 * shape S-FIO-38 measures. The renderer draws any number (slides draw their pies as they did).
 */
export const MAX_PIE_SLICES = 12;

/** Whether a pie has more points than a sheet draws as slices (`MAX_PIE_SLICES`). */
export const pieOver = (data: ChartData): boolean => data.kind === 'pie' && (data.series[0]?.values.length ?? 0) > MAX_PIE_SLICES;
