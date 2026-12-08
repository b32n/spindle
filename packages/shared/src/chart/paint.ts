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
