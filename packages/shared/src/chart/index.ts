// Read-only chart renderer (`@b32nio/spindle-shared/chart`, X11): ChartData model, axis scale and SVG drawing.
export * from './types';
export { niceScale, formatNumber } from './scale';
export type { NiceScale } from './scale';
export { renderChartSvg, renderChartImage, CHART_TEXT, MAX_CATEGORY_LABELS, MAX_LEGEND_ENTRIES, chartLabel, escapeXml, stripInvalidXmlChars, safeColor, CHART_PALETTE } from './render';
export type { ChartRenderOptions, ChartLabel, ChartImage } from './render';
export { chartSvgWeight, chartPaintOver, MAX_CHART_PAINT_COST, MAX_PIE_SLICES, pieOver } from './paint';
