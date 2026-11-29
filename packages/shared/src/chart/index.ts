// Read-only chart renderer (`@b32nio/spindle-shared/chart`, X11): ChartData model, axis scale and SVG drawing.
export * from './types';
export { niceScale, formatNumber } from './scale';
export type { NiceScale } from './scale';
export { renderChartSvg, chartLabel, escapeXml, stripInvalidXmlChars, safeColor, CHART_PALETTE } from './render';
export type { ChartRenderOptions } from './render';
