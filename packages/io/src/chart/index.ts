// Read-only chart support (`@b32nio/spindle-io/chart`, X11): DrawingML chart part -> ChartData for the shared SVG renderer.
export { parseChartXml } from './parse';
export { readChartPart, chartImageOf, chartPaintWeight, readChartMemo, clearChartMemo, chartReadStats, chartOver, chartBoxOf, admitChartParts, isChartPartType, MAX_CHART_PART_BYTES, CHART_DEFAULT_SIZE, MAX_CHART_READ_PARTS, MAX_CHART_READ_BYTES, MAX_CHART_MEMO, DEFAULT_CHART_READ_LIMITS } from './draw';
export type { ChartDrawing, ChartOver, ChartReadLimits } from './draw';
