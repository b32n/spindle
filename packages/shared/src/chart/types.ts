// The small chart model of the read-only chart renderer (X11): what a DrawingML chart part states in its cached values,
// nothing more. Parsing lives in @b32nio/spindle-io/chart, drawing in ./render; this module is pure data (no DOM).

/** The chart types the renderer draws. Everything else keeps the placeholder. */
export type ChartKind = 'bar' | 'column' | 'line' | 'pie';

export interface ChartSeries {
  name: string;
  /** `#rrggbb` when the chart states a plain colour for the series; otherwise the renderer picks from its palette. */
  color?: string;
  /** One entry per category; `null` for a point the cache does not hold. */
  values: (number | null)[];
}

export interface ChartData {
  kind: ChartKind;
  title?: string;
  categories: string[];
  series: ChartSeries[];
  legend: boolean;
  /** The category axis runs in reverse (`c:orientation val="maxMin"`). */
  reverseCategories?: boolean;
  /** Fixed value-axis bounds (`c:scaling/c:min`, `c:max`); the axis auto-scales where absent. */
  valueMin?: number;
  valueMax?: number;
  /** How a line treats a missing value (`c:dispBlanksAs`): `gap` (the default when absent), `span` bridges it, `zero` plots 0. */
  blanksAs?: 'gap' | 'span' | 'zero';
}

/** Why a chart is not drawn (the placeholder stays). */
export type ChartUnsupportedReason =
  | 'malformed'
  | 'no-chart'
  | 'unsupported-type'
  | 'combo'
  | 'stacked'
  | 'empty'
  | 'too-large'
  | 'multi-series-pie'
  | 'value-axis'
  /** The part is over the size a host reads (`MAX_CHART_PART_BYTES`), or holds a document type, an entity declaration or a processing instruction (S15's rule for any part that is read). */
  | 'part-size'
  | 'unsafe';

export type ChartParseResult = { ok: true; data: ChartData } | { ok: false; reason: ChartUnsupportedReason };

/** Size caps for one chart: a cache larger than this is not drawn. */
export const CHART_LIMITS = { maxSeries: 64, maxPoints: 2000 } as const;
