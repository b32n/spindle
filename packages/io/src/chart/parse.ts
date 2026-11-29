import { CHART_LIMITS, stripInvalidXmlChars, type ChartKind, type ChartParseResult, type ChartSeries } from '@b32nio/spindle-shared/chart';
import { descendants, kid, kids, parseXml, type XmlElement } from '../xlsx/xml';

// ---------------------------------------------------------------------------
// DrawingML chart part (`c:chartSpace`) -> ChartData, from the CACHED values only (c:numCache, c:strCache), for the
// read-only renderer (X11). Safety is the shared importer parser (`parseXml`: no entity expansion, DOCTYPE removed,
// depth cap, never throws) plus the series/point caps of CHART_LIMITS. Anything this does not draw (scatter, area,
// combo, 3-D, stacked, log or reversed value axis) answers `{ ok: false, reason }` and the caller keeps its placeholder. The part is never rewritten.
// ---------------------------------------------------------------------------

const DRAWN = ['barChart', 'lineChart', 'pieChart'];
const HEX = /^[0-9a-fA-F]{6}$/;
// Unambiguous alternation: `\d+\.?\d*` backtracks quadratically on a long digit run.
const DECIMAL = /^[+-]?(\d+(\.\d*)?|\.\d+)([eE][+-]?\d+)?$/;

const clean = (s: string): string => stripInvalidXmlChars(s).trim();

/** The chart-type elements of the plot area: every `c:*Chart` child (`c:*Chart3D` and the others included). */
const typeElements = (plot: XmlElement): XmlElement[] => plot.children.filter((c) => /Chart$/.test(c.name));

/** Points of a `c:numCache`/`c:strCache`/`c:numRef`-style container as a sparse index -> text map. */
function cachePoints(container: XmlElement | undefined): { count: number; pts: Map<number, string> } | undefined {
  const cache = kid(kid(container, 'numRef'), 'numCache') ?? kid(kid(container, 'strRef'), 'strCache') ?? kid(kid(container, 'multiLvlStrRef'), 'multiLvlStrCache') ?? kid(container, 'numLit') ?? kid(container, 'strLit');
  if (!cache) return undefined;
  const pts = new Map<number, string>();
  // a multi-level cache keeps its points per `c:lvl`; the first level is the innermost (the labels next to the data)
  const source = cache.name === 'multiLvlStrCache' ? (kid(cache, 'lvl') ?? cache) : cache;
  for (const pt of kids(source, 'pt')) {
    const idx = /^\d+$/.test(pt.attrs.idx ?? '') ? Number(pt.attrs.idx) : -1;
    if (idx >= 0 && idx < CHART_LIMITS.maxPoints) pts.set(idx, clean(kid(pt, 'v')?.text ?? ''));
  }
  const declared = Number(kid(cache, 'ptCount')?.attrs.val);
  const max = pts.size > 0 ? Math.max(...pts.keys()) + 1 : 0;
  return { count: Number.isInteger(declared) && declared > 0 ? declared : max, pts };
}

// Known limitation: a numeric category cache (dates with a `c:formatCode`) shows the raw serial numbers as labels.

/**
 * The chart title: rich text (paragraphs joined by a space) or a cell-linked `c:strRef` cache. A `c:title` without
 * `c:tx` is Excel's automatic title, which is the series name of a single-series chart (`auto`); none otherwise.
 */
function titleText(el: XmlElement | undefined, auto: string): string | undefined {
  const tx = kid(el, 'tx');
  if (el && !tx) return auto === '' ? undefined : auto;
  const paragraphs = descendants(tx, 'p').map((p) => descendants(p, 't').map((x) => x.text).join(''));
  const t = clean(paragraphs.length > 0 ? paragraphs.join(' ') : (cachePoints(tx)?.pts.get(0) ?? ''));
  return t === '' ? undefined : t;
}

/** The series name: a cell-linked cache, or the literal `c:tx/c:v`. */
function seriesName(tx: XmlElement | undefined): string {
  return cachePoints(tx)?.pts.get(0) || clean(kid(tx, 'v')?.text ?? '');
}

/** A cached value as a number: decimal notation only (`Number` would also take `0x10`), finite, else null. */
function toNumber(text: string | undefined): number | null {
  if (text === undefined || !DECIMAL.test(text)) return null;
  const n = Number(text);
  return Number.isFinite(n) ? n : null;
}

/** A fixed axis bound (`c:min`/`c:max` `val`), or null when absent or not a usable number. */
function axisBound(el: XmlElement | undefined): number | null {
  const n = toNumber(el?.attrs.val);
  return n !== null && Math.abs(n) <= 1e100 ? n : null;
}

/** `#rrggbb` from the series' own solid fill (or line colour), when it states a plain sRGB one. */
function seriesColor(ser: XmlElement, kind: ChartKind): string | undefined {
  const spPr = kid(ser, 'spPr');
  const fill = kind === 'line' ? kid(kid(spPr, 'ln'), 'solidFill') : kid(spPr, 'solidFill');
  const val = kid(fill, 'srgbClr')?.attrs.val;
  return val !== undefined && HEX.test(val) ? `#${val.toLowerCase()}` : undefined;
}

function kindOf(el: XmlElement): ChartKind | ChartParseResult {
  if (!DRAWN.includes(el.name)) return { ok: false, reason: 'unsupported-type' };
  const grouping = kid(el, 'grouping')?.attrs.val;
  if (grouping === 'stacked' || grouping === 'percentStacked') return { ok: false, reason: 'stacked' };
  if (el.name === 'pieChart') return 'pie';
  if (el.name === 'lineChart') return 'line';
  return kid(el, 'barDir')?.attrs.val === 'bar' ? 'bar' : 'column';
}

/** Read a chart part's XML into a drawable ChartData, or say why not. Never throws. No size cap here: callers must only reach it through the importer's part-size cap. */
export function parseChartXml(xml: string): ChartParseResult {
  const root = parseXml(xml);
  if (!root || root.name !== 'chartSpace') return { ok: false, reason: 'malformed' };
  const chart = kid(root, 'chart');
  const plot = kid(chart, 'plotArea');
  if (!chart || !plot) return { ok: false, reason: 'no-chart' };
  const types = typeElements(plot);
  if (types.length === 0) return { ok: false, reason: 'no-chart' };
  if (types.length > 1) return { ok: false, reason: 'combo' };
  const el = types[0];
  const kind = kindOf(el);
  if (typeof kind !== 'string') return kind;
  // Excel plots and lists series by `c:order`, not document order (stable for ties and missing orders)
  const orderOf = (e: XmlElement): number => {
    const o = kid(e, 'order')?.attrs.val ?? '';
    return /^\d+$/.test(o) ? Number(o) : Infinity;
  };
  const sers = kids(el, 'ser')
    .map((e, i) => ({ e, i }))
    .sort((a, b) => orderOf(a.e) - orderOf(b.e) || a.i - b.i)
    .map((x) => x.e);
  if (sers.length === 0) return { ok: false, reason: 'empty' };
  // a pie draws one series; hiding the rest silently would misreport the chart
  if (kind === 'pie' && sers.length > 1) return { ok: false, reason: 'multi-series-pie' };
  if (sers.length > CHART_LIMITS.maxSeries) return { ok: false, reason: 'too-large' };
  const series: ChartSeries[] = [];
  let categories: string[] = [];
  let count = 0;
  for (const ser of sers) {
    const values = cachePoints(kid(ser, 'val'));
    if (values && values.count > CHART_LIMITS.maxPoints) return { ok: false, reason: 'too-large' };
    count = Math.max(count, values?.count ?? 0);
    const cats = cachePoints(kid(ser, 'cat'));
    // the declared count is attacker-controlled: cap it before any array is sized from it
    if (cats && cats.count > CHART_LIMITS.maxPoints) return { ok: false, reason: 'too-large' };
    if (cats && cats.count > categories.length) categories = Array.from({ length: cats.count }, (_, i) => cats.pts.get(i) ?? '');
    const color = seriesColor(ser, kind);
    series.push({
      name: seriesName(kid(ser, 'tx')) || `Series${series.length + 1}`,
      ...(color ? { color } : {}),
      values: Array.from({ length: values?.count ?? 0 }, (_, i) => toNumber(values?.pts.get(i))),
    });
  }
  if (count === 0) return { ok: false, reason: 'empty' };
  const n = Math.max(count, categories.length);
  for (const s of series) while (s.values.length < n) s.values.push(null);
  while (categories.length < n) categories.push(String(categories.length + 1));
  // a value axis the renderer cannot reproduce (log scale, reversed) would be drawn on the wrong scale: keep the placeholder
  const scaling = kid(kid(plot, 'valAx'), 'scaling');
  if (kid(scaling, 'logBase') !== undefined || kid(scaling, 'orientation')?.attrs.val === 'maxMin') return { ok: false, reason: 'value-axis' };
  const valueMin = axisBound(kid(scaling, 'min'));
  const valueMax = axisBound(kid(scaling, 'max'));
  const title = titleText(kid(chart, 'title'), series.length === 1 ? series[0].name : '');
  const blanks = kid(chart, 'dispBlanksAs')?.attrs.val;
  const blanksAs = kind === 'line' && (blanks === 'span' || blanks === 'zero') ? blanks : undefined;
  const reverse = kid(kid(kid(plot, 'catAx'), 'scaling'), 'orientation')?.attrs.val === 'maxMin';
  return { ok: true, data: { kind, ...(reverse ? { reverseCategories: true } : {}), ...(valueMin !== null ? { valueMin } : {}), ...(valueMax !== null ? { valueMax } : {}), ...(title ? { title } : {}), ...(blanksAs ? { blanksAs } : {}), categories, series, legend: kid(chart, 'legend') !== undefined } };
}
