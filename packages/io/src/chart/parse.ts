import { CHART_LIMITS, type ChartKind, type ChartParseResult, type ChartSeries } from '@b32nio/spindle-shared/chart';
import { descendants, kid, kids, parseXml, type XmlElement } from '../xlsx/xml';

// ---------------------------------------------------------------------------
// DrawingML chart part (`c:chartSpace`) -> ChartData, from the CACHED values only (c:numCache, c:strCache), for the
// read-only renderer (X11). Safety is the shared importer parser (`parseXml`: no entity expansion, DOCTYPE removed,
// depth cap, never throws) plus the series/point caps of CHART_LIMITS. Anything this does not draw (scatter, area,
// combo, 3-D, stacked) answers `{ ok: false, reason }` and the caller keeps its placeholder. The part is never rewritten.
// ---------------------------------------------------------------------------

const DRAWN = ['barChart', 'lineChart', 'pieChart'];
const HEX = /^[0-9a-fA-F]{6}$/;

/** The chart-type elements of the plot area: every `c:*Chart` child (`c:*Chart3D` and the others included). */
const typeElements = (plot: XmlElement): XmlElement[] => plot.children.filter((c) => /Chart$/.test(c.name));

/** Points of a `c:numCache`/`c:strCache`/`c:numRef`-style container as a sparse index -> text map. */
function cachePoints(container: XmlElement | undefined): { count: number; pts: Map<number, string> } | undefined {
  const cache = kid(kid(container, 'numRef'), 'numCache') ?? kid(kid(container, 'strRef'), 'strCache') ?? kid(kid(container, 'multiLvlStrRef'), 'multiLvlStrCache') ?? kid(container, 'numLit') ?? kid(container, 'strLit');
  if (!cache) return undefined;
  const pts = new Map<number, string>();
  for (const pt of kids(cache, 'pt')) {
    const idx = Number(pt.attrs.idx);
    if (Number.isInteger(idx) && idx >= 0 && idx < CHART_LIMITS.maxPoints) pts.set(idx, (kid(pt, 'v')?.text ?? '').trim());
  }
  const declared = Number(kid(cache, 'ptCount')?.attrs.val);
  const max = pts.size > 0 ? Math.max(...pts.keys()) + 1 : 0;
  return { count: Number.isInteger(declared) && declared > 0 ? declared : max, pts };
}

function titleText(el: XmlElement | undefined): string | undefined {
  const t = descendants(kid(el, 'tx'), 't')
    .map((x) => x.text)
    .join('')
    .trim();
  return t === '' ? undefined : t;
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

/** Read a chart part's XML into a drawable ChartData, or say why not. Never throws. */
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
  const sers = kids(el, 'ser');
  if (sers.length === 0) return { ok: false, reason: 'empty' };
  if (sers.length > CHART_LIMITS.maxSeries) return { ok: false, reason: 'too-large' };
  const series: ChartSeries[] = [];
  let categories: string[] = [];
  let count = 0;
  for (const ser of sers) {
    const values = cachePoints(kid(ser, 'val'));
    if (values && values.count > CHART_LIMITS.maxPoints) return { ok: false, reason: 'too-large' };
    count = Math.max(count, values?.count ?? 0);
    const cats = cachePoints(kid(ser, 'cat'));
    if (cats && cats.count > categories.length) categories = Array.from({ length: cats.count }, (_, i) => cats.pts.get(i) ?? '');
    const nameCache = cachePoints(kid(ser, 'tx'));
    series.push({
      name: nameCache?.pts.get(0) || `Series ${series.length + 1}`,
      ...(seriesColor(ser, kind) ? { color: seriesColor(ser, kind) } : {}),
      values: Array.from({ length: values?.count ?? 0 }, (_, i) => {
        const n = Number(values?.pts.get(i));
        return values?.pts.has(i) && values.pts.get(i) !== '' && Number.isFinite(n) ? n : null;
      }),
    });
  }
  if (count === 0) return { ok: false, reason: 'empty' };
  const n = Math.max(count, categories.length);
  if (n > CHART_LIMITS.maxPoints) return { ok: false, reason: 'too-large' };
  for (const s of series) while (s.values.length < n) s.values.push(null);
  while (categories.length < n) categories.push(String(categories.length + 1));
  const title = titleText(kid(chart, 'title'));
  return { ok: true, data: { kind, ...(title ? { title } : {}), categories, series, legend: kid(chart, 'legend') !== undefined } };
}
