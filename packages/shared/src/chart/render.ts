import type { ChartData } from './types';
import { formatNumber, niceScale } from './scale';

// ---------------------------------------------------------------------------
// ChartData -> SVG string, display only (X11). Deterministic: same data and options, same bytes. No DOM, no fonts
// beyond generic families, no URLs, scripts or styles from the data: every piece of text is escaped and every colour
// must be `#rrggbb` or the palette is used.
// ---------------------------------------------------------------------------

export interface ChartRenderOptions {
  width?: number;
  height?: number;
}

/** Categorical palette used when a series (or a pie slice) states no colour. */
export const CHART_PALETTE = ['#4472c4', '#ed7d31', '#a5a5a5', '#ffc000', '#5b9bd5', '#70ad47', '#264478', '#9e480e'] as const;

const TEXT = '#404040';
const GRID = '#d9d9d9';
const FONT = 'font-family="sans-serif"';

/** Remove what XML 1.0 forbids in text (control characters, lone surrogates, U+FFFE/U+FFFF). */
export function stripInvalidXmlChars(s: string): string {
  return s.replace(/[^\t\n\r\u0020-\uD7FF\uE000-\uFFFD\u{10000}-\u{10FFFF}]/gu, '');
}

/** Escape text for element content and attribute values; characters XML cannot carry are dropped. */
export function escapeXml(s: string): string {
  return stripInvalidXmlChars(s).replace(/[&<>"']/g, (c) => (c === '&' ? '&amp;' : c === '<' ? '&lt;' : c === '>' ? '&gt;' : c === '"' ? '&quot;' : '&#39;'));
}

/** `#rrggbb` (lower-cased) or `undefined`. */
export function safeColor(c: string | undefined): string | undefined {
  return c !== undefined && /^#[0-9a-fA-F]{6}$/.test(c) ? c.toLowerCase() : undefined;
}

const DEFAULT_WIDTH = 480;
const DEFAULT_HEIGHT = 320;
const MIN_SIZE = 80;
const MAX_SIZE = 8192;
const MAX_LEGEND_ROWS = 3;
const MAX_LABEL = 300;
/** Values beyond this are treated as missing: arithmetic on them overflows to Infinity/NaN. */
const MAX_VALUE = 1e100;
/** Per-point elements (bars, dots, category labels) drawn at most; above it every n-th category is drawn, which bounds the SVG size. */
const MAX_DRAWN = 2000;
/** The text of the image form (`renderChartImage`, the sheets' page nodes) is bounded: category labels at most (above it every n-th category is labelled, from the first) and legend entries at most (then "…n more"), so with the ticks and the title the pieces of text of one chart are bounded whatever the cache holds. The markup form (`renderChartSvg`, slides) is not thinned: it is what it was. */
export const MAX_CATEGORY_LABELS = 40;
export const MAX_LEGEND_ENTRIES = 24;

const clampSize = (n: unknown, fallback: number): number => (typeof n === 'number' && Number.isFinite(n) ? Math.min(MAX_SIZE, Math.max(MIN_SIZE, n)) : fallback);
const usable = (v: number | null): v is number => v !== null && Number.isFinite(v) && Math.abs(v) <= MAX_VALUE;

const num = (n: number): string => String(Number(n.toFixed(2)));
const palette = (i: number): string => CHART_PALETTE[i % CHART_PALETTE.length];

/** The accessible name: title, kind and a series summary. */
export function chartLabel(d: ChartData): string {
  const names = trim(d.series.map((s) => s.name).join(', '), MAX_LABEL);
  const points = d.categories.length;
  return `${d.title ? `${trim(d.title, 80)}: ` : ''}${d.kind} chart, ${d.series.length} series${names ? ` (${names})` : ''}, ${points} categories`;
}

/** One piece of chart text, positioned on the chart's own pixel grid (`x`, `y` is the baseline start/middle/end point as in SVG `text`). */
export interface ChartLabel {
  text: string;
  x: number;
  y: number;
  anchor: 'start' | 'middle' | 'end';
  size: number;
  bold: boolean;
}

// Where `text` puts a piece of text instead of writing a `<text>` element: set by `renderChartImage` for its one synchronous call.
let sink: ChartLabel[] | undefined;

function text(x: number, y: number, s: string, anchor: 'start' | 'middle' | 'end', size: number, bold = false): string {
  if (sink !== undefined) {
    sink.push({ text: stripInvalidXmlChars(s), x: Number(num(x)), y: Number(num(y)), anchor, size, bold });
    return '';
  }
  return `<text x="${num(x)}" y="${num(y)}" text-anchor="${anchor}" font-size="${size}" fill="${TEXT}" ${FONT}${bold ? ' font-weight="bold"' : ''}>${escapeXml(s)}</text>`;
}

/** Shorten to `max` characters (code points, so a surrogate pair is never split) with an ellipsis. */
function trim(s: string, max: number): string {
  const chars = Array.from(s);
  return chars.length > max ? `${chars.slice(0, max - 1).join('')}…` : s;
}

/** Legend items laid out in one row (or wrapped, at most MAX_LEGEND_ROWS rows, then "…n more"); returns the markup and its height. */
function legend(items: { name: string; color: string }[], width: number, top: number): { svg: string; height: number } {
  let x = 12;
  let y = top;
  let svg = '';
  for (let i = 0; i < items.length; i++) {
    const it = items[i];
    const label = trim(it.name, 24);
    const w = 22 + Array.from(label).length * 6.2 + 12;
    if (sink !== undefined && i >= MAX_LEGEND_ENTRIES) {
      svg += text(x, y, `…${items.length - i} more`, 'start', 11);
      break;
    }
    if (x + w > width && x > 12) {
      if (y - top >= (MAX_LEGEND_ROWS - 1) * 16) {
        svg += text(x, y, `…${items.length - i} more`, 'start', 11);
        break;
      }
      x = 12;
      y += 16;
    }
    svg += `<rect x="${num(x)}" y="${num(y - 9)}" width="10" height="10" fill="${it.color}"/>${text(x + 14, y, label, 'start', 11)}`;
    x += w;
  }
  return { svg, height: y - top + 16 };
}

function pie(d: ChartData, width: number, height: number, top: number, bottom: number): string {
  if (d.series.length === 0) return text(width / 2, top + (height - top - bottom) / 2, 'No data', 'middle', 12);
  const values = d.series[0].values.map((v) => (usable(v) ? Math.abs(v) : 0)); // Excel plots a negative slice as its magnitude
  const total = values.reduce((a, b) => a + b, 0);
  const cx = width / 2;
  const cy = top + (height - top - bottom) / 2;
  const r = Math.max(10, Math.min(width / 2 - 20, (height - top - bottom) / 2 - 6));
  if (total <= 0) return text(cx, cy, 'No data', 'middle', 12);
  const nonZero = values.filter((v) => v > 0).length;
  if (nonZero === 1) {
    const i = values.findIndex((v) => v > 0);
    return `<circle cx="${num(cx)}" cy="${num(cy)}" r="${num(r)}" fill="${palette(i)}" stroke="#ffffff"/>`;
  }
  let angle = -Math.PI / 2;
  let out = '';
  // the image form (painted into a bitmap, S16) draws the boundaries of the slices once, as one filled path of one-unit-wide bars from the centre to the rim, and not the outline of each slice: a stroked slice, and a stroked path of radial lines too, cost more to paint on WebKit than a filled one
  const image = sink !== undefined;
  let dividers = '';
  values.forEach((v, i) => {
    if (v <= 0) return;
    const next = angle + (v / total) * Math.PI * 2;
    const large = next - angle > Math.PI ? 1 : 0;
    const p = (a: number): string => `${num(cx + r * Math.cos(a))} ${num(cy + r * Math.sin(a))}`;
    const edge = `M${num(cx)} ${num(cy)} L${p(angle)}`;
    out += `<path d="${edge} A${num(r)} ${num(r)} 0 ${large} 1 ${p(next)} Z" fill="${palette(i)}"${image ? '' : ' stroke="#ffffff"'}/>`;
    // the bar: half a unit to each side of the radius at the slice's start, so one unit wide
    const [nx, ny] = [-Math.sin(angle) / 2, Math.cos(angle) / 2];
    const [ex, ey] = [cx + r * Math.cos(angle), cy + r * Math.sin(angle)];
    dividers += `M${num(cx + nx)} ${num(cy + ny)} L${num(ex + nx)} ${num(ey + ny)} L${num(ex - nx)} ${num(ey - ny)} L${num(cx - nx)} ${num(cy - ny)} Z`;
    angle = next;
  });
  return image ? `${out}<path d="${dividers}" fill="#ffffff"/>` : out;
}

function axes(d: ChartData, width: number, height: number, top: number, bottom: number): string {
  const horizontal = d.kind === 'bar';
  let min = Infinity;
  let max = -Infinity;
  // `dispBlanksAs=zero` plots a missing line value as 0, so it takes part in the axis range too
  const zeroFill = d.kind === 'line' && d.blanksAs === 'zero';
  for (const s of d.series) {
    for (const raw of s.values) {
      const v = zeroFill && !usable(raw) ? 0 : raw;
      if (!usable(v)) continue;
      if (v < min) min = v;
      if (v > max) max = v;
    }
  }
  const any = max >= min;
  let lo = any ? Math.min(0, min) : 0;
  let hi = any ? Math.max(0, max) : 0;
  // a line need not include zero; like Excel, the axis reaches zero unless the data spans under a sixth of its largest
  // magnitude (bars and columns always include zero here: Excel's rule for them is undocumented, so that is an approximation)
  if (d.kind === 'line' && any) {
    lo = min;
    hi = max;
    if (lo > 0 && hi - lo > hi / 6) lo = 0;
    if (hi < 0 && hi - lo > -lo / 6) hi = 0;
  }
  const fixedMin = d.valueMin !== undefined && usable(d.valueMin) ? d.valueMin : undefined;
  const fixedMax = d.valueMax !== undefined && usable(d.valueMax) ? d.valueMax : undefined;
  if (fixedMin !== undefined) lo = fixedMin;
  if (fixedMax !== undefined) hi = fixedMax;
  let scale = niceScale(lo, hi);
  // a stated bound is the axis end exactly (the nice scale may round past it); ticks stay inside it
  if (fixedMin !== undefined || fixedMax !== undefined) {
    const a = fixedMin ?? scale.min;
    const b = fixedMax !== undefined && fixedMax > a ? fixedMax : Math.max(scale.max, a + 1);
    scale = { ...scale, min: a, max: b, ticks: scale.ticks.filter((t) => t >= a && t <= b) };
  }
  const labelW = Math.max(...scale.ticks.map((t) => formatNumber(t).length), 1) * 6 + 10;
  const left = horizontal ? 70 : 14 + labelW;
  const plotL = left;
  const plotR = width - 14;
  const plotT = top;
  const plotB = Math.max(plotT + 1, height - bottom - 22); // a tiny canvas keeps a sliver of plot, never a negative height
  const span = scale.max - scale.min;
  // a value outside a fixed axis range is pinned to the plot edge
  const frac = (v: number): number => Math.min(1, Math.max(0, (v - scale.min) / span));
  const val = (v: number): number => (horizontal ? plotL + frac(v) * (plotR - plotL) : plotB - frac(v) * (plotB - plotT));
  let out = '';
  for (const t of scale.ticks) {
    const p = val(t);
    out += horizontal
      ? `<line x1="${num(p)}" y1="${num(plotT)}" x2="${num(p)}" y2="${num(plotB)}" stroke="${GRID}"/>${text(p, plotB + 14, formatNumber(t), 'middle', 10)}`
      : `<line x1="${num(plotL)}" y1="${num(p)}" x2="${num(plotR)}" y2="${num(p)}" stroke="${GRID}"/>${text(plotL - 4, p + 3, formatNumber(t), 'end', 10)}`;
  }
  const sc = d.series.length;
  // the bands are the categories: a series with more values than categories has the extras ignored (never drawn outside the plot)
  const n = Math.max(1, d.categories.length);
  const step = Math.max(1, Math.ceil((n * Math.max(1, sc)) / MAX_DRAWN));
  const drawn = (i: number): boolean => i < n && i % step === 0;
  // in the image form every n-th category is named, from the first: the same on every peer, and at most MAX_CATEGORY_LABELS pieces of text whatever the count (the markup form names the categories it draws)
  const labelStep = Math.ceil(n / MAX_CATEGORY_LABELS);
  const named = (i: number): boolean => (sink === undefined ? drawn(i) : i % labelStep === 0);
  const band = (horizontal ? plotB - plotT : plotR - plotL) / n;
  const zero = val(Math.min(Math.max(0, scale.min), scale.max));
  // Excel puts the first category at the bottom of a horizontal bar chart; `reverseCategories` (axis maxMin) flips any chart
  const flip = horizontal ? !d.reverseCategories : d.reverseCategories === true;
  const slot = (i: number): number => (flip ? n - 1 - i : i);
  d.categories.forEach((c, i) => {
    if (!named(i)) return;
    const mid = (horizontal ? plotT : plotL) + band * (slot(i) + 0.5);
    out += horizontal ? text(plotL - 4, mid + 3, trim(c, 10), 'end', 10) : text(mid, plotB + 14, trim(c, Math.max(3, Math.floor(band / 6))), 'middle', 10);
  });
  if (d.kind === 'line') {
    d.series.forEach((s) => {
      const color = s.color as string; // resolved by renderChartSvg
      // a missing value breaks the line (`dispBlanksAs` gap, the default here), is bridged (`span`) or plotted as 0 (`zero`)
      let run: string[] = [];
      let dots = '';
      let lines = '';
      const flush = (): void => {
        if (run.length > 1) lines += `<polyline points="${run.join(' ')}" fill="none" stroke="${color}" stroke-width="2"/>`;
        run = [];
      };
      s.values.forEach((v, i) => {
        if (i >= n) return;
        if (!usable(v) && d.blanksAs === 'span') return;
        if (!usable(v) && !zeroFill) return flush();
        if (!drawn(i)) return;
        const x = plotL + band * (slot(i) + 0.5);
        const y = val(usable(v) ? v : 0);
        run.push(`${num(x)},${num(y)}`);
        dots += `<circle cx="${num(x)}" cy="${num(y)}" r="3" fill="${color}"/>`;
      });
      flush();
      out += `${lines}${dots}`;
    });
  } else {
    const inner = band * 0.8;
    const bw = inner / Math.max(1, sc);
    d.series.forEach((s, si) => {
      const color = s.color as string; // resolved by renderChartSvg
      s.values.forEach((v, i) => {
        if (!usable(v) || !drawn(i)) return;
        const start = (horizontal ? plotT : plotL) + band * slot(i) + band * 0.1 + bw * si;
        const end = val(v);
        const a = Math.min(zero, end);
        const len = Math.abs(end - zero);
        out += horizontal
          ? `<rect x="${num(a)}" y="${num(start)}" width="${num(len)}" height="${num(bw)}" fill="${color}"/>`
          : `<rect x="${num(start)}" y="${num(a)}" width="${num(bw)}" height="${num(len)}" fill="${color}"/>`;
      });
    });
  }
  out += `<line x1="${num(plotL)}" y1="${num(plotT)}" x2="${num(plotL)}" y2="${num(plotB)}" stroke="#808080"/><line x1="${num(plotL)}" y1="${num(plotB)}" x2="${num(plotR)}" y2="${num(plotB)}" stroke="#808080"/>`;
  return out;
}

/** The drawing of a chart inside its `<svg>` (and the size it was drawn for). With a `sink` the text goes to it, positioned, and the markup holds no `<text>`. */
function drawing(d: ChartData, options: ChartRenderOptions): { width: number; height: number; inner: string } {
  const width = clampSize(options.width, DEFAULT_WIDTH);
  const height = clampSize(options.height, DEFAULT_HEIGHT);
  const colors = d.kind === 'pie' ? d.categories.map((_, i) => palette(i)) : d.series.map((s, i) => safeColor(s.color) ?? palette(i));
  const items = d.kind === 'pie' ? d.categories.map((name, i) => ({ name, color: colors[i] })) : d.series.map((s, i) => ({ name: s.name, color: colors[i] }));
  const top = d.title ? 30 : 12;
  const drawn = d.legend ? legend(items, width, 0) : { svg: '', height: 0 };
  // the legend is the first text made: its labels are relative to its group, so they are taken out and put back where the group is
  const legendLabels = sink === undefined ? [] : sink.splice(0);
  // a legend that would take over the chart (tiny canvas) is left out
  const showLegend = d.legend && drawn.height + 8 <= height * 0.4;
  const lg = showLegend ? drawn : { svg: '', height: 0 };
  const bottom = showLegend ? lg.height + 8 : 8;
  const legendTop = height - bottom + 12;
  const legendSvg = showLegend ? `<g transform="translate(0 ${num(legendTop)})">${lg.svg}</g>` : '';
  const safe: ChartData = { ...d, series: d.series.map((s, i) => ({ ...s, color: colors[i] })) };
  const body = d.kind === 'pie' ? pie(safe, width, height, top, bottom) : axes(safe, width, height, top, bottom);
  const title = d.title ? text(width / 2, 20, trim(d.title, 80), 'middle', 14, true) : '';
  if (sink !== undefined && showLegend) for (const l of legendLabels) sink.push({ ...l, y: Number(num(l.y + legendTop)) });
  return { width, height, inner: `<rect width="${width}" height="${height}" fill="#ffffff"/>${title}${body}${legendSvg}` };
}

/** Render a chart as a standalone `<svg>` string with `role="img"` and an `aria-label`. */
export function renderChartSvg(d: ChartData, options: ChartRenderOptions = {}): string {
  const { width, height, inner } = drawing(d, options);
  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${width} ${height}" width="100%" height="100%" preserveAspectRatio="xMidYMid meet" role="img" aria-label="${escapeXml(chartLabel(d))}">${inner}</svg>`;
}

/** The text colour and font of the labels of a chart image (what `renderChartSvg` writes on each `<text>`). */
export const CHART_TEXT = { color: TEXT, family: 'sans-serif' } as const;

/** A chart as an image source and the text to lay over it. */
export interface ChartImage {
  /** Geometry only: no `<text>`, no `role`, no `aria-label`, no percentages, in the pixels of `width` x `height` (the size the labels are placed in). Every byte is ASCII. */
  svg: string;
  width: number;
  height: number;
  labels: ChartLabel[];
}

/**
 * A chart for a host that shows the drawing as an `<img>` data URL (painted into a bitmap) and draws the text itself as text nodes over it, so that what the browser paints holds no glyph (the S16 allow-list admits
 * only a few ASCII glyphs and charges the first non-ASCII one heavily), a label may be any text, and a screen reader is given the label of the chart once. The labels are in the pixels of `width` x `height`.
 */
export function renderChartImage(d: ChartData, options: ChartRenderOptions = {}): ChartImage {
  const labels: ChartLabel[] = [];
  sink = labels;
  try {
    const { width, height, inner } = drawing(d, options);
    return { svg: `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${width} ${height}" width="${width}" height="${height}">${inner}</svg>`, width, height, labels };
  } finally {
    sink = undefined;
  }
}
