const GOLDEN =
  '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 120 80" width="100%" height="100%" preserveAspectRatio="xMidYMid meet" role="img" aria-label="line chart, 1 series (S), 2 categories"><rect width="120" height="80" fill="#ffffff"/><line x1="42" y1="50" x2="106" y2="50" stroke="#d9d9d9"/><text x="38" y="53" text-anchor="end" font-size="10" fill="#404040" font-family="sans-serif">0</text><line x1="42" y1="42.4" x2="106" y2="42.4" stroke="#d9d9d9"/><text x="38" y="45.4" text-anchor="end" font-size="10" fill="#404040" font-family="sans-serif">0.2</text><line x1="42" y1="34.8" x2="106" y2="34.8" stroke="#d9d9d9"/><text x="38" y="37.8" text-anchor="end" font-size="10" fill="#404040" font-family="sans-serif">0.4</text><line x1="42" y1="27.2" x2="106" y2="27.2" stroke="#d9d9d9"/><text x="38" y="30.2" text-anchor="end" font-size="10" fill="#404040" font-family="sans-serif">0.6</text><line x1="42" y1="19.6" x2="106" y2="19.6" stroke="#d9d9d9"/><text x="38" y="22.6" text-anchor="end" font-size="10" fill="#404040" font-family="sans-serif">0.8</text><line x1="42" y1="12" x2="106" y2="12" stroke="#d9d9d9"/><text x="38" y="15" text-anchor="end" font-size="10" fill="#404040" font-family="sans-serif">1</text><text x="58" y="64" text-anchor="middle" font-size="10" fill="#404040" font-family="sans-serif">a</text><text x="90" y="64" text-anchor="middle" font-size="10" fill="#404040" font-family="sans-serif">b</text><polyline points="58,50 90,12" fill="none" stroke="#112233" stroke-width="2"/><circle cx="58" cy="50" r="3" fill="#112233"/><circle cx="90" cy="12" r="3" fill="#112233"/><line x1="42" y1="12" x2="42" y2="50" stroke="#808080"/><line x1="42" y1="50" x2="106" y2="50" stroke="#808080"/></svg>';
import { CHART_PALETTE, chartLabel, escapeXml, formatNumber, niceScale, renderChartSvg, safeColor, stripInvalidXmlChars } from './index';
import type { ChartData } from './index';

const base = (over: Partial<ChartData> = {}): ChartData => ({
  kind: 'column',
  title: 'Sales',
  categories: ['Q1', 'Q2', 'Q3'],
  series: [{ name: 'A', values: [1, 2, 3] }, { name: 'B', color: '#ff0000', values: [3, null, 1] }],
  legend: true,
  ...over,
});

describe('niceScale', () => {
  it('covers the bounds with round ticks', () => {
    expect(niceScale(0, 7)).toEqual({ min: 0, max: 8, step: 2, ticks: [0, 2, 4, 6, 8] });
    expect(niceScale(0, 1).ticks).toEqual([0, 0.2, 0.4, 0.6, 0.8, 1]);
    expect(niceScale(-3, 10).ticks[0]).toBe(-5);
  });
  it('handles flat, reversed and non-finite ranges', () => {
    expect(niceScale(0, 0).max).toBe(1);
    expect(niceScale(5, 5).min).toBe(0);
    expect(niceScale(-5, -5).max).toBe(0);
    expect(niceScale(10, 0).max).toBe(10);
    expect(niceScale(NaN, Infinity).ticks.length).toBeGreaterThanOrEqual(2);
    expect(niceScale(1e9, 1e9 + 1e-6).ticks).toEqual([1e9, 1e9 + 1e-6]);
    expect(niceScale(0, 10, 0).ticks.length).toBeGreaterThanOrEqual(2);
  });
  it('property: contains the range, ascending, bounded tick count', () => {
    let seed = 12345;
    const rnd = (): number => ((seed = (seed * 1103515245 + 12345) & 0x7fffffff) / 0x7fffffff);
    for (let i = 0; i < 500; i++) {
      const a = (rnd() - 0.5) * Math.pow(10, Math.floor(rnd() * 12) - 4);
      const b = a + rnd() * Math.pow(10, Math.floor(rnd() * 12) - 4);
      const s = niceScale(a, b);
      expect(s.min).toBeLessThanOrEqual(Math.min(a, b) + 1e-9 * Math.abs(a));
      expect(s.max).toBeGreaterThanOrEqual(Math.max(a, b) - 1e-9 * Math.abs(b));
      expect(s.ticks.length).toBeGreaterThanOrEqual(2);
      expect(s.ticks.length).toBeLessThanOrEqual(12);
      for (let k = 1; k < s.ticks.length; k++) expect(s.ticks[k]).toBeGreaterThan(s.ticks[k - 1]);
    }
  });
});

describe('formatNumber', () => {
  it('formats', () => {
    expect(formatNumber(1.5)).toBe('1.5');
    expect(formatNumber(0.1 + 0.2)).toBe('0.3');
    expect(formatNumber(NaN)).toBe('');
    expect(formatNumber(1e21)).toBe('1e21');
    expect(formatNumber(1.234e-9)).toBe('1.23e-9');
  });
});

describe('escape and colour', () => {
  it('escapes all five characters', () => {
    expect(escapeXml(`<a href="x">'&'</a>`)).toBe('&lt;a href=&quot;x&quot;&gt;&#39;&amp;&#39;&lt;/a&gt;');
  });
  it('accepts only #rrggbb', () => {
    expect(safeColor('#AABBCC')).toBe('#aabbcc');
    for (const bad of [undefined, 'red', '#abc', 'url(x)', '#12345g', '#aabbccdd', '" onload="x']) expect(safeColor(bad)).toBeUndefined();
  });
});

describe('renderChartSvg', () => {
  it('draws a column chart', () => {
    const svg = renderChartSvg(base());
    expect(svg.startsWith('<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 480 320"')).toBe(true);
    expect(svg).toContain('role="img"');
    expect(svg).toContain('aria-label="Sales: column chart, 2 series (A, B), 3 categories"');
    expect(svg.match(/<rect /g)?.length).toBe(1 + 5 + 2); // background, 5 bars, 2 legend swatches
    expect(svg).toContain('fill="#ff0000"');
    expect(svg).toContain(`fill="${CHART_PALETTE[0]}"`);
    expect(svg).toContain('>Sales</text>');
    expect(svg.endsWith('</svg>')).toBe(true);
  });
  it('is deterministic and honours size', () => {
    expect(renderChartSvg(base())).toBe(renderChartSvg(base()));
    expect(renderChartSvg(base(), { width: 200, height: 100 })).toContain('viewBox="0 0 200 100"');
  });
  it('draws bar (horizontal) with negative values and no legend or title', () => {
    const svg = renderChartSvg(base({ kind: 'bar', title: undefined, legend: false, series: [{ name: 'A', values: [-2, 4, 0] }] }));
    expect(svg).not.toContain('font-weight="bold"');
    expect(svg.match(/<rect /g)?.length).toBe(1 + 3);
    expect(svg).not.toContain('translate');
    expect(svg).toContain('text-anchor="end"');
  });
  it('draws lines, skipping missing points', () => {
    const svg = renderChartSvg(base({ kind: 'line' }));
    expect(svg.match(/<polyline /g)?.length).toBe(1); // B has a gap, so it is two lone dots
    expect(svg.match(/<circle /g)?.length).toBe(5);
  });
  it('breaks a line at a missing value and joins the runs either side', () => {
    const lines = (values: (number | null)[]): number => renderChartSvg({ kind: 'line', categories: values.map((_, i) => `c${i}`), series: [{ name: 'A', values }], legend: false }).match(/<polyline /g)?.length ?? 0;
    expect(lines([1, null, 3])).toBe(0);
    expect(lines([1, 2, null, 3, 4, 5])).toBe(2);
    expect(lines([1, 2, 3])).toBe(1);
  });
  it('dispBlanksAs: span bridges a missing value, zero plots it as 0 and widens the axis', () => {
    const line = (blanksAs: 'gap' | 'span' | 'zero', values: (number | null)[]): string => renderChartSvg({ kind: 'line', blanksAs, categories: values.map((_, i) => `c${i}`), series: [{ name: 'A', values }], legend: false });
    expect(line('span', [1, null, 3]).match(/<polyline /g)?.length).toBe(1);
    expect(line('span', [1, null, 3]).match(/<circle /g)?.length).toBe(2);
    expect(line('gap', [1, null, 3])).not.toContain('<polyline');
    const zero = line('zero', [100, null, 110]);
    expect(zero.match(/<polyline /g)?.length).toBe(1);
    expect(zero.match(/<circle /g)?.length).toBe(3);
    expect(zero).toContain('>0</text>'); // the 0 plotted for the gap puts zero on the axis
    expect(line('zero', [null, null])).toContain('<polyline');
  });
  it('line axis reaches zero for all-negative data unless it spans under a sixth of the magnitude', () => {
    const axis = (values: number[]): string => renderChartSvg(base({ kind: 'line', series: [{ name: 'A', values }], categories: values.map((_, i) => `c${i}`) }));
    expect(axis([-5, -3, -4])).toContain('>0</text>');
    expect(axis([-110, -100])).not.toContain('>0</text>');
  });
  it('a tiny canvas with a title and legend keeps the plot height non-negative', () => {
    const svg = renderChartSvg({ kind: 'column', title: 'T', categories: ['a'], series: [{ name: 'A', values: [5] }], legend: true }, { width: 80, height: 80 });
    for (const m of svg.matchAll(/<rect[^>]* height="([^"]+)"/g)) expect(Number(m[1])).toBeGreaterThanOrEqual(0);
    expect(svg).not.toContain('NaN');
  });
  it('ignores line values beyond the categories', () => {
    const svg = renderChartSvg({ kind: 'line', categories: ['a', 'b'], series: [{ name: 'A', values: [1, 2, 3, null, 5] }], legend: false });
    expect(svg.match(/<circle /g)?.length).toBe(2);
  });
  it('draws a negative pie value as its magnitude', () => {
    const pie = (values: number[]): string => renderChartSvg({ kind: 'pie', categories: values.map((_, i) => `c${i}`), series: [{ name: 'S', values }], legend: false });
    expect(pie([-3, 1]).match(/<path /g)?.length).toBe(2);
    expect(pie([-3, 1])).toBe(pie([3, 1]));
    expect(pie([-3])).toContain('<circle');
  });
  it('line axis can start above zero, or at zero when the data is near it', () => {
    expect(renderChartSvg(base({ kind: 'line', series: [{ name: 'A', values: [100, 110] }] }))).toContain('>100</text>');
    expect(renderChartSvg(base({ kind: 'line', series: [{ name: 'A', values: [1, 110] }] }))).toContain('>0</text>');
    // Excel's rule: zero-based unless the data spans under a sixth of its maximum
    expect(renderChartSvg(base({ kind: 'line', series: [{ name: 'A', values: [60, 100] }] }))).toContain('>0</text>');
    expect(renderChartSvg(base({ kind: 'line', series: [{ name: 'A', values: [90, 100] }] }))).not.toContain('>0</text>');
    expect(renderChartSvg(base({ kind: 'line', series: [{ name: 'A', values: [null] }], categories: ['x'] }))).not.toContain('<polyline');
  });
  it('draws pies: slices, one slice, zero data', () => {
    const pieData = (values: (number | null)[]): ChartData => ({ kind: 'pie', categories: values.map((_, i) => `c${i}`), series: [{ name: 'S', values }], legend: true });
    const svg = renderChartSvg(pieData([1, 2, null, -1, 3]));
    expect(svg.match(/<path /g)?.length).toBe(4);
    expect(renderChartSvg(pieData([5, 0]))).toContain('<circle');
    expect(renderChartSvg(pieData([0, null]))).toContain('No data');
    expect(renderChartSvg(pieData([9, 1]))).toContain('A');
    expect(renderChartSvg(pieData([1, 1]))).toContain(' 0 0 1 ');
  });
  it('large arc flag for a slice over half', () => {
    const d: ChartData = { kind: 'pie', categories: ['a', 'b'], series: [{ name: 'S', values: [9, 1] }], legend: false };
    expect(renderChartSvg(d)).toContain(' 0 1 1 ');
  });
  it('escapes text and rejects hostile colours', () => {
    const svg = renderChartSvg(base({ title: '<script>"x"', categories: ['</text>', 'b', 'c'], series: [{ name: '"><b>', color: '" onload="x', values: [1, 2, 3] }] }));
    expect(svg).not.toContain('<script');
    expect(svg).not.toContain('onload');
    expect(svg).not.toContain('<b>');
    expect(svg).toContain('&lt;script&gt;');
  });
  it('truncates long labels and wraps a long legend', () => {
    const many = Array.from({ length: 12 }, (_, i) => ({ name: `a long series name number ${i}`, values: [i] }));
    const svg = renderChartSvg(base({ categories: ['a very long category label'], series: many, title: 'T'.repeat(100) }));
    expect(svg).toContain('…');
    expect(svg).toContain('translate(0 ');
  });
  it('chartLabel without title or series names', () => {
    expect(chartLabel({ kind: 'line', categories: [], series: [], legend: false })).toBe('line chart, 0 series, 0 categories');
  });
  it('golden: tiny line chart', () => {
    expect(renderChartSvg({ kind: 'line', categories: ['a', 'b'], series: [{ name: 'S', color: '#112233', values: [0, 1] }], legend: false }, { width: 120, height: 80 })).toBe(GOLDEN);
  });
});

describe('robustness', () => {
  const noBad = (svg: string): void => {
    expect(svg).not.toMatch(/NaN|Infinity|undefined/);
  };
  it('draws the parser caps (64 series x 2000 points) without overflowing the stack', () => {
    const series = Array.from({ length: 64 }, (_, i) => ({ name: `S${i}`, values: Array.from({ length: 2000 }, (_, j) => (i * j) % 97) }));
    const categories = Array.from({ length: 2000 }, (_, j) => `c${j}`);
    for (const kind of ['column', 'bar', 'line'] as const) noBad(renderChartSvg({ kind, categories, series, legend: true }));
  });
  it('bounds the SVG size at the parser caps by drawing every n-th category', () => {
    const series = Array.from({ length: 64 }, (_, i) => ({ name: `S${i}`, values: Array.from({ length: 2000 }, (_, j) => (i * j) % 97) }));
    const categories = Array.from({ length: 2000 }, (_, j) => `c${j}`);
    for (const kind of ['column', 'bar', 'line'] as const) {
      const svg = renderChartSvg({ kind, categories, series, legend: true });
      expect(svg.length).toBeLessThan(400_000);
    }
    // below the budget nothing is skipped
    const small = renderChartSvg({ kind: 'column', categories: ['a', 'b', 'c'], series: [{ name: 'S', values: [1, 2, 3] }], legend: false });
    expect((small.match(/fill="#4472c4"/g) ?? []).length).toBe(3);
  });
  it('draws a pie with no series as No data', () => {
    expect(renderChartSvg({ kind: 'pie', categories: [], series: [], legend: false })).toContain('No data');
  });
  it('ignores values beyond the categories and tolerates no series', () => {
    const svg = renderChartSvg({ kind: 'column', categories: ['a'], series: [{ name: 'S', values: [1, 2, 3] }], legend: false });
    expect((svg.match(/<rect /g) ?? []).length).toBe(2); // background + one bar
    noBad(renderChartSvg({ kind: 'column', categories: ['a'], series: [], legend: false }));
  });
  it('honours fixed value-axis bounds and pins out-of-range values to the plot', () => {
    const base: ChartData = { kind: 'column', categories: ['a', 'b'], series: [{ name: 'S', color: '#112233', values: [5, 500] }], legend: false };
    const fixed = renderChartSvg({ ...base, valueMin: 0, valueMax: 10 });
    noBad(fixed);
    expect(fixed).toContain('>10</text>');
    expect(fixed).not.toContain('>500</text>');
    noBad(renderChartSvg({ ...base, valueMin: 2 }));
    noBad(renderChartSvg({ ...base, valueMax: -5 }));
    noBad(renderChartSvg({ ...base, valueMin: 7, valueMax: 3 }));
    // an unusable bound is ignored
    expect(renderChartSvg({ ...base, valueMin: Infinity })).toBe(renderChartSvg(base));
  });
  it('treats non-finite and overflowing values as missing in every chart kind', () => {
    const values = [Infinity, -Infinity, NaN, 1e308, -1e308, 2, 4];
    const categories = values.map((_, i) => `c${i}`);
    for (const kind of ['column', 'bar', 'line', 'pie'] as const) noBad(renderChartSvg({ kind, categories, series: [{ name: 'S', values }], legend: true }));
    noBad(renderChartSvg({ kind: 'column', categories: ['a'], series: [{ name: 'S', values: [Infinity] }], legend: false }));
    expect(renderChartSvg({ kind: 'pie', categories: ['a', 'b'], series: [{ name: 'S', values: [Infinity, 1e308] }], legend: false })).toContain('No data');
  });
  it('niceScale survives a span that overflows', () => {
    const s = niceScale(-1e308, 1e308);
    expect(Number.isFinite(s.step) && s.ticks.every(Number.isFinite)).toBe(true);
  });
  it('drops characters XML cannot carry', () => {
    expect(stripInvalidXmlChars('a\u0001b\ud800c\ufffed\t\n\r\u{1f600}')).toBe('abcd\t\n\r\u{1f600}');
    const svg = renderChartSvg(base({ title: 'x\u0001y', series: [{ name: 'n\u0002', values: [1] }] }));
    expect([...svg].some((c) => c.charCodeAt(0) < 32 && !'\t\n\r'.includes(c))).toBe(false);
    expect(escapeXml('a\u0000<')).toBe('a&lt;');
  });
  it('caps the aria-label', () => {
    const names = Array.from({ length: 64 }, (_, i) => ({ name: `series-${i}-${'x'.repeat(50)}`, values: [1] }));
    const label = /aria-label="([^"]*)"/.exec(renderChartSvg(base({ series: names, title: 'T'.repeat(5000) })))?.[1] ?? '';
    expect(label.length).toBeLessThan(500);
    expect(label).toContain('…');
  });
  it('validates the size', () => {
    for (const bad of [NaN, Infinity, '1" onload="x' as unknown as number]) expect(renderChartSvg(base(), { width: bad, height: bad })).toContain('viewBox="0 0 480 320"');
    expect(renderChartSvg(base(), { width: 0, height: -5 })).toContain('viewBox="0 0 80 80"');
    expect(renderChartSvg(base(), { width: 1, height: 1e9 })).toContain('viewBox="0 0 80 8192"');
  });
  it('bounds the legend: at most three rows, then "more"', () => {
    const categories = Array.from({ length: 2000 }, (_, i) => `category number ${i}`);
    const svg = renderChartSvg({ kind: 'pie', categories, series: [{ name: 'S', values: categories.map(() => 1) }], legend: true });
    expect(svg).toContain('more</text>');
    expect(svg.match(/<rect /g)?.length).toBeLessThan(30);
    const bottom = Number(/translate\(0 ([\d.]+)\)/.exec(svg)?.[1]);
    expect(bottom).toBeGreaterThan(320 * 0.5);
    noBad(svg);
    const wide = Array.from({ length: 64 }, (_, i) => ({ name: `long series name ${i}`, values: [1] }));
    expect(renderChartSvg(base({ series: wide }))).toContain('more</text>');
  });
  it('leaves the legend out when the canvas is too small for it', () => {
    const svg = renderChartSvg(base(), { width: 80, height: 80 });
    expect(svg).not.toContain('translate');
  });
  it('shortens by code points, never splitting a surrogate pair', () => {
    const svg = renderChartSvg(base({ title: '\u{1f600}'.repeat(100) }));
    expect(svg).toContain(`${'\u{1f600}'.repeat(79)}…`);
    expect(svg).not.toMatch(/[\ud800-\udbff](?![\udc00-\udfff])/);
  });
  it('first category at the bottom of a bar chart, top when the axis is reversed', () => {
    const y = (svg: string, label: string): number => Number(new RegExp(`y="([\\d.]+)"[^>]*>${label}</text>`).exec(svg)?.[1]);
    const bar = (reverseCategories?: boolean) => renderChartSvg({ kind: 'bar', categories: ['first', 'last'], series: [{ name: 'S', values: [1, 2] }], legend: false, ...(reverseCategories ? { reverseCategories } : {}) });
    expect(y(bar(), 'first')).toBeGreaterThan(y(bar(), 'last'));
    expect(y(bar(true), 'first')).toBeLessThan(y(bar(true), 'last'));
  });
  it('a reversed column chart runs right to left', () => {
    const x = (svg: string, label: string): number => Number(new RegExp(`x="([\\d.]+)"[^>]*>${label}</text>`).exec(svg)?.[1]);
    const col = (r: boolean) => renderChartSvg({ kind: 'column', categories: ['first', 'last'], series: [{ name: 'S', values: [1, 2] }], legend: false, reverseCategories: r });
    expect(x(col(false), 'first')).toBeLessThan(x(col(false), 'last'));
    expect(x(col(true), 'first')).toBeGreaterThan(x(col(true), 'last'));
  });
});
