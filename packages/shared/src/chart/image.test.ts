import * as chartModule from './index';
import { CHART_TEXT, MAX_PIE_SLICES, chartPaintOver, pieOver, chartSvgWeight, renderChartImage, renderChartSvg } from './index';
import type { ChartData } from './index';
import { sniffImage } from '../image-sniff';

const base = (over: Partial<ChartData> = {}): ChartData => ({
  kind: 'column',
  title: 'Sales',
  categories: ['Q1', 'Q2', 'Q3'],
  series: [{ name: 'A', values: [1, 2, 3] }, { name: 'B', color: '#ff0000', values: [3, null, 1] }],
  legend: true,
  ...over,
});
const sniff = (svg: string): ReturnType<typeof sniffImage> => sniffImage(new TextEncoder().encode(svg));

describe('renderChartImage (the chart as an image source and the text over it)', () => {
  it('draws geometry only: no text, role or label, the size in pixels, and an SVG the S16 allow-list takes with a paint weight', () => {
    const image = renderChartImage(base(), { width: 480, height: 320 });
    expect(image.svg).toMatch(/^<svg xmlns="http:\/\/www\.w3\.org\/2000\/svg" viewBox="0 0 480 320" width="480" height="320">/);
    expect(image.svg).not.toMatch(/<text|role=|aria-label|font-/);
    expect([image.width, image.height]).toEqual([480, 320]);
    const info = sniff(image.svg);
    expect(info).toMatchObject({ format: 'svg' });
    expect(info.refused).toBeUndefined();
    expect(info.weight).toBeGreaterThan(0);
  });

  it('draws the boundaries of the slices of a pie once, as one filled path of one-unit-wide bars, and not the outline of each slice (the markup form, which slides draw, keeps the stroke on each slice)', () => {
    const pie = base({ kind: 'pie', legend: false, categories: ['a', 'b', 'c'], series: [{ name: 'S', values: [1, 2, 0, 3] }] });
    const image = renderChartImage(pie, { width: 480, height: 320 }).svg;
    const slices = image.match(/<path d="[^"]* A[^"]*" fill="#[0-9a-f]{6}"\/>/g) ?? [];
    expect(slices).toHaveLength(3);
    // one divider for the start of each drawn slice (the zero slice is not drawn), after the slices
    const dividers = image.match(/<path d="((?:M[\d. -]+ L[\d. -]+ L[\d. -]+ L[\d. -]+ Z){3})" fill="#ffffff"\/>/);
    expect(dividers).not.toBeNull();
    expect(image.indexOf('fill="#ffffff"/>', image.indexOf('<path'))).toBeGreaterThan(image.lastIndexOf(slices[2]));
    expect(image).not.toContain('stroke=');
    expect(sniff(image).refused).toBeUndefined();
    const markup = renderChartSvg(pie, { width: 480, height: 320 });
    expect(markup.match(/stroke="#ffffff"/g)).toHaveLength(3);
    expect(markup).not.toContain('fill="none"');
  });

  it('gives each piece of text as a label in the pixels of the drawing: the title, the ticks, the categories and the legend where the legend is', () => {
    const image = renderChartImage(base(), { width: 480, height: 320 });
    const texts = image.labels.map((l) => l.text);
    expect(texts).toEqual(expect.arrayContaining(['Sales', 'Q1', 'Q2', 'Q3', 'A', 'B', '0']));
    const title = image.labels.find((l) => l.text === 'Sales');
    expect(title).toEqual({ text: 'Sales', x: 240, y: 20, anchor: 'middle', size: 14, bold: true });
    // (the legend is a group moved to the bottom of the chart: its labels are there, not at the top left)
    const legend = image.labels.find((l) => l.text === 'A' && l.anchor === 'start');
    expect(legend?.y).toBeGreaterThan(280);
    expect(legend?.size).toBe(11);
    // (every label is inside the drawing)
    for (const l of image.labels) expect([l.x >= 0 && l.x <= 480, l.y >= 0 && l.y <= 320]).toEqual([true, true]);
  });

  it('leaves out the labels of a legend that is not shown (a canvas too small for it), and says no data on an empty pie as a label', () => {
    const tiny = renderChartImage(base({ legend: true, series: Array.from({ length: 40 }, (_, i) => ({ name: `Series number ${i}`, values: [1, 2, 3] })) }), { width: 80, height: 80 });
    expect(tiny.labels.some((l) => l.text.startsWith('Series number'))).toBe(false);
    const empty = renderChartImage(base({ kind: 'pie', legend: false, series: [{ name: 'A', values: [0, 0, 0] }] }), { width: 200, height: 200 });
    expect(empty.labels.map((l) => l.text)).toEqual(['No data', 'Sales']);
    expect(empty.svg).not.toMatch(/<text/);
  });

  it('keeps any characters in a label (the text is a node of the page, not part of the picture) and drops what XML cannot carry', () => {
    const image = renderChartImage(base({ title: 'Umsätze € 日本 <b>x</b> \u0001', categories: ['é', '&', '"'] }));
    expect(image.labels.find((l) => l.bold)?.text).toBe('Umsätze € 日本 <b>x</b> ');
    expect(image.labels.map((l) => l.text)).toEqual(expect.arrayContaining(['é', '&', '"']));
    expect(image.svg).toMatch(/^[\x20-\x7e]*$/);
    expect([image.width, image.height]).toEqual([480, 320]);
  });

  it('is the same drawing as renderChartSvg, minus the text: the markup of the other form is untouched and the sink is released after a call', () => {
    const d = base();
    expect(renderChartSvg(d, { width: 300, height: 200 })).toContain('<text');
    const a = renderChartImage(d, { width: 300, height: 200 });
    expect(renderChartImage(d, { width: 300, height: 200 })).toEqual(a);
    expect(renderChartSvg(d, { width: 300, height: 200 })).toContain('<text');
    expect(CHART_TEXT).toEqual({ color: '#404040', family: 'sans-serif' });
  });

  it('a chart of every kind passes the allow-list, at several sizes', () => {
    for (const kind of ['column', 'bar', 'line', 'pie'] as const) {
      for (const [width, height] of [[80, 80], [480, 320], [1600, 900], [8192, 8192]]) {
        const info = sniff(renderChartImage(base({ kind }), { width, height }).svg);
        expect([kind, width, info.format, info.refused]).toEqual([kind, width, 'svg', undefined]);
      }
    }
  });
});

describe('the pieces of text of one chart are bounded whatever the cache holds', () => {
  const many = (n: number): string[] => Array.from({ length: n }, (_, i) => `c${i}`);
  const labels = (d: ChartData, size = 480): ReturnType<typeof renderChartImage>['labels'] => renderChartImage(d, { width: size, height: size === 480 ? 320 : size }).labels;
  // the category names: size 10 on the category axis (under a column, left of a bar)
  const cats = (d: ChartData): string[] => labels(d).filter((l) => l.size === 10 && l.anchor === (d.kind === 'bar' ? 'end' : 'middle')).map((l) => l.text);

  it('2,000 categories with no values: every 50th is named from the first, and nothing else grows (the title, the ticks, the legend)', () => {
    const d = base({ categories: many(2000), series: [{ name: 'A', values: [] }], legend: true });
    const named = cats(d);
    expect(named).toHaveLength(40);
    named.forEach((t, i) => expect(`c${i * 50}`.startsWith(t.replace('…', ''))).toBe(true));
    const all = labels(d);
    expect(all.filter((l) => l.size === 14)).toHaveLength(1);
    expect(all.length).toBeLessThanOrEqual(40 + 1 + 24 + 1 + 65);
  });

  it('exactly 40 categories are all named, 41 are named every second one (21 labels)', () => {
    expect(cats(base({ categories: many(40), series: [{ name: 'A', values: [1] }], legend: false }))).toHaveLength(40);
    expect(cats(base({ categories: many(41), series: [{ name: 'A', values: [1] }], legend: false }))).toHaveLength(21);
  });

  it('a horizontal bar chart thins its categories the same way', () => {
    expect(cats(base({ kind: 'bar', categories: many(400), series: [{ name: 'A', values: [1] }], legend: false }))).toHaveLength(40);
  });

  it('a pie of 2,000 slices has a legend of at most 24 entries and "…n more", whatever the width', () => {
    const d = base({ kind: 'pie', categories: many(2000), series: [{ name: 'A', values: many(2000).map(() => 1) }], legend: true });
    const t = labels(d, 8192).map((l) => l.text);
    expect(t.filter((s) => /^c\d+$/.test(s))).toHaveLength(24);
    expect(t).toContain('…1976 more');
  });

  it('64 series: the legend names 24 of them and counts the rest', () => {
    const series = Array.from({ length: 64 }, (_, i) => ({ name: `s${i}`, values: [1] }));
    const t = labels(base({ categories: ['a'], series }), 8192).map((l) => l.text);
    expect(t.filter((s) => /^s\d+$/.test(s))).toHaveLength(24);
    expect(t).toContain('…40 more');
  });

  it('the markup form (slides) is not thinned: it names every category it draws and every legend entry, as it did (markup.test.ts pins it byte for byte)', () => {
    const svg = renderChartSvg(base({ categories: many(2000), series: [{ name: 'A', values: [] }], legend: false }));
    expect((svg.match(/<text /g) ?? []).length).toBeGreaterThan(2000);
    const legend = renderChartSvg(base({ categories: ['a'], series: Array.from({ length: 30 }, (_, i) => ({ name: `s${i}`, values: [1] })) }), { width: 8192 });
    expect(legend).toContain('>s29<');
  });

  it('the thinning is deterministic: the same chart gives the same labels', () => {
    const d = base({ categories: many(777), series: [{ name: 'A', values: [] }] });
    expect(renderChartImage(d).labels).toEqual(renderChartImage(d).labels);
  });
});

describe('the paint of a chart', () => {
  it('weighs the geometry of a chart image by the S16 weights, and nothing for an SVG the allow-list does not take', () => {
    const weight = chartSvgWeight(renderChartImage(base(), { width: 480, height: 320 }).svg);
    expect(weight).toBeGreaterThan(0);
    expect(chartSvgWeight('<svg xmlns="http://www.w3.org/2000/svg"><script>x</script></svg>')).toBeUndefined();
    expect(chartSvgWeight(renderChartImage(base(), { width: 480, height: 320 }).svg, 10)).toBeUndefined();
  });

  it('is over the paint budget of one picture by weight times the pixels (at most 0.4 MP), and the largest bitmap when the pixels are not known', () => {
    expect([chartPaintOver(240, 250_000), chartPaintOver(241, 250_000), chartPaintOver(241, 100_000)]).toEqual([false, true, true]);
    expect([chartPaintOver(150), chartPaintOver(151), chartPaintOver(241, 100)]).toEqual([false, true, true]);
  });
});

describe('the slices of a pie a sheet draws', () => {
  const pieOf = (n: number): ChartData => ({ kind: 'pie', legend: false, categories: Array.from({ length: n }, (_, i) => `C${i}`), series: [{ name: 'S', values: Array.from({ length: n }, () => 1) }] });
  it('is 12: a pie of that many points is drawn, one more is over, and a chart of another kind or a pie with no series never is', () => {
    expect(MAX_PIE_SLICES).toBe(12);
    expect([pieOver(pieOf(1)), pieOver(pieOf(12)), pieOver(pieOf(13)), pieOver(pieOf(2000))]).toEqual([false, false, true, true]);
    expect(pieOver({ ...pieOf(13), kind: 'column' })).toBe(false);
    expect(pieOver({ kind: 'pie', legend: false, categories: [], series: [] })).toBe(false);
  });
});

describe('the exports of @b32nio/spindle-shared/chart', () => {
  it('names the model, the scale, the renderer and its bounds, each a value that is there', () => {
    const names = ['CHART_LIMITS', 'niceScale', 'formatNumber', 'renderChartSvg', 'renderChartImage', 'CHART_TEXT', 'MAX_CATEGORY_LABELS', 'MAX_LEGEND_ENTRIES', 'chartSvgWeight', 'chartPaintOver', 'MAX_CHART_PAINT_COST', 'MAX_PIE_SLICES', 'pieOver', 'chartLabel', 'escapeXml', 'stripInvalidXmlChars', 'safeColor', 'CHART_PALETTE'];
    for (const n of names) expect([n, (chartModule as Record<string, unknown>)[n] !== undefined]).toEqual([n, true]);
    expect(Object.keys(chartModule).sort()).toEqual([...names].sort());
  });
});
