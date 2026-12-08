import { CHART_TEXT, renderChartImage, renderChartSvg } from './index';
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
