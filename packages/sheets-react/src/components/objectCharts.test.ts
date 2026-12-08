import type { SheetObject } from '@b32nio/spindle-sheets-core';
import { MAX_SVG_PAINT_COST, svgPaintCost } from '@b32nio/spindle-shared';
import { chartLabelStyle, drawnAs, rasterSizeOf, shownAs, type Drawn } from './objectLayout';
import { ImageCache, MAX_CHARTS_READ, chartSourceOf, clearChartReads, drawBudget } from './objectImages';
import { SvgRasters, boxBucket, rasterSize } from './svgRaster';

// Charts drawn read only from the cached values of their kept part (X11c): the layer that decides what a chart object is (a drawing and its text, or a placeholder and why), as data.

const NS = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const pts = (vals: Array<string | number>): string => vals.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('');
const ser = (name: string, vals: number[], cats: string[]): string =>
  `<c:ser><c:tx><c:v>${name}</c:v></c:tx><c:cat><c:strLit><c:ptCount val="${cats.length}"/>${pts(cats)}</c:strLit></c:cat><c:val><c:numLit><c:ptCount val="${vals.length}"/>${pts(vals)}</c:numLit></c:val></c:ser>`;
const part = (plot: string, title = 'Sales'): Uint8Array =>
  new TextEncoder().encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><c:chartSpace ${NS}><c:chart><c:title><c:tx><c:rich><a:p><a:r><a:t>${title}</a:t></a:r></a:p></c:rich></c:tx></c:title><c:plotArea>${plot}</c:plotArea><c:legend/></c:chart></c:chartSpace>`);
const COLUMN = part(`<c:barChart><c:barDir val="col"/>${ser('North', [3, 5, 4], ['Jan', 'Feb', 'Mar'])}${ser('South', [2, 6, 1], ['Jan', 'Feb', 'Mar'])}</c:barChart>`);
const HASH = 'd'.repeat(64);
const chart = (over: Partial<SheetObject> = {}): SheetObject => ({ id: 'c1', kind: 'chart', anchor: { type: 'twoCell' }, partRefs: [{ name: 'xl/charts/chart1.xml', hash: HASH }], drawing: 'd', spans: {}, alt: 'Sales by region', ...over });
const cache = (): ImageCache => new ImageCache();
const BOX = { w: 480, h: 320 };
const SIZE = rasterSize(480, 320, 1000, 600);

beforeEach(() => clearChartReads());

describe('a chart object drawn from its kept part', () => {
  it('is the geometry as an SVG to be painted, the text to lay over it, and the name of the chart as saved, then the file\'s own alternative text', () => {
    const d = drawnAs(chart(), () => COLUMN, cache(), drawBudget(), SIZE, BOX);
    expect(d).toMatchObject({ type: 'svg', hash: `${HASH}:chart:480x320`, size: SIZE });
    const svg = d as Extract<Drawn, { type: 'svg' }>;
    expect(svg.src).toMatch(/^data:image\/svg\+xml;base64,/);
    expect(svg.alt).toBe('Sales: column chart, 2 series (North, South), 3 categories, as saved in the file. Sales by region');
    expect(svg.chart?.labels.map((l) => l.text)).toEqual(expect.arrayContaining(['Sales', 'Jan', 'North']));
    expect([svg.chart?.width, svg.chart?.height]).toEqual([480, 320]);
    // (no alternative text from the file: the name alone)
    expect((drawnAs(chart({ alt: undefined }), () => COLUMN, cache(), drawBudget(), SIZE, BOX) as { alt: string }).alt).toBe('Sales: column chart, 2 series (North, South), 3 categories, as saved in the file');
  });

  it('is drawn at the box it is in (taken to its bucket), by its own key in the cache, and a chart of the part at another box is another drawing', () => {
    const images = cache();
    const a = drawnAs(chart(), () => COLUMN, images, drawBudget(), SIZE, boxBucket(900, 500)) as Extract<Drawn, { type: 'svg' }>;
    const b = drawnAs(chart(), () => COLUMN, images, drawBudget(), SIZE, boxBucket(450, 250)) as Extract<Drawn, { type: 'svg' }>;
    expect([a.chart?.width, a.chart?.height]).not.toEqual([b.chart?.width, b.chart?.height]);
    expect(a.hash).not.toBe(b.hash);
    // (the part is read once: a second drawing at the same box is the cache's)
    let reads = 0;
    const counting = (): Uint8Array => (reads++, COLUMN);
    const fresh = cache();
    drawnAs(chart(), counting, fresh, drawBudget(), SIZE, BOX);
    drawnAs(chart(), counting, fresh, drawBudget(), SIZE, BOX);
    expect(reads).toBe(1);
    expect(fresh.size).toBe(1);
  });

  it('is a placeholder with the label it had when the editor does not draw the chart: a type, a cache, a part that is not a chart, no part named, a part this peer does not hold yet (asked again at the next render)', () => {
    const placeholder = { type: 'box', label: 'Chart (kept, not editable)', alt: 'Sales by region' };
    const scatter = part(`<c:scatterChart>${ser('A', [1], ['x'])}</c:scatterChart>`);
    const empty = part('<c:barChart/>');
    // (each part has the hash of its own bytes: a hash names one part)
    const own = (n: string): Partial<SheetObject> => ({ partRefs: [{ name: 'xl/charts/chart1.xml', hash: n.repeat(64) }] });
    expect(drawnAs(chart(own('1')), () => scatter, cache(), drawBudget(), SIZE, BOX)).toEqual(placeholder);
    expect(drawnAs(chart(own('2')), () => empty, cache(), drawBudget(), SIZE, BOX)).toEqual(placeholder);
    expect(drawnAs(chart(own('3')), () => new TextEncoder().encode('not a chart'), cache(), drawBudget(), SIZE, BOX)).toEqual(placeholder);
    expect(drawnAs(chart({ partRefs: [] }), () => COLUMN, cache(), drawBudget(), SIZE, BOX)).toEqual(placeholder);
    const images = cache();
    expect(drawnAs(chart(own('4')), () => undefined, images, drawBudget(), SIZE, BOX)).toEqual(placeholder);
    expect(images.size).toBe(0);
    expect(drawnAs(chart(own('4')), () => COLUMN, images, drawBudget(), SIZE, BOX)).toMatchObject({ type: 'svg' });
  });

  it('refuses a part with a document type or an entity declaration whoever sent it (a peer\'s part is not trusted because the file was), and one over 2 MiB', () => {
    const entity = new TextEncoder().encode(`<?xml version="1.0"?><!DOCTYPE c [<!ENTITY a "b">]><c:chartSpace ${NS}/>`);
    expect(drawnAs(chart({ partRefs: [{ name: 'a', hash: '5'.repeat(64) }] }), () => entity, cache(), drawBudget(), SIZE, BOX)).toMatchObject({ type: 'box', label: 'Chart (kept, not editable)' });
    expect(drawnAs(chart({ partRefs: [{ name: 'a', hash: '6'.repeat(64) }] }), () => new Uint8Array(2 * 1024 * 1024 + 1), cache(), drawBudget(), SIZE, BOX)).toMatchObject({ type: 'box', label: 'Chart (kept, not editable)' });
  });

  it('is a placeholder, told with the stable id, when its drawing costs more than one picture may (the weight of its geometry times the megapixels of its bitmap): 400 points are over, at any size', () => {
    const cats = Array.from({ length: 100 }, (_, i) => `C${i}`);
    const HEAVY_HASH = '7'.repeat(64);
    const heavy = part(`<c:barChart><c:barDir val="col"/>${Array.from({ length: 4 }, (_, k) => ser(`S${k}`, cats.map((_, i) => (i * 7 + k) % 23), cats)).join('')}</c:barChart>`);
    for (const size of [rasterSize(1200, 800, 2000, 2000), rasterSize(60, 40, 2000, 2000)]) {
      const d = drawnAs(chart({ partRefs: [{ name: 'a', hash: HEAVY_HASH }] }), () => heavy, cache(), drawBudget(), size, { w: 1200, h: 800 });
      expect(d).toEqual({ type: 'box', label: 'Chart (kept, not drawn: too costly to draw, over the paint budget of one picture, xlsx.charts.overBudget)', alt: 'Sales by region' });
    }
  });

  it('is charged against the view like an SVG picture: each chart pays its cost, a view that is left less shows the rest as placeholders, in the order of the drawing', () => {
    const one = drawnAs(chart(), () => COLUMN, cache(), drawBudget(), SIZE, BOX) as Extract<Drawn, { type: 'svg' }>;
    const weightCost = svgPaintCost(1, SIZE.w * SIZE.h);
    expect(weightCost).toBeGreaterThan(0);
    const budget = drawBudget(Infinity, Infinity, MAX_SVG_PAINT_COST);
    const before = budget.svg;
    drawnAs(chart(), () => COLUMN, cache(), budget, SIZE, BOX);
    const cost = before - budget.svg;
    expect(cost).toBeGreaterThan(0);
    const tight = drawBudget(Infinity, Infinity, cost * 2.5);
    const results = Array.from({ length: 4 }, (_, n) => drawnAs(chart({ id: `c${n}` }), () => COLUMN, cache(), tight, SIZE, BOX).type);
    expect(results).toEqual(['svg', 'svg', 'box', 'box']);
    expect(drawnAs(chart(), () => COLUMN, cache(), tight, SIZE, BOX)).toEqual({ type: 'box', label: 'Chart (kept, not drawn: more SVG than one view paints)', alt: 'Sales by region' });
    expect(one.type).toBe('svg');
  });

  it('is charged once for its data URL and its pixels however many objects show the part at that box, and a view that holds less shows a placeholder for it', () => {
    const src = (drawnAs(chart(), () => COLUMN, cache(), drawBudget(), SIZE, BOX) as { src: string }).src;
    const budget = drawBudget(src.length, 1_000_000);
    for (let i = 0; i < 5; i++) expect(drawnAs(chart({ id: `c${i}` }), () => COLUMN, cache(), budget, SIZE, BOX)).toMatchObject({ type: 'svg' });
    expect(budget).toMatchObject({ left: 0, pixels: 0 });
    expect(budget.charged).toEqual(new Set([`${HASH}:chart:480x320`]));
    // (another box of the same part is another drawing, and there is no room left)
    expect(drawnAs(chart(), () => COLUMN, cache(), budget, SIZE, { w: 300, h: 200 })).toEqual({ type: 'box', label: 'Chart (kept, not drawn: more pictures than one view holds)', alt: 'Sales by region' });
    const noPixels = drawBudget(Infinity, 999_999);
    expect(drawnAs(chart(), () => COLUMN, cache(), noPixels, SIZE, BOX)).toEqual({ type: 'box', label: 'Chart (kept, not drawn: more pixels than one view decodes)', alt: 'Sales by region' });
  });

  it('is a placeholder with its own label when the SVG of its drawing is not one the allow-list takes (over the SVG byte cap), and the chart\'s ordinary one for a source that is no drawing of a chart: the chart is kept', () => {
    const key = (n: string): string => `${n.repeat(64)}:chart:480x320`;
    const seeded = (n: string, source: Parameters<ImageCache['get']>[2]): ImageCache => {
      const images = cache();
      images.get(key(n), () => COLUMN, source);
      return images;
    };
    const own = (n: string): Partial<SheetObject> => ({ partRefs: [{ name: 'a', hash: n.repeat(64) }] });
    expect(drawnAs(chart(own('8')), () => COLUMN, seeded('8', () => ({ why: 'unsafe' })), drawBudget(), SIZE, BOX)).toEqual({ type: 'box', label: 'Chart (kept, not drawn: its drawing is more than the editor paints)', alt: 'Sales by region' });
    expect(drawnAs(chart(own('9')), () => COLUMN, seeded('9', () => ({ src: 'data:image/svg+xml;base64,AA==', pixels: 1 })), drawBudget(), SIZE, BOX)).toEqual({ type: 'box', label: 'Chart (kept, not editable)', alt: 'Sales by region' });
    expect(chartSourceOf(HASH, COLUMN, 480, 320)).toMatchObject({ src: expect.any(String), weight: expect.any(Number), pixels: 1_000_000 });
  });
});

describe('chartSourceOf', () => {
  it('says a part that is not here is missing, and a chart that is not drawn is of a format the page does not draw', () => {
    expect(chartSourceOf(HASH, undefined, 480, 320)).toEqual({ why: 'missing' });
    expect(chartSourceOf(HASH, new TextEncoder().encode('x'), 480, 320)).toEqual({ why: 'format' });
  });

  it('reads each part once by its hash (the oldest read goes first past the cap) and draws it at any number of sizes; the drawing has no text and no address', () => {
    let reads = 0;
    const source = (n: number): Uint8Array => {
      reads++;
      return part(`<c:barChart>${ser('A', [n + 1], ['a'])}</c:barChart>`, `T${n}`);
    };
    const first = chartSourceOf('0'.repeat(64), source(0), 480, 320);
    chartSourceOf('0'.repeat(64), source(0), 300, 200);
    expect(reads).toBe(2);
    for (let n = 1; n <= MAX_CHARTS_READ; n++) chartSourceOf(String(n).padStart(64, '0'), source(n), 480, 320);
    // (the first part was the oldest: read again)
    const again = chartSourceOf('0'.repeat(64), source(0), 480, 320);
    expect(reads).toBe(2 + MAX_CHARTS_READ + 1);
    expect(again).toEqual(first);
    const decoded = atob((first as { src: string }).src.replace('data:image/svg+xml;base64,', ''));
    expect(decoded).not.toMatch(/<text|<script|href|http:\/\/(?!www\.w3\.org)/);
  });
});

describe('what the overlay shows of a chart', () => {
  const svgDrawn = (): Extract<Drawn, { type: 'svg' }> => drawnAs(chart(), () => COLUMN, cache(), drawBudget(), SIZE, BOX) as Extract<Drawn, { type: 'svg' }>;

  it('is the bitmap with the labels over it once it is painted, a placeholder that says it is being drawn while it is not, and one that says it could not be', async () => {
    const d = svgDrawn();
    const rasters = new SvgRasters(() => Promise.resolve('data:image/png;base64,AA=='));
    expect(shownAs(d, rasters)).toEqual({ type: 'box', label: 'Chart (being drawn)', alt: d.alt });
    await new Promise((r) => setTimeout(r, 0));
    expect(shownAs(d, rasters)).toMatchObject({ type: 'image', src: 'data:image/png;base64,AA==', alt: d.alt, chart: d.chart });
    const failing = new SvgRasters(() => Promise.resolve(undefined));
    shownAs(d, failing);
    await new Promise((r) => setTimeout(r, 0));
    expect(shownAs(d, failing)).toEqual({ type: 'box', label: 'Chart (kept, not drawn: the chart could not be painted)', alt: d.alt });
  });

  it('sizes its bitmap like a picture\'s: its box before any crop, in the view', () => {
    expect(rasterSizeOf({ boxW: 480, boxH: 320 }, undefined, 1000, 600)).toEqual(SIZE);
  });

  it('puts each piece of text where the drawing put it, as a fraction of the drawing, by its start, middle or end, on its baseline', () => {
    const at = (anchor: 'start' | 'middle' | 'end', bold = false) => chartLabelStyle({ text: 't', x: 120, y: 80, anchor, size: 10, bold }, 480, 320);
    expect(at('start')).toMatchObject({ position: 'absolute', left: '25%', top: '25%', transform: 'translate(0, -80%)', font: '10px sans-serif', whiteSpace: 'nowrap' });
    expect(at('middle').transform).toBe('translate(-50%, -80%)');
    expect(at('end').transform).toBe('translate(-100%, -80%)');
    expect(at('start', true).font).toBe('bold 10px sans-serif');
  });
});

describe('boxBucket', () => {
  it('takes a box to the bucket of its longer side, the aspect kept, and never makes it larger or empty', () => {
    expect(boxBucket(480, 320)).toEqual({ w: 469, h: 313 });
    expect(boxBucket(0.2, 0.2)).toEqual({ w: 1, h: 1 });
    for (const [w, h] of [[1000, 10], [37, 91], [20000, 15000]]) {
      const b = boxBucket(w, h);
      expect([b.w <= w, b.h <= h, b.w >= 1, b.h >= 1]).toEqual([true, true, true, true]);
    }
  });
});
