import type { SheetObject } from '@b32nio/spindle-sheets-core';
import { MAX_SVG_PAINT_COST, svgPaintCost } from '@b32nio/spindle-shared';
import { MAX_CHART_PAINT_COST, chartPaintOver } from '@b32nio/spindle-sheets-core';
import { chartLabelStyle, drawnAs, rasterSizeOf, shownAs, type Drawn } from './objectLayout';
import { MAX_CHART_MEMO, MAX_CHART_PART_BYTES, chartReadStats } from '@b32nio/spindle-sheets-core';
import { ImageCache, LABEL_CHARS, MAX_DRAW_CHART_BOXES, MAX_DRAW_LABELS, chartSourceOf, clearChartReads, drawBudget, readableCharts, ReadableCharts } from './objectImages';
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
const size0 = (s: { w: number; h: number }): number => s.w * s.h;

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
      expect(d).toEqual({ type: 'box', label: 'Chart (kept, not drawn: too costly to draw, over the chart paint budget, xlsx.charts.overBudget)', alt: 'Sales by region' });
    }
  });

  describe('the chart paint budget (the one predicate import, export and the editor ask: chartPaintOver)', () => {
    const big = { w: 800, h: 500, step: 0 };
    const small = { w: 500, h: 500, step: 0 };
    const cats = (n: number): string[] => Array.from({ length: n }, (_, i) => `C${i}`);
    const column = (k: number, n: number): Uint8Array => part(`<c:barChart><c:barDir val="col"/>${Array.from({ length: k }, (_, j) => ser(`S${j}`, cats(n).map((_, i) => (i * 7 + j) % 23), cats(n))).join('')}</c:barChart>`);
    const line = (k: number, n: number): Uint8Array => part(`<c:lineChart>${Array.from({ length: k }, (_, j) => ser(`S${j}`, cats(n).map((_, i) => (i * 7 + j) % 23), cats(n))).join('')}</c:lineChart>`);
    const OVER = { type: 'box', label: 'Chart (kept, not drawn: too costly to draw, over the chart paint budget, xlsx.charts.overBudget)', alt: 'Sales by region' };
    let n = 0;
    const drawnAt = (bytes: Uint8Array, size: typeof big): Drawn => drawnAs(chart({ partRefs: [{ name: 'a', hash: String(++n).padStart(64, '0') }] }), () => bytes, cache(), drawBudget(), size, { w: 1200, h: 800 });
    // (the same table is in the export and import test of the package that reads the file, `charts-xlsx.test.ts`: a chart of these weights is over, or is drawn, at the largest bitmap)
    const TABLE: Array<[string, Uint8Array, boolean]> = [
      ['column 4 series x 20 (weight 71)', column(4, 20), false],
      ['column 4 series x 28 (weight 98, cost 39)', column(4, 28), false],
      ['column 4 series x 29 (weight 101, cost 40.3)', column(4, 29), true],
      ['column 4 series x 30 (weight 103, cost 41: over one chart, within one picture)', column(4, 30), true],
      ['column 4 series x 40 (weight 135, cost 54: over one chart, within one picture)', column(4, 40), true],
      ['column 4 series x 60 (weight 199)', column(4, 60), true],
      ['column 1 series x 100 (weight 87)', column(1, 100), false],
      ['line 2 series x 30 (weight 88)', line(2, 30), false],
      ['line 2 series x 40 (weight 115)', line(2, 40), true],
      ['line 1 series x 100 (weight 140)', line(1, 100), true],
    ];

    it.each(TABLE)('at the largest bitmap, %s is a placeholder when over the chart bound (40), and drawn when within it', (_name, bytes, over) => {
      expect(size0(big)).toBeLessThanOrEqual(400_000);
      const d = drawnAt(bytes, big);
      if (over) expect(d).toEqual(OVER);
      else expect(d).toMatchObject({ type: 'svg' });
    });

    it('a cost between 40 and 60 is a placeholder for a chart, the same drawing being drawn as a picture of that cost would be', () => {
      const d = drawnAt(column(4, 30), big);
      expect(d.type).toBe('box');
      const src = chartSourceOf('x'.repeat(64), column(4, 30), 1200, 800) as { weight: number };
      const cost = svgPaintCost(src.weight, size0(big));
      expect(cost).toBeGreaterThan(MAX_CHART_PAINT_COST);
      expect(cost).toBeLessThanOrEqual(MAX_SVG_PAINT_COST);
      expect(chartPaintOver(src.weight, size0(big))).toBe(true);
    });

    it('is decided at the size the chart is painted at: the weight of 135 is over at the largest bitmap and drawn at a quarter of a megapixel or less', () => {
      expect(drawnAt(column(4, 40), big)).toEqual(OVER);
      expect(drawnAt(column(4, 40), small)).toMatchObject({ type: 'svg' });
      expect(drawnAt(column(4, 60), small)).toEqual(OVER);
    });

    it('the boundary: a weight of 160 at a quarter of a megapixel costs exactly 40 and is drawn, a weight of 160.8 is over; at the largest bitmap both are over', () => {
      const w = (bytes: Uint8Array): number => (chartSourceOf(String(++n).padStart(64, '0'), bytes, 1200, 800) as { weight: number }).weight;
      expect(w(column(1, 190))).toBeCloseTo(160, 6);
      expect(svgPaintCost(w(column(1, 190)), size0(small))).toBeCloseTo(MAX_CHART_PAINT_COST, 6);
      expect(chartPaintOver(w(column(1, 190)), 250_000)).toBe(false);
      expect(chartPaintOver(w(column(1, 191)), 250_000)).toBe(true);
      expect(drawnAt(column(1, 190), small)).toMatchObject({ type: 'svg' });
      expect(drawnAt(column(1, 191), small)).toEqual(OVER);
      expect(drawnAt(column(1, 190), big)).toEqual(OVER);
    });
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
    for (let n = 1; n <= MAX_CHART_MEMO; n++) chartSourceOf(String(n).padStart(64, '0'), source(n), 480, 320);
    // (the first part was the oldest: read again)
    const again = chartSourceOf('0'.repeat(64), source(0), 480, 320);
    expect(reads).toBe(2 + MAX_CHART_MEMO + 1);
    expect(again).toEqual(first);
    const decoded = atob((first as { src: string }).src.replace('data:image/svg+xml;base64,', ''));
    expect(decoded).not.toMatch(/<text|<script|href|http:\/\/(?!www\.w3\.org)/);
  });
});

describe('the text of a chart is bounded and charged to the view', () => {
  const cats = (n: number): string[] => Array.from({ length: n }, (_, i) => `C${i}`);
  const own = (n: string): Partial<SheetObject> => ({ partRefs: [{ name: 'xl/charts/chart1.xml', hash: n.repeat(64) }] });
  const emptyValues = part(`<c:barChart><c:barDir val="col"/><c:ser><c:tx><c:v>S</c:v></c:tx><c:cat><c:strLit><c:ptCount val="2000"/>${pts(cats(2000))}</c:strLit></c:cat><c:val><c:numLit><c:ptCount val="2000"/></c:numLit></c:val></c:ser></c:barChart>`);
  const svgOf = (d: Drawn): Extract<Drawn, { type: 'svg' }> => d as Extract<Drawn, { type: 'svg' }>;

  it('2,000 categories and an empty value cache are drawn with 40 category names, not 2,000: the labels of the chart are counted and charged to the view', () => {
    const budget = drawBudget();
    const d = svgOf(drawnAs(chart(own('1')), () => emptyValues, cache(), budget, SIZE, BOX));
    expect(d.type).toBe('svg');
    const count = (d.chart as unknown as { labels: unknown[] }).labels.length;
    expect(count).toBe(48);
    expect(budget.labels).toBe(MAX_DRAW_LABELS - 48);
  });

  it('a chart whose text is more than the view has left is a placeholder that names xlsx.charts.overBudget, and charges nothing', () => {
    const budget = drawBudget(Infinity, Infinity, Infinity, 47);
    expect(drawnAs(chart(own('1')), () => emptyValues, cache(), budget, SIZE, BOX)).toEqual({ type: 'box', label: 'Chart (kept, not drawn: more chart text than one view holds, xlsx.charts.overBudget)', alt: 'Sales by region' });
    expect(budget).toMatchObject({ labels: 47, svg: Infinity, left: Infinity, pixels: Infinity });
    expect(budget.charged.size).toBe(0);
    // (exactly what it needs is enough, and the next one is over)
    const exact = drawBudget(Infinity, Infinity, Infinity, 48);
    expect(drawnAs(chart(own('1')), () => emptyValues, cache(), exact, SIZE, BOX).type).toBe('svg');
    expect(drawnAs(chart({ ...own('1'), id: 'c2' }), () => emptyValues, cache(), exact, SIZE, BOX)).toMatchObject({ type: 'box' });
  });

  it('more series or points than the reader draws is a placeholder that names xlsx.charts.overBudget (the cap), whatever the view has left', () => {
    const many = part(`<c:barChart>${Array.from({ length: 65 }, (_, k) => ser(`S${k}`, [1], ['a'])).join('')}</c:barChart>`);
    expect(drawnAs(chart(own('2')), () => many, cache(), drawBudget(), SIZE, BOX)).toEqual({ type: 'box', label: 'Chart (kept, not drawn: more series or points than the editor draws, xlsx.charts.overBudget)', alt: 'Sales by region' });
  });

  it('a pie of more slices than a sheet draws (5) is the cap\'s placeholder, one of 5 is drawn', () => {
    const pie = (n: number): Uint8Array => part(`<c:pieChart>${ser('Share', Array.from({ length: n }, (_, i) => i + 1), Array.from({ length: n }, (_, i) => `c${i}`))}</c:pieChart>`);
    expect(drawnAs(chart(own('8')), () => pie(5), cache(), drawBudget(), SIZE, BOX).type).toBe('svg');
    expect(drawnAs(chart(own('9')), () => pie(6), cache(), drawBudget(), SIZE, BOX)).toEqual({ type: 'box', label: 'Chart (kept, not drawn: a pie of more than 5 slices is not drawn, xlsx.charts.overBudget)', alt: 'Sales by region' });
  });

  it('a part beyond the chart parts the workbook is read for is a placeholder that names xlsx.charts.overBudget, is not parsed, and is asked again when the set changes (the answer is not cached)', () => {
    const images = cache();
    const parses = chartReadStats.parses;
    const none = drawBudget(Infinity, Infinity, Infinity, Infinity, new Set<string>());
    expect(drawnAs(chart(own('3')), () => COLUMN, images, none, SIZE, BOX)).toEqual({ type: 'box', label: 'Chart (kept, not drawn: more chart parts than one workbook reads, xlsx.charts.overBudget)', alt: 'Sales by region' });
    expect(chartReadStats.parses).toBe(parses);
    expect(images.size).toBe(0);
    const some = drawBudget(Infinity, Infinity, Infinity, Infinity, new Set(['3'.repeat(64)]));
    expect(drawnAs(chart(own('3')), () => COLUMN, images, some, SIZE, BOX).type).toBe('svg');
  });

  it('a part that is not typed as a chart (an Excel 2016 chartex part, application/xml) is the plain placeholder, never "more chart parts than one workbook reads": it is none of the budget\'s, even if its bytes are a chart the reader could draw, and is not parsed', () => {
    const CHART = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml';
    for (const type of ['application/vnd.ms-office.chartex+xml', 'application/xml']) {
      const readable = readableCharts([
        { hash: '5'.repeat(64), contentType: type, bytes: COLUMN },
        { hash: '6'.repeat(64), contentType: CHART, bytes: COLUMN },
      ]);
      const images = cache();
      const parses = chartReadStats.parses;
      const budget = (): ReturnType<typeof drawBudget> => drawBudget(Infinity, Infinity, Infinity, Infinity, readable);
      expect(drawnAs(chart(own('5')), () => COLUMN, images, budget(), SIZE, BOX)).toEqual({ type: 'box', label: 'Chart (kept, not editable)', alt: 'Sales by region' });
      expect(chartReadStats.parses).toBe(parses);
      expect(images.size).toBe(0);
      // (a part typed as a chart that the set holds is drawn, one it does not hold is over budget)
      expect(drawnAs(chart(own('6')), () => COLUMN, images, budget(), SIZE, BOX).type).toBe('svg');
      expect(drawnAs(chart(own('7')), () => COLUMN, images, drawBudget(Infinity, Infinity, Infinity, Infinity, Object.assign(new ReadableCharts(['6'.repeat(64)]), { typed: new Set(['6'.repeat(64), '7'.repeat(64)]) })), SIZE, BOX)).toMatchObject({ type: 'box', label: expect.stringContaining('xlsx.charts.overBudget') });
    }
  });

  it('a part over the size of a chart is not "beyond the budget": it takes no share and is the placeholder it was', () => {
    const big = new Uint8Array(MAX_CHART_PART_BYTES + 1);
    expect(drawnAs(chart(own('4')), () => big, cache(), drawBudget(Infinity, Infinity, Infinity, Infinity, new Set<string>()), SIZE, BOX)).toEqual({ type: 'box', label: 'Chart (kept, not editable)', alt: 'Sales by region' });
  });

  it('what is drawn is the admitted set\'s decision, not the cache\'s: a drawing in a warm cache stays a drawing only while its part is admitted, and is the placeholder the moment the set stops holding it', () => {
    const images = cache();
    const over = { type: 'box', label: 'Chart (kept, not drawn: more chart parts than one workbook reads, xlsx.charts.overBudget)', alt: 'Sales by region' };
    const admitted = drawBudget(Infinity, Infinity, Infinity, Infinity, new Set(['3'.repeat(64)]));
    expect(drawnAs(chart(own('3')), () => COLUMN, images, admitted, SIZE, BOX).type).toBe('svg');
    expect(images.size).toBe(1);
    const parses = chartReadStats.parses;
    // (the same cache, the part no longer in the set: the cache's drawing is not shown, what a fresh peer shows is)
    const gone = drawBudget(Infinity, Infinity, Infinity, Infinity, new Set<string>());
    expect(drawnAs(chart(own('3')), () => COLUMN, images, gone, SIZE, BOX)).toEqual(over);
    expect(drawnAs(chart(own('3')), () => COLUMN, cache(), drawBudget(Infinity, Infinity, Infinity, Infinity, new Set<string>()), SIZE, BOX)).toEqual(over);
    expect(chartReadStats.parses).toBe(parses);
    expect(gone).toMatchObject({ svg: Infinity, labels: Infinity, left: Infinity });
    // (admitted again: drawn from the cache, nothing parsed again)
    expect(drawnAs(chart(own('3')), () => COLUMN, images, drawBudget(Infinity, Infinity, Infinity, Infinity, new Set(['3'.repeat(64)])), SIZE, BOX).type).toBe('svg');
    expect(chartReadStats.parses).toBe(parses);
  });

  it('the cache is the page\'s, whatever workbook is open: a part another workbook was drawn from is not drawn in one whose admitted set does not hold it', () => {
    const images = cache();
    const first = new Set([HASH]);
    const second = new Set(['9'.repeat(64)]);
    expect(drawnAs(chart(), () => COLUMN, images, drawBudget(Infinity, Infinity, Infinity, Infinity, first), SIZE, BOX).type).toBe('svg');
    expect(drawnAs(chart(), () => COLUMN, images, drawBudget(Infinity, Infinity, Infinity, Infinity, second), SIZE, BOX)).toMatchObject({ type: 'box', label: expect.stringContaining('xlsx.charts.overBudget') });
    expect(drawnAs(chart(), () => COLUMN, images, drawBudget(Infinity, Infinity, Infinity, Infinity, first), SIZE, BOX).type).toBe('svg');
  });

  it('two peers with caches of any warmth show the same charts: over random sets and random histories, each chart is drawn exactly when its part is admitted', () => {
    const parts = Array.from({ length: 6 }, (_, i) => ({ hash: String(i + 1).repeat(64), bytes: part(`<c:barChart><c:barDir val="col"/>${ser('S', [i + 1, 2], ['a', 'b'])}</c:barChart>`, `Chart ${i}`) }));
    const bytesOf = (hash: string): Uint8Array | undefined => parts.find((p) => p.hash === hash)?.bytes;
    let seed = 12345;
    const random = (n: number): number => ((seed = (seed * 1103515245 + 12345) % 2147483648), seed % n);
    const subset = (): Set<string> => new Set(parts.filter(() => random(2) === 0).map((p) => p.hash));
    const shown = (images: ImageCache, admitted: Set<string>, order: number[]): string[] =>
      order.map((i) => drawnAs(chart({ id: `c${i}`, partRefs: [{ name: 'a', hash: parts[i].hash }] }), bytesOf, images, drawBudget(Infinity, Infinity, Infinity, Infinity, admitted), SIZE, BOX).type).map((t, k) => `${order[k]}:${t}`).sort();
    for (let trial = 0; trial < 150; trial++) {
      const warm = cache();
      for (let n = random(10); n > 0; n--) shown(warm, subset(), [random(6), random(6)]);
      const admitted = subset();
      const order = [0, 1, 2, 3, 4, 5].sort(() => random(3) - 1);
      const expected = parts.map((p, i) => `${i}:${admitted.has(p.hash) ? 'svg' : 'box'}`).sort();
      expect(shown(warm, admitted, order)).toEqual(expected);
      expect(shown(cache(), admitted, order)).toEqual(expected);
    }
  });

  it('readableCharts is the set the import and the export use: the chart parts of the store by content type, the first by hash that fit', () => {
    const parts = [
      { hash: 'b', contentType: 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml', bytes: new Uint8Array(10) },
      { hash: 'a', contentType: 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml', bytes: new Uint8Array(10) },
      { hash: 'c', contentType: 'image/png', bytes: new Uint8Array(10) },
    ];
    expect([...readableCharts(parts)]).toEqual(['a', 'b']);
  });

  it('the cache counts the text of a chart in the size of its entry: the labels are held for each size bucket, so two charts that fit by their data URLs alone are not both kept', () => {
    const one = chartSourceOf(HASH, COLUMN, 480, 320);
    const urlChars = (s: typeof one): number => ('src' in s ? s.src.length : 0);
    const labelChars = (s: typeof one): number => ('chart' in s && s.chart !== undefined ? s.chart.label.length + s.chart.labels.reduce((n: number, l: { text: string }) => n + l.text.length + LABEL_CHARS, 0) : 0);
    expect(labelChars(one)).toBeGreaterThan(500);
    // (room for two entries by their data URLs and keys; not for two with their text)
    const limit = 2 * (urlChars(one) + 3) + 100;
    const images = new ImageCache(limit);
    images.get('k1', () => COLUMN, (b) => chartSourceOf(HASH, b, 480, 320));
    images.get('k2', () => COLUMN, (b) => chartSourceOf(HASH, b, 480, 320));
    expect(images.size).toBe(1);
    // (a picture without text costs what it did)
    const plain = new ImageCache(limit);
    const png = (): Uint8Array => Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=='), (c) => c.charCodeAt(0));
    plain.get('k1', png);
    plain.get('k2', png);
    expect(plain.size).toBe(2);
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

describe('a chart in several panes is charged for each', () => {
  const cats = (n: number): string[] => Array.from({ length: n }, (_, i) => `C${i}`);
  const own = (n: string): Partial<SheetObject> => ({ partRefs: [{ name: 'xl/charts/chart1.xml', hash: n.repeat(64) }] });
  const many = part(`<c:barChart><c:barDir val="col"/>${ser('S', cats(30).map((_, i) => i), cats(30))}</c:barChart>`);
  const labelsOf = (d: Drawn): number => (d as Extract<Drawn, { type: 'svg' }>).chart?.labels.length ?? -1;

  it('pays its pieces of text and its pictures once for each pane it is drawn in', () => {
    const budget = drawBudget();
    const one = labelsOf(drawnAs(chart(own('1')), () => many, cache(), drawBudget(), SIZE, BOX));
    expect(drawnAs(chart(own('1')), () => many, cache(), budget, SIZE, BOX, 4).type).toBe('svg');
    expect(budget.labels).toBe(MAX_DRAW_LABELS - 4 * one);
    expect(budget.boxes).toBe(MAX_DRAW_CHART_BOXES - 4);
  });

  it('is a placeholder that names xlsx.charts.overBudget when its text in all its panes is more than the view has left (one pane fits), and charges nothing', () => {
    const one = labelsOf(drawnAs(chart(own('1')), () => many, cache(), drawBudget(), SIZE, BOX));
    const budget = drawBudget(Infinity, Infinity, Infinity, 4 * one - 1);
    expect(drawnAs(chart(own('1')), () => many, cache(), budget, SIZE, BOX, 4)).toEqual({ type: 'box', label: 'Chart (kept, not drawn: more chart text than one view holds, xlsx.charts.overBudget)', alt: 'Sales by region' });
    expect(budget).toMatchObject({ labels: 4 * one - 1, boxes: MAX_DRAW_CHART_BOXES });
    expect(drawnAs(chart(own('1')), () => many, cache(), drawBudget(Infinity, Infinity, Infinity, 4 * one), SIZE, BOX, 4).type).toBe('svg');
    expect(drawnAs(chart(own('1')), () => many, cache(), drawBudget(Infinity, Infinity, Infinity, 4 * one - 1), SIZE, BOX, 1).type).toBe('svg');
  });

  it('is a placeholder that names xlsx.charts.overBudget when its pictures in all its panes are more than the view holds', () => {
    const budget = drawBudget(Infinity, Infinity, Infinity, Infinity, undefined, 3);
    expect(drawnAs(chart(own('1')), () => many, cache(), budget, SIZE, BOX, 4)).toEqual({ type: 'box', label: 'Chart (kept, not drawn: more chart pictures than one view holds, xlsx.charts.overBudget)', alt: 'Sales by region' });
    expect(budget.boxes).toBe(3);
    expect(drawnAs(chart(own('1')), () => many, cache(), budget, SIZE, BOX, 3).type).toBe('svg');
    expect(budget.boxes).toBe(0);
  });
});
