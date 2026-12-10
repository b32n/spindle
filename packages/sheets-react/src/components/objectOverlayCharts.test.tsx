import React from 'react';
import { type ResolvedObject, type SheetImpl, type SheetObject, type WorkbookImpl } from '@b32nio/spindle-sheets-core';
import { findAll, isDirty, mockHooks, reset, settle, textOf, type MiniElement } from './miniReact';

jest.mock('react', () => {
  const actual = jest.requireActual('react');
  // eslint-disable-next-line @typescript-eslint/no-require-imports
  const merged = { ...actual, ...require('./miniReact').mockHooks };
  return { __esModule: true, ...merged, default: merged };
});

import { ObjectOverlay, type ObjectOverlayProps } from './ObjectOverlay';
import { clearChartReads } from './objectImages';
import { SvgRasters } from './svgRaster';

beforeAll(() => void mockHooks);
afterEach(() => reset());
beforeEach(() => clearChartReads());

// A chart drawn read only over the grid (X11c), through the real chain: kept part -> reader -> renderer -> allow-list -> bitmap -> overlay elements.

const NS = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const pts = (vals: Array<string | number>): string => vals.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('');
const ser = (name: string, vals: number[], cats: string[]): string =>
  `<c:ser><c:tx><c:v>${name}</c:v></c:tx><c:cat><c:strLit><c:ptCount val="${cats.length}"/>${pts(cats)}</c:strLit></c:cat><c:val><c:numLit><c:ptCount val="${vals.length}"/>${pts(vals)}</c:numLit></c:val></c:ser>`;
const part = (plot: string, title: string): Uint8Array =>
  new TextEncoder().encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><c:chartSpace ${NS}><c:chart><c:title><c:tx><c:rich><a:p><a:r><a:t>${title}</a:t></a:r></a:p></c:rich></c:tx></c:title><c:plotArea>${plot}</c:plotArea></c:chart></c:chartSpace>`);
const BAR = part(`<c:barChart><c:barDir val="col"/>${ser('North', [3, 5, 4], ['Jan', 'Feb', 'Mar'])}</c:barChart>`, 'Sales');
const PIE = part(`<c:pieChart>${ser('Share', [45, 25, 30], ['a', 'b', 'c'])}</c:pieChart>`, 'Umsätze in € &lt;b&gt;x&lt;/b&gt;');
const SCATTER = part(`<c:scatterChart>${ser('A', [1], ['x'])}</c:scatterChart>`, 'Dots');
const H = { bar: '1'.repeat(64), pie: '2'.repeat(64), scatter: '3'.repeat(64) };

const obj = (over: Partial<SheetObject>): SheetObject => ({ id: 'o1', kind: 'chart', anchor: { type: 'twoCell' }, partRefs: [], drawing: 'd', spans: {}, ...over });
const at = (row: number, col: number, o: Partial<SheetObject>): ResolvedObject => ({ object: obj(o), from: { row, col, rowOff: 0, colOff: 0 }, to: { row: row + 12, col: col + 4, rowOff: 0, colOff: 0 } });

function fakeWorkbook(parts: Array<[string, Uint8Array]>, contentType = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml') {
  const opaqueParts = new Map(parts.map(([hash, bytes]) => [hash, { name: `xl/charts/${hash.slice(0, 4)}`, hash, bytes, contentType }]));
  const workbook = { opaqueParts, date1904: false, getFormatPool: () => new Map(), on: () => () => undefined };
  return workbook as unknown as WorkbookImpl;
}
function props(resolved: ResolvedObject[], over: Partial<ObjectOverlayProps> = {}): ObjectOverlayProps {
  const sheet = { getResolvedObjects: () => resolved, getFrozenRows: () => 0, getFrozenCols: () => 0, getRowHeight: () => 20, getColWidth: () => 100, isRowHidden: () => false, isColHidden: () => false, getFilters: () => new Map() } as unknown as SheetImpl;
  return { sheet, workbook: fakeWorkbook([[H.bar, BAR], [H.pie, PIE], [H.scatter, SCATTER]]), scrollTop: 0, scrollLeft: 0, headerWidth: 50, headerHeight: 24, width: 850, height: 424, ...over };
}
const render = (p: ObjectOverlayProps) => settle(<ObjectOverlay {...p} />);
const tick = (): Promise<void> => new Promise((r) => setTimeout(r, 0));
function bitmaps() {
  const asked: Array<[string, number, number]> = [];
  const rasters = new SvgRasters((src, w, h) => (asked.push([src, w, h]), Promise.resolve(`data:image/png;base64,${asked.length}`)));
  return { rasters, asked };
}
const objects = (tree: unknown) => findAll(tree, (el) => el.props['data-testid'] === 'grid-object') as MiniElement[];
const bar = (row = 1, over: Partial<SheetObject> = {}): ResolvedObject => at(row, 1, { id: 'bar', alt: 'Sales by region', partRefs: [{ name: 'xl/charts/chart1.xml', hash: H.bar }], ...over });
const pie = (row = 1, over: Partial<SheetObject> = {}): ResolvedObject => at(row, 6, { id: 'pie', partRefs: [{ name: 'xl/charts/chart2.xml', hash: H.pie }], ...over });

describe('a chart over the grid', () => {
  it('shows the chart\'s drawing as an image whose accessible name is the chart\'s title, kind and series as saved (not the placeholder), and its text as text nodes over it, hidden from a reader; never markup', async () => {
    const { rasters, asked } = bitmaps();
    const p = props([bar(), pie()], { rasters });
    // (until its bitmap is made a chart says it is being drawn)
    expect(objects(render(p)).map((el) => textOf(el))).toEqual(['Chart (being drawn): Sales: column chart, 1 series (North), 3 categories, as saved in the file. Sales by region', 'Chart (being drawn): Umsätze in € <b>x</b>: pie chart, 1 series (Share), 3 categories, as saved in the file']);
    await tick();
    expect(isDirty()).toBe(true);
    const tree = render(p);
    const imgs = findAll(tree, (el) => el.type === 'img') as MiniElement[];
    expect(imgs.map((i) => i.props.alt)).toEqual(['Sales: column chart, 1 series (North), 3 categories, as saved in the file. Sales by region', 'Umsätze in € <b>x</b>: pie chart, 1 series (Share), 3 categories, as saved in the file']);
    expect(imgs.map((i) => i.props.src)).toEqual(['data:image/png;base64,1', 'data:image/png;base64,2']);
    expect(objects(tree).map((el) => el.props['data-kind'])).toEqual(['chart', 'chart']);
    // (the page holds the bitmap, never the SVG: what was painted is a data URL of geometry with no text)
    expect(asked).toHaveLength(2);
    const svg = atob(asked[0][0].replace('data:image/svg+xml;base64,', ''));
    expect(svg).toMatch(/^<svg /);
    expect(svg).not.toMatch(/<text|<script|aria-label/);
    expect(JSON.stringify(tree)).not.toContain('<rect');
    expect(findAll(tree, (el) => 'dangerouslySetInnerHTML' in el.props)).toEqual([]);
    // (the text: nodes of the page, in a box hidden from a reader, any characters, as text)
    const boxes = findAll(tree, (el) => el.props['data-testid'] === 'grid-chart-labels');
    expect(boxes).toHaveLength(2);
    for (const b of boxes) expect(b.props['aria-hidden']).toBe('true');
    const texts = (b: MiniElement): string[] => findAll(b, (el) => el.type === 'span').map((s) => textOf(s));
    expect(texts(boxes[0])).toEqual(expect.arrayContaining(['Sales', 'Jan', 'Feb', 'Mar']));
    expect(texts(boxes[1])).toContain('Umsätze in € <b>x</b>');
    // (no chart placeholder text anywhere)
    expect(textOf(tree)).not.toContain('Chart (kept, not editable)');
  });

  it('takes no pointer events and no focus, as every object does: the grid is used as it was', async () => {
    const { rasters } = bitmaps();
    const p = props([bar()], { rasters });
    render(p);
    await tick();
    const tree = render(p);
    const group = findAll(tree, (el) => el.props['data-testid'] === 'grid-objects')[0];
    expect((group.props.style as Record<string, unknown>).pointerEvents).toBe('none');
    for (const el of findAll(tree, () => true)) {
      expect(el.props.tabIndex).toBeUndefined();
      expect(el.props.onClick).toBeUndefined();
      expect(el.props.onKeyDown).toBeUndefined();
      expect(el.props.contentEditable).toBeUndefined();
    }
  });

  it('keeps the placeholder, with its label, for a chart the editor does not draw (a scatter chart) and for one whose part this peer does not hold yet', () => {
    const scatter = at(1, 1, { id: 's', alt: 'Dots', partRefs: [{ name: 'xl/charts/chart3.xml', hash: H.scatter }] });
    const missing = at(14, 1, { id: 'm', partRefs: [{ name: 'xl/charts/chart4.xml', hash: '4'.repeat(64) }] });
    const tree = render(props([scatter, missing]));
    expect(objects(tree).map((el) => textOf(el))).toEqual(['Chart (kept, not editable): Dots', 'Chart (kept, not editable)']);
    expect(findAll(tree, (el) => el.type === 'img')).toEqual([]);
  });

  it('moves with its anchor like every object: scrolled, it is where the scroll puts it, its bitmap is painted once, and the same chart in two boxes is two drawings', async () => {
    const { rasters, asked } = bitmaps();
    const p = props([bar(1)], { rasters });
    render(p);
    await tick();
    expect(findAll(render({ ...p, scrollTop: 40 }), (el) => el.type === 'img')).toHaveLength(1);
    expect(asked).toHaveLength(1);
    // (a box the scroll cuts at the top of the view is the part that shows: it begins at the top)
    const top = (tree: unknown): unknown => (objects(tree)[0].props.style as Record<string, unknown>).top;
    expect([top(render(p)), top(render({ ...p, scrollTop: 40 }))]).toEqual([20, 0]);
    const moved = props([bar(3)], { rasters, workbook: p.workbook });
    expect(findAll(render(moved), (el) => el.type === 'img')).toHaveLength(1);
    expect(asked).toHaveLength(1);
  });

  it('does not draw a chart the file hides, and a chart over the paint budget is a placeholder that says so with the stable id', () => {
    const hidden = bar(1, { hidden: true });
    expect(objects(render(props([hidden])))).toEqual([]);
    const cats = Array.from({ length: 100 }, (_, i) => `C${i}`);
    const heavy = part(`<c:barChart><c:barDir val="col"/>${Array.from({ length: 4 }, (_, k) => ser(`S${k}`, cats.map((_, i) => (i * 7 + k) % 23), cats)).join('')}</c:barChart>`, 'Heavy');
    const p = props([at(1, 1, { id: 'h', partRefs: [{ name: 'xl/charts/chart5.xml', hash: '5'.repeat(64) }] })], { workbook: fakeWorkbook([['5'.repeat(64), heavy]]) });
    expect(objects(render(p)).map((el) => textOf(el))).toEqual(['Chart (kept, not drawn: too costly to draw, over the chart paint budget, xlsx.charts.overBudget)']);
  });
  it('a chart whose cost is between the bound of one chart (40) and of one picture (60) is a placeholder that says so, at any size, and one within the chart bound is drawn: the overlay asks the predicate import and export ask', async () => {
    const { rasters } = bitmaps();
    const columns = (n: number): Uint8Array => {
      const cats = Array.from({ length: n }, (_, i) => `C${i}`);
      return part(`<c:barChart><c:barDir val="col"/>${Array.from({ length: 4 }, (_, j) => ser(`S${j}`, cats.map((_, i) => (i * 7 + j) % 23), cats)).join('')}</c:barChart>`, 'Mid');
    };
    // (4 series of 28 categories weigh 96.8: 24 at a quarter of a megapixel and 38.7 at 0.4 MP, within 40 at every size; 4 of 48 weigh 160.8: 40.2 at the smallest bitmap the cost counts, over 40 and within the 60 of a picture at every size)
    const one = (id: string, hash: string): ResolvedObject => at(1, 1, { id, partRefs: [{ name: `xl/charts/${id}.xml`, hash }] });
    const p = props([one('in', '8'.repeat(64)), one('out', '9'.repeat(64))], { rasters, workbook: fakeWorkbook([['8'.repeat(64), columns(28)], ['9'.repeat(64), columns(48)]]) });
    render(p);
    await tick();
    const tree = render(p);
    const [inside, outside] = objects(tree);
    expect(findAll(inside, (el) => el.type === 'img')).toHaveLength(1);
    expect(textOf(outside)).toBe('Chart (kept, not drawn: too costly to draw, over the chart paint budget, xlsx.charts.overBudget)');
    expect(findAll(outside, (el) => el.type === 'img')).toEqual([]);
  });
  it('a chart whose part is not typed as a chart (an Excel 2016 chartex part, application/xml) shows the plain placeholder, not "more chart parts than one workbook reads"', async () => {
    const { rasters } = bitmaps();
    for (const type of ['application/vnd.ms-office.chartex+xml', 'application/xml']) {
      const p = props([bar()], { rasters, workbook: fakeWorkbook([[H.bar, BAR]], type) });
      render(p);
      await tick();
      const tree = render(p);
      expect(objects(tree).map((el) => textOf(el))).toEqual(['Chart (kept, not editable): Sales by region']);
      expect(findAll(tree, (el) => el.type === 'img')).toHaveLength(0);
    }
  });
  it('is drawn in each pane of frozen rows and columns it spans, each pane its own box that clips it, the picture and its text moved together by what the pane cuts off', async () => {
    const { rasters } = bitmaps();
    const wide = { ...bar(0), to: { row: 12, col: 12, rowOff: 0, colOff: 0 }, from: { row: 0, col: 0, rowOff: 0, colOff: 0 } };
    const p = props([wide], { rasters, scrollTop: 100, scrollLeft: 300 });
    const sheet = p.sheet as unknown as { getFrozenRows: () => number; getFrozenCols: () => number };
    sheet.getFrozenRows = () => 2;
    sheet.getFrozenCols = () => 1;
    render(p);
    await tick();
    const tree = render(p);
    const panes = findAll(tree, (el) => el.props['data-testid'] === 'grid-objects-pane') as MiniElement[];
    expect(panes.map((el) => el.props['data-pane'])).toEqual(['corner', 'rows', 'cols', 'body']);
    for (const pane of panes) {
      expect((pane.props.style as Record<string, unknown>).overflow).toBe('hidden');
      // (the box of the chart is its whole size in each pane, shifted by what the pane cuts off: the picture and the labels are inside the same box)
      expect(findAll(pane, (el) => el.type === 'img')).toHaveLength(1);
      expect(findAll(pane, (el) => el.props['data-testid'] === 'grid-chart-labels')).toHaveLength(1);
    }
    expect(findAll(tree, (el) => el.type === 'img')).toHaveLength(4);
  });

  // (the overlay's cache is the page's: a part another workbook drew stays in it)
  it('draws what the workbook\'s admitted chart parts say, not what an earlier workbook left in the page\'s cache: the same chart is drawn in one workbook and a placeholder in another whose 64 smaller parts use up the reads', async () => {
    const { rasters } = bitmaps();
    const small = Array.from({ length: 64 }, (_, i): [string, Uint8Array] => [`0${i.toString(16).padStart(63, '0')}`, part(`<c:barChart><c:barDir val="col"/>${ser('S', [i], ['a'])}</c:barChart>`, `Small ${i}`)]);
    const alone = props([bar()], { rasters });
    render(alone);
    await tick();
    expect(findAll(render(alone), (el) => el.type === 'img')).toHaveLength(1);
    const crowded = props([bar()], { rasters, workbook: fakeWorkbook([[H.bar, BAR], ...small]) });
    expect(objects(render(crowded)).map((el) => textOf(el))).toEqual(['Chart (kept, not drawn: more chart parts than one workbook reads, xlsx.charts.overBudget): Sales by region']);
    // (back in a workbook that reads it: drawn again)
    expect(findAll(render(alone), (el) => el.type === 'img')).toHaveLength(1);
  });

  describe('frozen panes at the bound of the view', () => {
    const wide = (): ResolvedObject => ({ ...bar(0), from: { row: 0, col: 0, rowOff: 0, colOff: 0 }, to: { row: 12, col: 12, rowOff: 0, colOff: 0 } });
    async function frozen(over: Partial<ObjectOverlayProps>) {
      const { rasters } = bitmaps();
      const p = props([wide()], { rasters, ...over });
      const sheet = p.sheet as unknown as { getFrozenRows: () => number; getFrozenCols: () => number };
      sheet.getFrozenRows = () => 2;
      sheet.getFrozenCols = () => 1;
      render(p);
      await tick();
      return render(p);
    }
    const spans = (tree: unknown): number => findAll(tree, (el) => el.props['data-testid'] === 'grid-chart-labels').reduce((n, box) => n + findAll(box, (el) => el.type === 'span').length, 0);
    const imgs = (tree: unknown): number => findAll(tree, (el) => el.type === 'img').length;

    it('holds the text of the chart once for each of its four panes: the spans mounted are the labels times four, and a view that holds one fewer shows four placeholders and no span', async () => {
      const open = await frozen({});
      const total = spans(open);
      expect([imgs(open), total % 4, total > 0]).toEqual([4, 0, true]);
      const exact = await frozen({ labelLimit: total });
      expect([imgs(exact), spans(exact)]).toEqual([4, total]);
      const short = await frozen({ labelLimit: total - 1 });
      expect([imgs(short), spans(short), objects(short).map((el) => textOf(el))]).toEqual([0, 0, Array(4).fill('Chart (kept, not drawn: more chart text than one view holds, xlsx.charts.overBudget): Sales by region')]);
    });

    it('holds the picture of the chart once for each pane: a view that holds three pictures shows four placeholders, four shows four pictures', async () => {
      const four = await frozen({ chartBoxLimit: 4 });
      expect(imgs(four)).toBe(4);
      const three = await frozen({ chartBoxLimit: 3 });
      expect([imgs(three), objects(three).map((el) => textOf(el))]).toEqual([0, Array(4).fill('Chart (kept, not drawn: more chart pictures than one view holds, xlsx.charts.overBudget): Sales by region')]);
    });
  });
});
