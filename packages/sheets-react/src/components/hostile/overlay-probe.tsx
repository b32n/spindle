import { renderToStaticMarkup } from 'react-dom/server';
import type { ResolvedObject, SheetImpl, SheetObject, WorkbookImpl } from '@b32nio/spindle-sheets-core';
import { ObjectOverlay } from '../ObjectOverlay';
import { SvgRasters } from '../svgRaster';
import { clearChartReads } from '../objectImages';

// Run by `chartsHostile.test.ts` in a child process: the overlay of a sheet that holds up to 200 hostile charts (many categories with no values, many series, very long names), rendered to markup once its bitmaps are made,
// and the nodes counted in the markup. Prints what each shape gave as one JSON line.
const NS = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const pts = (vals: Array<string | number>): string => vals.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('');
const chartPart = (plot: string, title = ''): Uint8Array =>
  new TextEncoder().encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><c:chartSpace ${NS}><c:chart>${title === '' ? '' : `<c:title><c:tx><c:rich><a:p><a:r><a:t>${title}</a:t></a:r></a:p></c:rich></c:tx></c:title>`}<c:plotArea>${plot}</c:plotArea><c:legend/></c:chart></c:chartSpace>`);
const cats = (n: number, name = (i: number): string => `Category ${i}`): string => `<c:cat><c:strLit><c:ptCount val="${n}"/>${pts(Array.from({ length: n }, (_, i) => name(i)))}</c:strLit></c:cat>`;
const kind = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml';

const SHAPES: Record<string, () => Uint8Array> = {
  // 2,000 categories and an empty value cache: the shape whose paint weight is a few units
  categoriesNoValues: () => chartPart(`<c:barChart><c:barDir val="col"/><c:ser><c:tx><c:v>S</c:v></c:tx>${cats(2000)}<c:val><c:numLit><c:ptCount val="2000"/></c:numLit></c:val></c:ser></c:barChart>`),
  // 2,000 categories whose values are all not numbers
  categoriesNullValues: () => chartPart(`<c:barChart><c:barDir val="col"/><c:ser><c:tx><c:v>S</c:v></c:tx>${cats(2000)}<c:val><c:numLit><c:ptCount val="2000"/>${pts(Array.from({ length: 2000 }, () => 'NaN'))}</c:numLit></c:val></c:ser></c:barChart>`),
  // 64 series of one value
  manySeries: () => chartPart(`<c:barChart><c:barDir val="col"/>${Array.from({ length: 64 }, (_, k) => `<c:ser><c:tx><c:v>Series ${k}</c:v></c:tx>${cats(1)}<c:val><c:numLit><c:ptCount val="1"/>${pts([k])}</c:numLit></c:val></c:ser>`).join('')}</c:barChart>`),
  // a pie of 2,000 slices with no values
  pieNoValues: () => chartPart(`<c:pieChart><c:ser><c:tx><c:v>S</c:v></c:tx>${cats(2000)}<c:val><c:numLit><c:ptCount val="2000"/></c:numLit></c:val></c:ser></c:pieChart>`),
  // names of 50,000 characters: the title, the series and the categories
  // three series of 40 categories with values: about 70 pieces of text and 4 panes to be drawn in (run with frozen rows and columns, below)
  frozenPanes: () => chartPart(`<c:barChart><c:barDir val="col"/>${Array.from({ length: 3 }, (_, k) => `<c:ser><c:tx><c:v>Series ${k}</c:v></c:tx>${cats(40)}<c:val><c:numLit><c:ptCount val="40"/>${pts(Array.from({ length: 40 }, (_, i) => (i * 3 + k) % 11))}</c:numLit></c:val></c:ser>`).join('')}</c:barChart>`, 'Frozen'),
  longNames: () => chartPart(`<c:lineChart><c:ser><c:tx><c:v>${'s'.repeat(50_000)}</c:v></c:tx>${cats(30, () => 'k'.repeat(50_000))}<c:val><c:numLit><c:ptCount val="30"/>${pts(Array.from({ length: 30 }, (_, i) => i))}</c:numLit></c:val></c:ser></c:lineChart>`, 't'.repeat(50_000)),
};

function fakeWorkbook(part: Uint8Array, hash: string): WorkbookImpl {
  const parts = new Map([[hash, { name: 'xl/charts/chart1.xml', hash, bytes: part, contentType: kind }]]);
  return { opaqueParts: parts, date1904: false, getFormatPool: () => new Map(), on: () => () => undefined } as unknown as WorkbookImpl;
}

async function run(shape: string, objects: number, frozen = false): Promise<Record<string, number>> {
  clearChartReads();
  // (the page caches drawings by content hash: each shape is a part of its own)
  const hash = String(Object.keys(SHAPES).indexOf(shape)).repeat(64);
  const workbook = fakeWorkbook(SHAPES[shape](), hash);
  const resolved: ResolvedObject[] = Array.from({ length: objects }, (_, i) => ({
    object: { id: `o${i}`, kind: 'chart', anchor: { type: 'twoCell' }, partRefs: [{ name: 'xl/charts/chart1.xml', hash }], drawing: 'd', spans: {} } as SheetObject,
    // (a frozen view: every chart straddles both freeze lines, so it is drawn in all four panes)
    from: frozen ? { row: 0, col: 0, rowOff: 0, colOff: 0 } : { row: i % 20, col: i % 5, rowOff: 0, colOff: 0 },
    to: frozen ? { row: 10, col: 6, rowOff: 0, colOff: 0 } : { row: (i % 20) + 4 + (i % 7), col: (i % 5) + 2 + (i % 3), rowOff: 0, colOff: 0 },
  }));
  const sheet = { getResolvedObjects: () => resolved, getFrozenRows: () => (frozen ? 3 : 0), getFrozenCols: () => (frozen ? 2 : 0), getRowHeight: () => 20, getColWidth: () => 100, isRowHidden: () => false, isColHidden: () => false, getFilters: () => new Map() } as unknown as SheetImpl;
  const rasters = new SvgRasters(() => Promise.resolve('data:image/png;base64,AA=='));
  const props = { sheet, workbook, rasters, scrollTop: 0, scrollLeft: 0, headerWidth: 50, headerHeight: 24, width: 850, height: 424 };
  let html = '';
  // (bitmaps are made a few at a time: render until none is being made)
  for (let round = 0; round < 400; round++) {
    html = renderToStaticMarkup(<ObjectOverlay {...props} />);
    if (!html.includes('being drawn')) break;
    await new Promise((r) => setTimeout(r, 0));
  }
  const count = (re: RegExp): number => (html.match(re) ?? []).length;
  const objectsDrawn = count(/data-testid="grid-object"/g);
  const images = count(/<img /g);
  // (every object that is not an image holds one span of its placeholder text; every other span is a piece of chart text)
  return { objects: objectsDrawn, images, labelBoxes: count(/data-testid="grid-chart-labels"/g), labels: count(/<span[ >]/g) - (objectsDrawn - images), nodes: count(/<[a-z]/g), notDrawn: count(/Chart \(kept, not drawn/g), bytes: html.length };
}

(async () => {
  const out: Record<string, Record<string, number>> = {};
  for (const shape of Object.keys(SHAPES)) out[shape] = await run(shape, shape === 'frozenPanes' ? 60 : 200, shape === 'frozenPanes');
  console.log(JSON.stringify(out));
})();
