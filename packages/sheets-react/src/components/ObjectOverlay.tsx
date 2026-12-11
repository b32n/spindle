import React from 'react';
import type { SheetImpl, WorkbookImpl } from '@b32nio/spindle-sheets-core';
import { ImageCache, MAX_DRAW_CHART_BOXES, MAX_DRAW_LABELS, MAX_DRAW_SVG_COST, MAX_DRAW_TOTAL, MAX_DRAW_TOTAL_PIXELS, drawBudget, readableCharts } from './objectImages';
import { boxText, chartLabelStyle, cropStyle, drawnAs, MAX_PLACED, placeObjects, rasterSizeOf, shownAs, type ChartText, type Drawn, type Pane, type Placed } from './objectLayout';
import { boxBucket, scaledSize, SvgRasters } from './svgRaster';
import { filterHiddenRows } from './sheetView';

// The objects of a sheet's drawing over the canvas (S16): pictures drawn read only, everything else a labelled placeholder with the same box. A DOM overlay like the remote selections:
// it takes no pointer events and no focus, so selecting cells and moving with the keyboard are what they were; the labels are text and the alternative text is the file's. The layout is
// `objectLayout.ts` (tested as data); this only turns it into elements. A picture is an `<img>` with a data URL, never markup.
//
// The canvas draws the cells in up to four panes (the frozen corner, rows and columns, and the cells that scroll); so does this, each pane its own box that clips what is in it, so a picture
// that has scrolled never paints over the frozen cells and an object that spans panes is drawn in each. The overlay is above the canvas, so an object drawn over the active cell covers
// its ring (the cell is still selected: the formula bar and the editing are the cell's); that is not changed here (TODO.md).

export interface ObjectOverlayProps {
  sheet: SheetImpl;
  /** Holds the kept parts the pictures are drawn from (a part a peer sent after its objects repaints the overlay). */
  workbook: WorkbookImpl;
  /** The most characters of data URLs this render holds in all its pictures (default `MAX_DRAW_TOTAL`). */
  drawLimit?: number;
  /** The most pixels this render has the browser decode in all its pictures (default `MAX_DRAW_TOTAL_PIXELS`). */
  pixelLimit?: number;
  /** The most pieces of chart text (DOM nodes) this render holds in all its charts (default `MAX_DRAW_LABELS`). */
  labelLimit?: number;
  /** The most `<img>` elements this render holds for charts, one for each pane a chart is drawn in (default `MAX_DRAW_CHART_BOXES`). */
  chartBoxLimit?: number;
  /** Paints the SVGs into bitmaps (default one for the page: a bitmap is made once for each picture and size, so a scroll paints no SVG). */
  rasters?: SvgRasters;
  scrollTop: number;
  scrollLeft: number;
  headerWidth: number;
  headerHeight: number;
  width: number;
  height: number;
}

const images = new ImageCache();
const pageRasters = new SvgRasters();
// (the first paint of an arc and of a clip is made here, once, while the page is idle, through the queue of this rasteriser, so the first chart pays less of it)
void pageRasters.warmUp();

/** The text of a chart over its picture: text nodes of the page (the picture holds no glyph), hidden from a reader, which has the name of the chart on the image. */
function chartText(chart: ChartText): React.ReactElement {
  return (
    <div aria-hidden="true" data-testid="grid-chart-labels" style={{ position: 'absolute', left: 0, top: 0, width: '100%', height: '100%', overflow: 'hidden' }}>
      {chart.labels.map((l, i) => (
        <span key={i} style={chartLabelStyle(l, chart.width, chart.height)}>
          {l.text}
        </span>
      ))}
    </div>
  );
}

function element(p: Placed, drawn: Exclude<Drawn, { type: 'svg' }>): React.ReactElement {
  const outer: React.CSSProperties = { position: 'absolute', left: p.x, top: p.y, width: p.w, height: p.h, boxSizing: 'border-box', overflow: 'hidden' };
  // (the whole box, shifted by what the pane cuts off, so the picture is scaled to all of the object and shows its part)
  const whole: React.CSSProperties = { position: 'absolute', left: -p.clipLeft, top: -p.clipTop, width: p.boxW, height: p.boxH, boxSizing: 'border-box', overflow: 'hidden' };
  if (drawn.type === 'image') {
    return (
      <div key={`${p.object.id}:${p.pane}`} data-testid="grid-object" data-kind={drawn.chart === undefined ? 'image' : 'chart'} data-pane={p.pane} style={outer}>
        <div style={whole}>
          <img alt={drawn.alt} src={drawn.src} draggable={false} style={cropStyle(drawn.crop)} />
          {drawn.chart !== undefined && chartText(drawn.chart)}
        </div>
      </div>
    );
  }
  return (
    <div
      key={`${p.object.id}:${p.pane}`}
      data-testid="grid-object"
      data-kind={p.object.kind}
      data-pane={p.pane}
      style={{ ...outer, color: '#4b5059', font: '12px sans-serif', padding: 4 }}
    >
      <div aria-hidden="true" style={{ ...whole, border: '1px dashed #8a8f98', background: 'rgba(240, 242, 245, 0.85)' }} />
      <span style={{ position: 'relative' }}>{boxText(drawn)}</span>
    </div>
  );
}

/** The bytes of a kept part by hash (`undefined` when this peer does not hold it yet). */
const partOf = (workbook: WorkbookImpl, hash: string): Uint8Array | undefined => workbook.opaqueParts.get(hash)?.bytes;

function paneBox(pane: Pane, children: React.ReactNode): React.ReactElement {
  return (
    <div key={pane.name} data-testid="grid-objects-pane" data-pane={pane.name} style={{ position: 'absolute', left: pane.x, top: pane.y, width: pane.w, height: pane.h, overflow: 'hidden' }}>
      {children}
    </div>
  );
}

export function ObjectOverlay({ sheet, workbook, drawLimit = MAX_DRAW_TOTAL, pixelLimit = MAX_DRAW_TOTAL_PIXELS, labelLimit = MAX_DRAW_LABELS, chartBoxLimit = MAX_DRAW_CHART_BOXES, rasters = pageRasters, scrollTop, scrollLeft, headerWidth, headerHeight, width, height }: ObjectOverlayProps): React.ReactElement | null {
  // (the kept parts of a peer arrive after its objects: the overlay is drawn again when the workbook says it holds more)
  const [, setChanges] = React.useState(0);
  React.useEffect(() => workbook.on('workbookChange', () => setChanges((n) => n + 1)), [workbook]);
  // (an SVG whose bitmap is made replaces its placeholder)
  React.useEffect(() => rasters.on(() => setChanges((n) => n + 1)), [rasters]);
  // (the rows the filters hide are hidden for the distances of the objects too: where the grid draws them, and where the file puts them)
  const filtered = filterHiddenRows(sheet, workbook);
  const resolved = sheet.getResolvedObjects(filtered);
  if (resolved.length === 0) return null;
  const view = { scrollTop, scrollLeft, width: Math.max(0, width - headerWidth), height: Math.max(0, height - headerHeight), frozenRows: sheet.getFrozenRows(), frozenCols: sheet.getFrozenCols() };
  const { panes, placed, omitted } = placeObjects(sheet, resolved, view, MAX_PLACED, filtered);
  const budget = drawBudget(drawLimit, pixelLimit, MAX_DRAW_SVG_COST, labelLimit, readableCharts(workbook.opaqueParts.values()), chartBoxLimit);
  // (each object is drawn as one thing in every pane it is in, and paid for once; an SVG as the bitmap it is painted into, at the size of its box in this view)
  const inPanes = new Map<string, number>();
  for (const p of placed) inPanes.set(p.object.id, (inPanes.get(p.object.id) ?? 0) + 1);
  const first = new Map<string, Drawn>();
  for (const p of placed) if (!first.has(p.object.id)) first.set(p.object.id, drawnAs(p.object, (hash) => partOf(workbook, hash), images, budget, rasterSizeOf(p, p.object.crop, view.width, view.height), boxBucket(p.boxW, p.boxH), inPanes.get(p.object.id)));
  // (the bitmaps the view needs are taken down together to what the cache holds, and kept while this render shows them: a view larger than the cache is painted once, at a smaller size)
  const extra = rasters.plan([...first.values()].flatMap((d) => (d.type === 'svg' ? [{ hash: d.hash, size: d.size }] : [])));
  const drawn = new Map<string, Exclude<Drawn, { type: 'svg' }>>();
  for (const [id, d] of first) drawn.set(id, shownAs(d.type === 'svg' ? { ...d, size: scaledSize(d.size, extra) } : d, rasters));
  return (
    <div
      data-testid="grid-objects"
      role="group"
      aria-label="Objects on the sheet"
      style={{ position: 'absolute', top: headerHeight, left: headerWidth, width: view.width, height: view.height, overflow: 'hidden', pointerEvents: 'none', zIndex: 4 }}
    >
      {panes.map((pane) =>
        paneBox(
          pane,
          placed.filter((p) => p.pane === pane.name).map((p) => element(p, drawn.get(p.object.id) as Exclude<Drawn, { type: 'svg' }>))
        )
      )}
      {omitted > 0 && (
        // (not a live region: the count changes as the view scrolls, and a screen reader is not told of each change)
        <div data-testid="grid-objects-omitted" style={{ position: 'absolute', right: 4, bottom: 4, font: '11px sans-serif', background: '#fff', padding: '1px 4px' }}>
          {omitted} more objects in view are not drawn
        </div>
      )}
    </div>
  );
}
