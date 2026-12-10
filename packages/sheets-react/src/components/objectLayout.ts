import type { ResolvedObject, SheetObject } from '@b32nio/spindle-sheets-core';
import type { ChartLabel } from '@b32nio/spindle-sheets-core';
import { MAX_PIE_SLICES, chartPaintOver } from '@b32nio/spindle-sheets-core';
import { MAX_SVG_PAINT_COST, svgPaintCost } from '@b32nio/spindle-shared';
import type { DrawBudget, ImageCache } from './objectImages';
import { chartOverBudget, chartSourceOf, notChartPart, drawBudget } from './objectImages';
import { rasterSize, type RasterSize, type SvgRasters } from './svgRaster';
import { rowHiddenInGrid } from './sheetView';

// Where the objects of a sheet's drawing are on the screen (S16), as plain data so it is tested without a DOM. An object is where its cells are now (`Sheet.getResolvedObjects`: read from the
// converged order maps, so every peer puts it in the same place; moved by inserts and deletes, sized by the heights and widths of the rows and columns it covers, hidden rows and columns,
// and the rows an autofilter hides, count for nothing: the rule the canvas draws by, `rowHiddenInGrid`). An object is a box on the sheet; the screen shows the sheet in up to four panes, as the
// canvas does (the frozen corner, the frozen rows, the frozen columns, and the cells that scroll), each with its own scroll offsets and its own clip, so an object that spans panes is drawn in each
// of them, the part of it that is there, and a picture that has scrolled never paints over the frozen cells. Only the objects in view are placed, and no more than `MAX_PLACED` of them, so a
// sheet with thousands of objects costs what it shows.

export const EMU_PER_PX = 9525;
/** The most objects drawn at once; the others in view are counted. */
export const MAX_PLACED = 200;
/** The largest box an element is given (px): the layout of a browser stops at about 33 million, and a box taller than this is drawn at this size, clipped to the view as every box is. */
export const MAX_BOX_PX = 30_000_000;
/** What a one-cell or absolute object with no extent is drawn at (px). */
const DEFAULT_PX = { w: 96, h: 32 };
const MAX_LINES = 1_048_576;
const MAX_COLS = 16_384;

/** What the layout needs of a sheet. */
export interface GeometrySheet {
  getRowHeight(row: number): number;
  getColWidth(col: number): number;
  isRowHidden(row: number): boolean;
  isColHidden(col: number): boolean;
}

export interface ObjectView {
  scrollTop: number;
  scrollLeft: number;
  /** The size of the area the cells are drawn in (without the headers). */
  width: number;
  height: number;
  frozenRows: number;
  frozenCols: number;
}

/** The panes the cells are drawn in: the frozen corner, the frozen rows (they scroll across), the frozen columns (they scroll down), and the cells that scroll both ways. */
export type PaneName = 'corner' | 'rows' | 'cols' | 'body';

/** One pane: where it is in the area the cells are drawn in, and where in the sheet that is (`sheetX` and `sheetY`, the sheet's distance of its top left corner). */
export interface Pane {
  name: PaneName;
  x: number;
  y: number;
  w: number;
  h: number;
  sheetX: number;
  sheetY: number;
}

export interface Placed {
  object: SheetObject;
  pane: PaneName;
  /** The part of the object that is in the pane, from the top left of the pane (a box clipped by the pane or the view is the part that shows). */
  x: number;
  y: number;
  w: number;
  h: number;
  /** The whole box of the object (px, at most `MAX_BOX_PX`), and how much of its left and top is outside this pane (so the picture is scaled to the whole and shows its part). */
  boxW: number;
  boxH: number;
  clipLeft: number;
  clipTop: number;
}

/** Where the objects are: the panes that hold any, and what each pane holds. */
export interface ObjectLayout {
  panes: Pane[];
  placed: Placed[];
  /** How many objects in view were left out past the maximum. */
  omitted: number;
}

/**
 * Where each row begins (px from the start of the sheet), worked out only as far as something asks and the lines already end short of what it asks for: an object anchored at the last of a
 * million rows costs nothing while the view is at the top (reading the million rows took 30 to 50 ms at every change of the structure), and what is in view costs what is in view.
 */
class Lines {
  private starts = new Float64Array(1024);
  private known = 0;
  constructor(
    private readonly count: number,
    private readonly size: (i: number) => number,
    private readonly hidden: (i: number) => boolean
  ) {}

  /** The start of row `i` (the end of the last row, from `count`), or, when it is not below `cap`, some place at or past `cap` (the rows before it already end there). */
  at(i: number, cap: number): number {
    const row = Math.min(i, this.count);
    while (this.known < row && this.starts[this.known] < cap) {
      if (this.known + 1 >= this.starts.length) {
        const grown = new Float64Array(this.starts.length * 2);
        grown.set(this.starts);
        this.starts = grown;
      }
      this.starts[this.known + 1] = this.starts[this.known] + (this.hidden(this.known) ? 0 : this.size(this.known));
      this.known++;
    }
    return this.known >= row ? this.starts[row] : this.starts[this.known];
  }
}

interface Starts {
  rows: Lines;
  cols: Float64Array;
}
const cache = new WeakMap<readonly ResolvedObject[], { sheet: GeometrySheet; filtered: ReadonlySet<number>; frozenRows: number; frozenCols: number; starts: Starts }>();
const NO_ROWS: ReadonlySet<number> = new Set();

function prefix(count: number, size: (i: number) => number, hidden: (i: number) => boolean): Float64Array {
  const out = new Float64Array(count + 1);
  for (let i = 0; i < count; i++) out[i + 1] = out[i] + (hidden(i) ? 0 : size(i));
  return out;
}

function startsOf(sheet: GeometrySheet, resolved: readonly ResolvedObject[], filtered: ReadonlySet<number>, frozenRows: number, frozenCols: number): Starts {
  const known = cache.get(resolved);
  // (the rows a filter hides change with the cells, not with the structure the list of objects is kept for: the set is the same object until they do; the columns it reads reach the frozen ones)
  if (known !== undefined && known.sheet === sheet && known.filtered === filtered && known.frozenRows === frozenRows && known.frozenCols === frozenCols) return known.starts;
  let rows = 0;
  let cols = Math.min(frozenCols, MAX_COLS);
  for (const r of resolved) {
    for (const c of [r.from, r.to]) {
      if (c === undefined) continue;
      rows = Math.max(rows, Math.min(c.row + 1, MAX_LINES));
      cols = Math.max(cols, Math.min(c.col + 1, MAX_COLS));
    }
  }
  const starts = { rows: new Lines(Math.max(rows, frozenRows), (i) => sheet.getRowHeight(i), (i) => rowHiddenInGrid(sheet, filtered, i)), cols: prefix(cols, (i) => sheet.getColWidth(i), (i) => sheet.isColHidden(i)) };
  cache.set(resolved, { sheet, filtered, frozenRows, frozenCols, starts });
  return starts;
}

/** The panes of a view (the ones that have an area): the frozen rows and columns are cut to the area, and the cells that scroll begin where they end. */
export function panesOf(view: ObjectView, frozenWidth: number, frozenHeight: number): Pane[] {
  const fw = Math.max(0, Math.min(frozenWidth, view.width));
  const fh = Math.max(0, Math.min(frozenHeight, view.height));
  const all: Pane[] = [
    { name: 'corner', x: 0, y: 0, w: fw, h: fh, sheetX: 0, sheetY: 0 },
    { name: 'rows', x: fw, y: 0, w: view.width - fw, h: fh, sheetX: fw + view.scrollLeft, sheetY: 0 },
    { name: 'cols', x: 0, y: fh, w: fw, h: view.height - fh, sheetX: 0, sheetY: fh + view.scrollTop },
    { name: 'body', x: fw, y: fh, w: view.width - fw, h: view.height - fh, sheetX: fw + view.scrollLeft, sheetY: fh + view.scrollTop },
  ];
  return all.filter((p) => p.w > 0 && p.h > 0);
}

/** The objects that are in view, each with its box in each pane it shows in, in the order they are drawn (the order of the drawing: later ones on top), and how many in view were left out past `max`. */
export function placeObjects(sheet: GeometrySheet, resolved: readonly ResolvedObject[], view: ObjectView, max: number = MAX_PLACED, filtered: ReadonlySet<number> = NO_ROWS): ObjectLayout {
  const starts = startsOf(sheet, resolved, filtered.size === 0 ? NO_ROWS : filtered, view.frozenRows, view.frozenCols);
  const colStart = (col: number): number => starts.cols[Math.min(col, starts.cols.length - 1)];
  const panes = panesOf(view, colStart(view.frozenCols), starts.rows.at(view.frozenRows, Infinity));
  // (the rows are read as far as the view reaches, and past it only as far as an object in view needs)
  const cap = Math.max(...panes.map((p) => p.sheetY + p.h), 0);
  const placed: Placed[] = [];
  let omitted = 0;
  let drawn = 0;
  for (const entry of resolved) {
    // (an object the file hides is kept and saved back, and not drawn)
    if (entry.object.hidden === true) continue;
    const approx = boxOf(entry, starts, cap);
    if (approx === undefined) continue;
    const hits = panes.filter((p) => approx.x < p.sheetX + p.w && approx.x + approx.w > p.sheetX && approx.y < p.sheetY + p.h && approx.y + approx.h > p.sheetY);
    if (hits.length === 0) continue;
    if (drawn >= max) {
      omitted++;
      continue;
    }
    drawn++;
    // (the whole box, now that it is in view: its rows are read to its bottom, so a picture over a thousand rows is scaled to all of them and clipped to the view)
    const box = boxOf(entry, starts, Infinity) as Box;
    const boxW = Math.min(box.w, MAX_BOX_PX);
    const boxH = Math.min(box.h, MAX_BOX_PX);
    for (const p of hits) {
      const left = Math.max(box.x, p.sheetX);
      const top = Math.max(box.y, p.sheetY);
      const right = Math.min(box.x + box.w, p.sheetX + p.w);
      const bottom = Math.min(box.y + box.h, p.sheetY + p.h);
      placed.push({ object: entry.object, pane: p.name, x: left - p.sheetX, y: top - p.sheetY, w: right - left, h: bottom - top, boxW, boxH, clipLeft: Math.min(left - box.x, MAX_BOX_PX), clipTop: Math.min(top - box.y, MAX_BOX_PX) });
    }
  }
  return { panes: panes.filter((p) => placed.some((q) => q.pane === p.name)), placed, omitted };
}

interface Box {
  x: number;
  y: number;
  w: number;
  h: number;
}

/**
 * The box of an object on the sheet (px from its top left), with the rows read as far as `cap` (past it the bottom of a box is only known to be at or past `cap`); `undefined` for a box that is not a
 * number (a line that no prefix holds: a column past the last one), or with no area (every row or column it covers hidden).
 */
function boxOf({ object, from, to }: ResolvedObject, starts: Starts, cap: number): Box | undefined {
  const size = object.size === undefined ? DEFAULT_PX : { w: object.size.cx / EMU_PER_PX, h: object.size.cy / EMU_PER_PX };
  const colX = (col: number, off: number): number => (col < starts.cols.length ? starts.cols[col] + off / EMU_PER_PX : Number.NaN);
  const rowY = (row: number, off: number): number => starts.rows.at(row, cap) + off / EMU_PER_PX;
  let box: Box;
  if (from === undefined) {
    const pos = object.anchor.pos;
    box = pos === undefined ? { x: 0, y: 0, ...size } : { x: pos.x / EMU_PER_PX, y: pos.y / EMU_PER_PX, ...size };
  } else {
    const x = colX(from.col, from.colOff);
    const y = rowY(from.row, from.rowOff);
    const fixed = to === undefined ? undefined : object.anchor.box;
    if (fixed !== undefined && object.anchor.editAs === 'oneCell') {
      // (`oneCell`: moves with its cell, keeps its size, whatever the rows and columns it covers are made)
      box = { x, y, w: fixed.cx / EMU_PER_PX, h: fixed.cy / EMU_PER_PX };
    } else if (fixed !== undefined && object.anchor.editAs === 'absolute') {
      // (`absolute`: a distance from the top left of the sheet)
      box = { x: fixed.x / EMU_PER_PX, y: fixed.y / EMU_PER_PX, w: fixed.cx / EMU_PER_PX, h: fixed.cy / EMU_PER_PX };
    } else {
      box = to === undefined ? { x, y, ...size } : { x, y, w: colX(to.col, to.colOff) - x, h: rowY(to.row, to.rowOff) - y };
    }
  }
  // (a box with no area, because every row or column it covers is hidden, is nowhere, and so is one that is not a number)
  return Number.isFinite(box.x) && Number.isFinite(box.y) && Number.isFinite(box.w) && Number.isFinite(box.h) && box.w > 0 && box.h > 0 ? box : undefined;
}

const KIND_LABEL: Readonly<Record<SheetObject['kind'], string>> = { image: 'Picture', chart: 'Chart', shape: 'Shape', textbox: 'Text box', control: 'Control', other: 'Object' };

/** The longest alternative text a placeholder shows as its text (the file's can be 2,000 characters). */
const MAX_ALT_TEXT = 120;

/**
 * How an object is drawn: a picture as an image (`src` is a data URL) with the alternative text the file gave (`alt` is empty when the file gave none: the picture is then decorative, as a name
 * like "Picture 12" says nothing), anything else, or a picture that is not drawn, as a labelled placeholder whose text is the label and the alternative text of the file.
 */
export type Drawn =
  | { type: 'image'; src: string; alt: string; crop?: SheetObject['crop']; chart?: ChartText }
  // (an SVG is not shown as it is: `src` is its safe data URL, painted once into a bitmap of `size` by `svgRaster.ts`, and the bitmap is shown; `chart` is the text a chart's drawing has laid over it, X11c)
  | { type: 'svg'; hash: string; src: string; size: RasterSize; alt: string; crop?: SheetObject['crop']; chart?: ChartText }
  | { type: 'box'; label: string; alt: string };

/** The text of a chart drawn read only (X11c): its pieces, each placed on the `width` x `height` px the geometry was drawn for, laid over the picture as text nodes of the page (the picture holds no glyph). */
export interface ChartText {
  labels: readonly ChartLabel[];
  width: number;
  height: number;
}

/** The style of one piece of chart text in a box that shows the chart whole: where the drawing put it (a fraction of the drawing, so it follows the picture however it is scaled), by its start, middle or end, on its baseline. */
export function chartLabelStyle(label: ChartLabel, width: number, height: number): Record<string, string | number> {
  const across = label.anchor === 'middle' ? '-50%' : label.anchor === 'end' ? '-100%' : '0';
  return {
    position: 'absolute',
    left: `${(label.x / width) * 100}%`,
    top: `${(label.y / height) * 100}%`,
    transform: `translate(${across}, -80%)`,
    font: `${label.bold ? 'bold ' : ''}${label.size}px sans-serif`,
    lineHeight: 1,
    color: '#404040',
    whiteSpace: 'nowrap',
  };
}

/** The text of a placeholder: its label, and the alternative text of the file after it (cut when long). */
export const boxText = (drawn: { label: string; alt: string }): string => (drawn.alt === '' ? drawn.label : `${drawn.label}: ${drawn.alt.length > MAX_ALT_TEXT ? `${drawn.alt.slice(0, MAX_ALT_TEXT - 1)}…` : drawn.alt}`);

/** The size of the bitmap an SVG object is painted into: its box before the crop (a cropped picture is scaled up so that what stays fills the box), in a view of `viewW` x `viewH`. */
export function rasterSizeOf(placed: Pick<Placed, 'boxW' | 'boxH'>, crop: SheetObject['crop'] | undefined, viewW: number, viewH: number): RasterSize {
  const keepW = crop === undefined ? 1 : 1 - crop.l - crop.r;
  const keepH = crop === undefined ? 1 : 1 - crop.t - crop.b;
  return rasterSize(placed.boxW / keepW, placed.boxH / keepH, viewW, viewH);
}

/** What an SVG is shown as now: its bitmap when it is painted (or one of another size until it is), else a placeholder that says it is being painted, or that it could not be. Any other `Drawn` is as it is. */
export function shownAs(drawn: Drawn, rasters: SvgRasters): Exclude<Drawn, { type: 'svg' }> {
  if (drawn.type !== 'svg') return drawn;
  const found = rasters.lookup(drawn.hash, drawn.src, drawn.size);
  if (found.state === 'ready') return { type: 'image', src: found.url, alt: drawn.alt, ...(drawn.crop === undefined ? {} : { crop: drawn.crop }), ...(drawn.chart === undefined ? {} : { chart: drawn.chart }) };
  if (drawn.chart !== undefined) return { type: 'box', label: found.state === 'pending' ? 'Chart (being drawn)' : 'Chart (kept, not drawn: the chart could not be painted)', alt: drawn.alt };
  if (found.state === 'pending') return { type: 'box', label: 'Picture (SVG, being drawn)', alt: drawn.alt };
  return { type: 'box', label: 'Picture (kept, not drawn: the SVG could not be painted)', alt: drawn.alt };
}

/** The size of an SVG bitmap when none is given: the default box of an object that has no extent. */
const DEFAULT_RASTER: RasterSize = { w: DEFAULT_PX.w, h: DEFAULT_PX.h, step: 0 };

/**
 * What a placed object is drawn as. `budget` is what one render may still spend on data URLs, on pixels to decode (a picture over either is a placeholder; each picture drawn pays once however many
 * objects show it) and on SVG paint (each object that draws an SVG pays its paint weight times the megapixels of its bitmap `size`, so a part that many objects name is paid for by each; an SVG over the cost of one
 * picture, `MAX_SVG_PAINT_COST`, or over what the render has left, is a placeholder; a chart also pays its pieces of text and its pictures once for each of the `panes` it is drawn in). `bytes` gives the bytes of a kept part by hash (`undefined` when this peer does not hold it).
 */
export function drawnAs(
  object: SheetObject,
  bytes: (hash: string) => Uint8Array | undefined,
  images: ImageCache,
  budget: DrawBudget = drawBudget(Infinity, Infinity, Infinity),
  size: RasterSize = DEFAULT_RASTER,
  box: { w: number; h: number } = DEFAULT_PX,
  panes = 1
): Drawn {
  const alt = object.alt ?? '';
  if (object.kind === 'chart') return drawnChart(object, bytes, images, budget, size, box, alt, panes);
  if (object.kind === 'image') {
    const ref = object.partRefs[0];
    const source = ref === undefined || object.image?.shown === false ? undefined : images.get(ref.hash, () => bytes(ref.hash));
    if (source !== undefined && 'src' in source && ref !== undefined) {
      const cost = source.weight === undefined ? 0 : svgPaintCost(source.weight, size.w * size.h);
      if (cost > MAX_SVG_PAINT_COST) return { type: 'box', label: 'Picture (kept, not drawn: too costly to draw, an SVG over the paint budget of one picture, xlsx.images.svgOverBudget)', alt };
      if (cost > budget.svg) return { type: 'box', label: 'Picture (kept, not drawn: more SVG than one view paints)', alt };
      if (!budget.charged.has(ref.hash)) {
        if (source.src.length > budget.left) return { type: 'box', label: 'Picture (kept, not drawn: more pictures than one view holds)', alt };
        if (source.pixels > budget.pixels) return { type: 'box', label: 'Picture (kept, not drawn: more pixels than one view decodes)', alt };
        budget.left -= source.src.length;
        budget.pixels -= source.pixels;
        budget.charged.add(ref.hash);
      }
      const crop = object.crop === undefined ? {} : { crop: object.crop };
      if (source.weight === undefined) return { type: 'image', src: source.src, alt, ...crop };
      budget.svg -= cost;
      return { type: 'svg', hash: ref.hash, src: source.src, size, alt, ...crop };
    }
    if (source !== undefined && 'why' in source && source.why === 'unsafe') return { type: 'box', label: 'Picture (kept, not drawn: an SVG that loads other content or is too large)', alt };
    return { type: 'box', label: 'Picture (kept, not drawn)', alt };
  }
  return { type: 'box', label: `${KIND_LABEL[object.kind]} (kept, not editable)`, alt };
}

/** What the placeholder of a chart says when the editor does not draw it (a type, a cache or a part it does not read, or a part that is not here yet). */
const CHART_PLACEHOLDER = 'Chart (kept, not editable)';

/**
 * A chart drawn read only from the cached values of its kept part (X11c), or its placeholder. The geometry is an SVG (no text) at the box of the object taken to its bucket, held as a picture's SVG is: the same allow-list, byte and pixel bounds, the same paint
 * cost (its weight times the megapixels of the bitmap `size`) against the chart paint budget (`chartPaintOver`, the one predicate import and export use) and what the view has left, and the same bitmap cache; the text is `chart`, laid over the bitmap by the overlay. Never recomputed from the cells: the chart is as it was saved.
 */
function drawnChart(object: SheetObject, bytes: (hash: string) => Uint8Array | undefined, images: ImageCache, budget: DrawBudget, size: RasterSize, box: { w: number; h: number }, alt: string, panes: number): Drawn {
  const ref = object.partRefs[0];
  const placeholder: Drawn = { type: 'box', label: CHART_PLACEHOLDER, alt };
  if (ref === undefined) return placeholder;
  const key = `${ref.hash}:chart:${box.w}x${box.h}`;
  // (whether the workbook is read for the part is decided here, before the cache: the cache only remembers the drawing of an admitted part, so what is drawn is a function of the model and the admitted set, the same on every peer whatever each has drawn before)
  const held = budget.readable === undefined ? undefined : bytes(ref.hash);
  // (a part that is not typed as a chart is none of the budget's: the reader keeps it as a chart object, the editor does not draw it, and import and export tell it under `xlsx.charts` as before)
  if (held !== undefined && notChartPart(ref.hash, budget.readable)) return placeholder;
  if (held !== undefined && chartOverBudget(ref.hash, held, budget.readable)) return { type: 'box', label: 'Chart (kept, not drawn: more chart parts than one workbook reads, xlsx.charts.overBudget)', alt };
  const source = images.get(key, () => bytes(ref.hash), (b) => chartSourceOf(ref.hash, b, box.w, box.h));
  if ('why' in source && source.why === 'pie') return { type: 'box', label: `Chart (kept, not drawn: a pie of more than ${MAX_PIE_SLICES} slices is not drawn, xlsx.charts.overBudget)`, alt };
  if ('why' in source && source.why === 'cap') return { type: 'box', label: 'Chart (kept, not drawn: more series or points than the editor draws, xlsx.charts.overBudget)', alt };
  if (!('src' in source) || source.chart === undefined || source.weight === undefined) {
    return 'why' in source && source.why === 'unsafe' ? { type: 'box', label: 'Chart (kept, not drawn: its drawing is more than the editor paints)', alt } : placeholder;
  }
  const cost = svgPaintCost(source.weight, size.w * size.h);
  if (chartPaintOver(source.weight, size.w * size.h)) return { type: 'box', label: 'Chart (kept, not drawn: too costly to draw, over the chart paint budget, xlsx.charts.overBudget)', alt };
  if (cost > budget.svg) return { type: 'box', label: 'Chart (kept, not drawn: more SVG than one view paints)', alt };
  // (an object that spans panes is drawn in each, its picture and its text again: the view is charged for every pane)
  if (source.chart.labels.length * panes > budget.labels) return { type: 'box', label: 'Chart (kept, not drawn: more chart text than one view holds, xlsx.charts.overBudget)', alt };
  if (panes > budget.boxes) return { type: 'box', label: 'Chart (kept, not drawn: more chart pictures than one view holds, xlsx.charts.overBudget)', alt };
  if (!budget.charged.has(key)) {
    if (source.src.length > budget.left) return { type: 'box', label: 'Chart (kept, not drawn: more pictures than one view holds)', alt };
    if (source.pixels > budget.pixels) return { type: 'box', label: 'Chart (kept, not drawn: more pixels than one view decodes)', alt };
    budget.left -= source.src.length;
    budget.pixels -= source.pixels;
    budget.charged.add(key);
  }
  budget.svg -= cost;
  budget.labels -= source.chart.labels.length * panes;
  budget.boxes -= panes;
  // (the name of the chart: its title, kind and series; "as saved" says that the values are the file's, not the cells'; then the file's own alternative text)
  const name = `${source.chart.label}, as saved in the file`;
  return { type: 'svg', hash: key, src: source.src, size, alt: alt === '' ? name : `${name}. ${alt}`, chart: { labels: source.chart.labels, width: source.chart.width, height: source.chart.height } };
}

/** The style of a picture inside its box that shows only what is left after a crop (each edge a fraction of the image): the image is scaled up so the part that stays fills the box. */
export function cropStyle(crop: NonNullable<SheetObject['crop']> | undefined): Record<string, string> {
  if (crop === undefined) return { width: '100%', height: '100%' };
  const keepW = 1 - crop.l - crop.r;
  const keepH = 1 - crop.t - crop.b;
  return { position: 'absolute', width: `${100 / keepW}%`, height: `${100 / keepH}%`, left: `${(-crop.l / keepW) * 100}%`, top: `${(-crop.t / keepH) * 100}%` };
}
