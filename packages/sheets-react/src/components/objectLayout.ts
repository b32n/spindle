import type { ResolvedObject, SheetObject } from '@b32nio/spindle-sheets-core';
import type { DrawBudget, ImageCache } from './objectImages';
import { rowHiddenInGrid } from './sheetView';

// Where the objects of a sheet's drawing are on the screen (S16), as plain data so it is tested without a DOM. An object is where its cells are now (`Sheet.getResolvedObjects`: read from the
// converged order maps, so every peer puts it in the same place; moved by inserts and deletes, sized by the heights and widths of the rows and columns it covers, hidden rows and columns,
// and the rows an autofilter hides, count for nothing: the rule the canvas draws by, `rowHiddenInGrid`). Only the objects in view are placed, and no more than `MAX_PLACED` of them, so a sheet with thousands of objects costs what it shows.

export const EMU_PER_PX = 9525;
/** The most objects drawn at once; the others in view are counted. */
export const MAX_PLACED = 200;
/** The largest an object is drawn (px): a hostile extent does not make a hostile element. */
const MAX_PX = 10_000;
/** What a one-cell or absolute object with no extent is drawn at (px). */
const DEFAULT_PX = { w: 96, h: 32 };
const MAX_LINES = 1_048_576;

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

export interface Placed {
  object: SheetObject;
  /** Pixels from the top left of the area the cells are drawn in. */
  x: number;
  y: number;
  w: number;
  h: number;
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
const cache = new WeakMap<readonly ResolvedObject[], { sheet: GeometrySheet; filtered: ReadonlySet<number>; starts: Starts }>();
const NO_ROWS: ReadonlySet<number> = new Set();

function prefix(count: number, size: (i: number) => number, hidden: (i: number) => boolean): Float64Array {
  const out = new Float64Array(count + 1);
  for (let i = 0; i < count; i++) out[i + 1] = out[i] + (hidden(i) ? 0 : size(i));
  return out;
}

function startsOf(sheet: GeometrySheet, resolved: readonly ResolvedObject[], filtered: ReadonlySet<number>): Starts {
  const known = cache.get(resolved);
  // (the rows a filter hides change with the cells, not with the structure the list of objects is kept for: the set is the same object until they do)
  if (known !== undefined && known.sheet === sheet && known.filtered === filtered) return known.starts;
  let rows = 0;
  let cols = 0;
  for (const r of resolved) {
    for (const c of [r.from, r.to]) {
      if (c === undefined) continue;
      rows = Math.max(rows, Math.min(c.row + 1, MAX_LINES));
      cols = Math.max(cols, Math.min(c.col + 1, 16_384));
    }
  }
  const starts = { rows: new Lines(rows, (i) => sheet.getRowHeight(i), (i) => rowHiddenInGrid(sheet, filtered, i)), cols: prefix(cols, (i) => sheet.getColWidth(i), (i) => sheet.isColHidden(i)) };
  cache.set(resolved, { sheet, filtered, starts });
  return starts;
}

const clamp = (n: number): number => Math.min(MAX_PX, Math.max(0, n));

/** The objects that are in view, each with its box, in the order they are drawn (the order of the drawing: later ones on top), and how many in view were left out past `max`. */
export function placeObjects(sheet: GeometrySheet, resolved: readonly ResolvedObject[], view: ObjectView, max: number = MAX_PLACED, filtered: ReadonlySet<number> = NO_ROWS): { placed: Placed[]; omitted: number } {
  const starts = startsOf(sheet, resolved, filtered.size === 0 ? NO_ROWS : filtered);
  const placed: Placed[] = [];
  let omitted = 0;
  // a corner in the frozen rows or columns does not scroll with the others
  // (a row that starts past what the view can show, and a `MAX_PX` more for the size of a box, is as good as where it is: nothing in view is at it or reaches past it)
  const cap = view.scrollTop + view.height + MAX_PX;
  const y = (row: number, off: number): number => starts.rows.at(row, cap) + off / EMU_PER_PX - (row < view.frozenRows ? 0 : view.scrollTop);
  const x = (col: number, off: number): number => starts.cols[col] + off / EMU_PER_PX - (col < view.frozenCols ? 0 : view.scrollLeft);
  for (const { object, from, to } of resolved) {
    // (an object the file hides is kept and saved back, and not drawn)
    if (object.hidden === true) continue;
    const size = object.size === undefined ? DEFAULT_PX : { w: object.size.cx / EMU_PER_PX, h: object.size.cy / EMU_PER_PX };
    let box: { x: number; y: number; w: number; h: number };
    if (from === undefined) {
      const pos = object.anchor.pos;
      box = pos === undefined ? { x: 0, y: 0, w: size.w, h: size.h } : { x: pos.x / EMU_PER_PX - view.scrollLeft, y: pos.y / EMU_PER_PX - view.scrollTop, w: size.w, h: size.h };
    } else {
      const left = x(from.col, from.colOff);
      const top = y(from.row, from.rowOff);
      const fixed = to === undefined ? undefined : object.anchor.box;
      if (fixed !== undefined && object.anchor.editAs === 'oneCell') {
        // (`oneCell`: moves with its cell, keeps its size, whatever the rows and columns it covers are made)
        box = { x: left, y: top, w: fixed.cx / EMU_PER_PX, h: fixed.cy / EMU_PER_PX };
      } else if (fixed !== undefined && object.anchor.editAs === 'absolute') {
        // (`absolute`: a distance from the top left of the sheet, which scrolls unless its cell is frozen)
        box = { x: fixed.x / EMU_PER_PX - (from.col < view.frozenCols ? 0 : view.scrollLeft), y: fixed.y / EMU_PER_PX - (from.row < view.frozenRows ? 0 : view.scrollTop), w: fixed.cx / EMU_PER_PX, h: fixed.cy / EMU_PER_PX };
      } else {
        box = to === undefined ? { x: left, y: top, w: size.w, h: size.h } : { x: left, y: top, w: x(to.col, to.colOff) - left, h: y(to.row, to.rowOff) - top };
      }
    }
    const w = clamp(box.w);
    const h = clamp(box.h);
    // (a box with no area, because every row or column it covers is hidden, is nowhere; one outside the view is not placed)
    if (w <= 0 || h <= 0 || box.x + w <= 0 || box.y + h <= 0 || box.x >= view.width || box.y >= view.height) continue;
    if (placed.length >= max) omitted++;
    else placed.push({ object, x: box.x, y: box.y, w, h });
  }
  return { placed, omitted };
}

const KIND_LABEL: Readonly<Record<SheetObject['kind'], string>> = { image: 'Picture', chart: 'Chart', shape: 'Shape', textbox: 'Text box', control: 'Control', other: 'Object' };

/** How an object is drawn: a picture as an image (`src` is a data URL) with the alternative text the file gave, anything else, or a picture that is not drawn, as a labelled placeholder. */
export type Drawn = { type: 'image'; src: string; alt: string; crop?: SheetObject['crop'] } | { type: 'box'; label: string; title: string };

/** What a placed object is drawn as. `budget` is what one render may still spend on data URLs (a picture over it is a placeholder; each picture drawn takes its size from it). `bytes` gives the bytes of a kept part by hash (`undefined` when this peer does not hold it). */
export function drawnAs(object: SheetObject, bytes: (hash: string) => Uint8Array | undefined, images: ImageCache, budget: DrawBudget = { left: Infinity }): Drawn {
  const title = object.alt ?? object.name ?? '';
  if (object.kind === 'image') {
    const ref = object.partRefs[0];
    const source = ref === undefined || object.image?.shown === false ? undefined : images.get(ref.hash, () => bytes(ref.hash));
    if (source !== undefined && 'src' in source) {
      if (source.src.length > budget.left) return { type: 'box', label: 'Picture (kept, not drawn: more pictures than one view holds)', title };
      budget.left -= source.src.length;
      return { type: 'image', src: source.src, alt: title, ...(object.crop === undefined ? {} : { crop: object.crop }) };
    }
    return { type: 'box', label: 'Picture (kept, not drawn)', title };
  }
  return { type: 'box', label: `${KIND_LABEL[object.kind]} (kept, not editable)`, title };
}

/** The style of a picture inside its box that shows only what is left after a crop (each edge a fraction of the image): the image is scaled up so the part that stays fills the box. */
export function cropStyle(crop: NonNullable<SheetObject['crop']> | undefined): Record<string, string> {
  if (crop === undefined) return { width: '100%', height: '100%' };
  const keepW = 1 - crop.l - crop.r;
  const keepH = 1 - crop.t - crop.b;
  return { position: 'absolute', width: `${100 / keepW}%`, height: `${100 / keepH}%`, left: `${(-crop.l / keepW) * 100}%`, top: `${(-crop.t / keepH) * 100}%` };
}
