// The objects of a sheet's kept drawing (S16): pictures, charts, shapes, text boxes and controls, each with an anchor in the stable ids of rows and columns (like a merged region or
// a kept range), so an insert, a delete, a resize or a hidden row moves them with their cells and every peer of a room puts them in the same place: where an anchor is now is read from the
// converged order maps (and, for a corner whose line was deleted, the heirs every peer has: `kept-heirs.ts`), never written. The drawing part itself stays as it came, byte for byte;
// when the file is written the text of its anchor corners is put together again where the cells are now (`patchDrawing`), and nothing else of it changes.
//
// What crosses a boundary (a file, a peer, a saved document) is rebuilt by `sanitizeSheetObject`, never spread; every count and size is bounded.

import type { XlsxObjectSpan, XlsxOpaqueObject } from '@b32nio/spindle-shared/export/xlsx';
import { isOpaqueHash } from '@b32nio/spindle-shared/opaque';
import { resolveLine, type KeptHeirs } from './kept-heirs';
import { isLineId } from './line-format';
import { columnLetters } from './opaque-refs';

export type SheetObjectKind = 'image' | 'chart' | 'shape' | 'textbox' | 'control' | 'other';

/** One corner of an anchor: the ids of its row and column, the offsets into the cell (EMU), and where it was in the file (0-based, for the report when its cells are deleted). */
export interface ObjectCorner {
  rowId: string;
  colId: string;
  rowOff: number;
  colOff: number;
  row: number;
  col: number;
}

/** A distance on the sheet: from the top left (EMU), and how far across and down. */
export interface ObjectBox {
  x: number;
  y: number;
  cx: number;
  cy: number;
}

export interface ObjectAnchor {
  type: 'oneCell' | 'twoCell' | 'absolute';
  from?: ObjectCorner;
  to?: ObjectCorner;
  editAs?: 'twoCell' | 'oneCell' | 'absolute';
  /**
   * Where a two-cell anchor that says `oneCell` or `absolute` was in the file, in distance (EMU from the top left of the sheet, the heights and widths of the rows and columns the file gave): its
   * top left corner and its extent. What a change of heights or widths cannot move (`absolute`) or resize (`oneCell`) is this distance, not the cells it was in.
   */
  box?: ObjectBox;
  /** An absolute anchor's position (EMU from the top left of the sheet). */
  pos?: { x: number; y: number };
}

export type ImageWhy = 'format' | 'size' | 'count' | 'bytes' | 'missing' | 'unsafe';

export interface ObjectImage {
  format: string;
  width?: number;
  height?: number;
  /** Whether the picture is drawn (a placeholder shows otherwise, and `why` says why). */
  shown: boolean;
  why?: ImageWhy;
}

/** An object of a sheet's drawing, as the editor holds it. Not editable: moving, resizing and inserting are later work. */
export interface SheetObject {
  /** Unique on its sheet (the key it is shared under). */
  id: string;
  kind: SheetObjectKind;
  anchor: ObjectAnchor;
  /** The extent in EMU (914,400 to the inch, 9,525 to a pixel) when the file gives one. */
  size?: { cx: number; cy: number };
  name?: string;
  /** The alternative text the file gives. */
  alt?: string;
  /** The file hides the object (`hidden` on its properties): it is kept and written back, and not drawn. */
  hidden?: true;
  /** The kept parts the object shows or names (the picture's image, the chart), by name and hash. */
  partRefs: Array<{ name: string; hash: string }>;
  image?: ObjectImage;
  /** A picture's crop, each edge as a fraction of the image. */
  crop?: { l: number; t: number; r: number; b: number };
  /** The drawing part the anchor is written in, and the places in its text the corners are at. */
  drawing: string;
  spans: { from?: XlsxObjectSpan; to?: XlsxObjectSpan; anchor?: XlsxObjectSpan };
}

// ---- bounds ----------------------------------------------------------------------------------------------------------------------------------

/** Most objects one sheet holds, and the caps a room has on them (a flat key each in the shared document): over them, the rest of a drawing's anchors stay in it as kept content. */
export const MAX_SHEET_OBJECTS = 20_000;
export const MAX_ROOM_OBJECTS = 20_000;
/** Most drawings a room holds records for (one per sheet that has objects, at most as many as it has kept parts). */
const MAX_ROOM_DRAWINGS = 10_000;

const MAX_ROW = 1_048_575;
const MAX_COL = 16_383;
const MAX_EMU = 2_147_483_647;
/** The longest distance on a sheet (EMU): a million rows of 409 points. */
const MAX_DIST = 6_000_000_000_000;
/** 914,400 EMU to the inch, 9,525 to a pixel. */
export const EMU_PER_PX = 9525;
const MAX_NAME = 255;
const MAX_ALT = 2000;
const MAX_PART_NAME = 260;
const MAX_PARTS = 8;

const KINDS: ReadonlySet<string> = new Set(['image', 'chart', 'shape', 'textbox', 'control', 'other']);
const ANCHORS: ReadonlySet<string> = new Set(['oneCell', 'twoCell', 'absolute']);
const WHY: ReadonlySet<string> = new Set(['format', 'size', 'count', 'bytes', 'missing', 'unsafe']);
const FORMATS: ReadonlySet<string> = new Set(['png', 'jpeg', 'gif', 'webp', 'bmp', 'svg', 'emf', 'wmf', 'tiff', 'unknown']);
const OBJECT_ID = /^[A-Za-z0-9_-]{1,32}$/;
// (the element of a corner of an anchor is `from` or `to`, with the prefix the file gives it: nothing else is ever written over, whatever a peer says its span is)
const TAG = /^(?:[A-Za-z_][A-Za-z0-9._-]{0,63}:)?(from|to)$/;
const ANCHOR_TAG = /^(?:[A-Za-z_][A-Za-z0-9._-]{0,63}:)?(?:oneCellAnchor|twoCellAnchor|absoluteAnchor)$/;
const localName = (tag: string): string | undefined => TAG.exec(tag)?.[1];

const isObject = (v: unknown): v is Record<string, unknown> => typeof v === 'object' && v !== null && !Array.isArray(v);
const whole = (v: unknown, max: number): v is number => typeof v === 'number' && Number.isInteger(v) && v >= 0 && v <= max;
/** A whole number between `-max` and `max` (a coordinate in a drawing is signed: an offset into a cell, a position or a distance can be before the edge). */
const signed = (v: unknown, max: number): v is number => typeof v === 'number' && Number.isInteger(v) && v >= -max && v <= max;
const text = (v: unknown, max: number): v is string => typeof v === 'string' && v.length > 0 && v.length <= max;
const own = (s: string): string => `\0${s}`.slice(1);

/** Whether `id` can be the id of an object (and so a key of the shared document): short, plain characters, and no name that is special on an object. */
export const isObjectId = (id: unknown): id is string => typeof id === 'string' && OBJECT_ID.test(id) && id !== '__proto__' && id !== 'constructor' && id !== 'prototype';

function sanitizeCorner(value: unknown): ObjectCorner | undefined {
  if (!isObject(value)) return undefined;
  const { rowId, colId, rowOff, colOff, row, col } = value;
  if (!isLineId(rowId) || !isLineId(colId) || !signed(rowOff, MAX_EMU) || !signed(colOff, MAX_EMU) || !whole(row, MAX_ROW) || !whole(col, MAX_COL)) return undefined;
  return { rowId: own(rowId), colId: own(colId), rowOff, colOff, row, col };
}

function sanitizeSpan(value: unknown, corner: 'from' | 'to'): XlsxObjectSpan | undefined {
  if (!isObject(value)) return undefined;
  const { start, end, tag } = value;
  if (!whole(start, MAX_EMU) || !whole(end, MAX_EMU) || end <= start || end - start > MAX_CORNER_CHARS || typeof tag !== 'string' || localName(tag) !== corner) return undefined;
  return { start, end, tag: own(tag) };
}

/** The span of an anchor element (`oneCellAnchor`, `twoCellAnchor` or `absoluteAnchor`, with the prefix the file gives it) from anything a peer holds, or `undefined`. */
function sanitizeAnchorSpan(value: unknown): XlsxObjectSpan | undefined {
  if (!isObject(value)) return undefined;
  const { start, end, tag } = value;
  if (!whole(start, MAX_EMU) || !whole(end, MAX_EMU) || end <= start || typeof tag !== 'string' || !ANCHOR_TAG.test(tag)) return undefined;
  return { start, end, tag: own(tag) };
}

/** An object from anything a peer or a saved document holds: only a well-formed one (the anchor has what its kind needs), rebuilt field by field; `undefined` otherwise. */
export function sanitizeSheetObject(value: unknown): SheetObject | undefined {
  if (!isObject(value)) return undefined;
  const { id, kind, anchor, size, name, alt, partRefs, image, crop, drawing, spans } = value;
  if (!isObjectId(id) || typeof kind !== 'string' || !KINDS.has(kind) || !isObject(anchor) || typeof anchor.type !== 'string' || !ANCHORS.has(anchor.type) || !text(drawing, MAX_PART_NAME) || !isObject(spans)) return undefined;
  const type = anchor.type as ObjectAnchor['type'];
  const from = anchor.from === undefined ? undefined : sanitizeCorner(anchor.from);
  const to = anchor.to === undefined ? undefined : sanitizeCorner(anchor.to);
  const pos = isObject(anchor.pos) && signed(anchor.pos.x, MAX_EMU) && signed(anchor.pos.y, MAX_EMU) ? { x: anchor.pos.x, y: anchor.pos.y } : undefined;
  const sizeOk = isObject(size) && whole(size.cx, MAX_EMU) && whole(size.cy, MAX_EMU);
  // each kind of anchor has what it needs: a corner and an extent, two corners, a position and an extent
  if (type === 'oneCell' && (from === undefined || !sizeOk)) return undefined;
  if (type === 'twoCell' && (from === undefined || to === undefined)) return undefined;
  if (type === 'absolute' && (pos === undefined || !sizeOk)) return undefined;
  const refs: SheetObject['partRefs'] = [];
  for (const ref of Array.isArray(partRefs) ? partRefs.slice(0, MAX_PARTS) : []) {
    if (isObject(ref) && text(ref.name, MAX_PART_NAME) && isOpaqueHash(ref.hash)) refs.push({ name: own(ref.name), hash: ref.hash });
  }
  const out: SheetObject = { id: own(id), kind: kind as SheetObjectKind, anchor: { type }, partRefs: refs, drawing: own(drawing), spans: {} };
  if (from) {
    out.anchor.from = from;
    const span = sanitizeSpan(spans.from, 'from');
    if (span === undefined) return undefined;
    out.spans.from = span;
  }
  if (to) {
    out.anchor.to = to;
    const span = sanitizeSpan(spans.to, 'to');
    if (span === undefined) return undefined;
    out.spans.to = span;
  }
  // (the place of the anchor element is what the spans of the corners are checked against when the drawing is written: without it the corners cannot be, and the object is left where it was)
  const anchorSpan = spans.anchor === undefined ? undefined : sanitizeAnchorSpan(spans.anchor);
  if (anchorSpan !== undefined) out.spans.anchor = anchorSpan;
  if (pos && type === 'absolute') out.anchor.pos = pos;
  if (anchor.editAs === 'twoCell' || anchor.editAs === 'oneCell' || anchor.editAs === 'absolute') out.anchor.editAs = anchor.editAs;
  const box = anchor.box;
  if (type === 'twoCell' && isObject(box) && signed(box.x, MAX_DIST) && signed(box.y, MAX_DIST) && whole(box.cx, MAX_DIST) && whole(box.cy, MAX_DIST)) out.anchor.box = { x: box.x, y: box.y, cx: box.cx, cy: box.cy };
  if (sizeOk) out.size = { cx: (size as { cx: number }).cx, cy: (size as { cy: number }).cy };
  if (text(name, MAX_NAME)) out.name = own(name);
  if (text(alt, MAX_ALT)) out.alt = own(alt);
  if (value.hidden === true) out.hidden = true;
  if (isObject(image) && typeof image.format === 'string' && FORMATS.has(image.format) && typeof image.shown === 'boolean') {
    const img: ObjectImage = { format: image.format, shown: image.shown };
    if (whole(image.width, MAX_EMU) && whole(image.height, MAX_EMU)) {
      img.width = image.width;
      img.height = image.height;
    }
    if (typeof image.why === 'string' && WHY.has(image.why)) img.why = image.why as ImageWhy;
    out.image = img;
  }
  if (isObject(crop)) {
    const edge = (v: unknown): number | undefined => (typeof v === 'number' && Number.isFinite(v) && v >= 0 && v <= 1 ? v : undefined);
    const [l, t, r, b] = [edge(crop.l), edge(crop.t), edge(crop.r), edge(crop.b)];
    if (l !== undefined && t !== undefined && r !== undefined && b !== undefined && l + r < 1 && t + b < 1) out.crop = { l, t, r, b };
  }
  return out;
}

/** The objects of a sheet from a list (a saved document): each well-formed one, ids unique (the first wins), at most `MAX_SHEET_OBJECTS`; `undefined` when none is left. */
export function sanitizeSheetObjects(value: unknown): SheetObject[] | undefined {
  if (!Array.isArray(value)) return undefined;
  const out: SheetObject[] = [];
  const seen = new Set<string>();
  for (const item of value) {
    if (out.length >= MAX_SHEET_OBJECTS) break;
    const object = sanitizeSheetObject(item);
    if (object === undefined || seen.has(object.id)) continue;
    seen.add(object.id);
    out.push(object);
  }
  return out.length > 0 ? out : undefined;
}

/** A count of anchors left in a drawing that is a whole number, zero or more, and bounded, or `undefined`. Zero is told: a drawing that was read and has nothing left over is not one nobody read. */
export const restCount = (v: unknown): number | undefined => (typeof v === 'number' && Number.isInteger(v) && v >= 0 && v < 1_000_000_000 ? v : undefined);

// ---- anchoring (a file) ----------------------------------------------------------------------------------------------------------------------

/**
 * The sizes of the lines of one direction (rows or columns) as distances need them: the size every line has unless it is one of `odd`, and the size of a line in pixels (0 when it is hidden: by
 * the sheet, or by a filter for a row). `odd` holds the lines that can differ from `base` (a size of its own, hidden, filtered): a line not in it is `base`, so a distance to a line a million
 * lines down is worked out from the odd lines above it, not by walking every line.
 */
export interface LineSizes {
  base: number;
  odd: Iterable<number>;
  size(line: number): number;
}

/** What anchoring needs of a sheet: the stable id of a row or column, made when the line has none yet, and the sizes of its rows and columns. */
export interface ObjectLines {
  ensureRowId(row: number): string;
  ensureColId(col: number): string;
  rows: LineSizes;
  cols: LineSizes;
}

/**
 * Where the lines of one direction begin (EMU from the start of the sheet, each line's size rounded to a whole number of EMU so the sums are exact). A line that is not odd has the base size, so the
 * start of line `i` is `i` base sizes plus what the odd lines before it add (or take: a hidden line has size 0): a prefix sum over the odd lines, found by binary search. An object at the last of a
 * million rows costs the odd lines above it (the rows with a height of their own, hidden, or filtered), not a million.
 */
class Axis {
  private readonly odd: number[];
  /** `extra[k]`: what the first `k` odd lines add to the sum of base sizes (negative for a line that is smaller than the base). */
  private readonly extra: number[] = [0];
  private readonly unit: number;
  constructor(
    lines: LineSizes,
    private readonly count: number
  ) {
    this.unit = Math.round(lines.base * EMU_PER_PX);
    this.odd = [...new Set(lines.odd)].filter((i) => Number.isInteger(i) && i >= 0 && i < count).sort((x, y) => x - y);
    for (const i of this.odd) this.extra.push(this.extra[this.extra.length - 1] + Math.round(lines.size(i) * EMU_PER_PX) - this.unit);
  }

  /** The start of line `i` (the end of the last line, from `count`). */
  start(i: number): number {
    const to = Math.min(i, this.count);
    // how many odd lines are before `to`
    let lo = 0;
    let hi = this.odd.length;
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if (this.odd[mid] < to) lo = mid + 1;
      else hi = mid;
    }
    return to * this.unit + this.extra[lo];
  }

  /** The line `d` is in (the first one that ends past it: a hidden line, which ends where it begins, is passed) and how far into it, or the last line at 0 when `d` is past the end of all of them (`past`). */
  find(d: number): { index: number; off: number; past?: true } {
    if (this.start(this.count) <= d) return { index: this.count - 1, off: 0, past: true };
    let lo = 0;
    let hi = this.count;
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if (this.start(mid + 1) > d) hi = mid;
      else lo = mid + 1;
    }
    return { index: lo, off: d - this.start(lo) };
  }

  /** `d` as line and offset: the line `index` at `off` when `d` is where that is (a corner of the file that has not been moved is written as it was, whatever its offset), otherwise the line `d` is in. */
  settle(index: number, off: number, d: number): { index: number; off: number; past?: true } {
    return this.start(index) + off === d ? { index, off } : this.find(d);
  }
}

/** The rows and columns of a sheet as distances, made when an object needs them. */
export class Geometry {
  private r: Axis | undefined;
  private c: Axis | undefined;
  constructor(private readonly sheet: Pick<ObjectLines, 'rows' | 'cols'>) {}
  get rows(): Axis {
    return (this.r ??= new Axis(this.sheet.rows, MAX_ROW + 1));
  }
  get cols(): Axis {
    return (this.c ??= new Axis(this.sheet.cols, MAX_COL + 1));
  }
}

/** The objects a reader found, anchored to the rows and columns by id. `hashes` are the kept parts by name; a part that is not kept (a picture the budget left out) is not named. */
export function anchorObjects(sheet: ObjectLines, raw: readonly XlsxOpaqueObject[], hashes: ReadonlyMap<string, string>): SheetObject[] {
  const geometry = new Geometry(sheet);
  // (what the distance of a two-cell anchor that does not follow the cells is, with the heights and widths the file gave)
  const boxOf = (o: XlsxOpaqueObject): ObjectBox | undefined => {
    const { from, to } = o;
    if (o.anchor !== 'twoCell' || from === undefined || to === undefined || (o.editAs !== 'oneCell' && o.editAs !== 'absolute')) return undefined;
    const at = (axis: Axis, line: number, off: number): number => axis.start(line) + off;
    const x = at(geometry.cols, from.col, from.colOff);
    const y = at(geometry.rows, from.row, from.rowOff);
    return { x, y, cx: Math.max(0, at(geometry.cols, to.col, to.colOff) - x), cy: Math.max(0, at(geometry.rows, to.row, to.rowOff) - y) };
  };
  const corner = (c: NonNullable<XlsxOpaqueObject['from']>): ObjectCorner => ({ rowId: sheet.ensureRowId(c.row), colId: sheet.ensureColId(c.col), rowOff: c.rowOff, colOff: c.colOff, row: c.row, col: c.col });
  return raw.map((o, i): SheetObject => {
    const partRefs = o.parts.flatMap((name) => {
      const hash = hashes.get(name);
      return hash === undefined ? [] : [{ name, hash }];
    });
    const box = boxOf(o);
    const object: SheetObject = {
      // (zero-padded, so the keys the objects are shared under sort in the order they are drawn)
      id: `o${String(i + 1).padStart(5, '0')}`,
      kind: o.kind,
      anchor: { type: o.anchor, ...(o.from ? { from: corner(o.from) } : {}), ...(o.to ? { to: corner(o.to) } : {}), ...(o.editAs ? { editAs: o.editAs } : {}), ...(box ? { box } : {}), ...(o.pos ? { pos: o.pos } : {}) },
      partRefs,
      drawing: o.drawing,
      spans: o.spans,
    };
    if (o.size) object.size = o.size;
    if (o.name) object.name = o.name;
    if (o.alt) object.alt = o.alt;
    if (o.hidden) object.hidden = true;
    if (o.crop) object.crop = o.crop;
    if (o.image) {
      // (a picture whose part was not kept has nothing to draw)
      const missing = o.kind === 'image' && partRefs.length === 0 && o.image.shown;
      object.image = { ...o.image, format: o.image.format as ObjectImage['format'], ...(missing ? { shown: false, why: 'missing' as const } : {}) };
    }
    return object;
  });
}

// ---- where an object is now (read from the converged order maps) -----------------------------------------------------------------------------

/** What a resolver needs of a sheet: where a row or column id is now (`undefined` when the line is gone), and the heirs of the corners a delete took away. */
export interface ObjectPlaces {
  getRowIndex(rowId: string): number | undefined;
  getColIndex(colId: string): number | undefined;
  /** The sizes of the rows and columns now: a row or column that is hidden, and a row a filter hides, has size 0. */
  rows: LineSizes;
  cols: LineSizes;
  keptHeirs?: KeptHeirs;
}

export interface ResolvedCorner {
  row: number;
  col: number;
  rowOff: number;
  colOff: number;
  /** The distance the corner is at is past the last row or column of the sheet, so it is not a place (the last row or column is given): the object stays where the file had it. */
  past?: true;
}

/**
 * Why an object is not where its cells moved it: all its rows or columns were deleted (`deleted`), or its lines are no longer in the sheet though none was deleted (`absent`, two peers changed the
 * same place at once), or a corner would be past the last row (1,048,576) or column (XFD) of a sheet, which a file cannot hold (`limit`). It stays where the file had it.
 */
export type ObjectStay = 'deleted' | 'absent' | 'limit';

export interface ResolvedObject {
  object: SheetObject;
  from?: ResolvedCorner;
  to?: ResolvedCorner;
  stays?: ObjectStay;
  /** An object that keeps its size (a one-cell anchor, a two-cell one that says `oneCell`) whose cells were all deleted: it is at the first row and column after them, at its size, and follows what is inserted there later. */
  moved?: 'deleted';
}

/**
 * One corner now. A line that is in the order maps is where it is (the file's offset stays); one that was deleted is the first of its heirs that stays, a top or left corner (`after`) moving
 * down or right, a bottom or right one (`before`) up or left, and its offset into the cell is 0 (the cell is another one now). `undefined` when a line has nowhere to be.
 */
function resolveCorner(sheet: ObjectPlaces, c: ObjectCorner, toward: 'after' | 'before'): ResolvedCorner | undefined {
  const direct = { row: sheet.getRowIndex(c.rowId), col: sheet.getColIndex(c.colId) };
  const row = direct.row ?? resolveLine(sheet.keptHeirs, 'row', c.rowId, toward, (id) => sheet.getRowIndex(id));
  const col = direct.col ?? resolveLine(sheet.keptHeirs, 'col', c.colId, toward, (id) => sheet.getColIndex(id));
  if (row === undefined || col === undefined) return undefined;
  return { row, col, rowOff: direct.row === undefined ? 0 : c.rowOff, colOff: direct.col === undefined ? 0 : c.colOff };
}

/** The place the file had a corner at, for an object that stays. */
const fileCorner = (c: ObjectCorner): ResolvedCorner => ({ row: c.row, col: c.col, rowOff: c.rowOff, colOff: c.colOff });

/**
 * The bottom right corner of a two-cell anchor that does not resize (`editAs="oneCell"`): where `a` (the top left now) puts it when the anchor keeps the extent the file gave it, in distance
 * (`box`: the heights and widths of the rows and columns it covered in the file), so a covered row or column made taller or wider does not make the object so. A corner that is at the distance
 * the file had it is the file's (offsets and all). Worked out from the sizes every peer has, so it is the same on every peer.
 */
function keepExtent(geo: Geometry, a: ResolvedCorner, to: ObjectCorner, box: ObjectBox): ResolvedCorner {
  const row = geo.rows.settle(to.row, to.rowOff, geo.rows.start(a.row) + a.rowOff + box.cy);
  const col = geo.cols.settle(to.col, to.colOff, geo.cols.start(a.col) + a.colOff + box.cx);
  return { row: row.index, col: col.index, rowOff: row.off, colOff: col.off, ...(row.past || col.past ? { past: true as const } : {}) };
}

/** A corner of an anchor that does not move (`editAs="absolute"`) now: the cell at its distance from the top left of the sheet, which is the cell the file gave when nothing above or before it changed. */
function holdPlace(geo: Geometry, c: ObjectCorner, x: number, y: number): ResolvedCorner {
  const row = geo.rows.settle(c.row, c.rowOff, y);
  const col = geo.cols.settle(c.col, c.colOff, x);
  return { row: row.index, col: col.index, rowOff: row.off, colOff: col.off, ...(row.past || col.past ? { past: true as const } : {}) };
}

/**
 * Where `object` is now: its corners at the rows and columns they are at (an absolute anchor has none and does not move), or where the file had it with the reason it stays.
 *
 * A two-cell anchor says what a change of the cells under it does to it, in `editAs` (ECMA-376 Part 1, 18.18.10 ST_EditAs: `twoCell` is "Move and Size with Cells", `oneCell` is "Move with Cells but
 * do not Size", `absolute` is "Do not Move or Size with Cells"; `twoCell` when the attribute is missing, as the schema's default). A change of the cells is an insert, a delete, or a resize of a row or
 * a column. So both corners follow their cells for `twoCell`; `oneCell` keeps the top left corner with its cell and the extent in distance the file gave (`keepExtent`); `absolute` is at the distance the
 * file gave from the top left of the sheet (`holdPlace`), so rows or columns inserted, deleted or resized above or before it do not move it, and it is not told (it is not lost). The distance is
 * `anchor.box`, worked out when the file is read; an anchor without it (not a two-cell one, or a peer's that has none) is `twoCell`. An anchor that keeps its size and whose cells were all deleted is at
 * the first row and column after them (`moved`), at its size, and follows what is inserted there; one that follows its cells stays where the file had it. Not Excel-verified (D8).
 */
export function resolveObject(sheet: ObjectPlaces, object: SheetObject, geo: Geometry = new Geometry(sheet)): ResolvedObject {
  const placed = placeObject(sheet, object, geo);
  // (a corner past the last row or column is not a place in a file: the object stays where the file had it, and is told)
  const { from, to } = object.anchor;
  if (from !== undefined && placed.stays === undefined && [placed.from, placed.to].some((c) => c !== undefined && (c.past === true || c.row > MAX_ROW || c.col > MAX_COL))) {
    return { object, from: fileCorner(from), ...(to ? { to: fileCorner(to) } : {}), stays: 'limit' };
  }
  return placed;
}

function placeObject(sheet: ObjectPlaces, object: SheetObject, geo: Geometry): ResolvedObject {
  const { from, to, box, editAs } = object.anchor;
  if (from === undefined) return { object };
  const fixed = to !== undefined && box !== undefined ? { to, box } : undefined;
  if (fixed !== undefined && editAs === 'absolute') {
    const { x, y, cx, cy } = fixed.box;
    return { object, from: holdPlace(geo, from, x, y), to: holdPlace(geo, fixed.to, x + cx, y + cy) };
  }
  const keep = fixed !== undefined && editAs === 'oneCell' ? fixed : undefined;
  const a = resolveCorner(sheet, from, 'after');
  const b = to === undefined ? undefined : resolveCorner(sheet, to, 'before');
  // an anchor that keeps its size goes with its top left cell, through the heirs when that cell was deleted (the first row and column after the deleted ones): it has its size to keep, not cells to
  // shrink to. An anchor that follows its cells has nothing left when all its rows or all its columns were deleted (nothing between its corners): it stays where the file had it
  const keepsSize = to === undefined || keep !== undefined;
  const between = a !== undefined && to !== undefined && (b === undefined || a.row > b.row || a.col > b.col);
  const gone = a === undefined || (!keepsSize && between);
  if (!gone) {
    // (every cell the object had was deleted: said, so that it is told that it moved)
    const wholly = keepsSize && (sheet.getRowIndex(from.rowId) === undefined || sheet.getColIndex(from.colId) === undefined) && (to === undefined || between);
    return { object, from: a, ...(to === undefined ? {} : { to: keep ? keepExtent(geo, a, keep.to, keep.box) : (b as ResolvedCorner) }), ...(wholly ? { moved: 'deleted' as const } : {}) };
  }
  const unresolved = [from, ...(to ? [to] : [])].some((c) => sheet.keptHeirs?.has(`r:${c.rowId}`) === true || sheet.keptHeirs?.has(`c:${c.colId}`) === true);
  return { object, from: fileCorner(from), ...(to ? { to: fileCorner(to) } : {}), stays: unresolved ? 'deleted' : 'absent' };
}

/** Every object of a sheet where it is now. */
export function resolveObjects(sheet: ObjectPlaces, objects: readonly SheetObject[]): ResolvedObject[] {
  const geo = new Geometry(sheet);
  return objects.map((o) => resolveObject(sheet, o, geo));
}

// ---- a sort exchanged the ids of rows ----------------------------------------------------------------------------------------------------------

/** `objects` with the row ids of their corners replaced by `rows` (a sort moves the ids of the rows it sorts, and an object is a place on the sheet, not the rows that happen to be there). The same array when nothing changed. */
export function moveObjectRowIds(objects: readonly SheetObject[], rows: ReadonlyMap<string, string>): readonly SheetObject[] {
  let changed = false;
  const next = objects.map((o) => {
    const { from, to } = o.anchor;
    const f = from === undefined ? undefined : rows.get(from.rowId);
    const t = to === undefined ? undefined : rows.get(to.rowId);
    if (f === undefined && t === undefined) return o;
    changed = true;
    return { ...o, anchor: { ...o.anchor, ...(f === undefined || from === undefined ? {} : { from: { ...from, rowId: f } }), ...(t === undefined || to === undefined ? {} : { to: { ...to, rowId: t } }) } };
  });
  return changed ? next : objects;
}

// ---- writing the anchors again ---------------------------------------------------------------------------------------------------------------

const sameCorner = (c: ObjectCorner, r: ResolvedCorner): boolean => c.row === r.row && c.col === r.col && c.rowOff === r.rowOff && c.colOff === r.colOff;

/** The element of an anchor corner with its four children, in the prefix of the tag it replaces (`xdr:from` gives `xdr:col`...). */
function cornerXml(tag: string, c: ResolvedCorner): string {
  const p = tag.includes(':') ? tag.slice(0, tag.indexOf(':') + 1) : '';
  return `<${tag}><${p}col>${c.col}</${p}col><${p}colOff>${c.colOff}</${p}colOff><${p}row>${c.row}</${p}row><${p}rowOff>${c.rowOff}</${p}rowOff></${tag}>`;
}

/** What replaces a span of a drawing's text. */
export interface DrawingPatch {
  span: XlsxObjectSpan;
  xml: string;
}

/** The patches that put an object's corners where its cells are now: none for one that has not moved (the text is written as it was), and none for one that stays. */
export function patchesFor(resolved: ResolvedObject): DrawingPatch[] {
  const { object, from, to, stays } = resolved;
  if (stays !== undefined) return [];
  const out: DrawingPatch[] = [];
  const pairs: Array<[ObjectCorner | undefined, ResolvedCorner | undefined, XlsxObjectSpan | undefined]> = [
    [object.anchor.from, from, object.spans.from],
    [object.anchor.to, to, object.spans.to],
  ];
  for (const [was, now, span] of pairs) {
    if (was !== undefined && now !== undefined && span !== undefined && !sameCorner(was, now)) out.push({ span, xml: cornerXml(span.tag, now) });
  }
  return out;
}

/** The most characters a corner element is allowed to be (four numbers in four elements, with the white space of a pretty-printed file): a span longer than that is not one. */
const MAX_CORNER_CHARS = 1024;
// (the four children of a corner and nothing else: any prefix, one of each of `col`, `colOff`, `row`, `rowOff`, a whole number in each, white space between; no other `<`, so no element nested in it)
const CORNER_BODY = /^\s*(?:<((?:[A-Za-z_][A-Za-z0-9._-]{0,63}:)?)(col|colOff|row|rowOff)>\s*-?[0-9]{1,10}\s*<\/\1\2>\s*){4}$/;

/** Whether `inner` (what is between the start and the end tag of a corner) is exactly the four children of a corner, each once. */
function isCornerBody(inner: string): boolean {
  if (!CORNER_BODY.test(inner)) return false;
  const names = new Set<string>();
  for (const m of inner.matchAll(/<(?:[A-Za-z_][A-Za-z0-9._-]*:)?(col|colOff|row|rowOff)>/g)) names.add(m[1]);
  return names.size === 4;
}

/**
 * Whether `text` at `span` is exactly one corner element (`from` or `to`: its start tag, the four numeric children and its end tag, no other element between): a span a peer made wide,
 * from the first `from` to the last of a drawing, is not one, so a patch is never written over the objects between, and never over anything that is not a corner.
 */
const spanHolds = (source: string, span: XlsxObjectSpan): boolean =>
  localName(span.tag) !== undefined &&
  span.end > span.start &&
  span.end - span.start <= MAX_CORNER_CHARS &&
  span.end <= source.length &&
  source.startsWith(`<${span.tag}>`, span.start) &&
  source.endsWith(`</${span.tag}>`, span.end) &&
  isCornerBody(source.slice(span.start + span.tag.length + 2, span.end - span.tag.length - 3));

/** Whether the spans of an object's anchor corners are the elements they name in `source` (the drawing's text as the editor reads it): an object whose are not cannot be written again, and is not modelled. */
export function objectSpansHold(source: string, object: Pick<XlsxOpaqueObject, 'from' | 'to' | 'spans'>): boolean {
  return (object.from === undefined || (object.spans.from !== undefined && spanHolds(source, object.spans.from))) && (object.to === undefined || (object.spans.to !== undefined && spanHolds(source, object.spans.to)));
}

/** Whether `text` at `span` is an anchor element: its start tag (the name, then white space, `/` or `>`) and its end tag, which closes it. */
function anchorHolds(source: string, span: XlsxObjectSpan): boolean {
  if (!ANCHOR_TAG.test(span.tag) || span.end > source.length || !source.startsWith(`<${span.tag}`, span.start) || !/[\s>]/.test(source.charAt(span.start + span.tag.length + 1))) return false;
  const close = source.lastIndexOf(`</${span.tag}`, span.end - 1);
  return close > span.start && /^\s*>$/.test(source.slice(close + span.tag.length + 2, span.end));
}

// ---- what the reader recorded -----------------------------------------------------------------------------------------------------------------

/**
 * What the reader recorded, when the file was opened, of the objects it modelled in one drawing: for each object (by the id it has on its sheet) the exact places in the part's text of its
 * anchor element and of its corners, with the hash of the part they were read from. An anchor the reader did not model (over the room's cap, in a `Fallback`, not valid, or one that holds
 * another anchor or a second corner) is in no record, so no object can name it: an object's spans are used to write the drawing only when they are what was recorded for that object, never
 * because they look like an anchor or a corner of the text.
 */
export interface RecordedDrawing {
  sheet: string;
  name: string;
  hash: string;
  objects: Array<{ id: string; spans: SheetObject['spans'] }>;
}

/** The record of the objects of one drawing, as the reader found them (`objects` are the sheet's, all of this drawing's). */
export function recordDrawing(sheet: string, name: string, hash: string, objects: readonly SheetObject[]): RecordedDrawing {
  return { sheet, name, hash, objects: objects.map((o) => ({ id: o.id, spans: { ...o.spans } })) };
}

/** The most objects the records of a workbook hold (the room's cap on objects: there is one record for every object a room can have). */
const MAX_RECORDED = MAX_ROOM_OBJECTS;

/** The records of a graph from anything a peer or a saved document holds, rebuilt field by field, at most `MAX_RECORDED` objects in all; `undefined` when nothing is left. */
export function sanitizeRecordedDrawings(value: unknown): RecordedDrawing[] | undefined {
  if (!Array.isArray(value)) return undefined;
  const out: RecordedDrawing[] = [];
  let room = MAX_RECORDED;
  for (const item of value.slice(0, MAX_ROOM_DRAWINGS)) {
    if (room <= 0) break;
    if (!isObject(item) || !isLineId(item.sheet) || !text(item.name, MAX_PART_NAME) || !isOpaqueHash(item.hash) || !Array.isArray(item.objects)) continue;
    const objects: RecordedDrawing['objects'] = [];
    for (const entry of item.objects.slice(0, room)) {
      if (!isObject(entry) || !isObjectId(entry.id) || !isObject(entry.spans)) continue;
      const spans: SheetObject['spans'] = {};
      const from = sanitizeSpan(entry.spans.from, 'from');
      const to = sanitizeSpan(entry.spans.to, 'to');
      const anchor = sanitizeAnchorSpan(entry.spans.anchor);
      if (from) spans.from = from;
      if (to) spans.to = to;
      if (anchor) spans.anchor = anchor;
      objects.push({ id: own(entry.id), spans });
    }
    room -= objects.length;
    if (objects.length > 0) out.push({ sheet: own(item.sheet), name: own(item.name), hash: item.hash, objects });
  }
  return out.length > 0 ? out : undefined;
}

const sameSpan = (a: XlsxObjectSpan | undefined, b: XlsxObjectSpan | undefined): boolean => (a === undefined || b === undefined ? a === b : a.start === b.start && a.end === b.end && a.tag === b.tag);

/**
 * The objects of `placed` (every one of one drawing, `name`, whose part has `hash` now, each with the sheet it is on) whose spans are not exactly what was recorded for that object when the
 * file was read: no record of the drawing for this hash (the part is not the one that was read), none for the object, or a span of any of the three that differs. Such an object is never
 * written: its spans are a peer's, and the record is what the reader saw.
 */
export function objectsOffTheRecord(placed: ReadonlyArray<{ object: SheetObject; sheet: string }>, records: readonly RecordedDrawing[] | undefined, name: string, hash: string | undefined): Set<SheetObject> {
  const bad = new Set<SheetObject>();
  const known = new Map<string, SheetObject['spans']>();
  for (const r of records ?? []) {
    if (r.name !== name || r.hash !== hash) continue;
    for (const o of r.objects) known.set(`${r.sheet}\0${o.id}`, o.spans);
  }
  for (const { object, sheet } of placed) {
    const spans = known.get(`${sheet}\0${object.id}`);
    if (spans === undefined || !sameSpan(spans.anchor, object.spans.anchor) || !sameSpan(spans.from, object.spans.from) || !sameSpan(spans.to, object.spans.to)) bad.add(object);
  }
  return bad;
}

/** The objects of `entries` whose place overlaps another's (or is the same): all of those involved, in one pass over the places sorted. */
function overlapping(entries: ReadonlyArray<{ object: SheetObject; start: number; end: number }>, bad: Set<SheetObject>): void {
  const sorted = [...entries].sort((a, b) => a.start - b.start || a.end - b.end);
  let reach: (typeof sorted)[number] | undefined;
  for (const entry of sorted) {
    if (reach !== undefined && entry.start < reach.end) {
      bad.add(entry.object);
      bad.add(reach.object);
    }
    if (reach === undefined || entry.end > reach.end) reach = entry;
  }
}

/**
 * The objects of one drawing (`objects`: every one of them on any sheet, whether it moved or not) whose spans cannot be written over. The whole set is looked at, not the patches: each span
 * of an object is the corner it names (`from` for a from span, `to` for a to span) in `source`, inside that object's own anchor element, and no two spans of any two objects (nor two anchor
 * elements) overlap or are the same, so a span a peer pointed at another object's corner leaves out both objects, the one that was pointed at too.
 */
export function objectsWithBadSpans(source: string, objects: readonly SheetObject[]): Set<SheetObject> {
  const bad = new Set<SheetObject>();
  const corners: Array<{ object: SheetObject; start: number; end: number }> = [];
  const anchors: Array<{ object: SheetObject; start: number; end: number }> = [];
  for (const object of objects) {
    const { from, to, anchor } = object.spans;
    if (anchor !== undefined) anchors.push({ object, start: anchor.start, end: anchor.end });
    const inside = (span: XlsxObjectSpan, corner: 'from' | 'to'): boolean =>
      localName(span.tag) === corner && anchor !== undefined && anchorHolds(source, anchor) && span.start >= anchor.start && span.end <= anchor.end && spanHolds(source, span);
    for (const [span, corner] of [[from, 'from'], [to, 'to']] as const) {
      if (span === undefined) continue;
      corners.push({ object, start: span.start, end: span.end });
      if (!inside(span, corner)) bad.add(object);
    }
  }
  overlapping(corners, bad);
  overlapping(anchors, bad);
  return bad;
}

/**
 * `source` (a drawing's text) with `patches` written in place of the spans they name, in one pass over the patches (sorted by place) and one over the text. A patch whose span is not the
 * corner it names in this text (a text that is not the one the span was read from) is not written; nor are patches that overlap one another (each of them: which of two overlapping spans
 * is the right one cannot be told, and a chain of them costs no more than one), and they are returned in `skipped`. The text outside the spans is untouched.
 */
export function patchDrawing(source: string, patches: readonly DrawingPatch[]): { text: string; skipped: DrawingPatch[] } {
  const skipped = new Set<DrawingPatch>();
  const usable = patches.filter((p) => (spanHolds(source, p.span) ? true : (skipped.add(p), false))).sort((a, b) => a.span.start - b.span.start || a.span.end - b.span.end);
  // (the patch that reaches furthest so far: one that starts before its end overlaps it, and so it does anything that patch overlaps)
  let reach: DrawingPatch | undefined;
  for (const patch of usable) {
    if (reach !== undefined && patch.span.start < reach.span.end) {
      skipped.add(patch);
      skipped.add(reach);
    }
    if (reach === undefined || patch.span.end > reach.span.end) reach = patch;
  }
  const parts: string[] = [];
  let at = 0;
  for (const patch of usable) {
    if (skipped.has(patch)) continue;
    parts.push(source.slice(at, patch.span.start), patch.xml);
    at = patch.span.end;
  }
  parts.push(source.slice(at));
  return { text: parts.join(''), skipped: patches.filter((p) => skipped.has(p)) };
}

// ---- the report ------------------------------------------------------------------------------------------------------------------------------

const KIND_LABEL: Readonly<Record<SheetObjectKind, string>> = { image: 'picture', chart: 'chart', shape: 'shape', textbox: 'text box', control: 'control', other: 'object' };
const KIND_PLURAL: Readonly<Record<SheetObjectKind, string>> = { image: 'pictures', chart: 'charts', shape: 'shapes', textbox: 'text boxes', control: 'controls', other: 'objects' };

/** What an object is called in a line of the report (`picture "Logo"`). */
export function objectLabel(object: SheetObject): string {
  const name = object.name === undefined ? '' : ` "${object.name.length > 40 ? `${object.name.slice(0, 39)}…` : object.name}"`;
  return `${KIND_LABEL[object.kind]}${name}`;
}

/** The cells an object had in the file (`B3:D8`, `B3`), for the report of one that stays. */
export function objectRange(object: SheetObject): string {
  const cell = (c: ObjectCorner): string => `${columnLetters(c.col)}${c.row + 1}`;
  const { from, to } = object.anchor;
  if (from === undefined) return '';
  return to === undefined ? cell(from) : `${cell(from)}:${cell(to)}`;
}

/** The label of what a sheet's objects are, counted by the kind a person would name, for the editor's list of what is kept (an object the file hides is `kept, hidden`, of whatever kind: it is not drawn and has no placeholder). */
export function objectItems(objects: readonly SheetObject[]): Array<{ label: string; count: number }> {
  const counts = new Map<string, number>();
  for (const o of objects) {
    const label = o.hidden === true ? `${KIND_PLURAL[o.kind]} (kept, hidden)` : o.kind === 'image' ? (o.image?.shown === true ? 'pictures (shown, not editable)' : 'pictures (kept, not drawn)') : `${KIND_PLURAL[o.kind]} (kept, not editable)`;
    counts.set(label, (counts.get(label) ?? 0) + 1);
  }
  return [...counts].map(([label, count]) => ({ label, count }));
}

// ---- the caps of a room ----------------------------------------------------------------------------------------------------------------------

/** What a file's objects that the shared document cannot carry left out: how many, and the first few sheets. */
export interface ObjectsLeftOut {
  count: number;
  where: string[];
}

/** One sheet's objects, for `capObjectsForRoom`. */
export interface SheetObjectsCap {
  name: string;
  objects: readonly SheetObject[] | undefined;
  rest: number | undefined;
}

/**
 * The objects that fit a room's cap over all the sheets, in the order they come (the first `max` of the workbook): what is over it is left out of the object list and counted in the
 * sheet's `rest`, so the anchor stays in the drawing as kept content (the drawing itself is in the shared document whole). Returns each sheet's new list and rest, and what was left out.
 */
export function capObjectsForRoom(sheets: readonly SheetObjectsCap[], max: number = MAX_ROOM_OBJECTS): { sheets: Array<{ objects: SheetObject[] | undefined; rest: number | undefined }>; left: ObjectsLeftOut } {
  let room = max;
  const left: ObjectsLeftOut = { count: 0, where: [] };
  const out = sheets.map((s) => {
    const list = s.objects ?? [];
    const kept = list.slice(0, Math.max(0, room));
    room -= kept.length;
    const over = list.length - kept.length;
    if (over > 0) {
      left.count += over;
      if (left.where.length < 5) left.where.push(s.name);
    }
    return { objects: kept.length > 0 ? [...kept] : undefined, rest: over > 0 ? (s.rest ?? 0) + over : s.rest };
  });
  return { sheets: out, left };
}
