import type { ResolvedObject, SheetObject } from '@b32nio/spindle-sheets-core';
import { SVG_WEIGHTS, svgPaintCost } from '@b32nio/spindle-shared';
import { EMU_PER_PX, MAX_BOX_PX, MAX_PLACED, boxText, cropStyle, drawnAs, panesOf, placeObjects, rasterSizeOf, shownAs, type Drawn, type GeometrySheet, type ObjectView } from './objectLayout';
import { ImageCache, MAX_DRAW_SVG_COST, drawBudget } from './objectImages';
import { SvgRasters, rasterSize, type RasterSize } from './svgRaster';

const HASH = 'a'.repeat(64);
const be32 = (n: number): number[] => [(n >>> 24) & 255, (n >>> 16) & 255, (n >>> 8) & 255, n & 255];
const PNG = Uint8Array.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, ...be32(13), 0x49, 0x48, 0x44, 0x52, ...be32(2), ...be32(2), 8, 6, 0, 0, 0, 0, 0, 0, 0]);

const sheet = (over: Partial<GeometrySheet> & { hiddenRows?: number[]; hiddenCols?: number[] } = {}): GeometrySheet => ({
  getRowHeight: over.getRowHeight ?? (() => 20),
  getColWidth: over.getColWidth ?? (() => 100),
  isRowHidden: over.isRowHidden ?? ((r) => over.hiddenRows?.includes(r) === true),
  isColHidden: over.isColHidden ?? ((c) => over.hiddenCols?.includes(c) === true),
});
const view = (over: Partial<ObjectView> = {}): ObjectView => ({ scrollTop: 0, scrollLeft: 0, width: 1000, height: 600, frozenRows: 0, frozenCols: 0, ...over });
const obj = (over: Partial<SheetObject> = {}): SheetObject => ({ id: 'o1', kind: 'shape', anchor: { type: 'twoCell' }, partRefs: [], drawing: 'd', spans: {}, ...over });
const two = (from: [number, number, number?, number?], to: [number, number, number?, number?], o: Partial<SheetObject> = {}): ResolvedObject => ({ object: obj(o), from: { row: from[0], col: from[1], rowOff: from[2] ?? 0, colOff: from[3] ?? 0 }, to: { row: to[0], col: to[1], rowOff: to[2] ?? 0, colOff: to[3] ?? 0 } });
const rects = (r: readonly ResolvedObject[], s = sheet(), v = view()) => placeObjects(s, r, v).placed.map((p) => [p.x, p.y, p.w, p.h]);
/** Each placement as `pane x y w h`, for views with frozen panes. */
const inPanes = (r: readonly ResolvedObject[], s = sheet(), v = view()) => placeObjects(s, r, v).placed.map((p) => [p.pane, p.x, p.y, p.w, p.h]);

describe('placeObjects: where each object is on the screen', () => {
  it('puts a two-cell object over the cells it covers, a one-cell and an absolute one by their extent, offsets in EMU taken as pixels at 9,525 to one', () => {
    expect(rects([two([2, 1], [5, 4])])).toEqual([[100, 40, 300, 60]]);
    expect(rects([two([2, 1, 9525 * 3, 9525 * 5], [5, 4, 9525 * 2, 0])])).toEqual([[105, 43, 295, 59]]);
    const one: ResolvedObject = { object: obj({ anchor: { type: 'oneCell' }, size: { cx: 50 * EMU_PER_PX, cy: 30 * EMU_PER_PX } }), from: { row: 1, col: 2, rowOff: 0, colOff: 0 } };
    expect(rects([one])).toEqual([[200, 20, 50, 30]]);
    const abs: ResolvedObject = { object: obj({ anchor: { type: 'absolute', pos: { x: 40 * EMU_PER_PX, y: 60 * EMU_PER_PX } }, size: { cx: 10 * EMU_PER_PX, cy: 12 * EMU_PER_PX } }) };
    expect(rects([abs])).toEqual([[40, 60, 10, 12]]);
    expect(rects([abs], sheet(), view({ scrollTop: 10, scrollLeft: 5 }))).toEqual([[35, 50, 10, 12]]);
  });

  it('gives an object with no extent a default box, and an absolute one with no position the corner', () => {
    expect(rects([{ object: obj({ anchor: { type: 'oneCell' } }), from: { row: 0, col: 0, rowOff: 0, colOff: 0 } }])).toEqual([[0, 0, 96, 32]]);
    expect(rects([{ object: obj({ anchor: { type: 'absolute' } }) }])).toEqual([[0, 0, 96, 32]]);
  });

  it('follows the sizes of the rows and columns it covers, counts hidden ones for nothing and keeps the object attached', () => {
    const r = [two([2, 1], [5, 4])];
    expect(rects(r, sheet({ getRowHeight: (i) => (i === 3 ? 100 : 20) }))).toEqual([[100, 40, 300, 140]]);
    expect(rects(r, sheet({ hiddenRows: [3, 4] }))).toEqual([[100, 40, 300, 20]]);
    expect(rects(r, sheet({ hiddenCols: [0] }))).toEqual([[0, 40, 300, 60]]);
    // every row it covers hidden: it has no area and is nowhere
    expect(rects(r, sheet({ hiddenRows: [2, 3, 4] }))).toEqual([]);
    expect(rects(r, sheet({ hiddenCols: [1, 2, 3] }))).toEqual([]);
  });

  describe('a two-cell anchor that does not follow the cells (editAs, ECMA-376 ST_EditAs) is drawn at the size and the distance the file gave it', () => {
    const box = { x: 100 * EMU_PER_PX, y: 40 * EMU_PER_PX, cx: 300 * EMU_PER_PX, cy: 60 * EMU_PER_PX };
    const kept = (editAs: 'twoCell' | 'oneCell' | 'absolute', from: [number, number], to: [number, number]): ResolvedObject => two(from, to, { anchor: { type: 'twoCell', editAs, box } });

    it('oneCell: at its top left cell, and as big as the file made it whatever the rows and columns under it are', () => {
      const r = [kept('oneCell', [2, 1], [5, 4])];
      expect(rects(r)).toEqual([[100, 40, 300, 60]]);
      // the cells under it taller, hidden or wider: its corners say where it ends in cells, its size does not change
      expect(rects(r, sheet({ getRowHeight: (i) => (i === 3 ? 100 : 20) }))).toEqual([[100, 40, 300, 60]]);
      expect(rects(r, sheet({ hiddenRows: [3, 4] }))).toEqual([[100, 40, 300, 60]]);
      expect(rects(r, sheet({ getColWidth: (i) => (i === 2 ? 300 : 100) }))).toEqual([[100, 40, 300, 60]]);
      // it moves with its cell
      expect(rects([kept('oneCell', [4, 3], [7, 6])])).toEqual([[300, 80, 300, 60]]);
    });

    it('absolute: at its distance from the top left of the sheet, which scrolls and is drawn in each pane it reaches, whatever the rows and columns before it are', () => {
      const r = [kept('absolute', [2, 1], [5, 4])];
      expect(rects(r)).toEqual([[100, 40, 300, 60]]);
      expect(rects([kept('absolute', [9, 9], [12, 12])], sheet({ getRowHeight: () => 50 }))).toEqual([[100, 40, 300, 60]]);
      expect(rects(r, sheet(), view({ scrollTop: 10, scrollLeft: 30 }))).toEqual([[70, 30, 300, 60]]);
      // (three rows and two columns frozen: the object is drawn in the four panes it reaches, each the part that is there)
      expect(inPanes(r, sheet(), view({ scrollTop: 10, scrollLeft: 30, frozenRows: 3, frozenCols: 2 }))).toEqual([
        ['corner', 100, 40, 100, 20],
        ['rows', 0, 40, 170, 20],
        ['cols', 100, 0, 100, 30],
        ['body', 0, 0, 170, 30],
      ]);
      // (two rows and a column frozen: the object starts below the frozen rows and past the frozen column, so only the cells that scroll show it, from where it is after the scroll)
      expect(inPanes(r, sheet(), view({ scrollTop: 10, scrollLeft: 30, frozenRows: 2, frozenCols: 1 }))).toEqual([['body', 0, 0, 270, 50]]);
    });

    it('twoCell, or with no box to keep, follows its corners as before', () => {
      expect(rects([kept('twoCell', [2, 1], [5, 4])], sheet({ getRowHeight: (i) => (i === 3 ? 100 : 20) }))).toEqual([[100, 40, 300, 140]]);
      const no = two([2, 1], [5, 4], { anchor: { type: 'twoCell', editAs: 'absolute' } });
      expect(rects([no], sheet({ getRowHeight: (i) => (i === 3 ? 100 : 20) }))).toEqual([[100, 40, 300, 140]]);
    });
  });

  it('scrolls with the cells, except a corner in the frozen rows or columns, and leaves out what is out of view', () => {
    const r = [two([2, 1], [5, 4])];
    expect(rects(r, sheet(), view({ scrollTop: 30, scrollLeft: 50 }))).toEqual([[50, 10, 300, 60]]);
    // the top is in the frozen rows and the bottom in the rows that scroll: the box does not stretch with the scroll, it is the same box seen through two panes, each clipped to its own area
    expect(inPanes(r, sheet(), view({ scrollTop: 30, frozenRows: 3 }))).toEqual([['rows', 100, 40, 300, 20], ['body', 100, 0, 300, 10]]);
    expect(inPanes(r, sheet(), view({ scrollLeft: 30, frozenCols: 2 }))).toEqual([['cols', 100, 40, 100, 60], ['body', 0, 40, 170, 60]]);
    expect(rects(r, sheet(), view({ scrollTop: 500 }))).toEqual([]);
    expect(rects(r, sheet(), view({ scrollLeft: 500 }))).toEqual([]);
    expect(rects(r, sheet(), view({ width: 90 }))).toEqual([]);
    expect(rects(r, sheet(), view({ height: 40 }))).toEqual([]);
  });

  it('bounds a hostile extent, an anchor far outside the sheet, and the number placed (the rest in view is counted)', () => {
    const huge = { object: obj({ anchor: { type: 'oneCell' }, size: { cx: 2_000_000_000, cy: 2_000_000_000 } }), from: { row: 0, col: 0, rowOff: 0, colOff: 0 } } as ResolvedObject;
    // (clipped to the view, not cut short: the box is as big as it says, over 200,000 px, and what shows is the view)
    expect(rects([huge])).toEqual([[0, 0, 1000, 600]]);
    expect(placeObjects(sheet(), [huge], view()).placed[0]).toMatchObject({ boxW: 2_000_000_000 / EMU_PER_PX, boxH: 2_000_000_000 / EMU_PER_PX, clipLeft: 0, clipTop: 0 });
    const far = two([1_048_575, 16_383], [1_048_575, 16_383]);
    expect(rects([far])).toEqual([]);
    const many = Array.from({ length: MAX_PLACED + 5 }, (_, i) => two([i % 5, 0], [(i % 5) + 1, 1], { id: `o${i}` }));
    const out = placeObjects(sheet(), many, view());
    expect(out.placed).toHaveLength(MAX_PLACED);
    expect(out.omitted).toBe(5);
    expect(placeObjects(sheet(), many, view(), 3)).toMatchObject({ omitted: MAX_PLACED + 2 });
    expect(out.placed[0].object.id).toBe('o0');
  });

  it('reads the sizes of the lines once for a list of resolved objects, until the sheet or the list is another', () => {
    let reads = 0;
    const s = sheet({ getRowHeight: () => (reads++, 20) });
    const r = [two([2, 1], [5, 4])];
    placeObjects(s, r, view());
    const first = reads;
    placeObjects(s, r, view({ scrollTop: 5 }));
    expect(reads).toBe(first);
    placeObjects(sheet({ getRowHeight: () => (reads++, 20) }), r, view());
    expect(reads).toBeGreaterThan(first);
    placeObjects(s, [two([2, 1], [5, 4])], view());
    expect(reads).toBeGreaterThan(first + 5);
  });

  it('counts the rows an autofilter hides for nothing, as the grid does, and reads the sizes again when that set is another', () => {
    const r = [two([2, 1], [6, 4])];
    const filtered = new Set([3, 4]);
    expect(placeObjects(sheet(), r, view(), MAX_PLACED, filtered).placed.map((p) => [p.x, p.y, p.w, p.h])).toEqual([[100, 40, 300, 40]]);
    // the row above the object hidden by the filter: it is drawn higher, where its cells are
    const below = [two([5, 1], [6, 4])];
    expect(placeObjects(sheet(), below, view(), MAX_PLACED, new Set([1, 2])).placed[0].y).toBe(60);
    expect(placeObjects(sheet(), below, view()).placed[0].y).toBe(100);
    // a row the sheet hides and one a filter hides are one rule: both at once
    expect(placeObjects(sheet({ hiddenRows: [1] }), below, view(), MAX_PLACED, new Set([2])).placed[0].y).toBe(60);
    // every row it covers filtered out: nowhere
    expect(placeObjects(sheet(), r, view(), MAX_PLACED, new Set([2, 3, 4, 5])).placed).toEqual([]);
    // the same list and sheet with another set (the cells changed): the lines are read again; the same set: not
    let reads = 0;
    const s = sheet({ getRowHeight: () => (reads++, 20) });
    const set = new Set([1]);
    placeObjects(s, r, view(), MAX_PLACED, set);
    const first = reads;
    placeObjects(s, r, view({ scrollTop: 3 }), MAX_PLACED, set);
    expect(reads).toBe(first);
    placeObjects(s, r, view(), MAX_PLACED, new Set([1]));
    expect(reads).toBeGreaterThan(first);
    // (an empty set is the same as none, so a sheet without a filter keeps its lines while its cells change)
    placeObjects(s, r, view());
    const none = reads;
    placeObjects(s, r, view(), MAX_PLACED, new Set());
    expect(reads).toBe(none);
  });

  it('reads only the rows it needs: an object at the last of a million rows costs nothing while the view is at the top, and is where its rows put it once the view is there', () => {
    let reads = 0;
    const s = sheet({ getRowHeight: () => (reads++, 20) });
    const last = [two([1_048_574, 1], [1_048_575, 3])];
    expect(placeObjects(s, last, view()).placed).toEqual([]);
    // (the view and the largest box an object is drawn at: a few hundred rows, not a million)
    expect(reads).toBeLessThan(1_000);
    // (an object that is in view is drawn whole: its box is its rows, a million of them, clipped to the view, and they are read once)
    const everything = [two([0, 0], [1_048_575, 3])];
    const tall = placeObjects(s, everything, view());
    expect(tall.placed.map((p) => [p.h, p.boxH])).toEqual([[600, 1_048_575 * 20]]);
    const after = reads;
    expect(after).toBeGreaterThan(1_048_000);
    placeObjects(s, everything, view({ scrollTop: 100 }));
    expect(reads).toBe(after);
    // scrolled to it, it is drawn at the place its rows give (20 px each)
    const there = placeObjects(sheet(), last, view({ scrollTop: 1_048_574 * 20 - 100 }));
    expect(there.placed.map((p) => [p.x, p.y, p.w, p.h])).toEqual([[100, 100, 200, 20]]);
    // a row at or past the last row any object names is the end of the last (an anchor outside the sheet is nowhere)
    expect(placeObjects(sheet(), [{ ...two([0, 0], [3, 1]), to: { row: 2_000_000, col: 1, rowOff: 0, colOff: 0 } }], view()).placed.map((p) => [p.h, p.boxH])).toEqual([[600, 1_048_576 * 20]]);
    // a box taller than any element can be is given the most an element can be, and clipped to the view as every box is
    const tallRows = placeObjects(sheet({ getRowHeight: () => 400 }), [two([0, 0], [1_048_575, 3])], view());
    expect(tallRows.placed.map((p) => [p.h, p.boxH, p.clipTop])).toEqual([[600, MAX_BOX_PX, 0]]);
  });

  it('puts every object where reading all the rows would, for random sizes, hidden rows, filters, scrolls and frozen rows (the rows are read lazily, and past what the first read holds): each pane shows the part of the box that is in it', () => {
    let seed = 12345;
    const random = (n: number): number => {
      seed = (Math.imul(seed, 1_103_515_245) + 12_345) >>> 0;
      return seed % n;
    };
    for (let round = 0; round < 40; round++) {
      const heights = new Map<number, number>();
      const hidden = new Set<number>();
      const filtered = new Set<number>();
      for (let i = 0; i < 300; i++) {
        heights.set(random(6000), 1 + random(60));
        hidden.add(random(6000));
        filtered.add(random(6000));
      }
      const s = sheet({ getRowHeight: (r) => heights.get(r) ?? 20, isRowHidden: (r) => hidden.has(r) });
      const rowHeight = (r: number): number => (hidden.has(r) || filtered.has(r) ? 0 : (heights.get(r) ?? 20));
      const start = (row: number): number => {
        let y = 0;
        for (let r = 0; r < row; r++) y += rowHeight(r);
        return y;
      };
      const objects = Array.from({ length: 12 }, (_, i) => {
        const top = random(5500);
        return two([top, random(5)], [top + random(300), 5 + random(5)], { id: `o${i}` });
      });
      const v = view({ scrollTop: random(60_000), height: 300 + random(500), frozenRows: random(4) });
      const fh = start(v.frozenRows);
      const got = placeObjects(s, objects, v, MAX_PLACED, filtered).placed.map((p) => [p.object.id, p.pane, p.h]);
      const want = objects.flatMap((o) => {
        const y0 = start(o.from!.row) + o.from!.rowOff / EMU_PER_PX;
        const y1 = start(o.to!.row) + o.to!.rowOff / EMU_PER_PX;
        // (the box is on the sheet: the frozen rows show [0, fh), the rows that scroll show [fh + scrollTop, scrollTop + height))
        const above = Math.max(0, Math.min(y1, fh) - Math.max(y0, 0));
        const below = Math.max(0, Math.min(y1, v.scrollTop + v.height) - Math.max(y0, fh + v.scrollTop));
        return [...(above > 0 ? [[o.object.id, 'rows', above]] : []), ...(below > 0 ? [[o.object.id, 'body', below]] : [])]
      });
      // (with no frozen rows the frozen part is empty, and the cells that scroll are the one pane)
      expect(got).toEqual(want);
    }
  });

  it('leaves out an object the file hides', () => {
    expect(rects([two([2, 1], [5, 4], { hidden: true }), two([2, 1], [5, 4])])).toEqual([[100, 40, 300, 60]]);
  });

  it('places nothing for an empty list', () => {
    expect(placeObjects(sheet(), [], view())).toEqual({ panes: [], placed: [], omitted: 0 });
  });
});

describe('panes: the objects are drawn in the panes the canvas draws the cells in, each clipped to its own area (frozen corner, frozen rows, frozen columns, the cells that scroll)', () => {
  const r = (from: [number, number], to: [number, number], id = 'o') => two(from, to, { id });
  const frozen = (over: Partial<ObjectView> = {}): ObjectView => view({ frozenRows: 2, frozenCols: 1, ...over });

  it('is one pane of the whole area when nothing is frozen, and up to four when rows and columns are: their areas tile the area the cells are drawn in, and an empty one is not a pane', () => {
    expect(panesOf(view(), 0, 0)).toEqual([{ name: 'body', x: 0, y: 0, w: 1000, h: 600, sheetX: 0, sheetY: 0 }]);
    expect(panesOf(view({ scrollTop: 30, scrollLeft: 50 }), 100, 40)).toEqual([
      { name: 'corner', x: 0, y: 0, w: 100, h: 40, sheetX: 0, sheetY: 0 },
      { name: 'rows', x: 100, y: 0, w: 900, h: 40, sheetX: 150, sheetY: 0 },
      { name: 'cols', x: 0, y: 40, w: 100, h: 560, sheetX: 0, sheetY: 70 },
      { name: 'body', x: 100, y: 40, w: 900, h: 560, sheetX: 150, sheetY: 70 },
    ]);
    // frozen rows only: the rows that are frozen and the cells below them; columns only: the columns and the cells beside them
    expect(panesOf(view(), 0, 40).map((p) => p.name)).toEqual(['rows', 'body']);
    expect(panesOf(view(), 100, 0).map((p) => p.name)).toEqual(['cols', 'body']);
    // frozen panes wider or taller than the area are cut to it (the cells that scroll are then not in view); an area with no size has no pane
    expect(panesOf(view({ width: 80, height: 30 }), 100, 40).map((p) => [p.name, p.w, p.h])).toEqual([['corner', 80, 30]]);
    expect(panesOf(view({ width: 0, height: 0 }), 0, 0)).toEqual([]);
  });

  it('draws an object that is in one pane in that pane only, at its place in the pane (the corner and the frozen rows do not scroll, the frozen columns scroll down only, the rows across only)', () => {
    const v = frozen({ scrollTop: 100, scrollLeft: 300 });
    // frozen: rows 0 and 1 (40 px) and column 0 (100 px); the sheet is scrolled 100 px down and 300 px across
    expect(inPanes([r([0, 0], [1, 1])], sheet(), v)).toEqual([['corner', 0, 0, 100, 20]]);
    expect(inPanes([r([0, 5], [1, 7])], sheet(), v)).toEqual([['rows', 500 - 400, 0, 200, 20]]);
    expect(inPanes([r([10, 0], [12, 1])], sheet(), v)).toEqual([['cols', 0, 200 - 140, 100, 40]]);
    expect(inPanes([r([10, 5], [12, 7])], sheet(), v)).toEqual([['body', 500 - 400, 200 - 140, 200, 40]]);
  });

  it('draws an object that spans panes in each of them, the part that is there, and the same box in all: a box that starts in the frozen rows and ends in the rows that scroll does not change height with the scroll', () => {
    const o = r([1, 2], [6, 5]);
    // (the box is columns 2 to 4 and rows 1 to 5 of the sheet: 300 px wide, 100 px tall, from 20 px down)
    for (const top of [0, 17, 40, 300]) {
      const out = placeObjects(sheet(), [o], frozen({ scrollTop: top }));
      for (const p of out.placed) expect([p.boxW, p.boxH]).toEqual([300, 100]);
      // the frozen rows (40 px) show the 20 px of it that are in them, whatever the scroll is
      expect(out.placed.find((p) => p.pane === 'rows')).toMatchObject({ y: 20, h: 20, clipTop: 0 });
      // the rows that scroll begin at 40 + top on the sheet: what shows of the box is what is below that
      const h = Math.max(0, 120 - (40 + top));
      const body = out.placed.find((p) => p.pane === 'body');
      if (h > 0) expect(body).toMatchObject({ y: 0, h, clipTop: 40 + top - 20 });
      else expect(body).toBeUndefined();
    }
    const out = placeObjects(sheet(), [o], frozen({ scrollTop: 0 }));
    expect(out.placed.map((p) => [p.pane, p.x, p.y, p.w, p.h, p.clipLeft, p.clipTop])).toEqual([
      ['rows', 100, 20, 300, 20, 0, 0],
      ['body', 100, 0, 300, 80, 0, 20],
    ]);
  });

  it('a picture that has scrolled never paints over the frozen cells: the part of an object under the frozen columns is in the frozen pane, and the pane that scrolls begins where the frozen one ends', () => {
    // 500 px scrolled across, one column frozen: an object over columns 0 to 8 (900 px) shows its first 100 px in the frozen column, then what is at 600 and on
    const wide = [r([3, 0], [5, 8])];
    const out = placeObjects(sheet(), wide, view({ frozenCols: 1, scrollLeft: 500 }));
    expect(out.placed.map((p) => [p.pane, p.x, p.w, p.clipLeft])).toEqual([
      ['cols', 0, 100, 0],
      ['body', 0, 200, 600],
    ]);
    // (the body pane is the area right of the frozen column: nothing of the object is drawn at x < 100 outside the frozen pane)
    expect(out.panes.map((p) => [p.name, p.x, p.w])).toEqual([['cols', 0, 100], ['body', 100, 900]]);
  });

  it('leaves out of the panes an object that is in none, counts an object that is in two once, and only places the panes that hold something', () => {
    const v = frozen({ scrollTop: 1000 });
    const inFrozenRows = r([0, 2], [1, 4], 'a');
    const spans = r([1, 2], [30, 4], 'b');
    const gone = r([3, 2], [4, 4], 'c');
    const out = placeObjects(sheet(), [inFrozenRows, spans, gone], v, 1);
    // (a is placed, b is in view in two panes and is one object over the maximum of 1, c is under the scroll: in no pane)
    expect(out.placed.map((p) => [p.object.id, p.pane])).toEqual([['a', 'rows']]);
    expect(out.omitted).toBe(1);
    expect(out.panes.map((p) => p.name)).toEqual(['rows']);
    const two2 = placeObjects(sheet(), [spans, inFrozenRows], frozen({ scrollTop: 100 }), 2);
    expect(two2.omitted).toBe(0);
    expect(two2.placed.map((p) => [p.object.id, p.pane])).toEqual([['b', 'rows'], ['b', 'body'], ['a', 'rows']]);
  });

  it('is nowhere for a corner whose column no prefix holds (a column past the last one), and does not stop the others', () => {
    const past = two([1, 0], [2, 16_500], { id: 'past' });
    const ok = two([1, 0], [2, 2], { id: 'ok' });
    const out = placeObjects(sheet(), [past, ok], view());
    expect(out.placed.map((p) => p.object.id)).toEqual(['ok']);
  });

  it('reads the lines again when the frozen rows or columns change, and not for a scroll', () => {
    let reads = 0;
    const s = sheet({ getRowHeight: () => (reads++, 20) });
    const list = [two([1, 1], [3, 3])];
    placeObjects(s, list, frozen());
    const first = reads;
    placeObjects(s, list, frozen({ scrollTop: 40 }));
    expect(reads).toBe(first);
    placeObjects(s, list, frozen({ frozenRows: 3 }));
    expect(reads).toBeGreaterThan(first);
    const second = reads;
    placeObjects(s, list, frozen({ frozenRows: 3, frozenCols: 2 }));
    expect(reads).toBeGreaterThan(second);
  });
});

describe('drawnAs: what an object is drawn as', () => {
  const cache = () => new ImageCache();
  const pic = (over: Partial<SheetObject> = {}): SheetObject => obj({ kind: 'image', partRefs: [{ name: 'xl/media/a.png', hash: HASH }], image: { format: 'png', shown: true }, alt: 'A red square', name: 'Picture 1', ...over });

  it('draws a picture as an image with the alternative text of the file (and its crop), reading its bytes by hash; a picture with none is decorative, never named by its name', () => {
    const drawn = drawnAs(pic({ crop: { l: 0.1, t: 0, r: 0, b: 0 } }), (hash) => (hash === HASH ? PNG : undefined), cache());
    expect(drawn).toEqual({ type: 'image', src: expect.stringMatching(/^data:image\/png;base64,/), alt: 'A red square', crop: { l: 0.1, t: 0, r: 0, b: 0 } });
    // ("Picture 1" is a name made up for the file, not a description: the file's own text is the only alternative text)
    expect(drawnAs(pic({ alt: undefined }), () => PNG, cache())).toMatchObject({ type: 'image', alt: '' });
    expect(drawnAs(pic({ alt: undefined, name: undefined }), () => PNG, cache())).toMatchObject({ alt: '' });
  });

  it('is a labelled placeholder for a picture that is not drawn: the model says so, it names no part, this peer does not hold it, or the bytes are not an image a browser draws', () => {
    const label = { type: 'box', label: 'Picture (kept, not drawn)' };
    expect(drawnAs(pic({ image: { format: 'emf', shown: false, why: 'format' } }), () => PNG, cache())).toMatchObject(label);
    expect(drawnAs(pic({ partRefs: [] }), () => PNG, cache())).toMatchObject(label);
    expect(drawnAs(pic(), () => undefined, cache())).toMatchObject(label);
    expect(drawnAs(pic(), () => new Uint8Array(20), cache())).toMatchObject(label);
    expect(drawnAs(pic({ image: undefined }), () => PNG, cache())).toMatchObject({ type: 'image' });
  });

  it('is a placeholder with its own reason for an SVG that loads other content or is over its cap, which a peer can write whatever the model says: its bytes are looked at again', () => {
    const nested = new TextEncoder().encode(`<svg xmlns="http://www.w3.org/2000/svg"><image href="data:image/png;base64,${Buffer.from(PNG).toString('base64')}"/></svg>`);
    expect(drawnAs(pic({ image: { format: 'svg', shown: true } }), () => nested, cache())).toEqual({ type: 'box', label: 'Picture (kept, not drawn: an SVG that loads other content or is too large)', alt: 'A red square' });
    expect(boxText(drawnAs(pic({ image: { format: 'svg', shown: true } }), () => nested, cache()) as { label: string; alt: string })).toBe('Picture (kept, not drawn: an SVG that loads other content or is too large): A red square');
  });

  it('spends a budget of data URL characters: a picture that does not fit in what is left is a placeholder with its own label, one that does takes its size from it', () => {
    const src = (drawnAs(pic(), () => PNG, cache()) as { src: string }).src;
    const budget = drawBudget(src.length * 2 + 1, Infinity);
    // (two different pictures: the same one is paid for once)
    const other = (hash: string, alt?: string): SheetObject => pic({ partRefs: [{ name: 'b.png', hash }], ...(alt === undefined ? {} : { alt }) });
    const SECOND = 'c'.repeat(64);
    const THIRD = 'd'.repeat(64);
    expect(drawnAs(pic(), () => PNG, cache(), budget)).toMatchObject({ type: 'image' });
    expect(budget.left).toBe(src.length + 1);
    expect(drawnAs(other(SECOND), () => PNG, cache(), budget)).toMatchObject({ type: 'image' });
    expect(budget.left).toBe(1);
    expect(drawnAs(other(THIRD, 'Third'), () => PNG, cache(), budget)).toEqual({ type: 'box', label: 'Picture (kept, not drawn: more pictures than one view holds)', alt: 'Third' });
    expect(budget.left).toBe(1);
    // exactly what is left fits
    expect(drawnAs(pic(), () => PNG, cache(), drawBudget(src.length, Infinity))).toMatchObject({ type: 'image' });
    // a placeholder costs nothing
    expect(drawnAs(obj({ kind: 'chart' }), () => undefined, cache(), budget)).toMatchObject({ type: 'box' });
    expect(budget.left).toBe(1);
  });

  it('charges a picture once however many objects show it: 24 views of one logo are one logo, and the same hash is drawn again for nothing', () => {
    const src = (drawnAs(pic(), () => PNG, cache()) as { src: string }).src;
    const budget = drawBudget(src.length, 4);
    for (let i = 0; i < 24; i++) expect(drawnAs(pic({ id: `o${i}` }), () => PNG, cache(), budget)).toMatchObject({ type: 'image' });
    expect(budget).toMatchObject({ left: 0, pixels: 0 });
    expect(budget.charged).toEqual(new Set([HASH]));
  });

  it('spends a budget of pixels to decode: 200 different pictures of 6,000 x 6,000 give as many as the budget holds and placeholders, with their own label, for the rest', () => {
    const png6k = (n: number): Uint8Array => {
      const p = Uint8Array.from(PNG);
      p.set(be32(6000), 16);
      p.set(be32(6000), 20);
      p[26] = n;
      p[27] = n >> 8;
      return p;
    };
    const hashOf = (n: number): string => String(n).padStart(64, '0');
    const budget = drawBudget(Infinity, 64_000_000);
    const drawn = Array.from({ length: 200 }, (_, n) => drawnAs(pic({ id: `o${n}`, partRefs: [{ name: `p${n}.png`, hash: hashOf(n) }], alt: undefined }), (hash) => png6k(Number(hash)), cache(), budget));
    // (36,000,000 pixels each: one fits in 64,000,000, the second does not)
    expect(drawn.filter((d) => d.type === 'image')).toHaveLength(1);
    expect(drawn[1]).toEqual({ type: 'box', label: 'Picture (kept, not drawn: more pixels than one view decodes)', alt: '' });
    expect(budget.pixels).toBe(28_000_000);
    // a smaller picture still fits what is left, and an SVG is charged 1,000,000
    const svg = new TextEncoder().encode('<svg xmlns="http://www.w3.org/2000/svg"/>');
    expect(drawnAs(pic({ partRefs: [{ name: 's.svg', hash: 'e'.repeat(64) }] }), () => svg, cache(), budget)).toMatchObject({ type: 'svg', hash: 'e'.repeat(64) });
    expect(budget.pixels).toBe(27_000_000);
  });

  it('labels every other kind as kept and not editable, with the alternative text of the file as text after the label and never the name', () => {
    const label = (kind: SheetObject['kind']): unknown => drawnAs(obj({ kind, alt: kind === 'chart' ? 'Sales' : undefined, name: kind === 'shape' ? 'Callout' : undefined }), () => undefined, cache());
    expect(label('chart')).toEqual({ type: 'box', label: 'Chart (kept, not editable)', alt: 'Sales' });
    expect(label('shape')).toEqual({ type: 'box', label: 'Shape (kept, not editable)', alt: '' });
    expect(label('textbox')).toMatchObject({ label: 'Text box (kept, not editable)', alt: '' });
    expect(label('control')).toMatchObject({ label: 'Control (kept, not editable)' });
    expect(label('other')).toMatchObject({ label: 'Object (kept, not editable)' });
  });

  it('writes the text of a placeholder as its label, then the alternative text, cut at 120 characters', () => {
    expect(boxText({ label: 'Chart (kept, not editable)', alt: '' })).toBe('Chart (kept, not editable)');
    expect(boxText({ label: 'Chart (kept, not editable)', alt: 'Sales by region' })).toBe('Chart (kept, not editable): Sales by region');
    expect(boxText({ label: 'X', alt: 'a'.repeat(120) })).toBe(`X: ${'a'.repeat(120)}`);
    expect(boxText({ label: 'X', alt: 'a'.repeat(121) })).toBe(`X: ${'a'.repeat(119)}…`);
  });
});

describe('an SVG is charged by the weight of its geometry and the bitmap it is painted into, at each object that draws it, and painted once (the payloads of reviews 7 and 8)', () => {
  const NS = 'xmlns="http://www.w3.org/2000/svg"';
  const text = (s: string): Uint8Array => new TextEncoder().encode(s);
  // 81 KB: one gradient, 1,800 polylines that inherit stroke and fill as `url(#g)` from one group, a wide round stroke, an opacity
  const polylines = text(`<svg ${NS} viewBox="0 0 1000 1000"><defs><linearGradient id="g"><stop offset="0" stop-color="#f00"/><stop offset="1" stop-color="#00f"/></linearGradient></defs><g stroke="url(#g)" fill="url(#g)" stroke-width="900" stroke-linejoin="round" opacity=".6">${'<polyline points="1,1 999,500 1,999"/>'.repeat(1800)}</g></svg>`);
  // 154 KB: 4,800 full-cover rects that inherit one radial gradient
  const rectsOf = text(`<svg ${NS} viewBox="0 0 1000 1000"><defs><radialGradient id="g"><stop offset="0" stop-color="#f00"/></radialGradient></defs><g fill="url(#g)">${'<rect x="0" y="0" width="1000" height="1000"/>'.repeat(4800)}</g></svg>`);
  // 15 of the polylines: a payload that is within the budget at a small box
  const fewPolylines = text(`<svg ${NS} viewBox="0 0 1000 1000"><defs><linearGradient id="g"><stop offset="0" stop-color="#f00"/><stop offset="1" stop-color="#00f"/></linearGradient></defs><g stroke="url(#g)" fill="url(#g)" stroke-width="900" stroke-linejoin="round" opacity=".6">${'<polyline points="1,1 999,500 1,999"/>'.repeat(15)}</g></svg>`);
  // the payload of review 8: one path of 99 KB of random segments, evenodd, a stroke of 40, round joins, 50% opacity (7.1 s in a canvas of 1200 x 800)
  const r8 = ((): Uint8Array => {
    let seed = 7;
    const digit = (): number => (seed = (Math.imul(seed, 1103515245) + 12345) >>> 0) % 10;
    let d = 'M1 1 L';
    while (d.length < 99_000) d += `${digit()} ${digit()} `;
    return text(`<svg ${NS}><path fill="#369" fill-rule="evenodd" stroke="#000" stroke-width="40" stroke-linejoin="round" opacity=".5" d="${d}"/></svg>`);
  })();
  const chart = text(`<svg ${NS}>${'<rect width="9" height="9"/>'.repeat(149)}</svg>`);
  // (149 rects, no stroke)
  const CHART_WEIGHT = 149 * SVG_WEIGHTS.element;
  const svgPic = (hash: string, over: Partial<SheetObject> = {}): SheetObject => obj({ kind: 'image', partRefs: [{ name: 'xl/media/a.svg', hash }], image: { format: 'svg', shown: true }, alt: 'SVG', ...over });
  const H1 = '1'.repeat(64);
  const sized = (w: number, h: number, vw = 1200, vh = 800): RasterSize => rasterSize(w, h, vw, vh);
  const over = (d: Drawn): boolean => d.type === 'box' && d.label.includes('xlsx.images.svgOverBudget');

  it('is a placeholder with the loss id for each payload at the box sizes measured: 1,800 polylines at 1200x800 and at the 4,800 rects, the path of review 8 at 1200x800 and at any box; 15 polylines are drawn at 400x300 and 100x100', () => {
    const cache = new ImageCache();
    expect(over(drawnAs(svgPic(H1), () => polylines, cache, drawBudget(), sized(1200, 800)))).toBe(true);
    expect(over(drawnAs(svgPic(H1), () => polylines, cache, drawBudget(), sized(2400, 1600)))).toBe(true);
    expect(over(drawnAs(svgPic('2'.repeat(64)), () => rectsOf, cache, drawBudget(), sized(1200, 800)))).toBe(true);
    for (const [w, h] of [[1200, 800], [400, 300], [100, 100], [10, 10]]) expect(over(drawnAs(svgPic('4'.repeat(64)), () => r8, cache, drawBudget(), sized(w, h)))).toBe(true);
    expect(drawnAs(svgPic('5'.repeat(64)), () => fewPolylines, cache, drawBudget(), sized(400, 300))).toMatchObject({ type: 'svg', hash: '5'.repeat(64), size: { w: 394, h: 296, step: 0 } });
    expect(drawnAs(svgPic('5'.repeat(64)), () => fewPolylines, cache, drawBudget(), sized(100, 100))).toMatchObject({ type: 'svg' });
    // the payload of review 7 is over even at a small box (a quarter of a megapixel is the least a paint is charged for)
    expect(over(drawnAs(svgPic(H1), () => polylines, cache, drawBudget(), sized(100, 100)))).toBe(true);
    // the text of the placeholder, and what is kept: nothing is dropped, the part is the object's still
    expect(boxText(drawnAs(svgPic(H1), () => polylines, cache, drawBudget(), sized(1200, 800)) as { label: string; alt: string })).toBe('Picture (kept, not drawn: too costly to draw, an SVG over the paint budget of one picture, xlsx.images.svgOverBudget): SVG');
  });

  it('draws a chart of 150 elements at any box (the bitmap is the view at most) and is not charged for what the box holds past the bitmap', () => {
    const cache = new ImageCache();
    const budget = drawBudget();
    const box = sized(30_000_000, 30_000_000);
    expect(box).toEqual({ w: 449, h: 449, step: 16 });
    expect(drawnAs(svgPic(H1), () => chart, cache, budget, box)).toMatchObject({ type: 'svg' });
    // (149 elements and a bitmap of 201,601 pixels, charged as the quarter of a megapixel at the least)
    expect(budget.svg).toBeCloseTo(MAX_DRAW_SVG_COST - (CHART_WEIGHT * 250_000) / 1_000_000, 6);
  });

  it('charges each object that draws it, not each part: 200 objects that name one SVG of 150 elements at 300x300 (charged as a quarter of a megapixel) fill the view budget after 53, and the rest are placeholders in the order of the drawing', () => {
    const cache = new ImageCache();
    const budget = drawBudget();
    const result: Drawn[] = [];
    for (let i = 0; i < 200; i++) result.push(drawnAs(svgPic(H1, { id: `o${i}` }), () => chart, cache, budget, sized(300, 300)));
    const drawn = result.filter((d) => d.type === 'svg').length;
    // 44.7 x 0.25 = 11.175 units each: 53 of them fit 600
    expect(drawn).toBe(53);
    expect(result.slice(0, 53).every((d) => d.type === 'svg')).toBe(true);
    expect(result[53]).toEqual({ type: 'box', label: 'Picture (kept, not drawn: more SVG than one view paints)', alt: 'SVG' });
    expect(budget.svg).toBeCloseTo(600 - 53 * CHART_WEIGHT * 0.25, 6);
    // the data URL and the pixels of the part are paid once, as before
    expect(budget.charged).toEqual(new Set([H1]));
    expect(budget.pixels).toBe(63_000_000);
  });

  it('is decided by the model alone: the same objects, the same view and the same budget give the same pictures, whatever the cache holds (it is not asked), and in any peer', () => {
    const run = (): string[] => {
      const budget = drawBudget();
      return Array.from({ length: 120 }, (_, i) => {
        const d = drawnAs(svgPic(i % 2 === 0 ? H1 : '3'.repeat(64), { id: `o${i}` }), (h) => (h === H1 ? chart : polylines), new ImageCache(), budget, sized(100 + i * 20, 900));
        return d.type === 'box' ? d.label : d.type === 'svg' ? `svg ${d.size.w}x${d.size.h}` : 'image';
      });
    };
    expect(run()).toEqual(run());
    expect(run().some((l) => l.includes('svgOverBudget'))).toBe(true);
    expect(run().some((l) => l.startsWith('svg'))).toBe(true);
    expect(run().some((l) => l.includes('more SVG than one view paints'))).toBe(true);
  });

  it('is within the budgets for seeded large boxes: nothing drawn costs more than one picture may, and the sum is within the view budget', () => {
    let seed = 7_201_226;
    const next = (): number => ((seed = (Math.imul(seed, 1_103_515_245) + 12_345) >>> 0) / 2 ** 32);
    const cache = new ImageCache();
    for (let round = 0; round < 20; round++) {
      const budget = drawBudget();
      let spent = 0;
      for (let i = 0; i < 40; i++) {
        const box = sized(Math.floor(next() * 30_000_000) + 1, Math.floor(next() * 30_000_000) + 1, 800 + Math.floor(next() * 2000), 600 + Math.floor(next() * 1000));
        const d = drawnAs(svgPic(H1, { id: `o${i}` }), () => chart, cache, budget, box);
        if (d.type === 'svg') spent += svgPaintCost(CHART_WEIGHT, box.w * box.h);
      }
      expect(spent).toBeLessThanOrEqual(MAX_DRAW_SVG_COST + 1e-6);
      expect(budget.svg).toBeCloseTo(MAX_DRAW_SVG_COST - spent, 6);
    }
  });

  it('a placeholder that is not an SVG costs no SVG budget, and a raster picture is an image', () => {
    const budget = drawBudget();
    expect(drawnAs(obj({ kind: 'chart' }), () => undefined, new ImageCache(), budget)).toMatchObject({ type: 'box' });
    expect(drawnAs(obj({ kind: 'image', partRefs: [{ name: 'a.png', hash: HASH }], image: { format: 'png', shown: true } }), () => PNG, new ImageCache(), budget)).toMatchObject({ type: 'image' });
    expect(budget.svg).toBe(MAX_DRAW_SVG_COST);
  });

  it('has the SVG bitmap size of a box in a view, that of the box before a crop (a cropped picture is scaled up to fill)', () => {
    expect(rasterSizeOf({ boxW: 300, boxH: 200 }, undefined, 1200, 800)).toEqual({ w: 291, h: 194, step: 0 });
    expect(rasterSizeOf({ boxW: 300, boxH: 200 }, { l: 0.5, t: 0, r: 0, b: 0.5 }, 1200, 800)).toEqual({ w: 583, h: 389, step: 0 });
    expect(rasterSizeOf({ boxW: 1200, boxH: 800 }, { l: 0.25, t: 0.25, r: 0.25, b: 0.25 }, 1200, 800)).toEqual({ w: 583, h: 389, step: 2 });
  });

  it('shows an SVG as its bitmap when it is made (one of another size meanwhile), a placeholder while it is being painted or when it cannot be, and any other drawing as it is', async () => {
    const pending: Array<(u: string | undefined) => void> = [];
    const rasters = new SvgRasters(() => new Promise((resolve) => pending.push(resolve)));
    const svg: Drawn = { type: 'svg', hash: H1, src: 'data:svg', size: { w: 10, h: 10, step: 0 }, alt: 'SVG', crop: { l: 0.1, t: 0, r: 0, b: 0 } };
    expect(shownAs(svg, rasters)).toEqual({ type: 'box', label: 'Picture (SVG, being drawn)', alt: 'SVG' });
    pending.shift()?.('data:image/png;base64,QQ==');
    await new Promise((r) => setTimeout(r, 0));
    expect(shownAs(svg, rasters)).toEqual({ type: 'image', src: 'data:image/png;base64,QQ==', alt: 'SVG', crop: { l: 0.1, t: 0, r: 0, b: 0 } });
    const { crop: _crop, ...plain } = svg;
    expect(shownAs({ ...plain, size: { w: 5, h: 5, step: 1 } } as Drawn, rasters)).toEqual({ type: 'image', src: 'data:image/png;base64,QQ==', alt: 'SVG' });
    const failing = new SvgRasters(() => Promise.resolve(undefined));
    shownAs(svg, failing);
    await new Promise((r) => setTimeout(r, 0));
    expect(shownAs(svg, failing)).toEqual({ type: 'box', label: 'Picture (kept, not drawn: the SVG could not be painted)', alt: 'SVG' });
    const box: Drawn = { type: 'box', label: 'x', alt: '' };
    expect(shownAs(box, rasters)).toBe(box);
  });
});

describe('cropStyle', () => {
  it('fills the box with an image that is not cropped, and scales and shifts one that is so only what is left shows', () => {
    expect(cropStyle(undefined)).toEqual({ width: '100%', height: '100%' });
    const s = cropStyle({ l: 0.1, t: 0.2, r: 0.1, b: 0.05 });
    expect(s.position).toBe('absolute');
    expect(parseFloat(s.width)).toBeCloseTo(125);
    expect(parseFloat(s.height)).toBeCloseTo(133.333, 2);
    expect(parseFloat(s.left)).toBeCloseTo(-12.5);
    expect(parseFloat(s.top)).toBeCloseTo(-26.667, 2);
  });
});
