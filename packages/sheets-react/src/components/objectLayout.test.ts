import type { ResolvedObject, SheetObject } from '@b32nio/spindle-sheets-core';
import { EMU_PER_PX, MAX_PLACED, cropStyle, drawnAs, placeObjects, type GeometrySheet, type ObjectView } from './objectLayout';
import { ImageCache } from './objectImages';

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

    it('absolute: at its distance from the top left of the sheet, which scrolls (unless its cell is frozen), whatever the rows and columns before it are', () => {
      const r = [kept('absolute', [2, 1], [5, 4])];
      expect(rects(r)).toEqual([[100, 40, 300, 60]]);
      expect(rects([kept('absolute', [9, 9], [12, 12])], sheet({ getRowHeight: () => 50 }))).toEqual([[100, 40, 300, 60]]);
      expect(rects(r, sheet(), view({ scrollTop: 10, scrollLeft: 30 }))).toEqual([[70, 30, 300, 60]]);
      expect(rects(r, sheet(), view({ scrollTop: 10, scrollLeft: 30, frozenRows: 3, frozenCols: 2 }))).toEqual([[100, 40, 300, 60]]);
      expect(rects(r, sheet(), view({ scrollTop: 10, scrollLeft: 30, frozenRows: 2, frozenCols: 1 }))).toEqual([[70, 30, 300, 60]]);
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
    // the top corner is in the frozen rows (pinned), the bottom one is not (scrolls): the box stretches
    expect(rects(r, sheet(), view({ scrollTop: 30, frozenRows: 3 }))).toEqual([[100, 40, 300, 30]]);
    expect(rects(r, sheet(), view({ scrollLeft: 30, frozenCols: 2 }))).toEqual([[100, 40, 270, 60]]);
    expect(rects(r, sheet(), view({ scrollTop: 500 }))).toEqual([]);
    expect(rects(r, sheet(), view({ scrollLeft: 500 }))).toEqual([]);
    expect(rects(r, sheet(), view({ width: 90 }))).toEqual([]);
    expect(rects(r, sheet(), view({ height: 40 }))).toEqual([]);
  });

  it('bounds a hostile extent, an anchor far outside the sheet, and the number placed (the rest in view is counted)', () => {
    const huge = { object: obj({ anchor: { type: 'oneCell' }, size: { cx: 2_000_000_000, cy: 2_000_000_000 } }), from: { row: 0, col: 0, rowOff: 0, colOff: 0 } } as ResolvedObject;
    expect(rects([huge])).toEqual([[0, 0, 10_000, 10_000]]);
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
    expect(placeObjects(s, [two([0, 0], [1_048_575, 3])], view()).placed.map((p) => p.h)).toEqual([10_000]);
    expect(reads).toBeLessThan(1_500);
    // scrolled to it, it is drawn at the place its rows give (20 px each)
    const there = placeObjects(sheet(), last, view({ scrollTop: 1_048_574 * 20 - 100 }));
    expect(there.placed.map((p) => [p.x, p.y, p.w, p.h])).toEqual([[100, 100, 200, 20]]);
    // a row at or past the last row any object names is the end of the last (an anchor outside the sheet is nowhere)
    expect(placeObjects(sheet(), [{ ...two([0, 0], [3, 1]), to: { row: 2_000_000, col: 1, rowOff: 0, colOff: 0 } }], view()).placed.map((p) => p.h)).toEqual([10_000]);
  });

  it('puts every object where reading all the rows would, for random sizes, hidden rows, filters, scrolls and frozen rows (the rows are read lazily, and past what the first read holds)', () => {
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
      const got = placeObjects(s, objects, v, MAX_PLACED, filtered).placed.map((p) => [p.object.id, p.y, p.h]);
      const want = objects.flatMap((o) => {
        const yOf = (c: { row: number; rowOff: number }): number => start(c.row) + c.rowOff / EMU_PER_PX - (c.row < v.frozenRows ? 0 : v.scrollTop);
        const top = yOf(o.from!);
        const h = Math.min(10_000, Math.max(0, yOf(o.to!) - top));
        return h <= 0 || top + h <= 0 || top >= v.height ? [] : [[o.object.id, top, h]];
      });
      expect(got).toEqual(want);
    }
  });

  it('leaves out an object the file hides', () => {
    expect(rects([two([2, 1], [5, 4], { hidden: true }), two([2, 1], [5, 4])])).toEqual([[100, 40, 300, 60]]);
  });

  it('places nothing for an empty list', () => {
    expect(placeObjects(sheet(), [], view())).toEqual({ placed: [], omitted: 0 });
  });
});

describe('drawnAs: what an object is drawn as', () => {
  const cache = () => new ImageCache();
  const pic = (over: Partial<SheetObject> = {}): SheetObject => obj({ kind: 'image', partRefs: [{ name: 'xl/media/a.png', hash: HASH }], image: { format: 'png', shown: true }, alt: 'A red square', name: 'Picture 1', ...over });

  it('draws a picture as an image with the alternative text of the file (and its crop), reading its bytes by hash', () => {
    const drawn = drawnAs(pic({ crop: { l: 0.1, t: 0, r: 0, b: 0 } }), (hash) => (hash === HASH ? PNG : undefined), cache());
    expect(drawn).toEqual({ type: 'image', src: expect.stringMatching(/^data:image\/png;base64,/), alt: 'A red square', crop: { l: 0.1, t: 0, r: 0, b: 0 } });
    expect(drawnAs(pic({ alt: undefined }), () => PNG, cache())).toMatchObject({ alt: 'Picture 1' });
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

  it('spends a budget of data URL characters: a picture that does not fit in what is left is a placeholder with its own label, one that does takes its size from it', () => {
    const src = (drawnAs(pic(), () => PNG, cache()) as { src: string }).src;
    const budget = { left: src.length * 2 + 1 };
    expect(drawnAs(pic(), () => PNG, cache(), budget)).toMatchObject({ type: 'image' });
    expect(budget.left).toBe(src.length + 1);
    expect(drawnAs(pic(), () => PNG, cache(), budget)).toMatchObject({ type: 'image' });
    expect(budget.left).toBe(1);
    expect(drawnAs(pic({ alt: 'Third' }), () => PNG, cache(), budget)).toEqual({ type: 'box', label: 'Picture (kept, not drawn: more pictures than one view holds)', title: 'Third' });
    expect(budget.left).toBe(1);
    // exactly what is left fits
    expect(drawnAs(pic(), () => PNG, cache(), { left: src.length })).toMatchObject({ type: 'image' });
    // a placeholder costs nothing
    expect(drawnAs(obj({ kind: 'chart' }), () => undefined, cache(), budget)).toMatchObject({ type: 'box' });
    expect(budget.left).toBe(1);
  });

  it('labels every other kind as kept and not editable, with the alternative text or the name as its title', () => {
    const label = (kind: SheetObject['kind']): unknown => drawnAs(obj({ kind, alt: kind === 'chart' ? 'Sales' : undefined, name: kind === 'shape' ? 'Callout' : undefined }), () => undefined, cache());
    expect(label('chart')).toEqual({ type: 'box', label: 'Chart (kept, not editable)', title: 'Sales' });
    expect(label('shape')).toEqual({ type: 'box', label: 'Shape (kept, not editable)', title: 'Callout' });
    expect(label('textbox')).toMatchObject({ label: 'Text box (kept, not editable)', title: '' });
    expect(label('control')).toMatchObject({ label: 'Control (kept, not editable)' });
    expect(label('other')).toMatchObject({ label: 'Object (kept, not editable)' });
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
