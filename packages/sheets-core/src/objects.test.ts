import type { XlsxOpaqueObject } from '@b32nio/spindle-shared/export/xlsx';
import {
  MAX_ROOM_OBJECTS,
  MAX_SHEET_OBJECTS,
  Geometry,
  anchorObjects,
  capObjectsForRoom,
  isObjectId,
  moveObjectRowIds,
  objectItems,
  objectLabel,
  objectRange,
  objectSpansHold,
  objectsOffTheRecord,
  objectsWithBadSpans,
  patchDrawing,
  patchesFor,
  recordDrawing,
  resolveObject,
  resolveObjects,
  restCount,
  sanitizeRecordedDrawings,
  sanitizeSheetObject,
  sanitizeSheetObjects,
  type LineSizes,
  type ObjectLines,
  type ObjectPlaces,
  type SheetObject,
} from './objects';
import type { KeptHeirs } from './kept-heirs';

const HASH = 'a'.repeat(64);
const corner = (row: number, col: number, extra: Partial<SheetObject['anchor']['from']> = {}): NonNullable<SheetObject['anchor']['from']> => ({ rowId: `r${row}`, colId: `c${col}`, rowOff: 0, colOff: 0, row, col, ...extra });
const span = (start: number, end: number, tag = 'xdr:from'): { start: number; end: number; tag: string } => ({ start, end, tag });

function object(over: Partial<SheetObject> = {}): SheetObject {
  return { id: 'o00001', kind: 'shape', anchor: { type: 'twoCell', from: corner(2, 1), to: corner(5, 4) }, partRefs: [], drawing: 'xl/drawings/drawing1.xml', spans: { from: span(10, 20), to: span(30, 40, 'xdr:to') }, ...over };
}

/** A sheet whose rows and columns are at the places the maps say (a line not in the map is gone). */
type Sizes = { row?: (i: number) => number; col?: (i: number) => number };
/** The sizes of lines as `LineSizes`: the lines that are not `base` (looked for in the first `scan`) are the odd ones. */
const sizesOf = (size: ((i: number) => number) | undefined, base: number, scan: number): LineSizes => {
  const fn = size ?? (() => base);
  return { base, odd: Array.from({ length: scan }, (_, i) => i).filter((i) => fn(i) !== base), size: fn };
};
/** (rows are 20 px and columns 100 px, unless `sizes` says otherwise: 0 is hidden) */
function places(rows: Record<string, number>, cols: Record<string, number>, keptHeirs?: KeptHeirs, sizes: Sizes = {}): ObjectPlaces {
  return {
    getRowIndex: (id) => (Object.prototype.hasOwnProperty.call(rows, id) ? rows[id] : undefined),
    getColIndex: (id) => (Object.prototype.hasOwnProperty.call(cols, id) ? cols[id] : undefined),
    rows: sizesOf(sizes.row, 20, 2000),
    cols: sizesOf(sizes.col, 100, 200),
    keptHeirs,
  };
}
const identity = (rows: number[], cols: number[]): ObjectPlaces => places(Object.fromEntries(rows.map((r) => [`r${r}`, r])), Object.fromEntries(cols.map((c) => [`c${c}`, c])));

describe('sanitizeSheetObject: what a peer or a saved document may hold', () => {
  it('rebuilds a valid object of each anchor kind, field by field, with copies of the text', () => {
    const full = object({ kind: 'image', size: { cx: 5, cy: 6 }, name: 'n', alt: 'a', partRefs: [{ name: 'xl/media/a.png', hash: HASH }], image: { format: 'png', width: 3, height: 4, shown: false, why: 'size' }, crop: { l: 0.1, t: 0, r: 0.2, b: 0.3 }, anchor: { type: 'twoCell', from: corner(2, 1), to: corner(5, 4), editAs: 'oneCell' } });
    expect(sanitizeSheetObject(JSON.parse(JSON.stringify(full)))).toEqual(full);
    expect(sanitizeSheetObject({ ...JSON.parse(JSON.stringify(full)), hidden: true })?.hidden).toBe(true);
    expect(sanitizeSheetObject({ ...JSON.parse(JSON.stringify(full)), hidden: 'yes' })?.hidden).toBeUndefined();
    const one = object({ anchor: { type: 'oneCell', from: corner(0, 0) }, size: { cx: 1, cy: 1 }, spans: { from: span(1, 5) } });
    expect(sanitizeSheetObject(JSON.parse(JSON.stringify(one)))).toEqual(one);
    const abs = object({ anchor: { type: 'absolute', pos: { x: 5, y: 6 } }, size: { cx: 1, cy: 1 }, spans: {} });
    expect(sanitizeSheetObject(JSON.parse(JSON.stringify(abs)))).toEqual(abs);
  });

  it('keeps the distance of a two-cell anchor (box) when every number is a whole distance, and only on a two-cell anchor', () => {
    const box = { x: 952_508, y: 381_007, cx: 2_857_495, cy: 571_502 };
    const two = object({ anchor: { type: 'twoCell', from: corner(2, 1), to: corner(5, 4), editAs: 'absolute', box } });
    expect(sanitizeSheetObject(JSON.parse(JSON.stringify(two)))?.anchor.box).toEqual(box);
    // the most a sheet can be long (a million rows of 409 points) is allowed, a little more is not
    expect(sanitizeSheetObject({ ...two, anchor: { ...two.anchor, box: { ...box, y: 6_000_000_000_000 } } })?.anchor.box?.y).toBe(6_000_000_000_000);
    // a position before the edge of the sheet is a signed distance (a picture can start before its cell)
    expect(sanitizeSheetObject({ ...two, anchor: { ...two.anchor, box: { ...box, x: -1, y: -5 } } })?.anchor.box).toMatchObject({ x: -1, y: -5 });
    expect(sanitizeSheetObject({ ...object(), anchor: { type: 'absolute', pos: { x: -1, y: -2 } }, size: { cx: 1, cy: 1 } })?.anchor.pos).toEqual({ x: -1, y: -2 });
    for (const bad of [{ ...box, x: -6_000_000_000_001 }, { ...box, y: 6_000_000_000_001 }, { ...box, cx: 1.5 }, { ...box, cy: '5' }, { x: 1, y: 1, cx: 1 }, 'box', [], null]) {
      expect(sanitizeSheetObject({ ...two, anchor: { ...two.anchor, box: bad } })?.anchor.box).toBeUndefined();
    }
    const copy = sanitizeSheetObject({ ...two, anchor: { ...two.anchor, box: { ...box, extra: 1 } } })?.anchor.box;
    expect(copy).toEqual(box);
    const one = object({ anchor: { type: 'oneCell', from: corner(0, 0), box }, size: { cx: 1, cy: 1 }, spans: { from: span(1, 5) } });
    expect(sanitizeSheetObject(JSON.parse(JSON.stringify(one)))?.anchor.box).toBeUndefined();
  });

  it('refuses what is not an object, an id that is not a plain id, a kind or an anchor type it does not know', () => {
    for (const v of [undefined, null, 5, 'x', [], true]) expect(sanitizeSheetObject(v)).toBeUndefined();
    for (const id of ['__proto__', 'constructor', 'prototype', '', 'a b', 'o'.repeat(33), 5, null]) expect(sanitizeSheetObject({ ...object(), id })).toBeUndefined();
    expect(sanitizeSheetObject({ ...object(), kind: 'macro' })).toBeUndefined();
    expect(sanitizeSheetObject({ ...object(), kind: 5 })).toBeUndefined();
    expect(sanitizeSheetObject({ ...object(), anchor: { ...object().anchor, type: 'floating' } })).toBeUndefined();
    expect(sanitizeSheetObject({ ...object(), anchor: 'x' })).toBeUndefined();
    expect(sanitizeSheetObject({ ...object(), anchor: [] })).toBeUndefined();
    expect(sanitizeSheetObject({ ...object(), drawing: '' })).toBeUndefined();
    expect(sanitizeSheetObject({ ...object(), drawing: 'x'.repeat(261) })).toBeUndefined();
    expect(sanitizeSheetObject({ ...object(), spans: null })).toBeUndefined();
  });

  it('refuses an anchor that lacks what its kind needs or has a corner or a span that is not valid', () => {
    const base = object();
    expect(sanitizeSheetObject({ ...base, anchor: { type: 'oneCell', from: base.anchor.from } })).toBeUndefined();
    expect(sanitizeSheetObject({ ...base, anchor: { type: 'oneCell' }, size: { cx: 1, cy: 1 } })).toBeUndefined();
    expect(sanitizeSheetObject({ ...base, anchor: { type: 'twoCell', from: base.anchor.from } })).toBeUndefined();
    expect(sanitizeSheetObject({ ...base, anchor: { type: 'twoCell', to: base.anchor.to } })).toBeUndefined();
    expect(sanitizeSheetObject({ ...base, anchor: { type: 'absolute', pos: { x: 1, y: 2 } } })).toBeUndefined();
    expect(sanitizeSheetObject({ ...base, anchor: { type: 'absolute' }, size: { cx: 1, cy: 1 } })).toBeUndefined();
    expect(sanitizeSheetObject({ ...base, anchor: { type: 'absolute', pos: { x: -2147483649, y: 2 } }, size: { cx: 1, cy: 1 } })).toBeUndefined();
    const bad = (c: Record<string, unknown>) => sanitizeSheetObject({ ...base, anchor: { type: 'twoCell', from: { ...base.anchor.from, ...c }, to: base.anchor.to } });
    for (const c of [{ rowId: '__proto__' }, { colId: '' }, { rowOff: -2147483649 }, { colOff: 2147483648 }, { row: 1048576 }, { col: 16384 }, { row: 1.5 }, { col: '2' }]) expect(bad(c)).toBeUndefined();
    expect(sanitizeSheetObject({ ...base, anchor: { type: 'twoCell', from: 'x', to: base.anchor.to } })).toBeUndefined();
    for (const s of [undefined, null, { start: 1, end: 1, tag: 'a' }, { start: 5, end: 3, tag: 'a' }, { start: -1, end: 3, tag: 'a' }, { start: 1, end: 3, tag: '1a' }, { start: 1, end: 3, tag: 'a b' }, { start: 1, end: 3, tag: 5 }, { start: 1, end: 3, tag: 'a:b:c' }, { start: 1, end: 3, tag: 'x'.repeat(70) }, { start: 1, end: 3, tag: 'xdr:graphicFrame' }, { start: 1, end: 3, tag: 'xdr:twoCellAnchor' }, { start: 1, end: 3, tag: 'xdr:fromx' }, { start: 1, end: 3, tag: ':from' }]) {
      expect(sanitizeSheetObject({ ...base, spans: { from: s, to: base.spans.to } })).toBeUndefined();
      expect(sanitizeSheetObject({ ...base, spans: { from: base.spans.from, to: s } })).toBeUndefined();
    }
  });

  it('takes only a corner element for a span, and the right one for each corner: from for the top left, to for the bottom right, with any prefix or none', () => {
    const base = object();
    const tagged = (from: string, to: string): unknown => sanitizeSheetObject({ ...base, spans: { from: { ...(base.spans.from as object), tag: from }, to: { ...(base.spans.to as object), tag: to } } });
    expect(tagged('xdr:from', 'xdr:to')).toBeDefined();
    expect(tagged('from', 'to')).toBeDefined();
    expect(tagged('a.b-c:from', '_p:to')).toBeDefined();
    // (a span for one corner that names the other, or an element that is not a corner)
    expect(tagged('xdr:to', 'xdr:to')).toBeUndefined();
    expect(tagged('xdr:from', 'xdr:from')).toBeUndefined();
    expect(tagged('xdr:from', 'xdr:graphicFrame')).toBeUndefined();
    expect(tagged('xdr:sp', 'xdr:to')).toBeUndefined();
  });

  it('drops a field that is not valid and keeps the object: the size, the text, the parts, the picture verdict and the crop', () => {
    const o = sanitizeSheetObject({
      ...object(),
      size: { cx: -1, cy: 1 },
      name: 5,
      alt: '',
      partRefs: [{ name: 'p', hash: 'zz' }, { name: '', hash: HASH }, 7, { name: 'ok', hash: HASH }],
      image: { format: 'tga', shown: true },
      crop: { l: 0.7, t: 0, r: 0.5, b: 0 },
      anchor: { ...object().anchor, editAs: 'sideways' },
    }) as SheetObject;
    expect(o.size).toBeUndefined();
    expect(o.name).toBeUndefined();
    expect(o.alt).toBeUndefined();
    expect(o.partRefs).toEqual([{ name: 'ok', hash: HASH }]);
    expect(o.image).toBeUndefined();
    expect(o.crop).toBeUndefined();
    expect(o.anchor.editAs).toBeUndefined();
    expect(sanitizeSheetObject({ ...object(), partRefs: 'x' })?.partRefs).toEqual([]);
    expect(sanitizeSheetObject({ ...object(), partRefs: Array.from({ length: 20 }, (_, i) => ({ name: `p${i}`, hash: HASH })) })?.partRefs).toHaveLength(8);
  });

  it('keeps the verdict of a picture only with valid fields, and a crop only when every edge is a fraction and something is left', () => {
    expect(sanitizeSheetObject({ ...object(), image: { format: 'png', shown: true, width: 1, height: 1 } })?.image).toEqual({ format: 'png', shown: true, width: 1, height: 1 });
    expect(sanitizeSheetObject({ ...object(), image: { format: 'png', shown: true, width: 1 } })?.image).toEqual({ format: 'png', shown: true });
    expect(sanitizeSheetObject({ ...object(), image: { format: 'png', shown: 'yes' } })?.image).toBeUndefined();
    expect(sanitizeSheetObject({ ...object(), image: { format: 'png', shown: false, why: 'dunno' } })?.image).toEqual({ format: 'png', shown: false });
    for (const crop of [{ l: -0.1, t: 0, r: 0, b: 0 }, { l: 2, t: 0, r: 0, b: 0 }, { l: NaN, t: 0, r: 0, b: 0 }, { l: 0, t: 0, r: 0 }, { l: 0, t: 0.6, r: 0, b: 0.4 }, 'x']) expect(sanitizeSheetObject({ ...object(), crop })?.crop).toBeUndefined();
    expect(sanitizeSheetObject({ ...object(), crop: { l: 0, t: 0.5, r: 0, b: 0.4 } })?.crop).toEqual({ l: 0, t: 0.5, r: 0, b: 0.4 });
  });

  it('never hands on the peer’s own strings or objects (a copy of each, and unknown keys are gone)', () => {
    const peer = { ...JSON.parse(JSON.stringify(object({ name: 'n' }))), extra: { __proto__: { polluted: true } }, __proto__x: 1 };
    const clean = sanitizeSheetObject(peer) as SheetObject;
    expect(clean).not.toBe(peer);
    expect(Object.keys(clean).sort()).toEqual(['anchor', 'drawing', 'id', 'kind', 'name', 'partRefs', 'spans']);
    expect(clean.anchor.from).not.toBe(peer.anchor.from);
    expect(({} as Record<string, unknown>).polluted).toBeUndefined();
  });

  it('knows a plain id from a name that is special on an object', () => {
    for (const id of ['o00001', 'a-b_c', 'A1']) expect(isObjectId(id)).toBe(true);
    for (const id of ['__proto__', 'constructor', 'prototype', '', 'a.b', 'a/b', 5, undefined]) expect(isObjectId(id)).toBe(false);
  });
});

describe('sanitizeSheetObjects and restCount', () => {
  it('keeps each valid object once (the first of an id), skips the others, bounds the count and answers undefined for none', () => {
    const a = object({ id: 'o00001' });
    const list = sanitizeSheetObjects([a, 'x', { ...a, kind: 'chart' }, object({ id: 'o00002' })]) as SheetObject[];
    expect(list.map((o) => [o.id, o.kind])).toEqual([['o00001', 'shape'], ['o00002', 'shape']]);
    expect(sanitizeSheetObjects([])).toBeUndefined();
    expect(sanitizeSheetObjects(['x'])).toBeUndefined();
    expect(sanitizeSheetObjects('x')).toBeUndefined();
    expect(sanitizeSheetObjects(undefined)).toBeUndefined();
    const many = Array.from({ length: MAX_SHEET_OBJECTS + 5 }, (_, i) => object({ id: `o${i}` }));
    expect(sanitizeSheetObjects(many)).toHaveLength(MAX_SHEET_OBJECTS);
  });

  it('takes a whole number from zero (read, nothing left over) and below a bound as a count of anchors', () => {
    expect(restCount(3)).toBe(3);
    expect(restCount(0)).toBe(0);
    for (const v of [-1, -0.5, 1.5, '3', null, undefined, NaN, Infinity, 1e9]) expect(restCount(v)).toBeUndefined();
  });
});

describe('anchorObjects: a reader’s objects anchored by stable ids', () => {
  const lines = (sizes: Sizes = {}): ObjectLines => ({ ensureRowId: (n) => `R${n}`, ensureColId: (n) => `C${n}`, rows: sizesOf(sizes.row, 20, 2000), cols: sizesOf(sizes.col, 100, 200) });
  const raw = (over: Partial<XlsxOpaqueObject> = {}): XlsxOpaqueObject => ({
    kind: 'image',
    anchor: 'twoCell',
    from: { col: 1, row: 2, colOff: 3, rowOff: 4 },
    to: { col: 4, row: 5, colOff: 0, rowOff: 0 },
    editAs: 'oneCell',
    size: { cx: 9, cy: 8 },
    name: 'Logo',
    alt: 'Our logo',
    drawing: 'xl/drawings/drawing1.xml',
    parts: ['xl/media/a.png'],
    image: { format: 'png', width: 2, height: 3, shown: true },
    crop: { l: 0.1, t: 0, r: 0, b: 0 },
    spans: { from: span(10, 20), to: span(30, 40, 'xdr:to') },
    ...over,
  });

  it('gives each object a zero-padded id in drawing order, the ids of its corners, and the kept parts it names by hash', () => {
    const list = anchorObjects(lines(), [raw(), raw({ anchor: 'absolute', from: undefined, to: undefined, editAs: undefined, pos: { x: 1, y: 2 }, spans: {}, parts: [] })], new Map([['xl/media/a.png', HASH]]));
    expect(list.map((o) => o.id)).toEqual(['o00001', 'o00002']);
    expect(list[0]).toEqual({
      id: 'o00001',
      kind: 'image',
      anchor: { type: 'twoCell', from: { rowId: 'R2', colId: 'C1', rowOff: 4, colOff: 3, row: 2, col: 1 }, to: { rowId: 'R5', colId: 'C4', rowOff: 0, colOff: 0, row: 5, col: 4 }, editAs: 'oneCell', box: { x: 952_503, y: 381_004, cx: 2_857_497, cy: 571_496 } },
      size: { cx: 9, cy: 8 },
      name: 'Logo',
      alt: 'Our logo',
      partRefs: [{ name: 'xl/media/a.png', hash: HASH }],
      image: { format: 'png', width: 2, height: 3, shown: true },
      crop: { l: 0.1, t: 0, r: 0, b: 0 },
      drawing: 'xl/drawings/drawing1.xml',
      spans: { from: span(10, 20), to: span(30, 40, 'xdr:to') },
    });
    expect(list[1].anchor).toEqual({ type: 'absolute', pos: { x: 1, y: 2 } });
    expect(list[1].size).toEqual({ cx: 9, cy: 8 });
  });

  describe('the distance of a two-cell anchor that does not follow the cells (box)', () => {
    // the file's rows are 20 px (190,500 EMU) but row 3, 60 px, and column 2 is 10 px (95,250 EMU) and column 3 hidden
    const sizes: Sizes = { row: (i) => (i === 3 ? 60 : 20), col: (i) => (i === 2 ? 10 : i === 3 ? 0 : 100) };

    it('is the top left corner and the extent in EMU, with the heights and widths the file gave (a hidden line counts for nothing)', () => {
      const [o] = anchorObjects(lines(sizes), [raw({ editAs: 'oneCell' })], new Map());
      // from row 2 + 4 EMU and column 1 + 3; to row 5 and column 4: rows 2, 3 and 4 are 20 + 60 + 20 px, columns 1, 2 and 3 are 100 + 10 + 0 px
      expect(o.anchor.box).toEqual({ x: 100 * 9525 + 3, y: 2 * 20 * 9525 + 4, cx: 110 * 9525 - 3, cy: 100 * 9525 - 4 });
    });

    it('is made for oneCell and absolute only, on a two-cell anchor', () => {
      const [absolute, two, plain, one] = anchorObjects(lines(), [raw({ editAs: 'absolute' }), raw({ editAs: 'twoCell' }), raw({ editAs: undefined }), raw({ anchor: 'oneCell', to: undefined, editAs: 'oneCell' })], new Map());
      expect(absolute.anchor.box).toBeDefined();
      expect(two.anchor.box).toBeUndefined();
      expect(plain.anchor.box).toBeUndefined();
      expect(one.anchor.box).toBeUndefined();
    });

    it('has no negative extent: a bottom corner earlier in its cell than the top one is an extent of 0', () => {
      const [o] = anchorObjects(lines(), [raw({ editAs: 'oneCell', from: { col: 1, row: 2, colOff: 500, rowOff: 500 }, to: { col: 1, row: 2, colOff: 1, rowOff: 1 } })], new Map());
      expect(o.anchor.box).toMatchObject({ cx: 0, cy: 0 });
    });
  });

  it('does not name a part that was not kept, and a picture without its part is a placeholder; other kinds and optional fields are left out when the file has none', () => {
    const [picture] = anchorObjects(lines(), [raw()], new Map());
    expect(picture.partRefs).toEqual([]);
    expect(picture.image).toEqual({ format: 'png', width: 2, height: 3, shown: false, why: 'missing' });
    expect(anchorObjects(lines(), [raw({ hidden: true })], new Map())[0].hidden).toBe(true);
    const [plain] = anchorObjects(lines(), [raw({ kind: 'shape', parts: [], image: undefined, crop: undefined, name: undefined, alt: undefined, size: undefined, editAs: undefined, to: undefined, anchor: 'oneCell', spans: { from: span(1, 2) } })], new Map());
    expect(plain.image).toBeUndefined();
    expect(Object.keys(plain).sort()).toEqual(['anchor', 'drawing', 'id', 'kind', 'partRefs', 'spans']);
    expect(plain.anchor.to).toBeUndefined();
    const [chart] = anchorObjects(lines(), [raw({ kind: 'chart', image: undefined, parts: ['xl/charts/chart1.xml'] })], new Map([['xl/charts/chart1.xml', HASH]]));
    expect(chart.partRefs).toEqual([{ name: 'xl/charts/chart1.xml', hash: HASH }]);
    const [hidden] = anchorObjects(lines(), [raw({ image: { format: 'emf', shown: false, why: 'format' } })], new Map());
    expect(hidden.image).toEqual({ format: 'emf', shown: false, why: 'format' });
  });
});

describe('resolveObject: where an object is now, from the order maps and the heirs of deleted corners', () => {
  it('is at the cells its corners are at, with the offsets the file gave them; a line that moved moves the object; an absolute anchor does not move', () => {
    const o = object({ anchor: { type: 'twoCell', from: corner(2, 1, { rowOff: 7, colOff: 8 }), to: corner(5, 4, { rowOff: 9 }) } });
    expect(resolveObject(identity([2, 5], [1, 4]), o)).toEqual({ object: o, from: { row: 2, col: 1, rowOff: 7, colOff: 8 }, to: { row: 5, col: 4, rowOff: 9, colOff: 0 } });
    // two rows inserted before row 2 and a column before column 1
    expect(resolveObject(places({ r2: 4, r5: 7 }, { c1: 2, c4: 5 }), o)).toMatchObject({ from: { row: 4, col: 2 }, to: { row: 7, col: 5 } });
    // a row inserted inside it makes it taller
    expect(resolveObject(places({ r2: 2, r5: 6 }, { c1: 1, c4: 4 }), o)).toMatchObject({ from: { row: 2 }, to: { row: 6 } });
    const abs = object({ anchor: { type: 'absolute', pos: { x: 1, y: 1 } }, spans: {} });
    expect(resolveObject(places({}, {}), abs)).toEqual({ object: abs });
    const one = object({ anchor: { type: 'oneCell', from: corner(3, 3) }, spans: { from: span(1, 5) } });
    expect(resolveObject(places({ r3: 9 }, { c3: 2 }), one)).toEqual({ object: one, from: { row: 9, col: 2, rowOff: 0, colOff: 0 } });
  });

  it('moves a deleted corner onto its heir (a top or left corner down or right, a bottom or right one up or left) with the offset into the cell at 0', () => {
    const o = object({ anchor: { type: 'twoCell', from: corner(2, 1, { rowOff: 7, colOff: 8 }), to: corner(5, 4, { rowOff: 9, colOff: 3 }) } });
    const heirs: KeptHeirs = new Map([['r:r2', { a: ['r3'], b: ['r1'] }], ['r:r5', { a: ['r6'], b: ['r4'] }], ['c:c4', { a: ['c5'], b: ['c3'] }]]);
    // rows 2 and 5 deleted: the top moves to row 3 (now at index 2), the bottom up to row 4 (now at index 3)
    const r = resolveObject(places({ r3: 2, r4: 3, r1: 1 }, { c1: 1, c3: 3 }, heirs), o);
    expect(r.stays).toBeUndefined();
    expect(r.from).toEqual({ row: 2, col: 1, rowOff: 0, colOff: 8 });
    expect(r.to).toEqual({ row: 3, col: 3, rowOff: 0, colOff: 0 });
  });

  it('stays where the file had it, and says why, when nothing is left between its corners or its lines have nowhere to be', () => {
    const o = object();
    const heirs: KeptHeirs = new Map([['r:r2', { a: ['r6'] }], ['r:r5', { b: ['r1'] }]]);
    // every row it covered was deleted: the top corner moves past the bottom one
    const gone = resolveObject(places({ r6: 2, r1: 1 }, { c1: 1, c4: 4 }, heirs), o);
    expect(gone.stays).toBe('deleted');
    expect(gone.from).toEqual({ row: 2, col: 1, rowOff: 0, colOff: 0 });
    expect(gone.to).toEqual({ row: 5, col: 4, rowOff: 0, colOff: 0 });
    // a corner with no heir that stays
    expect(resolveObject(places({}, { c1: 1, c4: 4 }, new Map([['r:r2', { a: ['x'] }]])), o).stays).toBe('deleted');
    // columns: left past right
    expect(resolveObject(places({ r2: 2, r5: 5, c9: 9 }, { c9: 1 }, new Map([['c:c1', { a: ['c9'] }]])), o).stays).toBe('deleted');
    // no heir at all and the lines are not in the maps: two peers changed the same place at once
    expect(resolveObject(places({}, {}), o).stays).toBe('absent');
    // a one-cell anchor whose line has nothing to move to
    const one = object({ anchor: { type: 'oneCell', from: corner(3, 3) }, spans: { from: span(1, 5) } });
    expect(resolveObject(places({}, { c3: 3 }, new Map([['r:r3', { b: ['r1'] }]])), one)).toMatchObject({ stays: 'deleted', from: { row: 3, col: 3 } });
    // the heirs of another corner do not make this one deleted
    expect(resolveObject(places({}, {}, new Map([['r:other', { a: ['x'] }]])), o).stays).toBe('absent');
    expect(resolveObject(places({}, {}, new Map([['c:c4', { a: ['x'] }]])), o).stays).toBe('deleted');
    expect(resolveObject(places({}, {}, new Map([['c:c1', { a: ['x'] }]])), o).stays).toBe('deleted');
    expect(resolveObject(places({}, {}, new Map([['r:r5', { a: ['x'] }]])), o).stays).toBe('deleted');
  });

  describe('a two-cell anchor says what a change of the cells does to it (editAs, ECMA-376 ST_EditAs)', () => {
    /** The distance of a place in a line (EMU), summed one line at a time: the oracle for the distances the code reads. */
    const dist = (size: (i: number) => number, line: number, off: number): number => {
      let at = 0;
      for (let i = 0; i < line; i++) at += Math.round(size(i) * 9525);
      return at + off;
    };
    const fileSizes: Required<Sizes> = { row: () => 20, col: () => 100 };
    // the object is at rows 2 to 5 and columns 1 to 4, with offsets into its first and last cells; its box is the distance it had in the file
    const anchored = (editAs: 'twoCell' | 'oneCell' | 'absolute' | undefined, over: { from?: Partial<NonNullable<SheetObject['anchor']['from']>>; to?: Partial<NonNullable<SheetObject['anchor']['to']>>; box?: boolean; sizes?: Sizes } = {}): SheetObject => {
      const from = corner(2, 1, { rowOff: 7, colOff: 8, ...over.from });
      const to = corner(5, 4, { rowOff: 9, colOff: 3, ...over.to });
      const rows = over.sizes?.row ?? fileSizes.row;
      const cols = over.sizes?.col ?? fileSizes.col;
      const x = dist(cols, from.col, from.colOff);
      const y = dist(rows, from.row, from.rowOff);
      return object({ anchor: { type: 'twoCell', from, to, ...(editAs ? { editAs } : {}), ...(over.box === false ? {} : { box: { x, y, cx: dist(cols, to.col, to.colOff) - x, cy: dist(rows, to.row, to.rowOff) - y } }) } });
    };
    // two rows inserted before row 3, inside the object (its rows are 2 to 5), and a column inserted before column 2, inside it (columns 1 to 4)
    const inside = places({ r2: 2, r5: 7 }, { c1: 1, c4: 5 });
    // two rows and a column inserted above and before it
    const before = places({ r2: 4, r5: 7 }, { c1: 2, c4: 5 });
    const same = places({ r2: 2, r5: 5 }, { c1: 1, c4: 4 });
    /** `same` with other heights and widths. */
    const sized = (sizes: Sizes): ObjectPlaces => places({ r2: 2, r5: 5 }, { c1: 1, c4: 4 }, undefined, sizes);

    it('moves and sizes with the cells by default and for twoCell (an insert inside makes it bigger, a resize inside makes it bigger with the cells)', () => {
      for (const editAs of [undefined, 'twoCell'] as const) {
        expect(resolveObject(inside, anchored(editAs))).toMatchObject({ from: { row: 2, col: 1 }, to: { row: 7, col: 5 } });
        expect(resolveObject(before, anchored(editAs))).toMatchObject({ from: { row: 4, col: 2 }, to: { row: 7, col: 5 } });
        // its cells do not change with a height or a width: it is at the same cells, and the cells are taller and wider
        expect(resolveObject(sized({ row: (i) => (i === 3 ? 60 : 20), col: (i) => (i === 2 ? 10 : 100) }), anchored(editAs))).toMatchObject({ from: { row: 2, col: 1, rowOff: 7, colOff: 8 }, to: { row: 5, col: 4, rowOff: 9, colOff: 3 } });
      }
    });

    it('is twoCell when it has no box to keep (a peer’s anchor that has none), whatever editAs says', () => {
      for (const editAs of ['oneCell', 'absolute'] as const) {
        expect(resolveObject(inside, anchored(editAs, { box: false }))).toMatchObject({ from: { row: 2, col: 1 }, to: { row: 7, col: 5 } });
      }
    });

    describe('oneCell: moves with its top left cell and keeps its size (the distance the file gave) whatever is inserted, deleted or resized', () => {
      it('is at the corners of the file when nothing changed, offsets and all, even when an offset is more than its cell is long', () => {
        const o = anchored('oneCell');
        expect(resolveObject(same, o)).toEqual({ object: o, from: { row: 2, col: 1, rowOff: 7, colOff: 8 }, to: { row: 5, col: 4, rowOff: 9, colOff: 3 } });
        const long = anchored('oneCell', { to: { rowOff: 999_999, colOff: 999_999 } });
        expect(resolveObject(same, long)).toMatchObject({ to: { row: 5, col: 4, rowOff: 999_999, colOff: 999_999 } });
        expect(patchesFor(resolveObject(same, long))).toEqual([]);
      });

      it('an insert or a delete inside it does not resize it: the same rows and columns of the same sizes are under it', () => {
        const o = anchored('oneCell');
        expect(resolveObject(inside, o)).toEqual({ object: o, from: { row: 2, col: 1, rowOff: 7, colOff: 8 }, to: { row: 5, col: 4, rowOff: 9, colOff: 3 } });
        // a row of it deleted (row 3 is not in the maps), the rows of the others are what is left
        expect(resolveObject(places({ r2: 2, r5: 4 }, { c1: 1, c4: 3 }), o)).toMatchObject({ from: { row: 2, col: 1 }, to: { row: 5, col: 4 } });
      });

      it('moves, three rows tall and three columns wide as before, when rows and columns are inserted above and before it', () => {
        expect(resolveObject(before, anchored('oneCell'))).toMatchObject({ from: { row: 4, col: 2, rowOff: 7, colOff: 8 }, to: { row: 7, col: 5, rowOff: 9, colOff: 3 } });
      });

      it('a covered row made taller does not make it taller: its bottom corner is in the row the same distance on', () => {
        // row 3 is 60 px: rows 2, 3 and 4 are 20, 60 and 20 px, and the object's 571,502 EMU from 7 EMU into row 2 end 381,009 EMU into row 3
        const r = resolveObject(sized({ row: (i) => (i === 3 ? 60 : 20) }), anchored('oneCell'));
        expect(r).toMatchObject({ from: { row: 2, rowOff: 7 }, to: { row: 3, rowOff: 381_009, col: 4, colOff: 3 } });
        // the twoCell object is the one that grows with it
        expect(resolveObject(sized({ row: (i) => (i === 3 ? 60 : 20) }), anchored('twoCell'))).toMatchObject({ to: { row: 5, rowOff: 9 } });
        // a covered row made shorter: it ends further down, in a row after the one it ended in
        expect(resolveObject(sized({ row: (i) => (i === 3 ? 10 : 20) }), anchored('oneCell'))).toMatchObject({ to: { row: 5, rowOff: 9 + 9525 * 10 } });
      });

      it('a covered column made wider does not make it wider, and one made narrower does not make it narrower', () => {
        expect(resolveObject(sized({ col: (i) => (i === 2 ? 200 : 100) }), anchored('oneCell'))).toMatchObject({ from: { col: 1, colOff: 8 }, to: { col: 3, colOff: 3, row: 5 } });
        expect(resolveObject(sized({ col: (i) => (i === 2 ? 10 : 100) }), anchored('oneCell'))).toMatchObject({ to: { col: 4, colOff: 3 + 90 * 9525 } });
      });

      it('rows and columns resized above or before it move it, and its size stays', () => {
        // row 0 is 40 px: it is at the same cells and ends in the same cell; row 2, its own first row, 40 px: it ends two rows sooner in the cells, as the same distance is 20 px less of rows
        expect(resolveObject(sized({ row: (i) => (i === 0 ? 40 : 20) }), anchored('oneCell'))).toMatchObject({ from: { row: 2, rowOff: 7 }, to: { row: 5, rowOff: 9 } });
        expect(resolveObject(sized({ row: (i) => (i === 2 ? 40 : 20) }), anchored('oneCell'))).toMatchObject({ from: { row: 2 }, to: { row: 4, rowOff: 9 } });
      });

      it('a hidden row it covers counts for nothing: it keeps its size in the rows that show, so it ends in a row further on; and a hidden column the same', () => {
        expect(resolveObject(sized({ row: (i) => (i === 3 ? 0 : 20) }), anchored('oneCell'))).toMatchObject({ to: { row: 6, rowOff: 9 } });
        expect(resolveObject(sized({ col: (i) => (i === 2 ? 0 : 100) }), anchored('oneCell'))).toMatchObject({ to: { col: 5, colOff: 3 } });
      });

      it('ends in a visible line: a bottom corner that falls where a hidden row begins and ends is in the row after it', () => {
        // rows 3 and 4 hidden: the 571,502 EMU from 7 EMU into row 2 end in the third row that shows after it, row 7
        expect(resolveObject(sized({ row: (i) => (i === 3 || i === 4 ? 0 : 20) }), anchored('oneCell'))).toMatchObject({ to: { row: 7, rowOff: 9 } });
        // an object one row tall, from the top of row 2, ends where row 3 (hidden) begins and where row 4 begins: row 4, at 0 (the corner the file gave is another place)
        const o = anchored('oneCell', { from: { rowOff: 0 } });
        const one = { ...o, anchor: { ...o.anchor, box: { ...(o.anchor.box as NonNullable<typeof o.anchor.box>), cy: 190_500 } } };
        expect(resolveObject(sized({ row: (i) => (i === 3 ? 0 : 20) }), one)).toMatchObject({ from: { row: 2, rowOff: 0 }, to: { row: 4, rowOff: 0 } });
      });

      it('past the last row or column of a sheet it stays where the file had it, told as limit (a corner is never written past the last row or column)', () => {
        const object = anchored('oneCell');
        const edge = resolveObject(places({ r2: 1_048_574, r5: 1_048_575 }, { c1: 16_383, c4: 16_383 }), object);
        expect(edge).toMatchObject({ stays: 'limit', from: { row: object.anchor.from?.row, col: object.anchor.from?.col }, to: { row: object.anchor.to?.row, col: object.anchor.to?.col } });
      });

      it('a deleted top corner moves onto its heir (offset 0) and the extent follows it; a deleted bottom corner changes nothing', () => {
        const heirs: KeptHeirs = new Map([['r:r2', { a: ['r3'], b: ['r1'] }], ['r:r5', { a: ['r6'], b: ['r4'] }]]);
        const r = resolveObject(places({ r3: 2, r4: 3, r1: 1 }, { c1: 1, c4: 4 }, heirs), anchored('oneCell'));
        expect(r.stays).toBeUndefined();
        expect(r.from).toEqual({ row: 2, col: 1, rowOff: 0, colOff: 8 });
        // (its 571,502 EMU from the top of row 2: 2 EMU into row 5)
        expect(r.to).toEqual({ row: 5, col: 4, rowOff: 2, colOff: 3 });
      });

      it('when every row it covered is deleted it is at its heir (the first row after them), at its size, told as moved, and it follows what is inserted there later (it does not stay at the cells of the file)', () => {
        // rows 2 to 5 of the file deleted: the top corner's heir is the row now at 2 (r6), the bottom corner's the row before them (r1)
        const heirs: KeptHeirs = new Map([['r:r2', { a: ['r6'] }], ['r:r5', { b: ['r1'] }]]);
        const o = anchored('oneCell');
        const r = resolveObject(places({ r6: 2, r1: 1 }, { c1: 1, c4: 4 }, heirs), o);
        expect(r.stays).toBeUndefined();
        expect(r.moved).toBe('deleted');
        // (the offset into the cell it was in is gone with the cell; the size is the file's: 571,502 EMU tall is 3 rows less 2 EMU of 190,500, the bottom corner is 2 EMU into the third row after the heir)
        expect(r.from).toEqual({ row: 2, col: 1, rowOff: 0, colOff: 8 });
        expect(r.to).toEqual({ row: 5, col: 4, rowOff: 2, colOff: 3 });
        // two rows are inserted above it: the heir is two rows down, and the object with it, at the same size
        const later = resolveObject(places({ r6: 4, r1: 1 }, { c1: 1, c4: 4 }, heirs), o);
        expect(later.moved).toBe('deleted');
        expect(later.from).toEqual({ row: 4, col: 1, rowOff: 0, colOff: 8 });
        expect(later.to).toEqual({ row: 7, col: 4, rowOff: 2, colOff: 3 });
        // rows of another size under it do not change the size
        expect(resolveObject(places({ r6: 2, r1: 1 }, { c1: 1, c4: 4 }, heirs, { row: (i) => (i === 3 ? 60 : 20) }), o).to).toMatchObject({ row: 3, rowOff: 381_002 });
      });

      it('a one-cell anchor whose row or column was deleted is at its heir, told as moved; one whose corner is where it was is not told', () => {
        const heirs: KeptHeirs = new Map([['r:r2', { a: ['r6'] }]]);
        const one = object({ anchor: { type: 'oneCell', from: corner(2, 1) }, size: { cx: 100, cy: 100 }, spans: { from: span(10, 20) } });
        expect(resolveObject(places({ r6: 3 }, { c1: 1 }, heirs), one)).toMatchObject({ moved: 'deleted', from: { row: 3, col: 1, rowOff: 0 } });
        const colHeirs: KeptHeirs = new Map([['c:c1', { a: ['c7'] }]]);
        expect(resolveObject(places({ r2: 2 }, { c7: 5 }, colHeirs), one)).toMatchObject({ moved: 'deleted', from: { row: 2, col: 5, colOff: 0 } });
        expect(resolveObject(places({ r2: 2 }, { c1: 1 }), one).moved).toBeUndefined();
      });

      it('a top corner that was deleted with the bottom corner still there is moved to its heir without being told (the cells it covers are not all gone)', () => {
        const heirs: KeptHeirs = new Map([['r:r2', { a: ['r3'] }]]);
        const r = resolveObject(places({ r3: 2, r5: 5 }, { c1: 1, c4: 4 }, heirs), anchored('oneCell'));
        expect(r.moved).toBeUndefined();
        expect(r.stays).toBeUndefined();
        expect(r.from).toMatchObject({ row: 2, rowOff: 0 });
      });

      it('has nowhere to be when its top left cell has no heir either (two peers changed the same place at once): it stays where the file had it, told as absent', () => {
        const r = resolveObject(places({ r5: 5 }, { c1: 1, c4: 4 }), anchored('oneCell'));
        expect(r).toMatchObject({ stays: 'absent', from: { row: 2, col: 1 }, to: { row: 5, col: 4 } });
        expect(r.moved).toBeUndefined();
      });

      it('a two-cell anchor that follows its cells (twoCell) still stays where the file had it when every row it covered is deleted', () => {
        const heirs: KeptHeirs = new Map([['r:r2', { a: ['r6'] }], ['r:r5', { b: ['r1'] }]]);
        expect(resolveObject(places({ r6: 2, r1: 1 }, { c1: 1, c4: 4 }, heirs), anchored('twoCell'))).toMatchObject({ stays: 'deleted', from: { row: 2, col: 1 }, to: { row: 5, col: 4 } });
      });
    });

    describe('absolute: is at its distance from the top left of the sheet whatever is inserted, deleted or resized above or before it', () => {
      it('is at the corners of the file when nothing changed (offsets and all), and the order maps do not matter', () => {
        const o = anchored('absolute');
        for (const sheet of [same, places({}, {}), places({}, {}, new Map([['r:r2', { a: ['x'] }]]))]) {
          expect(resolveObject(sheet, o)).toEqual({ object: o, from: { row: 2, col: 1, rowOff: 7, colOff: 8 }, to: { row: 5, col: 4, rowOff: 9, colOff: 3 } });
        }
        // rows and columns inserted or deleted that leave every row the size it was: the same distance is the same cell
        expect(resolveObject(before, o)).toMatchObject({ from: { row: 2, col: 1 }, to: { row: 5, col: 4 } });
        const long = anchored('absolute', { from: { rowOff: 999_999 }, to: { colOff: 999_999 } });
        expect(resolveObject(same, long)).toMatchObject({ from: { row: 2, rowOff: 999_999 }, to: { col: 4, colOff: 999_999 } });
        expect(patchesFor(resolveObject(same, long))).toEqual([]);
        expect(patchesFor(resolveObject(before, o))).toEqual([]);
      });

      it('a row made taller above it moves it to the cells at its distance (and a row made shorter, the other way); a covered row resized resizes the cells it covers, not it', () => {
        const taller = resolveObject(sized({ row: (i) => (i === 0 ? 40 : 20) }), anchored('absolute'));
        expect(taller).toMatchObject({ from: { row: 1, rowOff: 7, col: 1, colOff: 8 }, to: { row: 4, rowOff: 9, col: 4, colOff: 3 } });
        const shorter = resolveObject(sized({ row: (i) => (i === 0 ? 10 : 20) }), anchored('absolute'));
        expect(shorter).toMatchObject({ from: { row: 2, rowOff: 7 + 95_250 } });
        const covered = resolveObject(sized({ row: (i) => (i === 3 ? 60 : 20) }), anchored('absolute'));
        expect(covered).toMatchObject({ from: { row: 2, rowOff: 7 }, to: { row: 3, rowOff: 381_009 } });
      });

      it('columns resized before it, and the same for a hidden row above it', () => {
        expect(resolveObject(sized({ col: (i) => (i === 0 ? 200 : 100) }), anchored('absolute'))).toMatchObject({ from: { col: 0, colOff: 952_508 }, to: { col: 3, colOff: 3 } });
        // a hidden row above: everything below moves up a row in the cells, so a distance is a row further on
        expect(resolveObject(sized({ row: (i) => (i === 0 ? 0 : 20) }), anchored('absolute'))).toMatchObject({ from: { row: 3, rowOff: 7 }, to: { row: 6, rowOff: 9 } });
      });

      it('a row deleted or inserted above it with other heights keeps its distance (the sizes are those of the rows now)', () => {
        // the file had a 60 px row 0; it was deleted, so the rows above are 20 px
        const o = anchored('absolute', { sizes: { row: (i) => (i === 0 ? 60 : 20) } });
        expect(resolveObject(same, o)).toMatchObject({ from: { row: 4, rowOff: 7 }, to: { row: 7, rowOff: 9 } });
        // (and in its own file's heights it is in its own cells)
        expect(resolveObject(sized({ row: (i) => (i === 0 ? 60 : 20) }), o)).toMatchObject({ from: { row: 2, rowOff: 7 }, to: { row: 5, rowOff: 9 } });
      });

      it('stays where the file had it, told as limit, when its distance is past the sheet', () => {
        const o = anchored('absolute', { box: false });
        const far = { ...o, anchor: { ...o.anchor, box: { x: 6_000_000_000_000, y: 6_000_000_000_000, cx: 1, cy: 1 } } };
        expect(resolveObject(same, far)).toMatchObject({ stays: 'limit', from: { row: o.anchor.from?.row, col: o.anchor.from?.col } });
      });

      it('writes nothing for an object that did not move, and the corners that did when it did', () => {
        expect(patchesFor(resolveObject(inside, anchored('absolute')))).toEqual([]);
        expect(patchesFor(resolveObject(sized({ row: (i) => (i === 0 ? 40 : 20) }), anchored('absolute'))).map((p) => p.span.tag)).toEqual(['xdr:from', 'xdr:to']);
      });
    });

    it('writes only what moved: nothing for a oneCell object inside which rows were inserted or resized, the corners of one that moved as a whole', () => {
      expect(patchesFor(resolveObject(inside, anchored('oneCell')))).toEqual([]);
      expect(patchesFor(resolveObject(inside, anchored('twoCell'))).map((p) => p.span.tag)).toEqual(['xdr:to']);
      expect(patchesFor(resolveObject(before, anchored('oneCell'))).map((p) => p.span.tag)).toEqual(['xdr:from', 'xdr:to']);
      expect(patchesFor(resolveObject(sized({ row: (i) => (i === 3 ? 60 : 20) }), anchored('oneCell'))).map((p) => p.span.tag)).toEqual(['xdr:to']);
    });

    it('is not for a one-cell or absolute anchor: editAs is only read on two corners (the picture keeps its extent and the position its place by their own anchor)', () => {
      const one = object({ anchor: { type: 'oneCell', from: corner(3, 3), editAs: 'absolute' }, spans: { from: span(1, 5) } });
      expect(resolveObject(places({ r3: 9 }, { c3: 2 }), one)).toEqual({ object: one, from: { row: 9, col: 2, rowOff: 0, colOff: 0 } });
    });
  });

  it('resolves a list in order', () => {
    const list = [object({ id: 'a' }), object({ id: 'b' })];
    expect(resolveObjects(identity([2, 5], [1, 4]), list).map((r) => r.object.id)).toEqual(['a', 'b']);
  });
});

describe('moveObjectRowIds: a sort moves the ids of rows, an object stays at its place', () => {
  it('replaces the row ids of the corners that were exchanged, keeps the others, and answers the same array when nothing moved', () => {
    const a = object({ id: 'a' });
    const b = object({ id: 'b', anchor: { type: 'oneCell', from: corner(9, 9) }, spans: { from: span(1, 5) }, size: { cx: 1, cy: 1 } });
    const list = [a, b];
    const moved = moveObjectRowIds(list, new Map([['r2', 'X'], ['r5', 'Y']]));
    expect(moved).not.toBe(list);
    expect(moved[0].anchor.from?.rowId).toBe('X');
    expect(moved[0].anchor.to?.rowId).toBe('Y');
    expect(moved[1]).toBe(b);
    expect(moveObjectRowIds(list, new Map([['nothing', 'X']]))).toBe(list);
    expect(moveObjectRowIds([object({ anchor: { type: 'absolute', pos: { x: 1, y: 1 } }, spans: {} })], new Map([['r2', 'X']]))[0].anchor.from).toBeUndefined();
    const onlyTo = moveObjectRowIds([a], new Map([['r5', 'Z']]));
    expect(onlyTo[0].anchor.from?.rowId).toBe('r2');
    expect(onlyTo[0].anchor.to?.rowId).toBe('Z');
    const onlyFrom = moveObjectRowIds([a], new Map([['r2', 'Z']]));
    expect(onlyFrom[0].anchor.to?.rowId).toBe('r5');
    expect(moveObjectRowIds([b], new Map([['r5', 'Z']]))).toEqual([b]);
  });
});

describe('patchesFor and patchDrawing: the anchor corners written where the cells are now', () => {
  const text = `<xdr:wsDr><xdr:twoCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp/></xdr:twoCellAnchor></xdr:wsDr>`;
  const fromAt = text.indexOf('<xdr:from>');
  const fromEnd = text.indexOf('</xdr:from>') + '</xdr:from>'.length;
  const toAt = text.indexOf('<xdr:to>');
  const toEnd = text.indexOf('</xdr:to>') + '</xdr:to>'.length;
  const o = object({ spans: { from: span(fromAt, fromEnd), to: span(toAt, toEnd, 'xdr:to') } });

  it('writes no patch for an object that has not moved, one that stays, or one with no corners', () => {
    expect(patchesFor(resolveObject(identity([2, 5], [1, 4]), o))).toEqual([]);
    expect(patchesFor({ object: o, stays: 'deleted', from: { row: 2, col: 1, rowOff: 0, colOff: 0 } })).toEqual([]);
    expect(patchesFor({ object: object({ anchor: { type: 'absolute', pos: { x: 1, y: 1 } }, spans: {} }) })).toEqual([]);
  });

  it('writes the corner that moved and only that one, in the prefix of the element it replaces', () => {
    const moved = patchesFor(resolveObject(places({ r2: 4, r5: 5 }, { c1: 1, c4: 4 }), o));
    expect(moved).toEqual([{ span: o.spans.from, xml: '<xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>' }]);
    const both = patchesFor(resolveObject(places({ r2: 4, r5: 7 }, { c1: 2, c4: 6 }), o));
    expect(both.map((p) => p.span.tag)).toEqual(['xdr:from', 'xdr:to']);
    expect(patchesFor({ object: o, from: { row: 2, col: 1, rowOff: 0, colOff: 0 }, to: { row: 5, col: 4, rowOff: 1, colOff: 0 } })).toHaveLength(1);
    expect(patchesFor({ object: o, from: { row: 2, col: 1, rowOff: 0, colOff: 3 }, to: { row: 5, col: 4, rowOff: 0, colOff: 0 } })).toHaveLength(1);
    const bare = object({ spans: { from: span(0, 1, 'from') } });
    expect(patchesFor({ object: bare, from: { row: 9, col: 9, rowOff: 0, colOff: 0 } })[0].xml).toBe('<from><col>9</col><colOff>0</colOff><row>9</row><rowOff>0</rowOff></from>');
    // a corner the object has no span for is not written
    expect(patchesFor({ object: object({ spans: {} }), from: { row: 9, col: 9, rowOff: 0, colOff: 0 } })).toEqual([]);
    expect(patchesFor({ object: o, from: undefined, to: undefined })).toEqual([]);
  });

  it('puts the patches in place of their spans and leaves every other character of the text', () => {
    const patches = patchesFor(resolveObject(places({ r2: 4, r5: 7 }, { c1: 2, c4: 6 }), o));
    const out = patchDrawing(text, patches);
    expect(out.skipped).toEqual([]);
    expect(out.text).toBe(text.replace('<xdr:col>1</xdr:col>', '<xdr:col>2</xdr:col>').replace('<xdr:row>2</xdr:row>', '<xdr:row>4</xdr:row>').replace('<xdr:col>4</xdr:col>', '<xdr:col>6</xdr:col>').replace('<xdr:row>5</xdr:row>', '<xdr:row>7</xdr:row>'));
    expect(patchDrawing(text, [])).toEqual({ text, skipped: [] });
  });

  it('skips a patch whose span is not the element it names in this text, or that overlaps another, and says which', () => {
    const wrong = { span: span(fromAt + 1, fromEnd), xml: '<x/>' };
    const beyond = { span: span(fromAt, text.length + 50), xml: '<x/>' };
    const otherTag = { span: span(fromAt, fromEnd, 'xdr:to'), xml: '<x/>' };
    const good = { span: o.spans.from as { start: number; end: number; tag: string }, xml: '<xdr:from/>' };
    const overlap = { span: span(fromAt, fromEnd), xml: '<xdr:from>2</xdr:from>' };
    const result = patchDrawing(text, [wrong, beyond, otherTag, good, overlap]);
    // (of two patches that overlap, neither is written: which one is right cannot be told)
    expect(result.skipped).toEqual([wrong, beyond, otherTag, good, overlap]);
    expect(result.text).toBe(text);
    // a patch that does not overlap the pair is written
    const other = { span: o.spans.to as { start: number; end: number; tag: string }, xml: '<xdr:to/>' };
    expect(patchDrawing(text, [good, overlap, other])).toEqual({ text: text.slice(0, toAt) + '<xdr:to/>' + text.slice(toEnd), skipped: [good, overlap] });
  });

  it('is one pass: a chain of 20,000 patches, each over the next, is skipped whole and the text is not copied once for each', () => {
    const one = '<xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>';
    const doc = `<w>${one}${' '.repeat(100_000)}</w>`;
    // spans that all begin in the first corner and each end one character further on: every one overlaps the next
    const chain = Array.from({ length: 20_000 }, (_, i) => ({ span: { start: 3 + (i % 5), end: 3 + one.length, tag: 'xdr:from' }, xml: '<xdr:from/>' }));
    const done = patchDrawing(doc, chain);
    expect(done.text).toBe(doc);
    expect(done.skipped).toHaveLength(20_000);
  });

  it('holds a span only when it is exactly one corner: the four numeric children, each once, in any prefix and with white space, and nothing else between the tags', () => {
    const corner = (inner: string, tag = 'xdr:from'): string => `<${tag}>${inner}</${tag}>`;
    const four = '<xdr:col>1</xdr:col><xdr:colOff>-5</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff>';
    const holds = (c: string, tag = 'xdr:from'): boolean => objectSpansHold(c, { from: { col: 1, row: 2, colOff: 0, rowOff: 0 }, spans: { from: span(0, c.length, tag) } });
    expect(holds(corner(four))).toBe(true);
    expect(holds(corner(`\n  ${four.replace(/></g, '>\n  <')}\n`))).toBe(true);
    expect(holds(corner(four.replace(/xdr:/g, 'x:'), 'x:from'), 'x:from')).toBe(true);
    // a corner with an element nested in it, one missing, one twice, a child that is not a number, a child of another name, a prefix that does not match, text between: none is a corner
    expect(holds(corner(`${four}<xdr:pic/>`))).toBe(false);
    expect(holds(corner(four.replace('<xdr:rowOff>0</xdr:rowOff>', '')))).toBe(false);
    expect(holds(corner(four.replace('<xdr:rowOff>0</xdr:rowOff>', '<xdr:col>0</xdr:col>')))).toBe(false);
    expect(holds(corner(four.replace('>1<', '>x<')))).toBe(false);
    expect(holds(corner(four.replace(/rowOff/g, 'other')))).toBe(false);
    expect(holds(corner(four.replace('</xdr:row>', '</y:row>')))).toBe(false);
    expect(holds(corner(`${four}text`))).toBe(false);
    expect(holds(corner(four.replace('xdr:colOff>-5<', 'xdr:colOff>--5<')))).toBe(false);
    // the whole of a drawing between the first corner and the last one is not a corner, nor is a corner over the length a corner can be
    const wide = `<xdr:from>${four}</xdr:from><xdr:sp/><xdr:pic/><xdr:from>${four}</xdr:from>`;
    expect(holds(wide)).toBe(false);
    expect(holds(corner(four + ' '.repeat(1100)))).toBe(false);
    expect(sanitizeSheetObject({ ...object(), spans: { from: span(0, 1025) } })?.spans.from).toBeUndefined();
  });

  it('never writes over an element that is not a corner, whatever tag a span carries and whether or not the text at it is that whole element (defence in depth after sanitising)', () => {
    const frame = '<xdr:graphicFrame><xdr:x/></xdr:graphicFrame>';
    const doc = `<xdr:wsDr>${frame}<xdr:from><xdr:col>1</xdr:col></xdr:from></xdr:wsDr>`;
    const start = doc.indexOf(frame);
    const hostile = { span: { start, end: start + frame.length, tag: 'xdr:graphicFrame' }, xml: '<xdr:graphicFrame><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:graphicFrame>' };
    expect(patchDrawing(doc, [hostile])).toEqual({ text: doc, skipped: [hostile] });
    // (and an object whose span names one is not one whose spans hold)
    expect(objectSpansHold(doc, { from: { col: 1, row: 2, colOff: 0, rowOff: 0 }, spans: { from: hostile.span } })).toBe(false);
    // the same span with a corner tag over the same text is no corner either: the text is not that element
    expect(patchDrawing(doc, [{ ...hostile, span: { ...hostile.span, tag: 'xdr:from' } }]).skipped).toHaveLength(1);
  });

  it('knows whether the spans of an object are the elements they name', () => {
    expect(objectSpansHold(text, { from: { col: 1, row: 2, colOff: 0, rowOff: 0 }, to: { col: 4, row: 5, colOff: 0, rowOff: 0 }, spans: o.spans })).toBe(true);
    expect(objectSpansHold(text, { from: { col: 1, row: 2, colOff: 0, rowOff: 0 }, spans: { from: o.spans.from } })).toBe(true);
    expect(objectSpansHold(text, { spans: {} })).toBe(true);
    expect(objectSpansHold(text, { from: { col: 1, row: 2, colOff: 0, rowOff: 0 }, spans: {} })).toBe(false);
    expect(objectSpansHold(text, { from: { col: 1, row: 2, colOff: 0, rowOff: 0 }, spans: { from: span(0, 5) } })).toBe(false);
    expect(objectSpansHold(text, { from: { col: 1, row: 2, colOff: 0, rowOff: 0 }, to: { col: 4, row: 5, colOff: 0, rowOff: 0 }, spans: { from: o.spans.from } })).toBe(false);
    expect(objectSpansHold(text, { from: { col: 1, row: 2, colOff: 0, rowOff: 0 }, to: { col: 4, row: 5, colOff: 0, rowOff: 0 }, spans: { from: o.spans.from, to: span(0, 5, 'xdr:to') } })).toBe(false);
  });
});

describe('the spans of all the objects of a drawing, looked at together', () => {
  const four = (c: number, r: number): string => `<xdr:col>${c}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${r}</xdr:row><xdr:rowOff>0</xdr:rowOff>`;
  const anchorXml = (n: number): string => `<xdr:twoCellAnchor><xdr:from>${four(n, 1)}</xdr:from><xdr:to>${four(n, 5)}</xdr:to><xdr:sp/></xdr:twoCellAnchor>`;
  const doc = `<xdr:wsDr>${anchorXml(1)}${anchorXml(2)}${anchorXml(3)}</xdr:wsDr>`;
  /** The span of the `n`th `tag` element of `doc` (0-based). */
  const spanOf = (tag: string, n: number, source = doc): { start: number; end: number; tag: string } => {
    let at = -1;
    for (let i = 0; i <= n; i++) at = source.indexOf(`<xdr:${tag}>`, at + 1);
    return { start: at, end: source.indexOf(`</xdr:${tag}>`, at) + `</xdr:${tag}>`.length, tag: `xdr:${tag}` };
  };
  const anchorOf = (n: number, source = doc): { start: number; end: number; tag: string } => {
    let at = -1;
    for (let i = 0; i <= n; i++) at = source.indexOf('<xdr:twoCellAnchor>', at + 1);
    return { start: at, end: source.indexOf('</xdr:twoCellAnchor>', at) + '</xdr:twoCellAnchor>'.length, tag: 'xdr:twoCellAnchor' };
  };
  const obj = (n: number, spans?: Partial<SheetObject['spans']>): SheetObject => object({ id: `o${n}`, spans: { from: spanOf('from', n), to: spanOf('to', n), anchor: anchorOf(n), ...spans } });
  const bad = (objects: SheetObject[], source = doc): string[] => [...objectsWithBadSpans(source, objects)].map((o) => o.id).sort();

  it('finds nothing wrong in objects whose spans are their own corners, inside their own anchors, apart from each other', () => {
    expect(bad([obj(0), obj(1), obj(2)])).toEqual([]);
    // (an absolute object has no corners: its anchor is all there is, and without one there is nothing to check)
    expect(bad([object({ id: 'abs', anchor: { type: 'absolute', pos: { x: 1, y: 1 } }, spans: {} })])).toEqual([]);
  });

  it('leaves out both objects when the span of one is the corner of another: the one that was pointed at is wrong as well, whether or not it moves', () => {
    expect(bad([obj(0, { from: spanOf('from', 1) }), obj(1), obj(2)])).toEqual(['o0', 'o1']);
    expect(bad([obj(0), obj(1, { to: spanOf('to', 0) }), obj(2)])).toEqual(['o0', 'o1']);
    // two objects that name the same corner of a third are all three
    expect(bad([obj(0, { from: spanOf('from', 2) }), obj(1, { from: spanOf('from', 2) }), obj(2)])).toEqual(['o0', 'o1', 'o2']);
    // the same corner twice for one object
    expect(bad([obj(0, { to: spanOf('from', 0) })])).toEqual(['o0']);
  });

  it('requires a from span to be a from element and a to span a to element', () => {
    expect(bad([obj(0, { from: spanOf('to', 0) })])).toEqual(['o0']);
    expect(bad([obj(0, { to: spanOf('from', 0) })])).toEqual(['o0']);
    expect(bad([obj(0, { to: { ...spanOf('to', 0), tag: 'xdr:from' } })])).toEqual(['o0']);
  });

  it('requires a span to hold, and to be inside the anchor element the object has', () => {
    expect(bad([obj(0, { from: { ...spanOf('from', 0), end: spanOf('from', 0).end - 1 } })])).toEqual(['o0']);
    // a corner of an object that has no anchor span cannot be placed inside one
    expect(bad([obj(0, { anchor: undefined })])).toEqual(['o0']);
    // a span that starts before its anchor, or ends after it
    expect(bad([obj(1, { anchor: { ...anchorOf(1), start: spanOf('from', 1).start + 1 } })])).toEqual(['o1']);
    expect(bad([obj(1, { anchor: { ...anchorOf(1), end: spanOf('to', 1).end - 1 } })])).toEqual(['o1']);
  });

  it('requires the anchor span to be the anchor element: its start tag and its end tag', () => {
    const a = anchorOf(0);
    const wrong = (anchor: { start: number; end: number; tag: string }, source = doc): string[] => bad([obj(0, { anchor })], source);
    expect(wrong({ ...a, start: a.start + 1 })).toEqual(['o0']);
    expect(wrong({ ...a, tag: 'xdr:oneCellAnchor' })).toEqual(['o0']);
    expect(wrong({ ...a, tag: 'xdr:sp' })).toEqual(['o0']);
    expect(wrong({ ...a, end: doc.length + 10 })).toEqual(['o0']);
    expect(wrong({ ...a, end: a.end - 1 })).toEqual(['o0']);
    // a name that goes on after the tag's name, an end tag that is not there, and one with something in it
    const longer = doc.replace('<xdr:twoCellAnchor>', '<xdr:twoCellAnchorX>');
    expect(wrong(a, longer)).toEqual(['o0']);
    const junk = doc.replace('</xdr:twoCellAnchor>', '</xdr:twoCellAnchor junk>');
    expect(wrong({ ...a, end: a.end + ' junk'.length }, junk)).toEqual(['o0']);
    // (white space before the closing bracket of an end tag is still the end tag)
    const spaced = doc.replace('</xdr:twoCellAnchor>', '</xdr:twoCellAnchor >');
    expect(wrong({ ...a, end: a.end + 1 }, spaced)).toEqual([]);
    // a start tag with attributes is an anchor too
    const edited = doc.replace('<xdr:twoCellAnchor>', '<xdr:twoCellAnchor editAs="oneCell">');
    const grown = ' editAs="oneCell"'.length;
    expect(bad([obj(0, { from: spanOf('from', 0, edited), to: spanOf('to', 0, edited), anchor: { ...a, end: a.end + grown } })], edited)).toEqual([]);
    // the start tag at the very end of the text, with nothing after its name
    expect(bad([obj(0, { anchor: { start: 0, end: 19, tag: 'xdr:twoCellAnchor' } })], '<xdr:twoCellAnchor')).toEqual(['o0']);
  });

  it('leaves out the objects whose anchor elements overlap or are the same (a peer gave one object the anchor of another), and no others', () => {
    expect(bad([obj(0, { anchor: anchorOf(1) }), obj(1), obj(2)])).toEqual(['o0', 'o1']);
    expect(bad([obj(0), obj(1), obj(2)])).toEqual([]);
  });

  it('keeps an anchor span a peer sends when it is an anchor element and drops one that is not (the object is then left where it was when it is written)', () => {
    const anchor = { start: 5, end: 90, tag: 'xdr:twoCellAnchor' };
    expect(sanitizeSheetObject(object({ spans: { from: span(10, 20), to: span(30, 40, 'xdr:to'), anchor } }))?.spans.anchor).toEqual(anchor);
    expect(sanitizeSheetObject(object({ spans: { from: span(10, 20), to: span(30, 40, 'xdr:to'), anchor: { ...anchor, tag: 'a:oneCellAnchor' } } }))?.spans.anchor).toEqual({ ...anchor, tag: 'a:oneCellAnchor' });
    for (const bad of [null, 'x', [], { ...anchor, tag: 'xdr:from' }, { ...anchor, tag: 7 }, { ...anchor, end: 5 }, { ...anchor, start: -1 }, { ...anchor, start: 1.5 }, { ...anchor, end: 2 ** 40 }, { ...anchor, tag: 'xdr:sp' }]) {
      expect(sanitizeSheetObject(object({ spans: { from: span(10, 20), to: span(30, 40, 'xdr:to'), anchor: bad as never } }))?.spans.anchor).toBeUndefined();
    }
    expect(sanitizeSheetObject(object())?.spans).toEqual({ from: span(10, 20), to: span(30, 40, 'xdr:to') });
  });
});

describe('the record of what the reader found: the only spans a drawing is written over', () => {
  const anchorSpan = span(0, 100, 'xdr:twoCellAnchor');
  const mine = (id: string, spans: SheetObject['spans']): SheetObject => object({ id, spans });
  const honest = { anchor: anchorSpan, from: span(10, 20), to: span(30, 40, 'xdr:to') };
  const record = recordDrawing('s1', 'xl/drawings/drawing1.xml', HASH, [mine('o00001', honest)]);

  it('is made of a copy of each object’s spans by its id, so a later change of the object does not change the record', () => {
    const o = mine('o00001', { ...honest });
    const rec = recordDrawing('s1', 'd', HASH, [o]);
    o.spans.from = span(50, 60);
    expect(rec).toEqual({ sheet: 's1', name: 'd', hash: HASH, objects: [{ id: 'o00001', spans: honest }] });
  });

  it('holds every object whose three spans are the recorded ones, and leaves out each one that has none, another id, another sheet, another drawing, another hash, or a span that differs in any field', () => {
    const off = (placed: Array<{ object: SheetObject; sheet: string }>, over: { name?: string; hash?: string | null; records?: Array<typeof record> | null } = {}): string[] =>
      [...objectsOffTheRecord(placed, over.records === null ? undefined : (over.records ?? [record]), over.name ?? 'xl/drawings/drawing1.xml', over.hash === null ? undefined : (over.hash ?? HASH))].map((o) => o.id).sort();
    const same = mine('o00001', { ...honest });
    expect(off([{ object: same, sheet: 's1' }])).toEqual([]);
    expect(off([{ object: same, sheet: 's2' }])).toEqual(['o00001']);
    expect(off([{ object: mine('o00002', { ...honest }), sheet: 's1' }])).toEqual(['o00002']);
    expect(off([{ object: same, sheet: 's1' }], { name: 'xl/drawings/drawing2.xml' })).toEqual(['o00001']);
    expect(off([{ object: same, sheet: 's1' }], { hash: 'b'.repeat(64) })).toEqual(['o00001']);
    expect(off([{ object: same, sheet: 's1' }], { hash: null })).toEqual(['o00001']);
    expect(off([{ object: same, sheet: 's1' }], { records: null })).toEqual(['o00001']);
    expect(off([{ object: same, sheet: 's1' }], { records: [] })).toEqual(['o00001']);
    const forged: Array<SheetObject['spans']> = [
      { ...honest, anchor: span(0, 101, 'xdr:twoCellAnchor') },
      { ...honest, anchor: span(1, 100, 'xdr:twoCellAnchor') },
      { ...honest, anchor: span(0, 100, 'x:twoCellAnchor') },
      { ...honest, from: span(11, 20) },
      { ...honest, from: span(10, 21) },
      { ...honest, from: span(10, 20, 'x:from') },
      { ...honest, to: span(30, 41, 'xdr:to') },
      { anchor: anchorSpan, from: honest.from },
      { from: honest.from, to: honest.to },
      { ...honest, from: undefined },
      { ...honest, to: undefined },
    ];
    for (const spans of forged) expect(off([{ object: mine('o00001', spans), sheet: 's1' }])).toEqual(['o00001']);
  });

  it('is rebuilt from anything: only well-formed entries, field by field, nothing spread, and at most as many objects as a room can have', () => {
    const entry = { sheet: 's1', name: 'xl/drawings/drawing1.xml', hash: HASH, objects: [{ id: 'o00001', spans: honest }] };
    expect(sanitizeRecordedDrawings([entry])).toEqual([entry]);
    const dirty = sanitizeRecordedDrawings([{ ...entry, extra: 1, objects: [{ id: 'o00001', spans: { ...honest, junk: 1, from: { ...honest.from, extra: 1 } }, more: 2 }] }]) as typeof record[];
    expect(dirty).toEqual([{ sheet: 's1', name: 'xl/drawings/drawing1.xml', hash: HASH, objects: [{ id: 'o00001', spans: honest }] }]);
    expect(Object.keys(dirty[0].objects[0].spans).sort()).toEqual(['anchor', 'from', 'to']);
    for (const bad of [undefined, null, 1, 'x', {}, [], [null], [1], [{}], [{ ...entry, sheet: '' }], [{ ...entry, sheet: 5 }], [{ ...entry, name: '' }], [{ ...entry, name: 'x'.repeat(300) }], [{ ...entry, hash: 'zz' }], [{ ...entry, objects: 'x' }], [{ ...entry, objects: [] }], [{ ...entry, objects: [null, 1, { id: '__proto__', spans: {} }, { id: 'o1', spans: 3 }, { id: 'o1' }] }]]) {
      expect(sanitizeRecordedDrawings(bad)).toBeUndefined();
    }
    // (spans that do not hold are left out of the entry, and an object whose three are gone stays with none: nothing can equal it)
    expect(sanitizeRecordedDrawings([{ ...entry, objects: [{ id: 'o00001', spans: { anchor: { start: 5, end: 1, tag: 'xdr:twoCellAnchor' }, from: { start: 1, end: 2, tag: 'xdr:to' }, to: 7 } }] }])).toEqual([{ ...entry, objects: [{ id: 'o00001', spans: {} }] }]);
    const many = (n: number): Array<{ id: string; spans: SheetObject['spans'] }> => Array.from({ length: n }, (_, i) => ({ id: `o${i}`, spans: honest }));
    const capped = sanitizeRecordedDrawings([{ ...entry, objects: many(MAX_ROOM_OBJECTS - 2) }, { ...entry, name: 'b', objects: many(5) }, { ...entry, name: 'c', objects: many(5) }]) as typeof record[];
    expect(capped.map((c) => c.objects.length)).toEqual([MAX_ROOM_OBJECTS - 2, 2]);
    expect(sanitizeRecordedDrawings(Array.from({ length: 10_001 }, (_, i) => ({ ...entry, name: `d${i}`, objects: many(1) })))).toHaveLength(10_000);
  });
});

describe('what the editor says about an object', () => {
  it('labels an object by its kind and its name (cut when long) and says the cells it had', () => {
    expect(objectLabel(object({ kind: 'image', name: 'Logo' }))).toBe('picture "Logo"');
    expect(objectLabel(object({ kind: 'chart' }))).toBe('chart');
    expect(objectLabel(object({ kind: 'textbox', name: 'n'.repeat(50) }))).toBe(`text box "${'n'.repeat(39)}…"`);
    expect(['shape', 'control', 'other'].map((kind) => objectLabel(object({ kind: kind as SheetObject['kind'] })))).toEqual(['shape', 'control', 'object']);
    expect(objectRange(object())).toBe('B3:E6');
    expect(objectRange(object({ anchor: { type: 'oneCell', from: corner(0, 0) }, spans: { from: span(1, 2) } }))).toBe('A1');
    expect(objectRange(object({ anchor: { type: 'absolute', pos: { x: 1, y: 1 } }, spans: {} }))).toBe('');
  });

  it('counts the objects by what a person would call them: pictures shown, pictures kept, charts, and the others', () => {
    const shown = object({ kind: 'image', image: { format: 'png', shown: true } });
    const items = objectItems([shown, shown, object({ kind: 'image', image: { format: 'emf', shown: false } }), object({ kind: 'image' }), object({ kind: 'chart' }), object({ kind: 'shape' }), object({ kind: 'textbox' }), object({ kind: 'control' }), object({ kind: 'other' })]);
    expect(items).toEqual([
      { label: 'pictures (shown, not editable)', count: 2 },
      { label: 'pictures (kept, not drawn)', count: 2 },
      { label: 'charts (kept, not editable)', count: 1 },
      { label: 'shapes (kept, not editable)', count: 1 },
      { label: 'text boxes (kept, not editable)', count: 1 },
      { label: 'controls (kept, not editable)', count: 1 },
      { label: 'objects (kept, not editable)', count: 1 },
    ]);
  });
});

describe('objectItems: an object the file hides', () => {
  it('is counted as kept, hidden, of whatever kind (a hidden picture whose image is drawn is not "shown"), apart from the ones that are not hidden', () => {
    const hidden = (kind: SheetObject['kind'], image?: SheetObject['image']) => object({ kind, hidden: true, ...(image ? { image } : {}) });
    const items = objectItems([hidden('image', { format: 'png', shown: true }), hidden('image', { format: 'emf', shown: false }), hidden('chart'), hidden('shape'), hidden('textbox'), object({ kind: 'chart' }), object({ kind: 'image', image: { format: 'png', shown: true } })]);
    expect(items).toEqual([
      { label: 'pictures (kept, hidden)', count: 2 },
      { label: 'charts (kept, hidden)', count: 1 },
      { label: 'shapes (kept, hidden)', count: 1 },
      { label: 'text boxes (kept, hidden)', count: 1 },
      { label: 'charts (kept, not editable)', count: 1 },
      { label: 'pictures (shown, not editable)', count: 1 },
    ]);
  });
});

describe('capObjectsForRoom: what a room carries', () => {
  const sheets = (...sizes: number[]) => sizes.map((n, i) => ({ name: `S${i}`, objects: n === 0 ? undefined : Array.from({ length: n }, (_, k) => object({ id: `o${k}` })), rest: i === 1 ? 2 : undefined }));

  it('keeps the first objects of the workbook up to the cap, counts the others in the rest of their sheet and names the sheets', () => {
    const { sheets: out, left } = capObjectsForRoom(sheets(3, 4, 0, 5), 5);
    expect(out.map((s) => s.objects?.length)).toEqual([3, 2, undefined, undefined]);
    expect(out.map((s) => s.rest)).toEqual([undefined, 4, undefined, 5]);
    expect(left).toEqual({ count: 7, where: ['S1', 'S3'] });
  });

  it('leaves everything alone when it fits, and names at most five sheets', () => {
    const fits = capObjectsForRoom(sheets(2, 3), MAX_ROOM_OBJECTS);
    expect(fits.left).toEqual({ count: 0, where: [] });
    expect(fits.sheets.map((s) => s.objects?.length)).toEqual([2, 3]);
    expect(fits.sheets.map((s) => s.rest)).toEqual([undefined, 2]);
    expect(capObjectsForRoom(sheets(1, 1, 1, 1, 1, 1, 1, 1), 0).left.where).toHaveLength(5);
    expect(capObjectsForRoom([{ name: 'A', objects: undefined, rest: 3 }]).sheets).toEqual([{ objects: undefined, rest: 3 }]);
  });
});

describe('Geometry: distances worked out from the lines that differ from the base, the same as adding every line up', () => {
  const EMU = 9525;
  // a layout of 5,000 lines of 20 px of which 300 are another size (0 is hidden), in a fixed pseudo-random order, and the same for a million lines after them
  let seed = 7;
  const next = (): number => (seed = (seed * 1_103_515_245 + 12_345) & 0x7fffffff);
  const own = new Map<number, number>();
  for (let i = 0; i < 300; i++) own.set(next() % 5000, [0, 5, 33.5, 77, 20, 0][next() % 6]);
  const sizeOf = (i: number): number => own.get(i) ?? 20;
  const lines: LineSizes = { base: 20, odd: [...own.keys(), -1, 1.5, Number.NaN, 2_000_000, 7, 7], size: sizeOf };
  const geo = new Geometry({ rows: lines, cols: lines });
  const walk = [0];
  for (let i = 0; i < 5000; i++) walk.push(walk[i] + Math.round(sizeOf(i) * EMU));
  const unit = 20 * EMU;

  it('gives the start of every line as the sum of the lines before it, past the odd ones and the end of them, and the end of the last line from the count', () => {
    for (let i = 0; i <= 5200; i++) expect([i, geo.rows.start(i)]).toEqual([i, i <= 5000 ? walk[i] : walk[5000] + (i - 5000) * unit]);
    expect(geo.rows.start(1_048_576)).toBe(walk[5000] + (1_048_576 - 5000) * unit);
    expect(geo.rows.start(5_000_000)).toBe(geo.rows.start(1_048_576));
    expect(geo.cols.start(16_384)).toBe(walk[5000] + (16_384 - 5000) * unit);
  });

  it('finds the line a distance is in the way a walk does: the first line that ends past it (a hidden line is passed), before the start at a negative offset, the last line at 0 past the end', () => {
    const naive = (d: number): { index: number; off: number } => {
      if (d >= walk[5000]) return { index: 5000 + Math.floor((d - walk[5000]) / unit), off: (d - walk[5000]) % unit };
      let i = 0;
      while (walk[i + 1] <= d) i++;
      return { index: i, off: d - walk[i] };
    };
    const probes = new Set<number>([0, 1, walk[5000], walk[5000] + 1, walk[5000] + 3 * unit + 7]);
    for (let i = 0; i < 5000; i += 7) for (const delta of [-1, 0, 1]) probes.add(walk[i] + delta);
    for (const d of probes) expect([d, geo.rows.find(d)]).toEqual([d, naive(d)]);
    expect(geo.rows.find(-5)).toEqual({ index: 0, off: -5 });
    // (past the end: the last line at 0, and said to be past it)
    expect(geo.rows.find(geo.rows.start(1_048_576))).toEqual({ index: 1_048_575, off: 0, past: true });
    expect(geo.rows.find(geo.rows.start(1_048_576) + 99)).toEqual({ index: 1_048_575, off: 0, past: true });
    expect(geo.rows.find(geo.rows.start(1_048_576) - 1).past).toBeUndefined();
    // the line that is settled on where the distance is the corner of the file is that corner, whatever its offset
    expect(geo.rows.settle(40, 12, geo.rows.start(40) + 12)).toEqual({ index: 40, off: 12 });
    expect(geo.rows.settle(40, 12, geo.rows.start(41))).toEqual(geo.rows.find(geo.rows.start(41)));
  });
});
