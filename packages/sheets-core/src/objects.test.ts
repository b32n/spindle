import type { XlsxOpaqueObject } from '@b32nio/spindle-shared/export/xlsx';
import {
  MAX_ROOM_OBJECTS,
  MAX_SHEET_OBJECTS,
  anchorObjects,
  capObjectsForRoom,
  isObjectId,
  moveObjectRowIds,
  objectItems,
  objectLabel,
  objectRange,
  objectSpansHold,
  patchDrawing,
  patchesFor,
  resolveObject,
  resolveObjects,
  restCount,
  sanitizeSheetObject,
  sanitizeSheetObjects,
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
function places(rows: Record<string, number>, cols: Record<string, number>, keptHeirs?: KeptHeirs): ObjectPlaces {
  return { getRowIndex: (id) => (Object.prototype.hasOwnProperty.call(rows, id) ? rows[id] : undefined), getColIndex: (id) => (Object.prototype.hasOwnProperty.call(cols, id) ? cols[id] : undefined), keptHeirs };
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
    expect(sanitizeSheetObject({ ...base, anchor: { type: 'absolute', pos: { x: -1, y: 2 } }, size: { cx: 1, cy: 1 } })).toBeUndefined();
    const bad = (c: Record<string, unknown>) => sanitizeSheetObject({ ...base, anchor: { type: 'twoCell', from: { ...base.anchor.from, ...c }, to: base.anchor.to } });
    for (const c of [{ rowId: '__proto__' }, { colId: '' }, { rowOff: -1 }, { colOff: 2147483648 }, { row: 1048576 }, { col: 16384 }, { row: 1.5 }, { col: '2' }]) expect(bad(c)).toBeUndefined();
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
  const lines = (): { ensureRowId(n: number): string; ensureColId(n: number): string } => ({ ensureRowId: (n) => `R${n}`, ensureColId: (n) => `C${n}` });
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
      anchor: { type: 'twoCell', from: { rowId: 'R2', colId: 'C1', rowOff: 4, colOff: 3, row: 2, col: 1 }, to: { rowId: 'R5', colId: 'C4', rowOff: 0, colOff: 0, row: 5, col: 4 }, editAs: 'oneCell' },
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
    const anchored = (editAs: 'twoCell' | 'oneCell' | 'absolute' | undefined, off = 0): SheetObject => object({ anchor: { type: 'twoCell', from: corner(2, 1, { rowOff: 7, colOff: 8 }), to: corner(5, 4, { rowOff: 9 + off, colOff: 3 }), ...(editAs ? { editAs } : {}) } });
    // two rows inserted before row 3, inside the object (its rows are 2 to 5), and a column inserted before column 2, inside it (columns 1 to 4)
    const inside = places({ r2: 2, r5: 7 }, { c1: 1, c4: 5 });
    // two rows and a column inserted above and before it
    const before = places({ r2: 4, r5: 7 }, { c1: 2, c4: 5 });

    it('moves and sizes with the cells by default and for twoCell (an insert inside makes it bigger)', () => {
      for (const editAs of [undefined, 'twoCell'] as const) {
        expect(resolveObject(inside, anchored(editAs))).toMatchObject({ from: { row: 2, col: 1 }, to: { row: 7, col: 5 } });
        expect(resolveObject(before, anchored(editAs))).toMatchObject({ from: { row: 4, col: 2 }, to: { row: 7, col: 5 } });
      }
    });

    it('oneCell moves with its top left cell and keeps the rows and columns the file gave it, and the offsets into the last cell: an insert or a delete inside does not resize it', () => {
      const o = anchored('oneCell');
      expect(resolveObject(inside, o)).toEqual({ object: o, from: { row: 2, col: 1, rowOff: 7, colOff: 8 }, to: { row: 5, col: 4, rowOff: 9, colOff: 3 } });
      // two rows and a column inserted above and before it: it moves, three rows tall and three columns wide as before
      expect(resolveObject(before, o)).toMatchObject({ from: { row: 4, col: 2, rowOff: 7, colOff: 8 }, to: { row: 7, col: 5, rowOff: 9, colOff: 3 } });
      // a row of it deleted (row 3 is not in the maps): the corners are the same for the lines that stay
      expect(resolveObject(places({ r2: 2, r5: 4 }, { c1: 1, c4: 3 }), o)).toMatchObject({ from: { row: 2, col: 1 }, to: { row: 5, col: 4 } });
    });

    it('oneCell: a deleted top corner moves onto its heir (offset 0) and the rest of the extent follows it; a deleted bottom corner changes nothing', () => {
      const o = anchored('oneCell');
      const heirs: KeptHeirs = new Map([['r:r2', { a: ['r3'], b: ['r1'] }], ['r:r5', { a: ['r6'], b: ['r4'] }]]);
      const r = resolveObject(places({ r3: 2, r4: 3, r1: 1 }, { c1: 1, c4: 4 }, heirs), o);
      expect(r.stays).toBeUndefined();
      expect(r.from).toEqual({ row: 2, col: 1, rowOff: 0, colOff: 8 });
      expect(r.to).toEqual({ row: 5, col: 4, rowOff: 9, colOff: 3 });
    });

    it('oneCell stays, and says so, when every row it covered is deleted, as any anchor does; and is kept within the sheet', () => {
      const o = anchored('oneCell');
      const heirs: KeptHeirs = new Map([['r:r2', { a: ['r6'] }], ['r:r5', { b: ['r1'] }]]);
      expect(resolveObject(places({ r6: 2, r1: 1 }, { c1: 1, c4: 4 }, heirs), o)).toMatchObject({ stays: 'deleted', from: { row: 2, col: 1 }, to: { row: 5, col: 4 } });
      const edge = resolveObject(places({ r2: 1_048_574, r5: 1_048_575 }, { c1: 16_383, c4: 16_383 }), o);
      expect(edge).toMatchObject({ from: { row: 1_048_574, col: 16_383 }, to: { row: 1_048_575, col: 16_383 } });
    });

    it('absolute is where the file had it whatever is inserted or deleted, and nothing is told for it', () => {
      const o = anchored('absolute');
      for (const sheet of [inside, before, places({}, {}), places({}, {}, new Map([['r:r2', { a: ['x'] }]]))]) {
        expect(resolveObject(sheet, o)).toEqual({ object: o, from: { row: 2, col: 1, rowOff: 7, colOff: 8 }, to: { row: 5, col: 4, rowOff: 9, colOff: 3 } });
      }
      expect(patchesFor(resolveObject(before, o))).toEqual([]);
    });

    it('writes only what moved: nothing for a oneCell object inside which rows were inserted, the corners of one that moved as a whole', () => {
      expect(patchesFor(resolveObject(inside, anchored('oneCell')))).toEqual([]);
      expect(patchesFor(resolveObject(inside, anchored('twoCell'))).map((p) => p.span.tag)).toEqual(['xdr:to']);
      expect(patchesFor(resolveObject(before, anchored('oneCell'))).map((p) => p.span.tag)).toEqual(['xdr:from', 'xdr:to']);
    });

    it('is not for a one-cell or absolute anchor: editAs is only read on two corners', () => {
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
    expect(result.skipped).toEqual([wrong, beyond, otherTag, overlap]);
    expect(result.text).toBe(text.slice(0, fromAt) + '<xdr:from/>' + text.slice(fromEnd));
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
