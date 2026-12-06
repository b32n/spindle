import {
  anchorSheetOpaque,
  resolveSheetOpaqueNoted,
  stayPut,
  resolveSheetOpaque,
  sanitizeSheetOpaque,
  sanitizeWorkbookOpaque,
  sheetItems,
  tally,
  workbookItems,
  MAX_OPAQUE_PARTS,
  MAX_OPAQUE_PART_BYTES,
  MAX_OPAQUE_TOTAL_BYTES,
  capPartsForRoom,
  MAX_SHEET_FRAGMENTS,
  type SheetOpaqueData,
} from './opaque';

const HASH = 'a'.repeat(64);
const part = (name: string, extra: object = {}) => ({ name, hash: HASH, contentType: 'application/xml', ...extra });
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

describe('sanitizeWorkbookOpaque', () => {
  it('rebuilds the graph from anything: valid parts, elements and relationships only, nothing spread', () => {
    const input = {
      parts: [part('xl/a.xml', { rels: [{ id: 'rId1', type: `${R}/image`, target: 'xl/b.png', extra: 1 }, { id: '', type: 'x', target: 'y' }, 5, null], evil: true }), part('xl/b.png')],
      fragments: [{ element: 'oleSize', xml: '<oleSize/>', rels: [{ id: 'rId2', type: 't', target: 'https://x', external: true }], evil: 1 }],
      rels: [{ id: 'rId3', type: 'customXml', target: 'customXml/item1.xml', external: false }],
      __proto__: { polluted: 1 },
    };
    expect(sanitizeWorkbookOpaque(input)).toEqual({
      parts: [{ name: 'xl/a.xml', hash: HASH, contentType: 'application/xml', rels: [{ id: 'rId1', type: `${R}/image`, target: 'xl/b.png' }] }, { name: 'xl/b.png', hash: HASH, contentType: 'application/xml' }],
      fragments: [{ element: 'oleSize', xml: '<oleSize/>', rels: [{ id: 'rId2', type: 't', target: 'https://x', external: true }] }],
      rels: [{ id: 'rId3', type: 'customXml', target: 'customXml/item1.xml' }],
    });
    expect(Object.keys(sanitizeWorkbookOpaque(input) as object)).not.toContain('evil');
  });
  it('drops what is not an entry: a part with no hash, a name that is empty or long, a content type that is not text, an element with no text', () => {
    const out = sanitizeWorkbookOpaque({
      parts: [part('x', { hash: 'nothash' }), part(''), part('n'.repeat(300)), part('ok', { contentType: 5 }), part('ok2', { contentType: 'c'.repeat(300) }), 'x', part('fine')],
      fragments: [{ element: '', xml: 'x' }, { element: 'e', xml: '' }, { element: 'e'.repeat(41), xml: 'x' }, { element: 'e', xml: 'x'.repeat(8 * 1024 * 1024 + 1) }, 'x'],
    });
    expect(out).toEqual({ parts: [expect.objectContaining({ name: 'fine' })], fragments: [], rels: [] });
  });
  it('is undefined for nothing, for what is not an object, and for an object with nothing valid', () => {
    for (const v of [undefined, null, 5, 'x', [], { parts: [], fragments: [], rels: [] }, { parts: 'x', fragments: 5, rels: {} }]) expect(sanitizeWorkbookOpaque(v)).toBeUndefined();
    expect(sanitizeWorkbookOpaque({ rels: [{ id: 'a', type: 'b', target: 'c' }] })).toEqual({ parts: [], fragments: [], rels: [{ id: 'a', type: 'b', target: 'c' }] });
  });
  it('keeps at most the number of parts, elements and relationships the bounds allow', () => {
    const parts = Array.from({ length: MAX_OPAQUE_PARTS + 5 }, (_, i) => part(`p${i}`));
    expect(sanitizeWorkbookOpaque({ parts })?.parts).toHaveLength(MAX_OPAQUE_PARTS);
    const fragments = Array.from({ length: MAX_SHEET_FRAGMENTS + 5 }, () => ({ element: 'e', xml: 'x' }));
    expect(sanitizeWorkbookOpaque({ fragments })?.fragments).toHaveLength(MAX_SHEET_FRAGMENTS);
    const rels = Array.from({ length: 5000 }, (_, i) => ({ id: `r${i}`, type: 't', target: 'x' }));
    expect(sanitizeWorkbookOpaque({ rels })?.rels).toHaveLength(4096);
  });
});

describe('sanitizeSheetOpaque', () => {
  const region = { startRowId: 'r1', startColId: 'c1', endRowId: 'r2', endColId: 'c2' };
  it('rebuilds the sheet\'s kept content: elements, relationships, breaks by id, ignored errors by region and flag', () => {
    const out = sanitizeSheetOpaque({
      fragments: [{ element: 'drawing', xml: '<drawing/>', rels: [{ id: 'rId1', type: 't', target: 'xl/d.xml' }] }],
      rels: [{ id: 'rId2', type: 't', target: 'xl/p.xml' }],
      rowBreaks: [{ id: 'r9', min: 0, max: 16383, man: true, pt: true, evil: 1 }, { id: '__proto__' }, { id: '' }, { id: 5 }, null],
      colBreaks: [{ id: 'c3', min: -1, max: 1.5, man: false }],
      ignoredErrors: [{ regions: [region, { startRowId: 'x' }], flags: ['formula', 5, 'f'.repeat(40)] }, { regions: [] }, { flags: [] }, null],
      evil: 1,
    });
    expect(out).toEqual({
      fragments: [{ element: 'drawing', xml: '<drawing/>', rels: [{ id: 'rId1', type: 't', target: 'xl/d.xml' }] }],
      rels: [{ id: 'rId2', type: 't', target: 'xl/p.xml' }],
      rowBreaks: [{ id: 'r9', min: 0, max: 16383, man: true, pt: true }],
      colBreaks: [{ id: 'c3' }],
      ignoredErrors: [{ regions: [region], flags: ['formula'] }],
    });
  });
  it('an ignored error with regions and no flags keeps its regions', () => {
    expect(sanitizeSheetOpaque({ ignoredErrors: [{ regions: [region] }] })?.ignoredErrors).toEqual([{ regions: [region], flags: [] }]);
  });
  it('is undefined for nothing valid, and an array of breaks with none valid is left out', () => {
    for (const v of [undefined, null, 'x', [], {}, { fragments: [{}], rowBreaks: [{}], ignoredErrors: [{ regions: [{}] }] }]) expect(sanitizeSheetOpaque(v)).toBeUndefined();
    expect(sanitizeSheetOpaque({ rowBreaks: 'x', colBreaks: {}, ignoredErrors: 5, fragments: 7, rels: {} })).toBeUndefined();
  });
  it('bounds the breaks, the ignored errors, and the regions of one', () => {
    expect(sanitizeSheetOpaque({ rowBreaks: Array.from({ length: 5000 }, (_, i) => ({ id: `r${i}` })) })?.rowBreaks).toHaveLength(4096);
    expect(sanitizeSheetOpaque({ ignoredErrors: Array.from({ length: 65_600 }, () => ({ regions: [region], flags: [] })) })?.ignoredErrors).toHaveLength(65_536);
    expect(sanitizeSheetOpaque({ ignoredErrors: [{ regions: Array.from({ length: 5000 }, () => region), flags: Array.from({ length: 30 }, () => 'f') }] })?.ignoredErrors?.[0]).toMatchObject({ regions: expect.any(Array), flags: expect.any(Array) });
    expect(sanitizeSheetOpaque({ ignoredErrors: [{ regions: Array.from({ length: 5000 }, () => region), flags: Array.from({ length: 30 }, () => 'f') }] })?.ignoredErrors?.[0].regions).toHaveLength(4096);
    expect(sanitizeSheetOpaque({ ignoredErrors: [{ regions: [region], flags: Array.from({ length: 30 }, () => 'f') }] })?.ignoredErrors?.[0].flags).toHaveLength(16);
  });
});

describe('the sheetId a sheet remembers', () => {
  it('is kept when it is a whole number of the file format, alone or with the rest, and left out otherwise', () => {
    expect(sanitizeSheetOpaque({ sheetId: 7 })).toEqual({ sheetId: 7, fragments: [] });
    expect(sanitizeSheetOpaque({ sheetId: 7, fragments: [{ element: 'e', xml: 'x' }] })).toEqual({ sheetId: 7, fragments: [{ element: 'e', xml: 'x' }] });
    for (const bad of [0, -1, 1.5, 65_001, '7', null, NaN, Infinity]) expect(sanitizeSheetOpaque({ sheetId: bad })).toBeUndefined();
    expect(sanitizeSheetOpaque({ sheetId: 0, fragments: [{ element: 'e', xml: 'x' }] })).toEqual({ fragments: [{ element: 'e', xml: 'x' }] });
  });
  it('goes through anchoring and resolving', () => {
    const sheet = { ensureRowId: (n: number) => `r${n}`, ensureColId: (n: number) => `c${n}`, getRowIndex: () => undefined, getColIndex: () => undefined };
    expect(anchorSheetOpaque(sheet, { sheetId: 4, fragments: [] })).toEqual({ sheetId: 4, fragments: [] });
    expect(resolveSheetOpaque(sheet, { sheetId: 4, fragments: [] })).toEqual({ sheetId: 4, fragments: [] });
  });
});

describe('anchoring to rows and columns and back', () => {
  /** A sheet whose rows and columns are numbered the way their ids are (`r0`...), made on demand. */
  const sheet = () => {
    const rows = new Map<number, string>();
    const cols = new Map<number, string>();
    return {
      rows,
      cols,
      ensureRowId: (n: number) => rows.get(n) ?? (rows.set(n, `r${n}`), `r${n}`),
      ensureColId: (n: number) => cols.get(n) ?? (cols.set(n, `c${n}`), `c${n}`),
      getRowIndex: (id: string) => [...rows].find(([, v]) => v === id)?.[0],
      getColIndex: (id: string) => [...cols].find(([, v]) => v === id)?.[0],
    };
  };
  const raw = {
    fragments: [{ element: 'pageSetup', xml: '<pageSetup/>' }],
    rels: [{ id: 'rId1', type: 't', target: 'xl/p.xml' }],
    rowBreaks: [{ id: 5, max: 16383, man: true as const }],
    colBreaks: [{ id: 2 }],
    ignoredErrors: [{ ranges: [{ startRow: 0, startCol: 0, endRow: 3, endCol: 1 }], flags: ['formula'] }],
  };

  it('anchors the breaks and ranges by the ids of the rows and columns they are at, and resolves them to where those are now', () => {
    const s = sheet();
    const anchored = anchorSheetOpaque(s, raw);
    expect(anchored).toEqual({
      fragments: raw.fragments,
      rels: raw.rels,
      rowBreaks: [{ id: 'r5', at: 5, max: 16383, man: true }],
      colBreaks: [{ id: 'c2', at: 2 }],
      ignoredErrors: [{ regions: [{ startRowId: 'r0', startColId: 'c0', endRowId: 'r3', endColId: 'c1' }], flags: ['formula'], ranges: ['A1:B4'] }],
    });
    expect(resolveSheetOpaque(s, anchored)).toEqual(raw);
    // rows were inserted above: the ids moved, so the anchors did
    s.rows.set(7, 'r5');
    s.rows.delete(5);
    s.rows.set(2, 'r3');
    s.rows.delete(3);
    expect(resolveSheetOpaque(s, anchored)).toMatchObject({ rowBreaks: [{ id: 7 }], ignoredErrors: [{ ranges: [{ startRow: 0, endRow: 2 }] }] });
  });
  it('leaves out an anchor whose row or column is gone, and puts the corners of a range in order', () => {
    const s = sheet();
    const anchored = anchorSheetOpaque(s, raw);
    s.rows.delete(5);
    s.cols.delete(2);
    s.cols.delete(1);
    expect(resolveSheetOpaque(s, anchored)).toEqual({ fragments: raw.fragments, rels: raw.rels });
    const flipped = sheet();
    const twisted: SheetOpaqueData = { fragments: [], ignoredErrors: [{ regions: [{ startRowId: 'b', startColId: 'd', endRowId: 'a', endColId: 'c' }], flags: [] }] };
    flipped.rows.set(9, 'b');
    flipped.rows.set(1, 'a');
    flipped.cols.set(8, 'd');
    flipped.cols.set(2, 'c');
    expect(resolveSheetOpaque(flipped, twisted).ignoredErrors).toEqual([{ ranges: [{ startRow: 1, endRow: 9, startCol: 2, endCol: 8 }], flags: [] }]);
  });
  it('a sheet with only elements, or with none of the special kinds, comes back the same', () => {
    const s = sheet();
    expect(anchorSheetOpaque(s, { fragments: [{ element: 'a', xml: 'x' }] })).toEqual({ fragments: [{ element: 'a', xml: 'x' }] });
    expect(anchorSheetOpaque(s, { fragments: [], rowBreaks: [], colBreaks: [], ignoredErrors: [], rels: [] })).toEqual({ fragments: [] });
    expect(resolveSheetOpaque(s, { fragments: [] })).toEqual({ fragments: [] });
  });
});

describe('what is kept, for the editor', () => {
  it('names it as a person would, one item for each kind, in the order met', () => {
    expect(tally(['drawing', 'pageSetup', 'drawing', 'printOptions', 'somethingElse'])).toEqual([{ label: 'drawing (charts, shapes, images)', count: 2 }, { label: 'page setup', count: 2 }, { label: 'somethingElse', count: 1 }]);
    expect(
      sheetItems({ fragments: [{ element: 'extLst', xml: 'x' }], rels: [{ id: 'a', type: `${R}/pivotTable`, target: 'x' }], rowBreaks: [{ id: 'r' }], colBreaks: [{ id: 'c' }], ignoredErrors: [{ regions: [], flags: [] }] })
    ).toEqual([{ label: 'extensions (sparklines, slicers, conditional formats)', count: 1 }, { label: 'pivot tables', count: 1 }, { label: 'page breaks', count: 2 }, { label: 'ignored errors', count: 1 }]);
    expect(workbookItems({ parts: [], fragments: [{ element: 'externalReferences', xml: 'x' }], rels: [{ id: 'a', type: `${R}/customXml`, target: 'x' }] })).toEqual([{ label: 'external links', count: 1 }, { label: 'custom XML', count: 1 }]);
  });
});

describe('the places of ranges inside kept content (S15)', () => {
  const anchor = { start: 1, end: 3, refs: [{ text: 'B2', form: 'cell', at: [1, 1, 1, 1] }] };
  it('sanitizeWorkbookOpaque keeps the part anchors of a part: its name, the kind of text it is, the sheet it is on, and its places; and nothing else', () => {
    const graph = { parts: [part('xl/tables/t1.xml')], fragments: [], rels: [] };
    expect(
      sanitizeWorkbookOpaque({ ...graph, partAnchors: [{ name: 'xl/tables/t1.xml', scope: 'table', sheet: 's1', anchors: [anchor], extra: 1 }, { name: 'xl/c.xml', scope: 'chart', anchors: [anchor] }] })?.partAnchors
    ).toEqual([
      { name: 'xl/tables/t1.xml', scope: 'table', sheet: 's1', anchors: [anchor] },
      { name: 'xl/c.xml', scope: 'chart', anchors: [anchor] },
    ]);
    const bad = [null, 4, { name: '', scope: 'table', anchors: [anchor] }, { name: 'a', scope: 'cube', anchors: [anchor] }, { name: 'a', scope: 7, anchors: [anchor] }, { name: 'a', scope: 'table', anchors: [] }, { name: 'a', scope: 'table', anchors: 'x' }, { name: 'a', scope: 'table', sheet: '__proto__', anchors: [anchor] }];
    expect(sanitizeWorkbookOpaque({ ...graph, partAnchors: bad })?.partAnchors).toEqual([{ name: 'a', scope: 'table', anchors: [anchor] }]);
    expect(sanitizeWorkbookOpaque({ ...graph, partAnchors: bad.slice(0, 7) })?.partAnchors).toBeUndefined();
    expect(sanitizeWorkbookOpaque({ ...graph, partAnchors: 'x' })?.partAnchors).toBeUndefined();
    expect(sanitizeWorkbookOpaque({ ...graph, partAnchors: Array.from({ length: MAX_OPAQUE_PARTS + 5 }, () => ({ name: 'a', scope: 'table', anchors: [anchor] })) })?.partAnchors).toHaveLength(MAX_OPAQUE_PARTS);
  });

  it('sanitizeSheetOpaque keeps the anchors of an element, the count of structural edits, where a break was, and the ranges of an ignored error as text', () => {
    const out = sanitizeSheetOpaque({
      fragments: [{ element: 'extLst', xml: '<extLst/>', anchors: [anchor, 5] }],
      edits: 3,
      rowBreaks: [{ id: 'r1', at: 9 }, { id: 'r2', at: -1 }, { id: 'r3', at: 'x' }],
      ignoredErrors: [{ regions: [{ startRowId: 'a', startColId: 'b', endRowId: 'c', endColId: 'd' }], flags: [], ranges: ['A1:B2', 5, '', 'x'.repeat(40)] }, { regions: [{ startRowId: 'a', startColId: 'b', endRowId: 'c', endColId: 'd' }], flags: [], ranges: 'A1' }],
    });
    expect(out).toEqual({
      edits: 3,
      fragments: [{ element: 'extLst', xml: '<extLst/>', anchors: [anchor] }],
      rowBreaks: [{ id: 'r1', at: 9 }, { id: 'r2' }, { id: 'r3' }],
      ignoredErrors: [{ regions: [{ startRowId: 'a', startColId: 'b', endRowId: 'c', endColId: 'd' }], flags: [], ranges: ['A1:B2'] }, { regions: [{ startRowId: 'a', startColId: 'b', endRowId: 'c', endColId: 'd' }], flags: [] }],
    });
    for (const edits of [0, -1, 1.5, '2', 2e9, null]) expect(sanitizeSheetOpaque({ fragments: [{ element: 'extLst', xml: 'x' }], edits })?.edits).toBeUndefined();
  });

  it('says what it left out without a place when the file had none (a peer wrote the break and the ignored range without it), and by the element’s own name when it has no label', () => {
    const rows = new Map([['r1', 4]]);
    const s = { getRowIndex: (id: string) => rows.get(id), getColIndex: () => undefined };
    const data: SheetOpaqueData = {
      fragments: [{ element: 'somethingNew', xml: '<somethingNew/>' }, { element: 'legacyDrawing', xml: '<legacyDrawing/>' }],
      edits: 1,
      colBreaks: [{ id: 'cx' }, { id: 'cy', at: 27 }],
      rowBreaks: [{ id: 'rx' }],
      ignoredErrors: [{ regions: [{ startRowId: 'r1', startColId: 'c1', endRowId: 'r1', endColId: 'c1' }], flags: ['formula'] }],
    };
    const { sheet, notes } = resolveSheetOpaqueNoted(s, data);
    expect(sheet.fragments.map((f) => f.element)).toEqual(['somethingNew', 'legacyDrawing']);
    expect(notes).toEqual([
      { what: 'ignored errors', range: '', reason: 'dropped' },
      { what: 'page breaks', range: '', reason: 'dropped' },
      { what: 'page breaks', range: '', reason: 'dropped' },
      { what: 'page breaks', range: 'column AB', reason: 'dropped' },
      { what: 'form controls', range: '', reason: 'stays' },
    ]);
    expect(stayPut('legacyDrawing')).toBe(true);
    // (the objects of a drawing are moved, so the drawing itself no longer stays: objects.ts)
    expect(stayPut('drawing')).toBe(false);
    expect(stayPut('extLst')).toBe(false);
  });

  it('tells a text that is not a plain range only once the sheet was edited', () => {
    const s = { getRowIndex: () => undefined, getColIndex: () => undefined };
    const fragments = [{ element: 'extLst', xml: '<a>Rates</a>', anchors: [{ start: 3, end: 8, fixed: 'Rates' }] }];
    const env = { fileName: () => 'S', rowIndex: () => undefined, colIndex: () => undefined };
    expect(resolveSheetOpaqueNoted(s, { fragments }, { env, sheetId: 'x' }).notes).toEqual([]);
    expect(resolveSheetOpaqueNoted(s, { fragments, edits: 2 }, { env, sheetId: 'x' }).notes).toEqual([{ what: 'extensions (sparklines, slicers, conditional formats)', range: 'Rates', reason: 'notPlain' }]);
    // (an element with anchors, resolved without the places to look them up in, comes back as it was)
    expect(resolveSheetOpaqueNoted(s, { fragments, edits: 2 }).sheet.fragments).toEqual([{ element: 'extLst', xml: '<a>Rates</a>' }]);
  });
});

describe('capPartsForRoom (the room\u2019s caps on kept parts, whatever the import limits were)', () => {
  const part = (n: number, size: number): { hash: string; contentType: string; bytes: Uint8Array } => ({ hash: n.toString(16).padStart(64, '0'), contentType: 'application/xml', bytes: { byteLength: size } as Uint8Array });
  const names = new Map([[part(1, 0).hash, 'xl/charts/chart1.xml']]);

  it('carries what is within the caps, in order, and leaves out a part over the part cap, one that would pass the total, and any past the count, counting them and naming the first few', () => {
    const none = capPartsForRoom([part(1, 10), part(2, MAX_OPAQUE_PART_BYTES)], names);
    expect(none.carried).toHaveLength(2);
    expect(none.left).toEqual({ count: 0, bytes: 0, where: [] });
    const big = capPartsForRoom([part(1, MAX_OPAQUE_PART_BYTES + 1), part(2, 5)], names);
    expect(big.carried.map((p) => p.hash)).toEqual([part(2, 5).hash]);
    expect(big.left).toEqual({ count: 1, bytes: MAX_OPAQUE_PART_BYTES + 1, where: ['xl/charts/chart1.xml'] });
    // the total: four parts of the part cap fill it, the fifth does not fit (a later small one still does)
    const fill = Array.from({ length: MAX_OPAQUE_TOTAL_BYTES / MAX_OPAQUE_PART_BYTES }, (_, i) => part(10 + i, MAX_OPAQUE_PART_BYTES));
    const total = capPartsForRoom([...fill, part(99, MAX_OPAQUE_PART_BYTES), part(98, 1)], names);
    expect(total.carried).toHaveLength(fill.length);
    expect(total.left).toMatchObject({ count: 2, bytes: MAX_OPAQUE_PART_BYTES + 1 });
    // the count, and at most five names
    const many = Array.from({ length: MAX_OPAQUE_PARTS + 8 }, (_, i) => part(1000 + i, 1));
    const counted = capPartsForRoom(many, names);
    expect(counted.carried).toHaveLength(MAX_OPAQUE_PARTS);
    expect(counted.left.count).toBe(8);
    expect(counted.left.where).toHaveLength(5);
    expect(counted.left.where[0]).toBe(many[MAX_OPAQUE_PARTS].hash.slice(0, 12));
  });
});
