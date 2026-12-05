import {
  anchorSheetOpaque,
  hasUnanchoredOpaque,
  resolveSheetOpaque,
  sanitizeSheetOpaque,
  sanitizeWorkbookOpaque,
  sheetItems,
  tally,
  workbookItems,
  MAX_OPAQUE_PARTS,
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
  it('knows which content the editor does not move with the rows and columns: the anchors inside drawings, form controls and embedded objects (plan S16); not page setup, tables, extensions or a pivot table', () => {
    expect(hasUnanchoredOpaque(undefined)).toBe(false);
    expect(hasUnanchoredOpaque({ fragments: [{ element: 'pageSetup', xml: 'x' }], rowBreaks: [{ id: 'r' }] })).toBe(false);
    expect(hasUnanchoredOpaque({ fragments: [{ element: 'drawing', xml: 'x' }] })).toBe(true);
    // (a pivot table is a relationship: its location is anchored inside its part, and a table, an extension and the rest by the ranges in their text)
    expect(hasUnanchoredOpaque({ fragments: [], rels: [{ id: 'a', type: 'pivotTable', target: 'x' }] })).toBe(false);
    expect(hasUnanchoredOpaque({ fragments: [{ element: 'extLst', xml: 'x' }, { element: 'tableParts', xml: 'x' }] })).toBe(false);
  });
  it('names it as a person would, one item for each kind, in the order met', () => {
    expect(tally(['drawing', 'pageSetup', 'drawing', 'printOptions', 'somethingElse'])).toEqual([{ label: 'drawing (charts, shapes, images)', count: 2 }, { label: 'page setup', count: 2 }, { label: 'somethingElse', count: 1 }]);
    expect(
      sheetItems({ fragments: [{ element: 'extLst', xml: 'x' }], rels: [{ id: 'a', type: `${R}/pivotTable`, target: 'x' }], rowBreaks: [{ id: 'r' }], colBreaks: [{ id: 'c' }], ignoredErrors: [{ regions: [], flags: [] }] })
    ).toEqual([{ label: 'extensions (sparklines, slicers, conditional formats)', count: 1 }, { label: 'pivot tables', count: 1 }, { label: 'page breaks', count: 2 }, { label: 'ignored errors', count: 1 }]);
    expect(workbookItems({ parts: [], fragments: [{ element: 'externalReferences', xml: 'x' }], rels: [{ id: 'a', type: `${R}/customXml`, target: 'x' }] })).toEqual([{ label: 'external links', count: 1 }, { label: 'custom XML', count: 1 }]);
  });
});
