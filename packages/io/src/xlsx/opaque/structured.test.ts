import { IGNORED_ERROR_FLAGS, isIgnoredErrorFlag, MAX_BREAKS, MAX_IGNORED_ERRORS, MAX_IGNORED_RANGES, MAX_SQREF_CHARS, StructuredKept } from './structured';

const attrs = (o: Record<string, string>): Record<string, string> => Object.assign(Object.create(null), o);

describe('sections', () => {
  it('opens each of the three once and says when one is repeated; other names are no section', () => {
    const kept = new StructuredKept();
    expect(kept.section('rowBreaks')).toBe('new');
    expect(kept.section('colBreaks')).toBe('new');
    expect(kept.section('ignoredErrors')).toBe('new');
    expect(kept.section('rowBreaks')).toBe('repeated');
    expect(kept.section('ignoredErrors')).toBe('repeated');
    expect(kept.section('sheetData')).toBeUndefined();
    expect(kept.rowBreaks).toEqual([]);
    expect(kept.colBreaks).toEqual([]);
    expect(kept.ignoredErrors).toEqual([]);
  });
});

describe('brk', () => {
  const rows = (): StructuredKept => {
    const k = new StructuredKept();
    k.section('rowBreaks');
    k.section('colBreaks');
    return k;
  };
  it('keeps the id, the extent and the flags the file format allows', () => {
    const k = rows();
    expect(k.brk('row', attrs({ id: '20', min: '0', max: '16383', man: '1', pt: 'true' }), true)).toBe(true);
    expect(k.brk('col', attrs({ id: '3', man: '0' }), true)).toBe(true);
    expect(k.rowBreaks).toEqual([{ id: 20, min: 0, max: 16383, man: true, pt: true }]);
    expect(k.colBreaks).toEqual([{ id: 3 }]);
  });
  it('refuses an id that is not a position of the sheet (row 1,048,576 and column 16,384 are past it), and an extent that is not one is left out', () => {
    const k = rows();
    for (const id of [undefined, '-1', 'x', '1048576', '1.5']) expect(k.brk('row', attrs(id === undefined ? {} : { id }), true)).toBe(false);
    expect(k.brk('col', attrs({ id: '16384' }), true)).toBe(false);
    expect(k.invalid).toBe(6);
    expect(k.brk('row', attrs({ id: '1', min: '16384', max: '-1' }), true)).toBe(true);
    expect(k.rowBreaks).toEqual([{ id: 1 }]);
    expect(k.brk('col', attrs({ id: '1', min: '1048576', max: '1048575' }), true)).toBe(true);
    expect(k.colBreaks).toEqual([{ id: 1, max: 1048575 }]);
  });
  it('counts what is over the limit of one axis, or over the package budget, and never keeps it', () => {
    const k = rows();
    for (let i = 0; i < MAX_BREAKS; i++) k.brk('row', attrs({ id: String(i) }), true);
    expect(k.brk('row', attrs({ id: '9000' }), true)).toBe(false);
    expect(k.brk('col', attrs({ id: '1' }), false)).toBe(false);
    expect(k.overLimit).toBe(2);
    expect(k.rowBreaks).toHaveLength(MAX_BREAKS);
    expect(k.colBreaks).toEqual([]);
  });
});

describe('ignoredError', () => {
  const sheet = (): StructuredKept => {
    const k = new StructuredKept();
    k.section('ignoredErrors');
    return k;
  };
  it('keeps the ranges of its sqref (a cell or a range, many) and the checks it switches off, by the names of the file format', () => {
    const k = sheet();
    expect(k.ignoredError(attrs({ sqref: ' A1:B2 D4  F6 ', numberStoredAsText: '1', formula: 'true', evalError: '0', bogus: '1' }), 10)).toBe(3);
    expect(k.ignoredErrors).toEqual([
      {
        ranges: [
          { startRow: 0, startCol: 0, endRow: 1, endCol: 1 },
          { startRow: 3, startCol: 3, endRow: 3, endCol: 3 },
          { startRow: 5, startCol: 5, endRow: 5, endCol: 5 },
        ],
        flags: ['numberStoredAsText', 'formula'],
      },
    ]);
  });
  it('drops a range that is not one and an entry that has none or has no sqref, and counts them', () => {
    const k = sheet();
    expect(k.ignoredError(attrs({ sqref: 'A1 nonsense B2' }), 10)).toBe(2);
    expect(k.ignoredError(attrs({ sqref: 'nonsense' }), 10)).toBe(0);
    expect(k.ignoredError(attrs({}), 10)).toBe(0);
    expect(k.ignoredError(attrs({ sqref: 'A1'.padEnd(MAX_SQREF_CHARS + 1, ' ') }), 10)).toBe(0);
    expect(k.invalid).toBe(4);
    expect(k.ignoredErrors).toHaveLength(1);
  });
  it('is cut by the budget, the entries a sheet may have and the ranges one entry may have, and counts the cuts', () => {
    const k = sheet();
    expect(k.ignoredError(attrs({ sqref: 'A1' }), 0)).toBe(0);
    expect(k.ignoredError(attrs({ sqref: 'A1 A2 A3' }), 2)).toBe(2);
    const many = Array.from({ length: MAX_IGNORED_RANGES + 5 }, (_, i) => `A${i + 1}`).join(' ');
    expect(k.ignoredError(attrs({ sqref: many.slice(0, MAX_SQREF_CHARS) }), 1_000_000)).toBe(MAX_IGNORED_RANGES);
    expect(k.overLimit).toBe(3);
    const full = sheet();
    for (let i = 0; i < MAX_IGNORED_ERRORS; i++) full.ignoredError(attrs({ sqref: 'A1' }), 1_000_000);
    expect(full.ignoredError(attrs({ sqref: 'A1' }), 1_000_000)).toBe(0);
    expect(full.overLimit).toBe(1);
  });
});

describe('the flags', () => {
  it('are the checks of CT_IgnoredError', () => {
    expect(IGNORED_ERROR_FLAGS).toHaveLength(9);
    for (const f of IGNORED_ERROR_FLAGS) expect(isIgnoredErrorFlag(f)).toBe(true);
    for (const f of ['sqref', '__proto__', 'constructor', 'toString', '']) expect(isIgnoredErrorFlag(f)).toBe(false);
  });
});
