import { DEFAULT_CHUNK_CELLS, DEFAULT_CREDIT, MAX_CHUNK_CELLS, MAX_CREDIT, MIN_CHUNK_CELLS, PROTOCOL_VERSION, isCount, isLossReport, isTagged, resolveChunkCells, resolveCredit } from './protocol';

describe('resolveChunkCells', () => {
  it('keeps a whole number in range, cuts a number outside it down, and gives the default for anything that is not a finite number', () => {
    expect(resolveChunkCells(50)).toBe(50);
    expect(resolveChunkCells(7.9)).toBe(7);
    expect(resolveChunkCells(0)).toBe(MIN_CHUNK_CELLS);
    expect(resolveChunkCells(-5)).toBe(MIN_CHUNK_CELLS);
    expect(resolveChunkCells(1e12)).toBe(MAX_CHUNK_CELLS);
    for (const bad of [undefined, null, NaN, Infinity, -Infinity, '20', {}, []]) expect(resolveChunkCells(bad)).toBe(DEFAULT_CHUNK_CELLS);
  });
});

describe('isTagged', () => {
  it('takes an object of this protocol version with a string type', () => {
    expect(isTagged({ v: PROTOCOL_VERSION, type: 'ready' })).toBe(true);
    expect(isTagged({ v: PROTOCOL_VERSION + 1, type: 'ready' })).toBe(false);
    expect(isTagged({ v: PROTOCOL_VERSION, type: 5 })).toBe(false);
    for (const bad of [null, undefined, 'ready', 3, true]) expect(isTagged(bad)).toBe(false);
  });
});

describe('resolveCredit', () => {
  it('keeps a whole number from 1 to the maximum, cuts others down, and gives the default for anything that is not a finite number', () => {
    expect(resolveCredit(3)).toBe(3);
    expect(resolveCredit(2.9)).toBe(2);
    expect(resolveCredit(0)).toBe(1);
    expect(resolveCredit(-4)).toBe(1);
    expect(resolveCredit(1e9)).toBe(MAX_CREDIT);
    for (const bad of [undefined, null, NaN, Infinity, '4', {}]) expect(resolveCredit(bad)).toBe(DEFAULT_CREDIT);
  });
});

describe('isCount', () => {
  it('is a whole number from 0 up', () => {
    for (const ok of [0, 1, 1e9]) expect(isCount(ok)).toBe(true);
    for (const bad of [-1, 1.5, NaN, Infinity, '1', null, undefined]) expect(isCount(bad)).toBe(false);
  });
});

describe('isLossReport', () => {
  const item = { id: 'a', label: 'b', count: 1, effect: 'c' };
  it('takes a format and items with their texts and count, with an optional list of places', () => {
    expect(isLossReport({ format: 'xlsx', items: [] })).toBe(true);
    expect(isLossReport({ format: 'xlsx', items: [item, { ...item, where: ['S'] }, { ...item, state: 'kept' }] })).toBe(true);
  });
  it('refuses anything else', () => {
    for (const bad of [null, 'x', 3, {}, { format: 1, items: [] }, { format: 'xlsx' }, { format: 'xlsx', items: {} }, { format: 'xlsx', items: [null] }]) expect(isLossReport(bad)).toBe(false);
    for (const wrong of [{ ...item, id: 1 }, { ...item, label: 1 }, { ...item, effect: 1 }, { ...item, count: -1 }, { ...item, count: 'x' }, { ...item, where: 'S' }, { ...item, where: [1] }]) expect(isLossReport({ format: 'xlsx', items: [wrong] })).toBe(false);
  });
});
