import { DEFAULT_CHUNK_CELLS, MAX_CHUNK_CELLS, MIN_CHUNK_CELLS, PROTOCOL_VERSION, isTagged, resolveChunkCells } from './protocol';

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
