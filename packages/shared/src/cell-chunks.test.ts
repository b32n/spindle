import { BlockedMap } from './blocked-map';
import { cellCountOf, holdCellChunks, takeCellChunks, type CellChunk } from './cell-chunks';

interface Owner {
  name: string;
  cells: Map<string, number>;
  after: boolean;
}

const chunk = (from: number, n: number): CellChunk<number> => Array.from({ length: n }, (_, i) => [`${from + i}:0`, from + i]);
const owner = (): Owner => ({ name: 'S', cells: new Map(), after: true });

describe('cells held as chunks', () => {
  it('makes the map on the first read: a BlockedMap with the entries in the order of the chunks, the same map every time', () => {
    const o = owner();
    holdCellChunks(o, [chunk(0, 3), chunk(3, 2)], 5);
    const map = o.cells;
    expect(map).toBeInstanceOf(Map);
    expect(map).toBeInstanceOf(BlockedMap);
    expect([...map]).toEqual([...chunk(0, 3), ...chunk(3, 2)]);
    expect(o.cells).toBe(map);
    expect(Object.getOwnPropertyDescriptor(o, 'cells')?.get).toBeUndefined();
  });

  it('is the map the chunks would have made one entry at a time, past the size where a BlockedMap splits into blocks', () => {
    const n = 20_000;
    const chunks = Array.from({ length: n / 2000 }, (_, i) => chunk(i * 2000, 2000));
    const o = owner();
    holdCellChunks(o, chunks, n);
    const reference = new Map(chunks.flat());
    expect(o.cells.size).toBe(n);
    expect([...o.cells.entries()]).toEqual([...reference.entries()]);
    expect(o.cells.get('19999:0')).toBe(19999);
    expect(o.cells.has('20000:0')).toBe(false);
  });

  it('counts the cells without making the map, and counts the map once it is made (and for an owner that holds none)', () => {
    const o = owner();
    holdCellChunks(o, [chunk(0, 4)], 4);
    expect(cellCountOf(o)).toBe(4);
    expect(Object.getOwnPropertyDescriptor(o, 'cells')?.get).toBeDefined();
    expect(o.cells.size).toBe(4);
    o.cells.delete('0:0');
    expect(cellCountOf(o)).toBe(3);
    expect(cellCountOf({ cells: new Map([['a', 1]]) })).toBe(1);
  });

  it('keeps the place of the property among the keys of the owner, before and after the map is made, and shows it to a spread, JSON and Object.keys', () => {
    const o = owner();
    holdCellChunks(o, [chunk(0, 2)], 2);
    expect(Object.keys(o)).toEqual(['name', 'cells', 'after']);
    expect(Object.keys({ ...o })).toEqual(['name', 'cells', 'after']);
    expect(JSON.stringify({ ...o, cells: undefined })).toBe('{"name":"S","after":true}');
    void o.cells;
    expect(Object.keys(o)).toEqual(['name', 'cells', 'after']);
    expect(Object.getOwnPropertyDescriptor(o, 'cells')).toMatchObject({ enumerable: true, configurable: true, writable: true });
  });

  it('gives the chunks to the one that takes them, leaves an empty BlockedMap, and then has none to give', () => {
    const o = owner();
    const chunks = [chunk(0, 2), chunk(2, 2)];
    holdCellChunks(o, chunks, 4);
    expect(takeCellChunks(o)).toBe(chunks);
    expect(o.cells).toBeInstanceOf(BlockedMap);
    expect(o.cells.size).toBe(0);
    expect(cellCountOf(o)).toBe(0);
    expect(takeCellChunks(o)).toBeUndefined();
  });

  it('gives nothing to take once the map has been made, or when the cells were never held as chunks', () => {
    const o = owner();
    holdCellChunks(o, [chunk(0, 2)], 2);
    void o.cells;
    expect(takeCellChunks(o)).toBeUndefined();
    expect(o.cells.size).toBe(2);
    const plain = owner();
    plain.cells.set('x', 1);
    expect(takeCellChunks(plain)).toBeUndefined();
    expect(plain.cells.size).toBe(1);
  });

  it('is replaced by what is assigned to it, and the held chunks are let go', () => {
    const o = owner();
    holdCellChunks(o, [chunk(0, 2)], 2);
    const mine = new Map([['q', 9]]);
    o.cells = mine;
    expect(o.cells).toBe(mine);
    expect(takeCellChunks(o)).toBeUndefined();
    expect(cellCountOf(o)).toBe(1);
  });

  it('holds an owner at a time: another owner of the same chunks is not touched', () => {
    const a = owner();
    const b = owner();
    holdCellChunks(a, [chunk(0, 1)], 1);
    holdCellChunks(b, [chunk(5, 2)], 2);
    expect([...a.cells.keys()]).toEqual(['0:0']);
    expect(cellCountOf(b)).toBe(2);
    expect([...b.cells.keys()]).toEqual(['5:0', '6:0']);
  });
});
