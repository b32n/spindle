import { BlockedMap, cellCountOf, takeCellChunks } from '@b32nio/spindle-shared';
import type { SpreadsheetCell, SpreadsheetSheet } from '@b32nio/spindle-shared/export/xlsx';
import { ImportError } from '../../common/import-error';
import { ResultAssembler } from './assemble';
import { PROTOCOL_VERSION, type CellsMessage, type DoneMessage, type SheetMessage } from './protocol';

// The assembler keeps the cells of a sheet as the chunks they came in. What it checked when it put them in a map (a key sent twice, a count that is not the declared one) it still checks,
// without the map: these tests hold it to that with a map as the reference, key stream for key stream.

const v = PROTOCOL_VERSION;
const sheetMsg = (index: number, cellCount: number): SheetMessage => ({ v, type: 'sheet', index, cellCount, sheet: { name: `S${index}`, cells: new Map() } as SpreadsheetSheet });
const cellsMsg = (index: number, keys: string[]): CellsMessage => ({ v, type: 'cells', index, entries: keys.map((k, i) => [k, { value: `${k}#${i}` }]) });
const doneMsg = (sheets: number, cells: number): DoneMessage => ({ v, type: 'done', sheets, cells, result: { warnings: [] } });

type Outcome = { error: string } | { keys: string[]; values: unknown[] };

/** What the assembler does with `chunks` for one sheet that declares `declared` cells: the error code and message, or the cells it hands over. */
function run(chunks: string[][], declared: number): Outcome {
  const a = new ResultAssembler(1_000_000);
  try {
    a.begin({ v, type: 'begin', sheetsTotal: 1 });
    let total = 0;
    for (const keys of chunks) {
      a.cellsChunk(cellsMsg(0, keys));
      total += keys.length;
    }
    a.sheet(sheetMsg(0, declared));
    const cells = a.done(doneMsg(1, total)).sheets[0].cells;
    return { keys: [...cells.keys()], values: [...cells.values()] };
  } catch (e) {
    expect(e).toBeInstanceOf(ImportError);
    expect((e as ImportError).code).toBe('worker-failed');
    return { error: (e as Error).message };
  }
}

/** The same with a `Map` the cells are put in, the way the assembler did: the declared count against its size, and `done` against the pairs received. */
function reference(chunks: string[][], declared: number): 'accepted' | 'refused' {
  const map = new Map<string, number>();
  let received = 0;
  for (const keys of chunks) {
    for (const k of keys) map.set(k, 1);
    received += keys.length;
  }
  return map.size === declared && map.size === received ? 'accepted' : 'refused';
}

const refused = (o: Outcome): o is { error: string } => 'error' in o;

describe('ResultAssembler: the cells of a sheet kept as chunks', () => {
  it('hands the cells over in the order they came, with their own cell objects, whatever the chunk sizes', () => {
    const out = run([['0:0', '0:1'], ['1:0'], [], ['2:5', '3:0']], 5);
    expect(out).toEqual({ keys: ['0:0', '0:1', '1:0', '2:5', '3:0'], values: [{ value: '0:0#0' }, { value: '0:1#1' }, { value: '1:0#0' }, { value: '2:5#0' }, { value: '3:0#1' }] });
  });

  it('holds the cells without a map: the count is the chunks\', the chunks can be taken, and the sheet is left with an empty map', () => {
    const a = new ResultAssembler(100);
    a.begin({ v, type: 'begin', sheetsTotal: 1 });
    const first = cellsMsg(0, ['0:0', '0:1']);
    a.cellsChunk(first);
    a.cellsChunk(cellsMsg(0, ['1:0']));
    a.sheet(sheetMsg(0, 3));
    const sheet = a.done(doneMsg(1, 3)).sheets[0];
    expect(cellCountOf(sheet)).toBe(3);
    const chunks = takeCellChunks<SpreadsheetCell>(sheet);
    expect(chunks?.map((c) => c.map(([k]) => k))).toEqual([['0:0', '0:1'], ['1:0']]);
    expect(chunks?.[0]).toBe(first.entries);
    expect(sheet.cells.size).toBe(0);
  });

  it('makes a BlockedMap, the same entries, when the cells are read as a map', () => {
    const a = new ResultAssembler(100);
    a.begin({ v, type: 'begin', sheetsTotal: 1 });
    a.cellsChunk(cellsMsg(0, ['0:0', '1:0']));
    a.sheet(sheetMsg(0, 2));
    const { cells } = a.done(doneMsg(1, 2)).sheets[0];
    expect(cells).toBeInstanceOf(BlockedMap);
    expect(cells.get('1:0')).toEqual({ value: '1:0#1' });
    expect(cells.has('2:0')).toBe(false);
  });

  it('gives a sheet with no cells an empty map, and refuses a declared count above 0 for it', () => {
    expect(run([], 0)).toEqual({ keys: [], values: [] });
    expect(refused(run([], 2))).toBe(true);
  });

  it('makes no set of keys while the keys come in rising order (a big sheet costs no second copy of its keys), and one set when they do not', () => {
    const Real = globalThis.Set;
    let made = 0;
    class Counting<T> extends Real<T> {
      constructor(items?: Iterable<T> | null) {
        super(items);
        made++;
      }
    }
    globalThis.Set = Counting as unknown as SetConstructor;
    try {
      // (the assembler makes sets of its own, for the strings: what is compared is the same stream of chunks, in rising order and not)
      expect(run([['0:0', '1:0'], ['2:0', '3:0'], ['4:5']], 5)).toMatchObject({ keys: ['0:0', '1:0', '2:0', '3:0', '4:5'] });
      const rising = made;
      made = 0;
      expect(run([['0:0', '2:0'], ['1:0', '3:0'], ['0:5']], 5)).toMatchObject({ keys: ['0:0', '2:0', '1:0', '3:0', '0:5'] });
      expect(made).toBe(rising + 1);
    } finally {
      globalThis.Set = Real;
    }
  });

  describe('a key sent twice', () => {
    it('across two chunks, in order: refused (the sheet has fewer cells than the pairs it was sent)', () => {
      expect(run([['0:0', '0:1'], ['0:1', '0:2']], 3)).toEqual({ error: 'The import worker sent something unexpected (done).' });
      // (and when the head declares the pairs it was sent, the count is wrong at the head)
      expect(run([['0:0', '0:1'], ['0:1', '0:2']], 4)).toEqual({ error: 'The import worker sent something unexpected (a sheet whose cells are not the number it declared).' });
    });

    it('within one chunk: refused', () => {
      expect(refused(run([['0:0', '0:0']], 1))).toBe(true);
      expect(run([['0:0', '0:0']], 2)).toEqual({ error: 'The import worker sent something unexpected (a sheet whose cells are not the number it declared).' });
    });

    it('the key of the last cell of a chunk at the start of the next', () => {
      expect(refused(run([['5:5'], ['5:5']], 1))).toBe(true);
    });

    it('after the order has broken, in an earlier chunk, in the same chunk, and the first one after the break', () => {
      expect(refused(run([['3:0', '1:0'], ['3:0']], 2))).toBe(true);
      expect(refused(run([['3:0', '1:0', '3:0']], 2))).toBe(true);
      expect(refused(run([['3:0', '1:0'], ['1:0']], 2))).toBe(true);
      // (the earliest key, which was read while the keys were in order)
      expect(refused(run([['0:0', '1:0', '2:0'], ['x', '0:0']], 4))).toBe(true);
    });

    it('as the same row and column written another way is not the same key: it is two cells, as it is for a Map', () => {
      expect(run([['1:2', '01:2']], 2)).toMatchObject({ keys: ['1:2', '01:2'] });
      expect(run([['01:2', '1:2']], 2)).toMatchObject({ keys: ['01:2', '1:2'] });
    });
  });

  describe('the count of the head', () => {
    it('is refused when it is more than the cells sent (a missing cell), and when it is less', () => {
      expect(refused(run([['0:0', '0:1']], 3))).toBe(true);
      expect(refused(run([['0:0', '0:1']], 1))).toBe(true);
      expect(run([['0:0', '0:1']], 3)).toEqual({ error: 'The import worker sent something unexpected (a sheet whose cells are not the number it declared).' });
    });

    it('is the number of cells in a sheet whose chunks span the order, by one cell either way', () => {
      expect(refused(run([['0:0'], ['0:1'], ['0:2']], 2))).toBe(true);
      expect(refused(run([['0:0'], ['0:1'], ['0:2']], 4))).toBe(true);
      expect(run([['0:0'], ['0:1'], ['0:2']], 3)).toMatchObject({ keys: ['0:0', '0:1', '0:2'] });
    });
  });

  describe('keys that are out of order', () => {
    it('rows going back, a column going back in the same row, and the same position twice, are kept in the order sent when none repeats', () => {
      expect(refused(run([['5:0', '2:0'], ['2:1', '2:0']], 3))).toBe(true);
      expect(run([['5:0', '2:0'], ['2:1', '1:9']], 4)).toMatchObject({ keys: ['5:0', '2:0', '2:1', '1:9'] });
      expect(run([['0:3', '0:1', '0:2']], 3)).toMatchObject({ keys: ['0:3', '0:1', '0:2'] });
    });

    it('rows that arrive in a later chunk before the rows of an earlier one', () => {
      expect(run([['10:0', '10:1'], ['3:0', '3:1'], ['11:0']], 5)).toMatchObject({ keys: ['10:0', '10:1', '3:0', '3:1', '11:0'] });
    });

    it('keys that are not two plain numbers (empty, letters, a sign, a space, a third part, an exponent, a fraction, more digits than a number holds) are cells, once each', () => {
      const odd = ['', ':', 'a:b', '1:', ':1', '1:2:3', '-1:2', '1: 2', '1e3:2', '1.5:2', '0x1:2', '9'.repeat(16) + ':1', '1:' + '9'.repeat(16), 'x'];
      for (const key of odd) {
        expect(run([['0:0', key, '9:9']], 3)).toMatchObject({ keys: ['0:0', key, '9:9'] });
        expect(refused(run([['0:0', key, key]], 2))).toBe(true);
        expect(run([[key]], 1)).toMatchObject({ keys: [key] });
      }
    });

    it('keys of 15 digits are ordered as numbers, and 16 digits is the first that is not trusted to be (and is still a cell, once)', () => {
      const big = '9'.repeat(15);
      expect(run([[`${big}:${big}`, `${big}:${big}`]], 1)).toMatchObject({ error: expect.any(String) });
      expect(run([['1:1', `${big}:1`, `${big}:2`]], 3)).toMatchObject({ keys: ['1:1', `${big}:1`, `${big}:2`] });
      expect(refused(run([[`${'9'.repeat(16)}:1`, `${'9'.repeat(16)}:1`]], 1))).toBe(true);
      expect(refused(run([['1:1', `1:${'9'.repeat(16)}`, `1:${'9'.repeat(16)}`]], 2))).toBe(true);
    });
  });

  it('agrees with a Map on 4,000 random key streams (in order, out of order, odd keys, repeats; any chunking; any declared count near the truth)', () => {
    let seed = 0x1badf00d;
    const next = (): number => {
      seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0;
      return seed / 0x100000000;
    };
    const pick = <T>(list: T[]): T => list[Math.floor(next() * list.length)];
    const odd = ['', 'x', '1:', 'a:b', '01:1', '1:2:3', '9999999999999999:1'];
    for (let round = 0; round < 4000; round++) {
      const mode = round % 4;
      const total = Math.floor(next() * 14);
      const keys: string[] = [];
      let row = 0;
      let col = 0;
      for (let i = 0; i < total; i++) {
        if (mode === 0) {
          // rising: a new row, or the next column of the row
          if (next() < 0.4) {
            row += 1 + Math.floor(next() * 3);
            col = 0;
          } else col += 1 + Math.floor(next() * 3);
          keys.push(`${row}:${col}`);
        } else if (mode === 1) keys.push(`${Math.floor(next() * 4)}:${Math.floor(next() * 4)}`);
        else if (mode === 2) keys.push(next() < 0.25 ? pick(odd) : `${i}:${Math.floor(next() * 3)}`);
        else keys.push(keys.length > 0 && next() < 0.2 ? pick(keys) : `${i}:0`);
      }
      const chunks: string[][] = [];
      for (let i = 0; i < keys.length; ) {
        const size = Math.floor(next() * 5);
        chunks.push(keys.slice(i, i + size));
        i += size;
        if (size === 0 && chunks.length > 40) break;
      }
      const flat = chunks.flat();
      const distinct = new Set(flat).size;
      const declared = pick([distinct, distinct, flat.length, distinct + 1, Math.max(0, distinct - 1)]);
      const outcome = run(chunks, declared);
      const expected = reference(chunks, declared);
      if (expected === 'refused') {
        if (!refused(outcome)) throw new Error(`accepted what a map refuses: ${JSON.stringify(chunks)} declared ${declared}`);
      } else {
        if (refused(outcome)) throw new Error(`refused what a map accepts: ${JSON.stringify(chunks)} declared ${declared}`);
        expect(outcome.keys).toEqual([...new Set(flat)]);
      }
    }
  });
});
