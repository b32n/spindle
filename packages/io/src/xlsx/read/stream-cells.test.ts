import type { SpreadsheetCell, SpreadsheetLink } from '@b32nio/spindle-shared/export/xlsx';
import { copyOf, StreamedCells, type CellPatch, type CellStream } from './stream-cells';
import type { RangeBounds } from './cell-ref';

// The tracker that hands a sheet's cells to a stream as they are read, and the patches it makes of what the sheet's own map would have done afterwards.

const cell = (value: number | string): SpreadsheetCell => ({ value });
const range = (startRow: number, startCol: number, endRow: number, endCol: number): RangeBounds => ({ startRow, startCol, endRow, endCol });

interface Rec {
  stream: CellStream;
  chunks: Array<Array<[string, SpreadsheetCell]>>;
  patches: CellPatch[];
  ended: number[];
  /** What the stream returns from `chunk` and `patch` (a promise makes the reader wait). */
  hold: { next: Promise<void> | undefined };
}

function recorder(chunkCells: number): Rec {
  const rec: Rec = {
    chunks: [],
    patches: [],
    ended: [],
    hold: { next: undefined },
    stream: {
      chunkCells,
      chunk: (entries) => {
        rec.chunks.push(entries);
        const w = rec.hold.next;
        rec.hold.next = undefined;
        return w;
      },
      patch: (p) => {
        rec.patches.push(p);
        const w = rec.hold.next;
        rec.hold.next = undefined;
        return w;
      },
      end: (n) => void rec.ended.push(n),
    },
  };
  return rec;
}

/** Runs `finish` to its end, counting the promises it yields. */
function finish(tracker: StreamedCells, dropped: Uint8Array | undefined, links = { ordinals: [] as number[], values: [] as Array<string | SpreadsheetLink> }): number {
  let waits = 0;
  for (const step = tracker.finish(dropped, links); !step.next().done; ) waits++;
  return waits;
}

describe('StreamedCells: the cells in order', () => {
  it('sends a chunk when it is full, the rest at the end, and ends with the count', () => {
    const rec = recorder(2);
    const t = new StreamedCells(rec.stream);
    for (let c = 0; c < 5; c++) t.add(0, c, cell(c));
    expect(rec.chunks.map((c) => c.map(([k]) => k))).toEqual([['0:0', '0:1'], ['0:2', '0:3']]);
    expect(t.count).toBe(5);
    finish(t, undefined);
    expect(rec.chunks.map((c) => c.map(([k]) => k))).toEqual([['0:0', '0:1'], ['0:2', '0:3'], ['0:4']]);
    expect(rec.patches).toEqual([]);
    expect(rec.ended).toEqual([5]);
  });

  it('sends nothing for a sheet with no cell and ends with 0', () => {
    const rec = recorder(2);
    finish(new StreamedCells(rec.stream), undefined);
    expect(rec.chunks).toEqual([]);
    expect(rec.ended).toEqual([0]);
  });

  it('grows its tables past 1,024 cells and keeps every position', () => {
    const rec = recorder(1_000_000);
    const t = new StreamedCells(rec.stream);
    for (let r = 0; r < 2_100; r++) t.add(r, 3, cell(r));
    expect(t.extent(undefined)).toEqual({ row: 2_099, col: 3 });
    const dropped = t.covered([range(5, 3, 2_050, 3)]) as Uint8Array;
    expect(dropped.reduce((n, d) => n + d, 0)).toBe(2_045);
    expect(dropped[5]).toBe(0);
    expect(dropped[6]).toBe(1);
    expect(dropped[2_050]).toBe(1);
    expect(dropped[2_051]).toBe(0);
  });

  it('makes the reader wait for a chunk the stream is not ready for: the promise is in `waiting`', () => {
    const rec = recorder(1);
    const t = new StreamedCells(rec.stream);
    const gate = Promise.resolve();
    rec.hold.next = gate;
    t.add(0, 0, cell(1));
    expect(t.waiting).toBe(gate);
    t.waiting = undefined;
    t.add(0, 1, cell(2));
    expect(t.waiting).toBeUndefined();
  });

  it('waits for a pending chunk before it ends, and for each patch and the last chunk the stream holds back', () => {
    const rec = recorder(2);
    const t = new StreamedCells(rec.stream);
    rec.hold.next = Promise.resolve();
    t.add(0, 0, cell(1));
    t.add(0, 1, cell(2));
    expect(t.waiting).toBeDefined();
    t.add(0, 2, cell(3));
    rec.hold.next = Promise.resolve();
    expect(finish(t, undefined)).toBe(2);
    expect(rec.ended).toEqual([3]);
  });
});

describe('StreamedCells: a cell reference that comes again', () => {
  it('replaces a cell not sent yet where it is, keeping its place', () => {
    const rec = recorder(10);
    const t = new StreamedCells(rec.stream);
    t.add(0, 0, cell('a'));
    t.add(0, 1, cell('b'));
    t.add(0, 0, cell('c'));
    expect(t.count).toBe(2);
    finish(t, undefined);
    expect(rec.chunks).toEqual([[['0:0', cell('c')], ['0:1', cell('b')]]]);
    expect(rec.patches).toEqual([]);
  });

  it('sends a patch for a cell sent already, one entry for a cell replaced many times (the last value), in messages of a chunk', () => {
    const rec = recorder(2);
    const t = new StreamedCells(rec.stream);
    for (let c = 0; c < 6; c++) t.add(0, c, cell(c));
    t.add(0, 0, cell('x'));
    t.add(0, 0, cell('y'));
    t.add(0, 1, cell('z'));
    t.add(0, 2, cell('w'));
    expect(t.count).toBe(6);
    finish(t, undefined);
    expect(rec.patches).toEqual([
      { kind: 'replace', entries: [[0, cell('y')], [1, cell('z')]] },
      { kind: 'replace', entries: [[2, cell('w')]] },
    ]);
    expect(rec.ended).toEqual([6]);
  });

  it('knows a position from the cells before it when the cells come out of order', () => {
    const rec = recorder(100);
    const t = new StreamedCells(rec.stream);
    t.add(2, 0, cell(1));
    t.add(1, 0, cell(2));
    t.add(0, 0, cell(3));
    t.add(1, 0, cell(4));
    t.add(2, 0, cell(5));
    expect(t.count).toBe(3);
    finish(t, undefined);
    expect(rec.chunks.flat().map(([k, c]) => [k, c.value])).toEqual([['2:0', 5], ['1:0', 4], ['0:0', 3]]);
  });
});

describe('StreamedCells: positions', () => {
  it('tells apart two positions whose row and column add up alike (the last column of a row and the first of the next)', () => {
    const rec = recorder(100);
    const t = new StreamedCells(rec.stream);
    t.add(1, 0, cell('a'));
    t.add(0, 16_383, cell('b'));
    expect(t.count).toBe(2);
    t.add(0, 16_383, cell('c'));
    t.add(1, 0, cell('d'));
    expect(t.count).toBe(2);
    finish(t, undefined);
    expect(rec.chunks.flat().map(([k, c]) => [k, c.value])).toEqual([['1:0', 'd'], ['0:16383', 'c']]);
  });
});

describe('StreamedCells: merges and links', () => {
  /** 3 rows of 3 cells, chunks of 4: ordinal = row * 3 + column. */
  const grid = (chunkCells: number): { rec: Rec; t: StreamedCells } => {
    const rec = recorder(chunkCells);
    const t = new StreamedCells(rec.stream);
    for (let r = 0; r < 3; r++) for (let c = 0; c < 3; c++) t.add(r, c, cell(r * 3 + c));
    return { rec, t };
  };

  it('finds the cells a merge covers but its first, counting the merges that start on a cell', () => {
    const { t } = grid(100);
    expect([...(t.covered([range(0, 0, 1, 1)]) as Uint8Array)]).toEqual([0, 1, 0, 1, 1, 0, 0, 0, 0]);
    // a second merge that starts on a covered cell keeps it
    expect([...(t.covered([range(0, 0, 1, 1), range(1, 1, 2, 2)]) as Uint8Array)]).toEqual([0, 1, 0, 1, 1, 1, 0, 1, 1]);
    expect(t.covered([range(0, 0, 0, 0)])).toBeUndefined();
    expect(t.covered([])).toBeUndefined();
    expect(new StreamedCells(recorder(1).stream).covered([range(0, 0, 5, 5)])).toBeUndefined();
  });

  it('gives the extent of the cells kept', () => {
    const { t } = grid(100);
    expect(t.extent(undefined)).toEqual({ row: 2, col: 2 });
    const dropped = new Uint8Array(9);
    dropped[8] = 1;
    dropped[5] = 1;
    dropped[2] = 1;
    expect(t.extent(dropped)).toEqual({ row: 2, col: 1 });
    expect(new StreamedCells(recorder(1).stream).extent(undefined)).toEqual({ row: 0, col: 0 });
  });

  it('sorts the cells by row for the sweep when they came out of order, and gives the same cover', () => {
    const rec = recorder(100);
    const t = new StreamedCells(rec.stream);
    t.add(2, 0, cell('c'));
    t.add(0, 0, cell('a'));
    t.add(1, 0, cell('b'));
    expect([...(t.covered([range(0, 0, 1, 0)]) as Uint8Array)]).toEqual([0, 0, 1]);
    const linked = t.linked(undefined, [range(0, 0, 1, 0)], ['u']);
    expect(linked.ordinals.sort()).toEqual([1, 2]);
  });

  it('puts a link on a cell not sent and drops a cell not sent, with no patch, and the last chunk holds what is left', () => {
    const { rec, t } = grid(100);
    const dropped = t.covered([range(0, 0, 0, 1)]) as Uint8Array;
    const linked = t.linked(dropped, [range(0, 0, 2, 2), range(2, 2, 2, 2)], ['https://a/', { url: 'https://b/' }]);
    finish(t, dropped, linked);
    expect(rec.patches).toEqual([]);
    const sent = rec.chunks.flat();
    expect(sent.map(([k]) => k)).toEqual(['0:0', '0:2', '1:0', '1:1', '1:2', '2:0', '2:1', '2:2']);
    expect(sent.map(([, c]) => c.hyperlink)).toEqual(['https://a/', 'https://a/', 'https://a/', 'https://a/', 'https://a/', 'https://a/', 'https://a/', { url: 'https://b/' }]);
    expect(rec.ended).toEqual([8]);
  });

  it('sends patches for the cells sent: links (not for the cells not sent, not for dropped ones), then drops, in messages of a chunk, before the last chunk', () => {
    const { rec, t } = grid(4);
    expect(rec.chunks.length).toBe(2);
    const dropped = t.covered([range(0, 0, 1, 1)]) as Uint8Array;
    const linked = t.linked(dropped, [range(0, 0, 2, 2)], ['u']);
    finish(t, dropped, linked);
    // sent: ordinals 0..7; the cell 8 is in the last chunk
    expect(rec.patches).toEqual([
      { kind: 'link', ordinals: [0, 2, 5, 6], values: ['u', 'u', 'u', 'u'] },
      { kind: 'link', ordinals: [7], values: ['u'] },
      { kind: 'drop', ordinals: [1, 3, 4] },
    ]);
    expect(rec.chunks.length).toBe(3);
    expect(rec.chunks[2].map(([k, c]) => [k, c.hyperlink])).toEqual([['2:2', 'u']]);
    expect(rec.ended).toEqual([6]);
  });

  it('splits drops in messages of a chunk too, and sends no link patch when every linked cell is in the last chunk', () => {
    const { rec, t } = grid(2);
    const dropped = t.covered([range(0, 0, 1, 2)]) as Uint8Array;
    finish(t, dropped, t.linked(dropped, [range(2, 0, 2, 2)], ['u']));
    expect(rec.patches).toEqual([
      { kind: 'link', ordinals: [6, 7], values: ['u', 'u'] },
      { kind: 'drop', ordinals: [1, 2] },
      { kind: 'drop', ordinals: [3, 4] },
      { kind: 'drop', ordinals: [5] },
    ]);
    const lastOnly = grid(4);
    finish(lastOnly.t, undefined, lastOnly.t.linked(undefined, [range(2, 2, 2, 2)], ['u']));
    expect(lastOnly.rec.patches).toEqual([]);
  });

  it('gives no link for no range or no cell', () => {
    const { t } = grid(100);
    expect(t.linked(undefined, [], [])).toEqual({ ordinals: [], values: [] });
    expect(t.linked(undefined, [range(9, 9, 9, 9)], ['u'])).toEqual({ ordinals: [], values: [] });
    expect(new StreamedCells(recorder(1).stream).linked(undefined, [range(0, 0, 1, 1)], ['u'])).toEqual({ ordinals: [], values: [] });
  });
});

describe('copyOf', () => {
  it('keeps a string and copies an object', () => {
    const link = { url: 'u' };
    expect(copyOf('s')).toBe('s');
    expect(copyOf(link)).toEqual(link);
    expect(copyOf(link)).not.toBe(link);
  });
});
