import { cellCountOf, takeCellChunks } from '@b32nio/spindle-shared';
import type { SpreadsheetCell, SpreadsheetSheet } from '@b32nio/spindle-shared/export/xlsx';
import { ImportError } from '../../common/import-error';
import { patchWorkBound, ResultAssembler } from './assemble';
import { PROTOCOL_VERSION, type CellsMessage, type PatchMessage, type SheetMessage } from './protocol';
import { seeded } from './stream-support';

// What the page holds a patch to: at most a chunk of entries, a cell replaced or linked once, no `replace` or `link` after a `drop`, no drop of a linked cell; and what a patch costs the page
// (the drops are applied as each patch arrives, in work that does not grow with the sheet: a merge over a million cells is not one long task at the sheet's head).

const v = PROTOCOL_VERSION;
const cells = (index: number, keys: string[]): CellsMessage => ({ v, type: 'cells', index, entries: keys.map((k) => [k, { value: k }]) });
const patch = (index: number, p: unknown): PatchMessage => ({ v, type: 'patch', index, patch: p as PatchMessage['patch'] });
const head = (index: number, cellCount: number): SheetMessage => ({ v, type: 'sheet', index, cellCount, sheet: { name: `S${index}`, cells: new Map() } as SpreadsheetSheet });

/** The keys of a million-cell sheet in row-major order: 10 columns. */
const keyOf = (n: number): string => `${Math.floor(n / 10)}:${n % 10}`;

function refusal(run: () => void): string | undefined {
  try {
    run();
  } catch (e) {
    expect(e).toBeInstanceOf(ImportError);
    expect((e as ImportError).code).toBe('worker-failed');
    return (e as Error).message;
  }
  return undefined;
}

/** An assembler with chunks of 2 (`chunkCells` 2) that has received 8 cells of sheet 0, in 4 chunks. */
function eight(chunkCells = 2): ResultAssembler {
  const a = new ResultAssembler(1_000, chunkCells);
  a.begin({ v, type: 'begin', sheetsTotal: 1 });
  for (let c = 0; c < 8; c += 2) a.cellsChunk(cells(0, [keyOf(c), keyOf(c + 1)]));
  return a;
}

describe('ResultAssembler: what a patch may be', () => {
  it.each([
    ['a replace', { kind: 'replace', entries: [[0, { value: 1 }], [1, { value: 2 }], [2, { value: 3 }]] }],
    ['a link', { kind: 'link', ordinals: [0, 1, 2], values: ['a', 'b', 'c'] }],
    ['a drop', { kind: 'drop', ordinals: [0, 1, 2] }],
  ])('refuses %s of more entries than a chunk', (_name, p) => {
    expect(refusal(() => eight().patch(patch(0, p)))).toBe('The import worker sent something unexpected (a patch with more entries than a chunk).');
  });

  it.each([
    ['a replace', { kind: 'replace', entries: [[0, { value: 1 }], [1, { value: 2 }]] }],
    ['a link', { kind: 'link', ordinals: [0, 1], values: ['a', 'b'] }],
    ['a drop', { kind: 'drop', ordinals: [0, 1] }],
  ])('takes %s of exactly a chunk of entries', (_name, p) => {
    expect(refusal(() => eight().patch(patch(0, p)))).toBeUndefined();
  });

  it('holds no patch to a size when the assembler was not told the chunk (any size up to the most a chunk can be)', () => {
    const a = new ResultAssembler(100);
    a.begin({ v, type: 'begin', sheetsTotal: 1 });
    a.cellsChunk(cells(0, Array.from({ length: 20 }, (_, i) => keyOf(i))));
    expect(refusal(() => a.patch(patch(0, { kind: 'drop', ordinals: Array.from({ length: 20 }, (_, i) => i) })))).toBeUndefined();
  });

  it('refuses a cell replaced twice, in one patch and in two', () => {
    const one = eight(4);
    expect(refusal(() => one.patch(patch(0, { kind: 'replace', entries: [[3, { value: 1 }], [3, { value: 2 }]] })))).toContain('replaces a cell twice');
    const two = eight(4);
    two.patch(patch(0, { kind: 'replace', entries: [[3, { value: 1 }]] }));
    expect(refusal(() => two.patch(patch(0, { kind: 'replace', entries: [[2, { value: 1 }], [3, { value: 2 }]] })))).toContain('replaces a cell twice');
  });

  it('refuses a cell linked twice, in one patch and in two', () => {
    const one = eight(4);
    expect(refusal(() => one.patch(patch(0, { kind: 'link', ordinals: [5, 5], values: ['a', 'b'] })))).toContain('links a cell twice');
    const two = eight(4);
    two.patch(patch(0, { kind: 'link', ordinals: [5], values: ['a'] }));
    expect(refusal(() => two.patch(patch(0, { kind: 'link', ordinals: [4, 5], values: ['a', 'b'] })))).toContain('links a cell twice');
  });

  it('takes a cell that is replaced and linked (one of each), and a replaced cell that is dropped', () => {
    const a = eight(4);
    a.patch(patch(0, { kind: 'replace', entries: [[1, { value: 'r' }], [2, { value: 's' }]] }));
    a.patch(patch(0, { kind: 'link', ordinals: [1], values: ['https://a/'] }));
    a.patch(patch(0, { kind: 'drop', ordinals: [2] }));
    a.sheet(head(0, 7));
    const sheet = a.done({ v, type: 'done', sheets: 1, cells: 7, result: { warnings: [] } }).sheets[0];
    expect([...sheet.cells.values()].map((c) => [c.value, c.hyperlink])).toEqual([
      ['0:0', undefined],
      ['r', 'https://a/'],
      ['0:3', undefined],
      ['0:4', undefined],
      ['0:5', undefined],
      ['0:6', undefined],
      ['0:7', undefined],
    ]);
  });

  it.each([
    ['replace', { kind: 'replace', entries: [[6, { value: 1 }]] }],
    ['link', { kind: 'link', ordinals: [6], values: ['u'] }],
    ['replace of a cell nothing dropped', { kind: 'replace', entries: [[0, { value: 1 }]] }],
  ])('refuses a %s once a drop has come (the cell may be one that is gone)', (_name, p) => {
    const a = eight(4);
    a.patch(patch(0, { kind: 'drop', ordinals: [2] }));
    expect(refusal(() => a.patch(patch(0, p)))).toContain('may be dropped already');
  });

  it('refuses a drop of a cell that was given a link, and of one that is linked in the same message order', () => {
    const a = eight(4);
    a.patch(patch(0, { kind: 'link', ordinals: [5], values: ['u'] }));
    expect(refusal(() => a.patch(patch(0, { kind: 'drop', ordinals: [4, 5] })))).toContain('drops a cell that was linked');
  });

  it('takes a drop of a cell that was replaced but not linked, and of one above the linked cells', () => {
    const a = eight(4);
    a.patch(patch(0, { kind: 'link', ordinals: [5], values: ['u'] }));
    expect(refusal(() => a.patch(patch(0, { kind: 'drop', ordinals: [4, 6] })))).toBeUndefined();
  });

  it('refuses nothing it did before for a drop in order across messages, and counts the cells the drops take out', () => {
    const a = eight(3);
    a.patch(patch(0, { kind: 'drop', ordinals: [0, 3, 4] }));
    a.patch(patch(0, { kind: 'drop', ordinals: [5, 7] }));
    a.sheet(head(0, 3));
    expect(a.cellsReceived).toBe(3);
  });
});

/** What each patch cost, by the assembler's own count. */
function costs(a: ResultAssembler, patches: unknown[]): number[] {
  return patches.map((p) => {
    const before = a.patchWork;
    a.patch(patch(0, p));
    return a.patchWork - before;
  });
}

describe('ResultAssembler: the page\'s work for a patch', () => {
  const CELLS = 1_000_000;
  const CHUNK = 2_000;

  /** A sheet of a million cells (chunks of 2,000), received. */
  function million(): ResultAssembler {
    const a = new ResultAssembler(CELLS, CHUNK);
    a.begin({ v, type: 'begin', sheetsTotal: 1 });
    for (let at = 0; at < CELLS; at += CHUNK) a.cellsChunk(cells(0, Array.from({ length: CHUNK }, (_, i) => keyOf(at + i))));
    return a;
  }
  const held = (a: ResultAssembler): Array<unknown[]> => (a as unknown as { cells: Array<{ chunks: unknown[][] }> }).cells[0].chunks;
  const total = (a: ResultAssembler): number => held(a).reduce((n, c) => n + c.length, 0);

  it('applies the drops of a merge over all but the first cell of a million as the patches arrive: each patch costs a few chunks, the head costs a pass over the chunks', () => {
    const a = million();
    const patches: unknown[] = [];
    for (let at = 1; at < CELLS; at += CHUNK) patches.push({ kind: 'drop', ordinals: Array.from({ length: Math.min(CHUNK, CELLS - at) }, (_, i) => at + i) });
    const per = costs(a, patches);
    // (the cells are out of the chunks before the head comes: the head has nothing to take out)
    expect(total(a)).toBe(1);
    expect(Math.max(...per)).toBeLessThanOrEqual(3 * CHUNK + 8);
    expect(Math.max(...per)).toBeLessThan(patchWorkBound(CHUNK));
    const before = a.patchWork;
    a.sheet(head(0, 1));
    expect(a.patchWork - before).toBeLessThanOrEqual(CELLS / CHUNK);
    const sheet = a.done({ v, type: 'done', sheets: 1, cells: 1, result: { warnings: [] } }).sheets[0];
    expect(cellCountOf(sheet)).toBe(1);
    expect((takeCellChunks<SpreadsheetCell>(sheet) ?? []).map((c) => c.map(([k]) => k))).toEqual([['0:0']]);
  });

  it('keeps the work of one patch within the bound for the worst drops: one cell in each chunk, in one patch', () => {
    const a = million();
    const ordinals = Array.from({ length: CELLS / CHUNK }, (_, i) => i * CHUNK + 1);
    const [cost] = costs(a, [{ kind: 'drop', ordinals }]);
    expect(cost).toBeLessThanOrEqual(patchWorkBound(CHUNK));
    // (a chunk's cells after the one dropped move up: about all of them here)
    expect(cost).toBeGreaterThan((CELLS / CHUNK) * (CHUNK - 3));
    expect(total(a)).toBe(CELLS - CELLS / CHUNK);
  });

  it('takes the cells of a patch that ends inside a chunk and goes on in the next patch', () => {
    const a = million();
    const per = costs(a, [
      { kind: 'drop', ordinals: Array.from({ length: 1500 }, (_, i) => 100 + i) },
      { kind: 'drop', ordinals: Array.from({ length: 1500 }, (_, i) => 1600 + i) },
      { kind: 'drop', ordinals: [3100, 3101] },
    ]);
    expect(Math.max(...per)).toBeLessThanOrEqual(patchWorkBound(CHUNK));
    expect(total(a)).toBe(CELLS - 3002);
    const first = held(a)[0] as Array<[string, SpreadsheetCell]>;
    expect(first.map(([k]) => k)).toEqual(Array.from({ length: 100 }, (_, i) => keyOf(i)));
    const second = held(a)[1] as Array<[string, SpreadsheetCell]>;
    expect(second.length).toBe(CHUNK - 1102);
    expect(second[0][0]).toBe(keyOf(3102));
  });

  it('costs a replace or a link what it names: an entry and a search', () => {
    const a = million();
    const per = costs(a, [
      { kind: 'replace', entries: Array.from({ length: CHUNK }, (_, i) => [i * 400, { value: i }]) },
      { kind: 'link', ordinals: Array.from({ length: CHUNK }, (_, i) => i * 300 + 1), values: Array.from({ length: CHUNK }, () => 'u') },
    ]);
    // (one search for each ordinal: about 9 steps over 500 chunks, counted as one unit)
    for (const cost of per) expect(cost).toBeLessThanOrEqual(2 * CHUNK);
  });
});

describe('ResultAssembler: the patches against a plain model', () => {
  /** A random sheet of `n` cells in chunks of `size`, patches of at most `size` entries that follow the protocol (replaces, then links, then drops), and the sheet the worker means. */
  it.each(Array.from({ length: 60 }, (_, i) => i))('seed %i: replaces, links and drops give the cells a plain filter gives', (seed) => {
    const rand = seeded(seed + 500);
    const int = (n: number): number => Math.floor(rand() * n);
    const size = 1 + int(6);
    const n = 1 + int(60);
    const disorder = seed % 3 === 0;
    const keys = Array.from({ length: n }, (_, i) => (disorder ? `${(i * 7) % 11}:${i}` : keyOf(i)));
    const a = new ResultAssembler(10_000, size);
    a.begin({ v, type: 'begin', sheetsTotal: 1 });
    // some cells follow the drops (the last chunk)
    const last = int(size + 1);
    const sent = n - Math.min(last, n);
    for (let at = 0; at < sent; at += size) a.cellsChunk(cells(0, keys.slice(at, Math.min(at + size, sent))));
    const values = keys.map((k) => ({ value: k }) as { value: unknown; hyperlink?: unknown });
    const pick = (): number[] => Array.from({ length: sent }, (_, i) => i).filter(() => rand() < 0.4);
    const chunked = <T>(list: T[]): T[][] => Array.from({ length: Math.ceil(list.length / size) }, (_, i) => list.slice(i * size, (i + 1) * size));
    const replaced = pick().sort(() => rand() - 0.5);
    for (const group of chunked(replaced)) {
      a.patch(patch(0, { kind: 'replace', entries: group.map((o) => [o, { value: `r${o}` }]) }));
      for (const o of group) values[o] = { value: `r${o}` };
    }
    const dropped = new Set(pick());
    const linked = pick()
      .filter((o) => !dropped.has(o))
      .sort(() => rand() - 0.5);
    for (const group of chunked(linked)) {
      a.patch(patch(0, { kind: 'link', ordinals: group, values: group.map((o) => `u${o}`) }));
      for (const o of group) values[o].hyperlink = `u${o}`;
    }
    for (const group of chunked([...dropped].sort((x, y) => x - y))) a.patch(patch(0, { kind: 'drop', ordinals: group }));
    if (last > 0) a.cellsChunk(cells(0, keys.slice(sent)));
    const expected = keys.map((k, i) => [k, values[i]] as const).filter((_, i) => !dropped.has(i));
    a.sheet(head(0, expected.length));
    const sheet = a.done({ v, type: 'done', sheets: 1, cells: expected.length, result: { warnings: [] } }).sheets[0];
    const got = (takeCellChunks<SpreadsheetCell>(sheet) ?? []).flat();
    expect(got.map(([k, c]) => [k, c.value, c.hyperlink])).toEqual(expected.map(([k, c]) => [k, c.value, c.hyperlink]));
    expect(got.length).toBe(expected.length);
  });
});
