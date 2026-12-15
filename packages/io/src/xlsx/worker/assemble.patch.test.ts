import { cellCountOf, takeCellChunks } from '@b32nio/spindle-shared';
import type { SpreadsheetCell, SpreadsheetSheet } from '@b32nio/spindle-shared/export/xlsx';
import { ImportError } from '../../common/import-error';
import { ResultAssembler } from './assemble';
import { PROTOCOL_VERSION, type CellsMessage, type PatchMessage, type SheetMessage } from './protocol';

// The patches of the streamed read: what the page does with a change to cells it has received already (`replace`, `link`, `drop`), and what it refuses.

const v = PROTOCOL_VERSION;
const cells = (index: number, keys: string[]): CellsMessage => ({ v, type: 'cells', index, entries: keys.map((k) => [k, { value: k }]) });
const patch = (index: number, p: unknown): PatchMessage => ({ v, type: 'patch', index, patch: p as PatchMessage['patch'] });
const head = (index: number, cellCount: number): SheetMessage => ({ v, type: 'sheet', index, cellCount, sheet: { name: `S${index}`, cells: new Map() } as SpreadsheetSheet });

/** An assembler that has received 3 chunks (2, 2 and 1 cells: ordinals 0 to 4) of sheet 0. */
function filled(max = 100): ResultAssembler {
  const a = new ResultAssembler(max);
  a.begin({ v, type: 'begin', sheetsTotal: 2 });
  a.cellsChunk(cells(0, ['0:0', '0:1']));
  a.cellsChunk(cells(0, ['1:0', '1:1']));
  a.cellsChunk(cells(0, ['2:0']));
  return a;
}

const refusal = (run: () => void): string | undefined => {
  try {
    run();
  } catch (e) {
    expect(e).toBeInstanceOf(ImportError);
    expect((e as ImportError).code).toBe('worker-failed');
    return (e as Error).message;
  }
  return undefined;
};

const finishWith = (a: ResultAssembler, count: number): SpreadsheetSheet => {
  a.sheet(head(0, count));
  a.sheet(head(1, 0));
  return a.done({ v, type: 'done', sheets: 2, cells: count, result: { warnings: [] } }).sheets[0];
};

const keysOf = (sheet: SpreadsheetSheet): string[][] => (takeCellChunks<SpreadsheetCell>(sheet) ?? []).map((c) => c.map(([k]) => k));

describe('ResultAssembler: patches', () => {
  it('replaces a cell by its ordinal, in whichever chunk it is, keeping its key and place', () => {
    const a = filled();
    a.patch(patch(0, { kind: 'replace', entries: [[0, { value: 'first' }], [3, { value: 'fourth' }], [4, { value: 'last' }]] }));
    const sheet = finishWith(a, 5);
    expect([...sheet.cells].map(([k, c]) => [k, c.value])).toEqual([['0:0', 'first'], ['0:1', '0:1'], ['1:0', '1:0'], ['1:1', 'fourth'], ['2:0', 'last']]);
  });

  it('puts a link on a cell by its ordinal, a copy for each cell of an object', () => {
    const a = filled();
    const link = { url: 'https://a/' };
    a.patch(patch(0, { kind: 'link', ordinals: [1, 2, 4], values: ['https://s/', link, link] }));
    const sheet = finishWith(a, 5);
    const links = [...sheet.cells.values()].map((c) => c.hyperlink);
    expect(links).toEqual([undefined, 'https://s/', link, undefined, link]);
    expect(links[2]).not.toBe(links[4]);
  });

  it('takes the dropped cells out of the chunks at the sheet head, across messages, and the counts follow', () => {
    const a = filled();
    a.patch(patch(0, { kind: 'drop', ordinals: [1, 2] }));
    a.patch(patch(0, { kind: 'drop', ordinals: [4] }));
    const sheet = finishWith(a, 2);
    expect(cellCountOf(sheet)).toBe(2);
    expect(keysOf(sheet)).toEqual([['0:0'], ['1:1']]);
    expect(a.cellsReceived).toBe(2);
  });

  it('leaves the chunks that hold no dropped cell as they are, and lets go of a chunk that is left empty', () => {
    const a = filled();
    const first = (a as unknown as { cells: Array<{ chunks: unknown[] }> }).cells[0].chunks[0];
    a.patch(patch(0, { kind: 'drop', ordinals: [4] }));
    const sheet = finishWith(a, 4);
    const chunks = takeCellChunks<SpreadsheetCell>(sheet) ?? [];
    expect(chunks[0]).toBe(first);
    expect(chunks.map((c) => c.length)).toEqual([2, 2]);
  });

  it('counts the cells it received against the cell limit, the dropped ones included', () => {
    const a = filled(6);
    a.patch(patch(0, { kind: 'drop', ordinals: [0, 1, 2, 3, 4] }));
    expect(refusal(() => a.cellsChunk(cells(0, ['3:0'])))).toBeUndefined();
    expect(refusal(() => a.cellsChunk(cells(0, ['3:1'])))).toContain('more cells than the import limit allows');
  });

  it('leaves the keys of a dropped cell free in the set kept for cells that came out of order', () => {
    const a = new ResultAssembler(100);
    a.begin({ v, type: 'begin', sheetsTotal: 1 });
    a.cellsChunk(cells(0, ['5:0', '1:0']));
    a.cellsChunk(cells(0, ['3:0']));
    a.patch(patch(0, { kind: 'drop', ordinals: [1] }));
    a.sheet(head(0, 2));
    expect(a.done({ v, type: 'done', sheets: 1, cells: 2, result: { warnings: [] } }).sheets[0].cells.size).toBe(2);
  });

  it('refuses a patch that does not match the cells: a count that is not the one declared after the drops', () => {
    const a = filled();
    a.patch(patch(0, { kind: 'drop', ordinals: [0] }));
    expect(refusal(() => a.sheet(head(0, 5)))).toContain('declared');
  });

  it.each([
    ['a patch with no kind', {}],
    ['a patch that is not an object', 'drop'],
    ['an unknown kind', { kind: 'swap' }],
    ['a replace without entries', { kind: 'replace' }],
    ['a replace entry that is not a pair', { kind: 'replace', entries: [[0]] }],
    ['a replace of a cell that is not there', { kind: 'replace', entries: [[5, { value: 1 }]] }],
    ['a replace by a negative ordinal', { kind: 'replace', entries: [[-1, { value: 1 }]] }],
    ['a replace by a cell that is not an object', { kind: 'replace', entries: [[0, 'x']] }],
    ['a link of unequal lists', { kind: 'link', ordinals: [0, 1], values: ['u'] }],
    ['a link without lists', { kind: 'link' }],
    ['a link of a cell that is not there', { kind: 'link', ordinals: [9], values: ['u'] }],
    ['a link with a value that is a number', { kind: 'link', ordinals: [0], values: [7] }],
    ['a drop without ordinals', { kind: 'drop' }],
    ['a drop of a cell that is not there', { kind: 'drop', ordinals: [5] }],
    ['a drop out of order', { kind: 'drop', ordinals: [2, 1] }],
    ['a drop twice', { kind: 'drop', ordinals: [1, 1] }],
  ])('refuses %s', (_name, p) => {
    expect(refusal(() => filled().patch(patch(0, p)))).toContain('a patch');
  });

  it('refuses a drop that goes back over the ones of an earlier message', () => {
    const a = filled();
    a.patch(patch(0, { kind: 'drop', ordinals: [3] }));
    expect(refusal(() => a.patch(patch(0, { kind: 'drop', ordinals: [2] })))).toContain('a patch');
  });

  it('refuses a patch out of its place: before the protocol begins, for a sheet that has no cells, for an earlier sheet, after a head', () => {
    expect(refusal(() => new ResultAssembler(10).patch(patch(0, { kind: 'drop', ordinals: [] })))).toContain('patch');
    expect(refusal(() => filled().patch(patch(1, { kind: 'drop', ordinals: [] })))).toContain('patch');
    const later = filled();
    later.cellsChunk(cells(1, ['0:0']));
    expect(refusal(() => later.patch(patch(0, { kind: 'drop', ordinals: [] })))).toContain('patch');
    const after = filled();
    after.sheet(head(0, 5));
    expect(refusal(() => after.patch(patch(0, { kind: 'drop', ordinals: [] })))).toContain('patch');
  });

  it('refuses a patch that names a long string that is not in the table', () => {
    expect(refusal(() => filled().patch(patch(0, { kind: 'replace', entries: [[0, { value: { '\u0000s': 4 } }]] })))).toContain('table');
  });
});
