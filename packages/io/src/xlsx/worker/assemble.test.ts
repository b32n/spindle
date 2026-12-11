import { BLOCKED_MAP_THRESHOLD } from '@b32nio/spindle-shared';
import type { SpreadsheetSheet } from '@b32nio/spindle-shared/export/xlsx';
import { ImportError } from '../../common/import-error';
import { ResultAssembler } from './assemble';
import { STRING_KEY } from './intern';
import { PROTOCOL_VERSION, type StringsMessage, type BeginMessage, type CellsMessage, type DoneMessage, type SheetMessage } from './protocol';

const v = PROTOCOL_VERSION;
const beginMsg = (sheetsTotal: number): BeginMessage => ({ v, type: 'begin', sheetsTotal });
const sheetMsg = (index: number, cellCount: number, over: Partial<SheetMessage> = {}): SheetMessage => ({ v, type: 'sheet', index, cellCount, sheet: { name: `S${index}`, cells: new Map() } as SpreadsheetSheet, ...over });
const cellsMsg = (index: number, keys: string[], over: Partial<CellsMessage> = {}): CellsMessage => ({ v, type: 'cells', index, entries: keys.map((k) => [k, { value: k }]), ...over });
const doneMsg = (sheets: number, cells: number, over: Partial<DoneMessage> = {}): DoneMessage => ({ v, type: 'done', sheets, cells, result: { warnings: ['w'], activeSheetIndex: 1 }, ...over });
/** An assembler that has begun with room for `total` sheets and `max` cells. */
const begun = (total = 3, max = 100): ResultAssembler => {
  const a = new ResultAssembler(max);
  a.begin(beginMsg(total));
  return a;
};

const rejects = (run: () => unknown): void => {
  try {
    run();
  } catch (e) {
    expect(e).toBeInstanceOf(ImportError);
    expect((e as ImportError).code).toBe('worker-failed');
    return;
  }
  throw new Error('expected an ImportError');
};

describe('ResultAssembler', () => {
  it('keeps the cells of a sheet in blocks past a size, which is a Map in the order the cells came, whole when the sheet takes it', () => {
    const n = BLOCKED_MAP_THRESHOLD + 500;
    const a = begun(1, n);
    for (let from = 0; from < n; from += 2000) {
      a.cellsChunk(cellsMsg(0, Array.from({ length: Math.min(2000, n - from) }, (_, k) => `${from + k}:0`)));
    }
    a.sheet(sheetMsg(0, n));
    const cells = a.done(doneMsg(1, n)).sheets[0].cells;
    expect(cells).toBeInstanceOf(Map);
    expect(cells.size).toBe(n);
    expect(cells.get(`${n - 1}:0`)).toEqual({ value: `${n - 1}:0` });
    expect([...cells.keys()].slice(0, 3)).toEqual(['0:0', '1:0', '2:0']);
    expect([...cells.keys()].slice(-1)).toEqual([`${n - 1}:0`]);
  });

  it('puts the messages back together: the cells first as they come, then the heads, the sheets first in the result, the cells in the order they came', () => {
    const a = begun(3);
    expect(a.total).toBe(3);
    a.cellsChunk(cellsMsg(0, ['0:0', '0:1']));
    expect(a.sheetsDone).toBe(0);
    a.cellsChunk(cellsMsg(0, ['1:0']));
    // sheet 1 has no cells; sheet 2 has some
    a.cellsChunk(cellsMsg(2, ['x']));
    expect(a.sheetsDone).toBe(2);
    expect(a.cellsReceived).toBe(4);
    a.sheet(sheetMsg(0, 3));
    a.sheet(sheetMsg(1, 0));
    a.sheet(sheetMsg(2, 1));
    expect(a.sheetsDone).toBe(3);
    const result = a.done(doneMsg(3, 4));
    expect(Object.keys(result)).toEqual(['sheets', 'warnings', 'activeSheetIndex']);
    expect([...result.sheets[0].cells.keys()]).toEqual(['0:0', '0:1', '1:0']);
    expect(result.sheets[1].cells.size).toBe(0);
    expect([...result.sheets[2].cells.keys()]).toEqual(['x']);
    expect(result.warnings).toEqual(['w']);
  });

  it('does not let a worker result replace the validated sheets', () => {
    const a = begun(1);
    a.cellsChunk(cellsMsg(0, ['a']));
    a.sheet(sheetMsg(0, 1));
    const forged = [{ name: 'forged', cells: new Map() }];
    const result = a.done(doneMsg(1, 1, { result: { warnings: [], sheets: forged } as never }));
    expect(result.sheets).not.toBe(forged);
    expect(result.sheets).toHaveLength(1);
    expect([...result.sheets[0].cells.keys()]).toEqual(['a']);
    expect(Object.keys(result)).toEqual(['sheets', 'warnings']);
  });

  it('keeps the key order of a head: its cells map is replaced in its place', () => {
    const a = begun(1);
    a.cellsChunk(cellsMsg(0, ['a']));
    const head = { name: 'S', cells: new Map(), zoom: 90 } as unknown as SpreadsheetSheet;
    a.sheet(sheetMsg(0, 1, { sheet: head }));
    expect(Object.keys(a.done(doneMsg(1, 1)).sheets[0])).toEqual(['name', 'cells', 'zoom']);
  });

  it('refuses a begin that is repeated or has no count', () => {
    const a = begun(1);
    rejects(() => a.begin(beginMsg(1)));
    const b = new ResultAssembler(10);
    rejects(() => b.begin(beginMsg(-1)));
    rejects(() => b.begin(beginMsg(1.5)));
    rejects(() => b.begin({ v, type: 'begin', sheetsTotal: '1' as unknown as number }));
  });

  it('refuses cells before the begin, for a sheet the workbook cannot have, for an earlier sheet, or after a head', () => {
    rejects(() => new ResultAssembler(10).cellsChunk(cellsMsg(0, ['a'])));
    rejects(() => begun(2).cellsChunk(cellsMsg(2, ['a'])));
    rejects(() => begun(2).cellsChunk(cellsMsg(-1, ['a'])));
    rejects(() => begun(2).cellsChunk(cellsMsg(0.5, ['a'])));
    const a = begun(2);
    a.cellsChunk(cellsMsg(1, ['a']));
    rejects(() => a.cellsChunk(cellsMsg(0, ['b'])));
    const b = begun(2);
    b.sheet(sheetMsg(0, 0));
    rejects(() => b.cellsChunk(cellsMsg(1, ['a'])));
  });

  it('refuses more cells than the import limit allows, over all sheets', () => {
    const a = begun(2, 3);
    a.cellsChunk(cellsMsg(0, ['a', 'b']));
    rejects(() => a.cellsChunk(cellsMsg(1, ['c', 'd'])));
  });

  it('refuses a cell that is not a [key, object] pair, and entries that are not a list', () => {
    const bad = (entries: unknown): unknown => begun(1).cellsChunk(cellsMsg(0, [], { entries: entries as CellsMessage['entries'] }));
    rejects(() => bad('no'));
    rejects(() => bad([['a']]));
    rejects(() => bad([[1, { value: 1 }]]));
    rejects(() => bad([['a', 5]]));
    rejects(() => bad([['a', [1]]]));
    rejects(() => bad([['a', null]]));
  });

  it('refuses a head out of order, before the begin, past the total, with a bad count or a bad sheet object, or whose cells are not as many as it declares', () => {
    rejects(() => new ResultAssembler(10).sheet(sheetMsg(0, 0)));
    rejects(() => begun(2).sheet(sheetMsg(1, 0)));
    rejects(() => begun(0).sheet(sheetMsg(0, 0)));
    rejects(() => begun().sheet(sheetMsg(0, -1)));
    rejects(() => begun().sheet(sheetMsg(0, 1.5)));
    rejects(() => begun().sheet(sheetMsg(0, 0, { sheet: null as unknown as SpreadsheetSheet })));
    rejects(() => begun().sheet(sheetMsg(0, 0, { sheet: [] as unknown as SpreadsheetSheet })));
    rejects(() => begun().sheet(sheetMsg(0, 0, { sheet: { name: 'x', cells: {} } as unknown as SpreadsheetSheet })));
    rejects(() => begun().sheet(sheetMsg(0, 0, { sheet: { name: 'x', cells: new Map([['0:0', { value: 1 }]]) } as unknown as SpreadsheetSheet })));
    // fewer than declared, more than declared, and a key sent twice
    const fewer = begun();
    fewer.cellsChunk(cellsMsg(0, ['a']));
    rejects(() => fewer.sheet(sheetMsg(0, 2)));
    const more = begun();
    more.cellsChunk(cellsMsg(0, ['a', 'b']));
    rejects(() => more.sheet(sheetMsg(0, 1)));
    const twice = begun();
    twice.cellsChunk(cellsMsg(0, ['a', 'a']));
    rejects(() => twice.sheet(sheetMsg(0, 2)));
    rejects(() => begun().sheet(sheetMsg(0, 1)));
  });

  it('refuses a done whose totals or result do not match, with cells no sheet claimed, and a second done', () => {
    const make = (): ResultAssembler => {
      const a = begun(1);
      a.cellsChunk(cellsMsg(0, ['a']));
      a.sheet(sheetMsg(0, 1));
      return a;
    };
    rejects(() => make().done(doneMsg(2, 1)));
    rejects(() => make().done(doneMsg(1, 2)));
    rejects(() => make().done(doneMsg(1, 1, { result: null as unknown as DoneMessage['result'] })));
    rejects(() => make().done(doneMsg(1, 1, { result: { warnings: 'x' } as unknown as DoneMessage['result'] })));
    const unclaimed = begun(2);
    unclaimed.cellsChunk(cellsMsg(0, ['a']));
    unclaimed.cellsChunk(cellsMsg(1, ['b']));
    unclaimed.sheet(sheetMsg(0, 1));
    rejects(() => unclaimed.done(doneMsg(1, 2)));
    const a = make();
    a.done(doneMsg(1, 1));
    rejects(() => a.done(doneMsg(1, 1)));
  });

  it('puts the long strings back in the cells, the heads and the rest, from the table the worker sent first', () => {
    const a = begun(1);
    const stringsMsg = (first: number, list: unknown): StringsMessage => ({ v, type: 'strings', first, list: list as string[] });
    a.addStrings(stringsMsg(0, ['LONG-A', 'LONG-B']));
    a.cellsChunk(cellsMsg(0, [], { entries: [['0:0', { value: { [STRING_KEY]: 0 } }], ['1:0', { value: { [STRING_KEY]: 0 } }]] as never }));
    a.sheet(sheetMsg(0, 2, { sheet: { name: { [STRING_KEY]: 1 }, cells: new Map() } as never }));
    const result = a.done(doneMsg(1, 2, { result: { warnings: [{ [STRING_KEY]: 1 }] } as never }));
    expect([...result.sheets[0].cells.values()].map((c) => c.value)).toEqual(['LONG-A', 'LONG-A']);
    expect(result.sheets[0].name).toBe('LONG-B');
    expect(result.warnings).toEqual(['LONG-B']);
  });

  it('refuses strings before the begin, out of order, or not strings, and a stand-in for a string it was never sent (in cells, heads and the rest)', () => {
    const msg = (first: number, list: unknown): StringsMessage => ({ v, type: 'strings', first, list: list as string[] });
    rejects(() => new ResultAssembler(10).addStrings(msg(0, ['a'])));
    rejects(() => begun().addStrings(msg(1, ['a'])));
    rejects(() => begun().addStrings(msg(0, [5])));
    const bad = { [STRING_KEY]: 4 };
    rejects(() => begun(1).cellsChunk(cellsMsg(0, [], { entries: [['0:0', { value: bad }]] as never })));
    rejects(() => begun(1).sheet(sheetMsg(0, 0, { sheet: { name: bad, cells: new Map() } as never })));
    const a = begun(1);
    a.sheet(sheetMsg(0, 0));
    rejects(() => a.done(doneMsg(1, 0, { result: { warnings: [], x: bad } as never })));
  });
});
