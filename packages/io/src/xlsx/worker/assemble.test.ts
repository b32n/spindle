import type { SpreadsheetSheet } from '@b32nio/spindle-shared/export/xlsx';
import { ImportError } from '../../common/import-error';
import { ResultAssembler } from './assemble';
import { PROTOCOL_VERSION, type CellsMessage, type DoneMessage, type SheetMessage } from './protocol';

const v = PROTOCOL_VERSION;
const sheetMsg = (index: number, cellCount: number, over: Partial<SheetMessage> = {}): SheetMessage => ({ v, type: 'sheet', index, cellCount, sheet: { name: `S${index}`, cells: new Map() } as SpreadsheetSheet, ...over });
const cellsMsg = (index: number, keys: string[], over: Partial<CellsMessage> = {}): CellsMessage => ({ v, type: 'cells', index, entries: keys.map((k) => [k, { value: k }]), ...over });
const doneMsg = (sheets: number, cells: number, over: Partial<DoneMessage> = {}): DoneMessage => ({ v, type: 'done', sheets, cells, result: { warnings: ['w'], activeSheetIndex: 1 }, ...over });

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
  it('puts the messages back together: the sheets first, the cells in the order they came, the rest as it was', () => {
    const a = new ResultAssembler(100);
    a.begin({ v, type: 'begin', sheetsTotal: 2 });
    expect(a.total).toBe(2);
    a.sheet(sheetMsg(0, 3));
    a.cellsChunk(cellsMsg(0, ['0:0', '0:1']));
    a.cellsChunk(cellsMsg(0, ['1:0']));
    a.sheet(sheetMsg(1, 0));
    expect(a.sheetsDone).toBe(2);
    expect(a.cellsReceived).toBe(3);
    const result = a.done(doneMsg(2, 3));
    expect(Object.keys(result)).toEqual(['sheets', 'warnings', 'activeSheetIndex']);
    expect([...result.sheets[0].cells.keys()]).toEqual(['0:0', '0:1', '1:0']);
    expect(result.sheets[1].cells.size).toBe(0);
    expect(result.warnings).toEqual(['w']);
  });

  it('refuses a begin that is repeated, late or has no count', () => {
    const a = new ResultAssembler(10);
    a.begin({ v, type: 'begin', sheetsTotal: 1 });
    rejects(() => a.begin({ v, type: 'begin', sheetsTotal: 1 }));
    const b = new ResultAssembler(10);
    rejects(() => b.begin({ v, type: 'begin', sheetsTotal: -1 }));
    rejects(() => b.begin({ v, type: 'begin', sheetsTotal: 1.5 }));
    rejects(() => b.begin({ v, type: 'begin', sheetsTotal: '1' as unknown as number }));
    const c = new ResultAssembler(10);
    c.sheet(sheetMsg(0, 0));
    rejects(() => c.begin({ v, type: 'begin', sheetsTotal: 1 }));
  });

  it('refuses a sheet out of order, with a bad count or a bad sheet object, or over the cell limit', () => {
    rejects(() => new ResultAssembler(10).sheet(sheetMsg(1, 0)));
    rejects(() => new ResultAssembler(10).sheet(sheetMsg(0, -1)));
    rejects(() => new ResultAssembler(10).sheet(sheetMsg(0, 1.5)));
    rejects(() => new ResultAssembler(10).sheet(sheetMsg(0, 0, { sheet: null as unknown as SpreadsheetSheet })));
    rejects(() => new ResultAssembler(10).sheet(sheetMsg(0, 0, { sheet: [] as unknown as SpreadsheetSheet })));
    rejects(() => new ResultAssembler(10).sheet(sheetMsg(0, 0, { sheet: { name: 'x', cells: {} } as unknown as SpreadsheetSheet })));
    rejects(() => new ResultAssembler(10).sheet(sheetMsg(0, 0, { sheet: { name: 'x', cells: new Map([['0:0', { value: 1 }]]) } as unknown as SpreadsheetSheet })));
    rejects(() => new ResultAssembler(10).sheet(sheetMsg(0, 11)));
    const a = new ResultAssembler(5);
    a.sheet(sheetMsg(0, 3));
    a.cellsChunk(cellsMsg(0, ['a', 'b', 'c']));
    rejects(() => a.sheet(sheetMsg(1, 3)));
  });

  it('refuses cells for another sheet, more cells than declared, and a cell that is not a [key, object] pair', () => {
    const a = new ResultAssembler(10);
    a.sheet(sheetMsg(0, 2));
    rejects(() => a.cellsChunk(cellsMsg(1, ['a'])));
    rejects(() => a.cellsChunk(cellsMsg(0, ['a', 'b', 'c'])));
    rejects(() => a.cellsChunk(cellsMsg(0, [], { entries: 'no' as unknown as CellsMessage['entries'] })));
    rejects(() => a.cellsChunk(cellsMsg(0, [], { entries: [['a']] as unknown as CellsMessage['entries'] })));
    rejects(() => a.cellsChunk(cellsMsg(0, [], { entries: [[1, { value: 1 }]] as unknown as CellsMessage['entries'] })));
    rejects(() => a.cellsChunk(cellsMsg(0, [], { entries: [['a', 5]] as unknown as CellsMessage['entries'] })));
    rejects(() => a.cellsChunk(cellsMsg(0, [], { entries: [['a', [1]]] as unknown as CellsMessage['entries'] })));
    rejects(() => new ResultAssembler(10).cellsChunk(cellsMsg(0, ['a'])));
    // earlier sheets are closed
    const b = new ResultAssembler(10);
    b.sheet(sheetMsg(0, 0));
    b.sheet(sheetMsg(1, 1));
    rejects(() => b.cellsChunk(cellsMsg(0, ['a'])));
  });

  it('refuses a sheet that ends with fewer cells than it declared, also when a key was sent twice', () => {
    const a = new ResultAssembler(10);
    a.sheet(sheetMsg(0, 2));
    a.cellsChunk(cellsMsg(0, ['a']));
    rejects(() => a.sheet(sheetMsg(1, 0)));
    const b = new ResultAssembler(10);
    b.sheet(sheetMsg(0, 2));
    b.cellsChunk(cellsMsg(0, ['a', 'a']));
    rejects(() => b.done(doneMsg(1, 2)));
  });

  it('refuses a done whose totals or result do not match, and a second done', () => {
    const make = (): ResultAssembler => {
      const a = new ResultAssembler(10);
      a.sheet(sheetMsg(0, 1));
      a.cellsChunk(cellsMsg(0, ['a']));
      return a;
    };
    rejects(() => make().done(doneMsg(2, 1)));
    rejects(() => make().done(doneMsg(1, 2)));
    rejects(() => make().done(doneMsg(1, 1, { result: null as unknown as DoneMessage['result'] })));
    rejects(() => make().done(doneMsg(1, 1, { result: { warnings: 'x' } as unknown as DoneMessage['result'] })));
    const a = make();
    a.done(doneMsg(1, 1));
    rejects(() => a.done(doneMsg(1, 1)));
  });
});
