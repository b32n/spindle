import { SheetImpl } from './sheet';
import { WorkbookImpl } from './workbook';
import type { Cell, WorkbookData } from './types';
import { parseCellKey } from './utils/cell-key';

// `setData` reads the cell keys of the numeric form ("row:col") with a parser that makes no array or number of its own (`parseCellKeyInto`): every key must give the cell the old
// parse gave it (`parseCellKey`, the cell kept when both numbers are finite), the key that is not two numbers still skipped, and the formula graph is only walked for a sheet that took a formula.

/** `getData()` of an empty workbook, its first sheet given these cells in the numeric form. */
function legacy(keys: string[]): WorkbookData {
  const data = new WorkbookImpl('w', 'W').getData();
  data.sheets[0].rowOrder = undefined;
  data.sheets[0].colOrder = undefined;
  data.sheets[0].cells = keys.map((key, i) => ({ key, cell: { value: `${key}@${i}` } as Cell }));
  return data;
}

/** What the sheet holds, as `row,col` -> value, in a form that can be compared with the oracle. */
function held(wb: WorkbookImpl): Map<string, unknown> {
  const out = new Map<string, unknown>();
  for (const [row, col, cell] of wb.getSheet().entries()) out.set(`${row},${col}`, cell.value);
  return out;
}

/** The old decision, key by key: a cell is kept at (row, col) of `parseCellKey` when both are finite, and a later key at the same place replaces the value. */
function oracle(keys: string[]): Map<string, unknown> {
  const out = new Map<string, unknown>();
  keys.forEach((key, i) => {
    const { row, col } = parseCellKey(key);
    if (Number.isFinite(row) && Number.isFinite(col)) out.set(`${row},${col}`, `${key}@${i}`);
  });
  return out;
}

const KEYS = [
  '0:0', '1:2', '12:345', '', ':', '1:', ':1', 'a:b', '1:b', 'a:2', '1:2:3', '01:02', '007:7', '-1:5', '5:-1', '1e1:2', '1:2e0', ' 3:3', '4 :4', '0x2:2', '2:0x2', '1.5:1', 'Infinity:1', 'NaN:2',
  '9007199254740991:1', '9007199254740993:1', '1' + '0'.repeat(30) + ':1', '999999999999999:999999999999999', '1:2 ', '+1:2', '٣:٤',
];

describe('setData with the numeric key form', () => {
  it('keeps a cell for the keys the old parse kept, at the place it gave, and skips the rest', () => {
    const wb = new WorkbookImpl('x', 'X');
    wb.setData(legacy(KEYS));
    const expected = oracle(KEYS);
    expect(held(wb)).toEqual(expected);
    // (some of the keys are skipped, some replace another's cell: the test is not over a set that is all kept)
    expect(expected.size).toBeGreaterThan(10);
    expect(expected.size).toBeLessThan(KEYS.length - 5);
  });

  it.each(KEYS.map((key) => [JSON.stringify(key.length > 30 ? `${key.slice(0, 12)}...` : key), key]))('the key %s alone', (_label, key) => {
    const wb = new WorkbookImpl('x', 'X');
    wb.setData(legacy([key]));
    expect(held(wb)).toEqual(oracle([key]));
  });

  it('skips a key with no colon, an empty part kept as 0 (the old parse read "" as 0) and two parts of a longer key', () => {
    const wb = new WorkbookImpl('x', 'X');
    wb.setData(legacy(['7', ':', '2:', ':3', '4:5:6']));
    expect(held(wb)).toEqual(
      new Map<string, unknown>([
        ['0,0', ':@1'],
        ['2,0', '2:@2'],
        ['0,3', ':3@3'],
        ['4,5', '4:5:6@4'],
      ])
    );
  });

  it('agrees with the old parse on 3,000 random keys in one load (the later of two keys with the same numbers wins)', () => {
    let seed = 0x5eed1234;
    const next = (): number => {
      seed ^= seed << 13;
      seed ^= seed >>> 17;
      seed ^= seed << 5;
      return (seed >>> 0) / 0x100000000;
    };
    const alphabet = '0123456789::-.e x';
    const keys: string[] = [];
    for (let i = 0; i < 3000; i++) {
      let key = '';
      for (let k = Math.floor(next() * 9); k > 0; k--) key += alphabet[Math.floor(next() * alphabet.length)];
      keys.push(key);
    }
    const wb = new WorkbookImpl('x', 'X');
    wb.setData(legacy(keys));
    expect(held(wb)).toEqual(oracle(keys));
  });
});

describe('the formula graph on load', () => {
  // (the walk of the graph is the one load step that reads every cell of a sheet through `entries()`)
  // (the sheets it reads, told by the step that asks)
  let walked: SheetImpl[];
  let walks: jest.SpyInstance;
  beforeEach(() => {
    walked = [];
    const entries = SheetImpl.prototype.entries;
    walks = jest.spyOn(SheetImpl.prototype, 'entries').mockImplementation(function (this: SheetImpl) {
      if (new Error().stack?.includes('rebuildFormulaGraphSteps')) walked.push(this);
      return entries.call(this);
    });
  });
  afterEach(() => walks.mockRestore());

  it('is not walked for a workbook with no formula: no formula is parsed, and the graph is empty', () => {
    const wb = new WorkbookImpl('x', 'X');
    wb.setData(legacy(['0:0', '1:1', '2:2']));
    expect(walked).toHaveLength(0);
    expect(held(wb).size).toBe(3);
  });

  it('is walked for a sheet that has a formula, and not for the sheets beside it that have none', () => {
    const src = new WorkbookImpl('s', 'S');
    const second = src.addSheet('Second');
    src.getSheet().setCellValue(0, 0, 4);
    src.setFormula(src.getSheet().id, 0, 1, '=A1*2');
    second.setCellValue(0, 0, 'plain');
    const data = src.getData();
    const wb = new WorkbookImpl('x', 'X');
    wb.setData(data, { keepCachedValues: true });
    // (the first sheet is walked and the second is not; the formula of the first is registered: an edit of its precedent reaches it)
    expect(walked).toEqual([wb.getSheet(data.sheets[0].id)]);
    wb.setCellValue(wb.getData().sheets[0].id, 0, 0, 10);
    expect(wb.getSheet(wb.getData().sheets[0].id).getCell(0, 1)?.value).toBe(20);
    expect(wb.getSheet(wb.getData().sheets[1].id).getCell(0, 0)?.value).toBe('plain');
  });

  it('is walked for a cell that has only a formula tree (the cell that a peer or a saved document can hold) and for a cached-only formula, which is left alone', () => {
    const src = new WorkbookImpl('s', 'S');
    src.getSheet().setCellValue(0, 0, 1);
    src.setFormula(src.getSheet().id, 0, 1, '=A1+1');
    const data = src.getData();
    const wb = new WorkbookImpl('x', 'X');
    wb.setData(data);
    expect(wb.getSheet().getCell(0, 1)?.value).toBe(2);
    const cachedOnly = legacy(['0:0']);
    cachedOnly.sheets[0].cells[0].cell = { value: 5, formula: '=SUM(Z9)', cachedOnly: true } as Cell;
    wb.setData(cachedOnly, { keepCachedValues: true });
    expect(wb.getSheet().getCell(0, 0)?.value).toBe(5);
  });
});
