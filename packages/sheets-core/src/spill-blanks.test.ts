import { blanksAsZero, isPlainReference } from './spill';
import { FormulaParser } from './formula-parser/parser';
import { WorkbookImpl } from './workbook';

// A blank cell in a range reference that spills shows 0 in the plan's Excel values (A1 = 1, A2 empty, A3 = 3: `=A1:A3` gives 1, 0, 3, and `=B2&"x"` over the
// spilled B2 gives "0x"). The same range inside an operator or a call keeps the engine's blank. Expected values are the plan's (S8b), not run in Excel here and not from the engine.

function sheetWith(data: Record<string, unknown>): WorkbookImpl {
  const wb = new WorkbookImpl('wb', 'WB');
  for (const [at, v] of Object.entries(data)) wb.setCellValue(undefined, Number(at.slice(1)) - 1, at.charCodeAt(0) - 65, v as never);
  return wb;
}
const column = (wb: WorkbookImpl, col: number, rows: number): unknown[] => Array.from({ length: rows }, (_, r) => wb.getCellCalculatedValue(undefined, r, col));

describe('a range reference that spills shows blank cells as 0', () => {
  it('=A1:A3 with a blank middle cell spills 1, 0, 3 and a reader of the spilled cell gets 0', () => {
    const wb = sheetWith({ A1: 1, A3: 3 });
    wb.setFormula(undefined, 0, 1, '=A1:A3');
    wb.setFormula(undefined, 0, 3, '=B2&"x"');
    expect(column(wb, 1, 3)).toEqual([1, 0, 3]);
    expect(wb.getCellCalculatedValue(undefined, 0, 3)).toBe('0x');
  });

  it('every blank: all zeros', () => {
    const wb = sheetWith({});
    wb.setFormula(undefined, 0, 1, '=A1:A3');
    expect(column(wb, 1, 3)).toEqual([0, 0, 0]);
  });

  it('text and errors come through as they are, numbers and false too', () => {
    const wb = sheetWith({ A1: 'text', A2: false, A4: 7 });
    wb.setFormula(undefined, 4, 0, '=1/0');
    wb.setFormula(undefined, 0, 1, '=A1:A5');
    expect(column(wb, 1, 5)).toEqual(['text', false, 0, 7, '#DIV/0!']);
  });

  it('a row range, a rectangle, a whole column, a name and a reference to another sheet', () => {
    const wb = sheetWith({ A1: 1, C1: 3, A2: 4, B3: 6 });
    wb.setFormula(undefined, 5, 0, '=A1:C1');
    expect([0, 1, 2].map((c) => wb.getCellCalculatedValue(undefined, 5, c))).toEqual([1, 0, 3]);
    wb.setFormula(undefined, 8, 0, '=A1:C3');
    expect([8, 9, 10].map((r) => [0, 1, 2].map((c) => wb.getCellCalculatedValue(undefined, r, c)))).toEqual([
      [1, 0, 3],
      [4, 0, 0],
      [0, 6, 0],
    ]);
    const other = sheetWith({ A1: 1, A3: 3 });
    const two = other.addSheet('Two').id;
    other.setCellValue(two, 0, 0, 5);
    other.setCellValue(two, 2, 0, 6);
    other.setFormula(undefined, 0, 2, '=Two!A1:A3');
    expect(column(other, 2, 3)).toEqual([5, 0, 6]);
    other.setFormula(undefined, 0, 4, '=(A1:A3)');
    expect(column(other, 4, 3)).toEqual([1, 0, 3]);
  });

  it('a name that is a range spills as one', () => {
    const wb = sheetWith({ A1: 1, A3: 3 });
    wb.addDefinedName({ name: 'Col', refersTo: 'Sheet1!$A$1:$A$3' });
    wb.setFormula(undefined, 0, 1, '=Col');
    expect(column(wb, 1, 3)).toEqual([1, 0, 3]);
  });

  it('follows the cells: a value typed into the blank cell replaces the 0', () => {
    const wb = sheetWith({ A1: 1, A3: 3 });
    wb.setFormula(undefined, 0, 1, '=A1:A3');
    expect(column(wb, 1, 3)).toEqual([1, 0, 3]);
    wb.setCellValue(undefined, 1, 0, 2);
    expect(column(wb, 1, 3)).toEqual([1, 2, 3]);
  });
});

describe('everything else keeps its blanks', () => {
  it('an operator over the range: =A1:A3*1 is 1, 0, 3 (a blank is 0 in arithmetic) and =A1:A3&"" is blank text', () => {
    const wb = sheetWith({ A1: 1, A3: 3 });
    wb.setFormula(undefined, 0, 1, '=A1:A3*1');
    wb.setFormula(undefined, 0, 3, '=A1:A3&""');
    expect(column(wb, 1, 3)).toEqual([1, 0, 3]);
    expect(column(wb, 3, 3)).toEqual(['1', '', '3']);
  });

  it('a call that returns part of the range: FILTER, SORT and UNIQUE keep the blank the engine gives', () => {
    const wb = sheetWith({ A1: 1, A3: 3 });
    wb.setFormula(undefined, 0, 1, '=FILTER(A1:A3,A1:A3=A1:A3)');
    wb.setFormula(undefined, 0, 3, '=SORT(A1:A3,1,-1)');
    wb.setFormula(undefined, 0, 5, '=UNIQUE(A1:A3)');
    wb.getCellCalculatedValue(undefined, 0, 1);
    wb.getCellCalculatedValue(undefined, 0, 3);
    expect(wb.getSpillRegion(undefined, 0, 1)?.values).toEqual([[1], [null], [3]]);
    expect(wb.getSpillRegion(undefined, 0, 3)?.values).toEqual([[3], [1], [null]]);
    wb.getCellCalculatedValue(undefined, 0, 5);
    expect(wb.getSpillRegion(undefined, 0, 5)?.values).toEqual([[1], [null], [3]]);
  });

  it('a call that returns a reference to one blank cell is 0 as before (INDEX, OFFSET): not an array', () => {
    const wb = sheetWith({ A1: 1, A3: 3 });
    wb.setFormula(undefined, 0, 1, '=INDEX(A1:A3,2)');
    wb.setFormula(undefined, 0, 2, '=OFFSET(A1,1,0)');
    expect([wb.getCellCalculatedValue(undefined, 0, 1), wb.getCellCalculatedValue(undefined, 0, 2)]).toEqual([0, 0]);
    expect(wb.getSpillRegion(undefined, 0, 1)).toBeUndefined();
  });

  it('a spill reference =B1# keeps what the spill holds', () => {
    const wb = sheetWith({ A1: 1, A3: 3 });
    wb.setFormula(undefined, 0, 1, '=FILTER(A1:A3,A1:A3=A1:A3)');
    wb.setFormula(undefined, 0, 3, '=B1#');
    wb.getCellCalculatedValue(undefined, 0, 3);
    expect(wb.getSpillRegion(undefined, 0, 3)?.values).toEqual([[1], [null], [3]]);
  });
});

describe('isPlainReference and blanksAsZero', () => {
  const parser = new FormulaParser();
  it.each([
    ['A1:A3', true],
    ['A:A', true],
    ['1:1', true],
    ['(A1:A3)', true],
    ['INDEX(A1:A3,0)', false],
    ['A1:A3*1', false],
    ['A1', false],
    ['@A1:A3', false],
    ['A1#', false],
    ['SUM(A1:A3)', false],
    ['{1,2}', false],
  ])('%s -> %s', (formula, expected) => {
    expect(isPlainReference(parser.parse(formula).ast)).toBe(expected);
  });
  it('isPlainReference is true for a reference operator (intersection of two ranges)', () => {
    expect(isPlainReference(parser.parse('A1:C3 B2:D4').ast)).toBe(true);
  });

  it('blanksAsZero keeps every other value, copies, and tolerates a flat row', () => {
    const input = [[null, 'a', undefined], [0, false, '#N/A']];
    expect(blanksAsZero(input)).toEqual([[0, 'a', 0], [0, false, '#N/A']]);
    expect(input[0][0]).toBeNull();
    expect(blanksAsZero([5 as never])).toEqual([5]);
  });
});
