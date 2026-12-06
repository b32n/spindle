import type { SpreadsheetSheet } from '@b32nio/spindle-shared/export/xlsx';
import { readTable, tableProblem } from './tables';

const enc = (s: string): Uint8Array => new TextEncoder().encode(s);
const table = (attrs: string, cols: string[]): string =>
  `<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ${attrs}><tableColumns count="${cols.length}">${cols.map((c, i) => `<tableColumn id="${i + 1}" name="${c}"/>`).join('')}</tableColumns></table>`;
const sheet = (cells: Array<[string, unknown]>): SpreadsheetSheet => ({ name: 'S', cells: new Map(cells.map(([k, value]) => [k, { value: value as string }])) });

describe('readTable', () => {
  it('reads the range, the header row count and the column names (displayName before name)', () => {
    expect(readTable(enc(table('name="a" displayName="Sales" ref="A1:B3" headerRowCount="0"', ['X', 'Y'])))).toEqual({ name: 'Sales', ref: 'A1:B3', headerRows: 0, columns: ['X', 'Y'] });
    expect(readTable(enc(table('name="a" ref="A1:B3" headerRowCount="x"', ['X'])))).toEqual({ name: 'a', ref: 'A1:B3', headerRows: 1, columns: ['X'] });
    expect(readTable(enc(table('ref="A1"', [])))).toEqual({ name: '', ref: 'A1', headerRows: 1, columns: [] });
    expect(readTable(enc('<table xmlns="x"><tableColumns><tableColumn id="1"/></tableColumns></table>'))).toEqual({ name: '', ref: '', headerRows: 1, columns: [''] });
  });
  it('is undefined for what is not a table definition: damaged markup, another root, or more columns than a sheet has', () => {
    expect(readTable(enc('<table ref="A1">'))).toBeUndefined();
    expect(readTable(enc('<other/>'))).toBeUndefined();
    expect(readTable(enc(table('ref="A1"', Array.from({ length: 16_385 }, (_, i) => `c${i}`))))).toBeUndefined();
  });
});

describe('tableProblem', () => {
  const facts = (columns: string[], ref = 'A1:B3', headerRows = 1) => ({ name: 'T', ref, headerRows, columns });
  const cells = sheet([['0:0', 'Region'], ['0:1', 'Total']]);
  it('has none while the header cells hold the column names (a number as its digits, escapes decoded), and none to check for a table with no header', () => {
    expect(tableProblem(facts(['Region', 'Total']), cells)).toBeUndefined();
    expect(tableProblem(facts(['2021'], 'A1:A3'), sheet([['0:0', 2021]]))).toBeUndefined();
    expect(tableProblem(facts(['a_x000a_b'], 'A1:A2'), sheet([['0:0', 'a\nb']]))).toBeUndefined();
    expect(tableProblem(facts(['Nope', 'Nope']), cells)).toBeDefined();
    expect(tableProblem(facts(['x'], 'A1:A1', 0), cells)).toBeUndefined();
  });
  it('says why when the range is not one, the columns are not as many as it is wide, or a header cell differs, is missing or is not text', () => {
    expect(tableProblem(facts(['a'], 'nonsense'), cells)).toMatch(/not a range/);
    expect(tableProblem(facts(['Region']), cells)).toMatch(/not as many/);
    expect(tableProblem(facts(['Region', 'Other']), cells)).toMatch(/no longer hold/);
    expect(tableProblem(facts(['Region', 'Total']), sheet([['0:0', 'Region']]))).toMatch(/no longer hold/);
    expect(tableProblem(facts(['Region', 'Total']), sheet([['0:0', 'Region'], ['0:1', true]]))).toMatch(/no longer hold/);
    expect(tableProblem(facts(['Region', 'Total']), sheet([['0:0', 'Region'], ['0:1', Infinity]]))).toMatch(/no longer hold/);
    expect(tableProblem(facts(['Region', 'Total']), { name: 'S', cells: {} as never })).toMatch(/no longer hold/);
  });
  it('looks at the header row of the range, wherever it is', () => {
    expect(tableProblem(facts(['A', 'B'], 'C5:D9'), sheet([['4:2', 'A'], ['4:3', 'B']]))).toBeUndefined();
  });
});
