import { normalizeDataValidations } from './normalize-validations';

// The data validations of a sheet for the model golden (the harness test, `normalize.test.ts`, has the whole model through it): what a config that is not what the model would hold gives.

const at = (rows: Record<string, number>, cols: Record<string, number>) => ({ rowOf: (id: unknown) => rows[String(id)], colOf: (id: unknown) => cols[String(id)], address: (r: number, c: number) => `${'ABC'[c]}${r + 1}` });

describe('normalizeDataValidations', () => {
  const { rowOf, colOf, address } = at({ r0: 0, r1: 1 }, { c0: 0, c1: 1 });

  it('gives nothing for a sheet without rules or settings', () => {
    expect(normalizeDataValidations({}, rowOf, colOf, address)).toEqual({});
    expect(normalizeDataValidations({ dvRules: [] }, rowOf, colOf, address)).toEqual({});
    expect(normalizeDataValidations({ dvRules: 'junk' }, rowOf, colOf, address)).toEqual({});
  });

  it('gives a line for each rule at the cells it is at, an anchor that is nowhere as orphaned, and a formula as its text and whether it can be calculated', () => {
    const out = normalizeDataValidations(
      {
        dvRules: [
          { id: 'a', type: 'custom', ranges: [{ startRowId: 'r0', startColId: 'c0', endRowId: 'r1', endColId: 'c1' }, { startRowId: 'gone', startColId: 'c0', endRowId: 'r1', endColId: 'c1' }], anchor: { rowId: 'r0', colId: 'c0' }, formula1: { text: 'A1>0', ast: {} } },
          { id: 'b', type: 'list', ranges: [{ startRowId: 'r1', startColId: 'c1', endRowId: 'r1', endColId: 'c1' }], anchor: { rowId: 'gone', colId: 'c0' }, formula1: { text: 'X(' } },
        ],
        dvSettings: { disablePrompts: true },
      },
      rowOf,
      colOf,
      address
    );
    expect(out.dataValidations?.map((l) => JSON.parse(l))).toEqual([
      { ranges: 'A1:B2', type: 'custom', anchor: 'A1', formula1: { text: 'A1>0', calculable: true } },
      { ranges: 'B2:B2', type: 'list', anchor: 'orphaned', formula1: { text: 'X(', calculable: false } },
    ]);
    expect(out.dataValidationSettings).toEqual({ disablePrompts: true });
  });

  it('copes with what is not a rule, a range that is not an object, an anchor and a formula that are not objects', () => {
    const out = normalizeDataValidations({ dvRules: [5, null, { id: 'x', ranges: 'no', anchor: 7, formula1: 'text' }, { id: 'y', ranges: [null, 3] }] }, rowOf, colOf, address);
    expect(out.dataValidations?.map((l) => JSON.parse(l))).toEqual([
      { ranges: '' },
      { ranges: '' },
      { ranges: '', anchor: 'orphaned', formula1: { text: 'undefined', calculable: false } },
      { ranges: '' },
    ]);
  });
});
