import { WorkbookImpl, type DvRule, type SheetImpl } from '@b32nio/spindle-sheets-core';
import { reset, settle } from './miniReact';

// The hook run with the mini renderer (no DOM under node): a stand-in component calls it, and what it returned is kept for the test.

jest.mock('react', () => {
  const actual = jest.requireActual('react');
  // eslint-disable-next-line @typescript-eslint/no-require-imports
  const merged = { ...actual, ...require('./miniReact').mockHooks };
  return { __esModule: true, ...merged, default: merged };
});

import { MAX_NOTICE_CHARS } from './dvEntry';
import { useDvEntry } from './useDvEntry';

type Result = ReturnType<typeof useDvEntry>;

function setup() {
  const wb = new WorkbookImpl('b', 'B');
  const sheet = wb.getSheet() as SheetImpl;
  const r1 = sheet.ensureRowId(0);
  const r2 = sheet.ensureRowId(9);
  const c = sheet.ensureColId(0);
  const rule = { id: 'v00001', ranges: [{ startRowId: r1, startColId: c, endRowId: r2, endColId: c }], type: 'whole', operator: 'between', formula1: { text: '1', ast: { type: 'number', value: 1 } }, formula2: { text: '9', ast: { type: 'number', value: 9 } }, showErrorMessage: true, errorTitle: 'Nope', error: 'Between 1 and 9.' } as DvRule;
  wb.setDataValidations(sheet.id, [rule]);
  let out!: Result;
  const Comp = (): unknown => {
    out = useDvEntry(wb);
    return null;
  };
  const render = () => settle({ type: Comp, props: {} });
  render();
  return { wb, render, result: () => out };
}

afterEach(() => reset());

describe('useDvEntry', () => {
  it('lets an entry that fits go on at once (nothing asked) and tells nothing', () => {
    const t = setup();
    const calls: string[] = [];
    expect(t.result().guard(undefined, 0, 0, '5', () => calls.push('go'), () => calls.push('give'), () => calls.push('keep'))).toBe(true);
    t.render();
    expect(calls).toEqual([]);
    expect(t.result().ask).toBeUndefined();
    expect(t.result().notice).toBeUndefined();
  });

  it('asks about an entry that does not fit, with the rule’s words, and goes on, gives up or keeps editing by the answer; the question is gone after it', () => {
    const t = setup();
    const calls: string[] = [];
    const go = () => calls.push('go');
    const give = () => calls.push('give');
    const keep = () => calls.push('keep');
    const ask = (): boolean => t.result().guard(undefined, 0, 0, '50', go, give, keep);
    expect(ask()).toBe(false);
    t.render();
    expect(t.result().ask).toEqual({ style: 'stop', title: 'Nope', message: 'Between 1 and 9.' });
    t.result().answer('commit');
    t.render();
    expect(t.result().ask).toBeUndefined();
    expect(calls).toEqual(['go']);
    ask();
    t.render();
    t.result().answer('discard');
    ask();
    t.render();
    t.result().answer('keepEditing');
    expect(calls).toEqual(['go', 'give', 'keep']);
    // an answer with no question is nothing
    t.result().answer('commit');
    expect(calls).toEqual(['go', 'give', 'keep']);
  });

  it('tells a notice, cuts it to the length a notice has, and clears it', () => {
    const t = setup();
    t.result().tell('x'.repeat(MAX_NOTICE_CHARS + 50));
    t.render();
    expect(t.result().notice).toHaveLength(MAX_NOTICE_CHARS);
    t.result().tell('short');
    t.render();
    expect(t.result().notice).toBe('short');
    t.result().tell(undefined);
    t.render();
    expect(t.result().notice).toBeUndefined();
  });
});
