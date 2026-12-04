import React from 'react';
import { WorkbookImpl } from '@b32nio/spindle-sheets-core';
import type { ColumnFilter, FilterDisplay } from '@b32nio/spindle-sheets-core';
import { findAll, mockHooks, reset, settle, type MiniElement } from './miniReact';

// The filter dialog mounted for real (no DOM under node: the hooks are miniReact's): the list of values it offers is the texts the cells show
// when it is given the workbook's display, and the list a person confirms is handed on as a frozen set of strings and numbers only.

jest.mock('react', () => {
  const actual = jest.requireActual('react');
  // eslint-disable-next-line @typescript-eslint/no-require-imports
  const merged = { ...actual, ...require('./miniReact').mockHooks };
  return { __esModule: true, ...merged, default: merged };
});

import { FilterModal } from './FilterModal';

beforeAll(() => {
  void mockHooks;
  jest.useFakeTimers();
});
afterAll(() => jest.useRealTimers());
afterEach(() => reset());

const call = (el: MiniElement, handler: string, event: unknown = {}) => (el.props[handler] as (e: unknown) => void)(event);
const checkboxes = (tree: unknown) => findAll(tree, (el) => el.type === 'input' && el.props.type === 'checkbox');
const buttonNamed = (tree: unknown, label: string) => findAll(tree, (el) => el.type === 'button' && el.props.children === label)[0];

function setup(existing?: ColumnFilter, withDisplay = true) {
  const wb = new WorkbookImpl('w', 'W');
  const sheet = wb.getSheet();
  wb.setCellValue(undefined, 0, 0, 'Header');
  wb.setCell(undefined, 1, 0, { value: 1.5, format: { type: 'number', decimalPlaces: 2 } } as never);
  wb.setCellValue(undefined, 2, 0, 'x');
  wb.setCell(undefined, 3, 0, { value: 1.5, format: { type: 'number', decimalPlaces: 2 } } as never);
  const display: FilterDisplay = { formats: wb.getFormatPool(), dateSystem: 1900 };
  const applied: ColumnFilter[] = [];
  const closed: number[] = [];
  const root = (
    <FilterModal isOpen sheet={sheet} column={0} existingFilter={existing} display={withDisplay ? display : undefined} onClose={() => closed.push(1)} onApply={(f) => applied.push(f)} onClear={() => {}} />
  );
  return { root, applied, closed, tree: () => settle(root) };
}

const custom = (values: unknown[]): ColumnFilter => ({ column: 0, type: 'text', criteria: { type: 'custom', values: new Set(values) as Set<string | number> } });
const labels = (tree: unknown) => findAll(tree, (el) => el.type === 'span').map((el) => el.props.children);

describe('the filter dialog: the values it lists', () => {
  it('lists the texts the cells show when it is given the display, and the stored values when it is not', () => {
    const shown = setup(custom([]));
    expect(labels(shown.tree())).toEqual(['1.50', 'x']);
    reset();
    const raw = setup(custom([]), false);
    expect(labels(raw.tree())).toEqual([1.5, 'x'].map(String));
  });
});

describe('the filter dialog: confirming a list', () => {
  it('hands on a frozen set of the strings and numbers that are ticked and nothing else (a boolean or null from a peer is dropped)', () => {
    const { tree, applied, closed } = setup(custom(['1.50', 7, true, null]));
    const t = tree();
    expect(checkboxes(t).map((c) => c.props.checked)).toEqual([true, false]);
    call(buttonNamed(t, 'Apply Filter'), 'onClick');
    expect(applied).toHaveLength(1);
    const criteria = applied[0].criteria;
    if (criteria.type !== 'custom') throw new Error('not a list');
    expect([...criteria.values]).toEqual(['1.50', 7]);
    expect(() => criteria.values.add('y')).toThrow();
    expect(() => criteria.values.clear()).toThrow();
    expect(closed).toEqual([1]);
  });

  it('keeps a string only, a number only, and drops a boolean: each branch of the type test', () => {
    for (const [given, expected] of [[['a'], ['a']], [[3], [3]], [[true], []]] as Array<[unknown[], unknown[]]>) {
      reset();
      const { tree, applied } = setup(custom(given));
      const t = tree();
      // (a ticked boolean counts as a selection for the button's rule, so Enter applies; only its value is dropped)
      const handler = findAll(t, (el) => typeof el.props.onKeyDown === 'function')[0];
      call(handler, 'onKeyDown', { key: 'Enter' });
      const criteria = applied[0].criteria;
      if (criteria.type !== 'custom') throw new Error('not a list');
      expect([...criteria.values]).toEqual(expected);
    }
  });
});
