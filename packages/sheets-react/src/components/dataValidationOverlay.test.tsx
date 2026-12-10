import React from 'react';
import { WorkbookImpl, type DvRule, type SheetImpl } from '@b32nio/spindle-sheets-core';
import { findAll, mockHooks, reset, settle, textOf, type MiniElement } from './miniReact';

jest.mock('react', () => {
  const actual = jest.requireActual('react');
  // eslint-disable-next-line @typescript-eslint/no-require-imports
  const merged = { ...actual, ...require('./miniReact').mockHooks };
  return { __esModule: true, ...merged, default: merged };
});

import { DataValidationOverlay, type DataValidationOverlayProps } from './DataValidationOverlay';
import { DataValidationAlert } from './DataValidationAlert';
import { DataValidationNotice } from './DataValidationNotice';

beforeAll(() => void mockHooks);
afterEach(() => reset());

// The list dropdown and the prompt over the real workbook (rules, checker), rendered with the mini renderer (no DOM under node): what is shown, its roles and labels, every key, what is picked.

const range = (sheet: SheetImpl, r1: number, c1: number, r2: number, c2: number) => ({ startRowId: sheet.ensureRowId(r1), startColId: sheet.ensureColId(c1), endRowId: sheet.ensureRowId(r2), endColId: sheet.ensureColId(c2) });

function setup(rules: Array<Partial<DvRule> & { type: DvRule['type'] }>, values: unknown[] = [], over: Partial<DataValidationOverlayProps> = {}) {
  const wb = new WorkbookImpl('b', 'B');
  const sheet = wb.getSheet() as SheetImpl;
  values.forEach((v, i) => wb.setCellValue(undefined, i, 5, v));
  wb.setDataValidations(sheet.id, rules.map((r, i) => ({ id: `v0000${i + 1}`, ranges: [range(sheet, 0, 0, 9, 0)], ...r }) as DvRule));
  const picked: Array<[unknown, string]> = [];
  let time = 1000;
  const props: DataValidationOverlayProps = { workbook: wb, sheet, activeCell: { row: 1, col: 0 }, editing: false, onPick: (cell, text) => picked.push([cell, text]), scrollTop: 0, scrollLeft: 0, headerWidth: 50, headerHeight: 24, width: 850, height: 424, now: () => (time += 10), ...over };
  const render = (next: Partial<DataValidationOverlayProps> = {}) => settle(<DataValidationOverlay {...props} {...next} />);
  return { wb, sheet, props, picked, render };
}
const byId = (tree: unknown, id: string): MiniElement[] => findAll(tree, (el) => el.props['data-testid'] === id);
const key = (el: MiniElement, k: string, extra: object = {}) => {
  const e = { key: k, preventDefault: jest.fn(), stopPropagation: jest.fn(), ...extra };
  (el.props.onKeyDown as (e: unknown) => void)(e);
  return e;
};
const LIST: Partial<DvRule> & { type: 'list' } = { type: 'list', items: ['Apple', 'Banana', 'Cherry'], showErrorMessage: true };

describe('what is shown', () => {
  it('is nothing for a cell with no list and no prompt, no active cell, a cell scrolled out, and a hidden row', () => {
    expect(byId(setup([{ type: 'whole', operator: 'between', formula1: { text: '1' }, formula2: { text: '2' } }]).render(), 'dv-list-button')).toEqual([]);
    const t = setup([LIST]);
    expect(byId(t.render({ activeCell: null }), 'dv-list-button')).toEqual([]);
    expect(byId(t.render({ activeCell: { row: 40, col: 0 } }), 'dv-list-button')).toEqual([]);
    expect(byId(t.render({ activeCell: { row: 1, col: 0 }, scrollTop: 500 }), 'dv-list-button')).toEqual([]);
    expect(byId(t.render({ activeCell: { row: 1, col: 0 }, readOnly: true }), 'dv-list-button')).toEqual([]);
    t.sheet.hideRow(1);
    expect(byId(t.render({ activeCell: { row: 1, col: 0 } }), 'dv-list-button')).toEqual([]);
  });

  it('is nothing for a list the file hides the arrow of, and has a button for a list that is an error that opens nothing (the items are read when it is opened)', () => {
    expect(byId(setup([{ ...LIST, hideDropDown: true }]).render(), 'dv-list-button')).toEqual([]);
    const t = setup([{ type: 'list', formula1: { text: '1/0', ast: { type: 'operator', operator: '/', left: { type: 'number', value: 1 }, right: { type: 'number', value: 0 } } as never } }]);
    const tree = t.render();
    expect(byId(tree, 'dv-list-button')).toHaveLength(1);
    (byId(tree, 'dv-list-button')[0].props.onClick as () => void)();
    expect(byId(t.render(), 'dv-listbox')).toEqual([]);
  });

  it('has a button at the right edge of the cell, named for it, that opens a listbox, and none while the cell is edited', () => {
    const t = setup([LIST]);
    const tree = t.render();
    const [button] = byId(tree, 'dv-list-button');
    expect(button.props['aria-label']).toBe('Show the list of values for A2');
    expect(button.props['aria-haspopup']).toBe('listbox');
    expect(button.props['aria-expanded']).toBe(false);
    expect(button.props.tabIndex).toBe(-1);
    expect(button.props.type).toBe('button');
    expect(button.props.style).toMatchObject({ position: 'absolute', left: 100 - 18 - 1, top: 20 + 1, width: 18, height: 18 });
    // (the glyph is hidden from a reader: the button has its name)
    expect(findAll(tree, (e) => e.props['aria-hidden'] === 'true').length).toBe(1);
    expect(byId(t.render({ editing: true }), 'dv-list-button')).toEqual([]);
    expect(byId(tree, 'dv-listbox')).toEqual([]);
  });

  it('shows the prompt of a rule as text, with its title, under the cell, and not while the list is open', () => {
    const t = setup([{ type: 'none', showInputMessage: true, promptTitle: 'Hint', prompt: '<img src=x onerror=alert(1)>' }]);
    const tree = t.render();
    const [prompt] = byId(tree, 'dv-prompt');
    expect(prompt.props.role).toBe('status');
    expect(textOf(prompt)).toBe('Hint<img src=x onerror=alert(1)>');
    expect(byId(tree, 'dv-list-button')).toEqual([]);
    expect(prompt.props.style).toMatchObject({ position: 'absolute', left: 0, top: 20 + 20 + 2 });
    const withTitleOnly = setup([{ type: 'none', showInputMessage: true, promptTitle: 'Only a title' }]).render();
    expect(textOf(byId(withTitleOnly, 'dv-prompt')[0])).toBe('Only a title');
    const messageOnly = setup([{ type: 'none', showInputMessage: true, prompt: 'Only a message' }]).render();
    expect(textOf(byId(messageOnly, 'dv-prompt')[0])).toBe('Only a message');
  });
});

describe('what changes in the workbook', () => {
  it('asks again when the rules change, and stops listening to a workbook that is replaced', () => {
    const t = setup([LIST]);
    expect(byId(t.render(), 'dv-list-button')).toHaveLength(1);
    // (a change of the rules is an event the overlay listens to; the next render has no list)
    t.wb.setDataValidations(t.sheet.id, []);
    expect(byId(t.render(), 'dv-list-button')).toEqual([]);
    // (a change of the sheet is one too)
    t.wb.setCellValue(undefined, 0, 5, 'x');
    expect(byId(t.render(), 'dv-list-button')).toEqual([]);
    // the workbook is replaced: the listeners of the old one are removed, so its changes no longer reach the overlay
    const other = setup([LIST]);
    expect(byId(t.render({ workbook: other.wb, sheet: other.sheet }), 'dv-list-button')).toHaveLength(1);
    t.wb.setDataValidations(t.sheet.id, []);
    expect(byId(t.render({ workbook: other.wb, sheet: other.sheet }), 'dv-list-button')).toHaveLength(1);
  });
});

describe('the list', () => {
  it('opens on a click of the button as a labelled listbox of options with their positions, the cell’s own value active, every option as text', () => {
    const t = setup([{ type: 'list', items: ['Apple', '<b>bold</b>', 'Cherry'], showErrorMessage: true }], []);
    t.wb.setCellValue(undefined, 1, 0, 'cherry');
    const closed = t.render();
    (byId(closed, 'dv-list-button')[0].props.onClick as () => void)();
    const tree = t.render();
    const [box] = byId(tree, 'dv-listbox');
    expect(box.props.role).toBe('listbox');
    expect(box.props['aria-label']).toBe('Values for A2');
    expect(box.props.tabIndex).toBe(-1);
    expect(box.props['aria-activedescendant']).toBe('dv-option-2');
    const options = byId(tree, 'dv-option');
    expect(options.map((o) => textOf(o))).toEqual(['Apple', '<b>bold</b>', 'Cherry']);
    expect(options.map((o) => [o.props.role, o.props['aria-selected'], o.props['aria-posinset'], o.props['aria-setsize']])).toEqual([
      ['option', false, 1, 3],
      ['option', false, 2, 3],
      ['option', true, 3, 3],
    ]);
    expect(byId(tree, 'dv-list-button')[0].props['aria-expanded']).toBe(true);
    // (a click on the button again closes it)
    (byId(tree, 'dv-list-button')[0].props.onClick as () => void)();
    expect(byId(t.render(), 'dv-listbox')).toEqual([]);
  });

  it('is scrolled by the wheel to the options past the window, and a click on a late one chooses it; a key brings the active option back', () => {
    const items = Array.from({ length: 30 }, (_, i) => `Item ${i + 1}`);
    const t = setup([{ type: 'list', items, showErrorMessage: true }]);
    (byId(t.render(), 'dv-list-button')[0].props.onClick as () => void)();
    let tree = t.render();
    expect(byId(tree, 'dv-option').map((o) => textOf(o))).toEqual(items.slice(0, 8));
    const wheel = (deltaY: number): void => {
      (byId(tree, 'dv-listbox')[0].props.onWheel as (e: unknown) => void)({ deltaY });
      tree = t.render();
    };
    wheel(100);
    expect(byId(tree, 'dv-option').map((o) => textOf(o))).toEqual(items.slice(3, 11));
    // (the active option, the first, is out of the window: nothing is pointed at that is not there)
    expect(byId(tree, 'dv-listbox')[0].props['aria-activedescendant']).toBeUndefined();
    for (let i = 0; i < 12; i++) wheel(100);
    const late = byId(tree, 'dv-option');
    expect(late.map((o) => textOf(o))).toEqual(items.slice(22, 30));
    expect(late[7].props['aria-posinset']).toBe(30);
    wheel(-100);
    expect(byId(tree, 'dv-option').map((o) => textOf(o))[0]).toBe('Item 20');
    (byId(tree, 'dv-option')[2].props.onClick as () => void)();
    expect(t.picked).toEqual([[{ row: 1, col: 0 }, 'Item 22']]);
    expect(byId(t.render(), 'dv-listbox')).toEqual([]);
  });

  it('brings the window back to the active option on a key after the wheel', () => {
    const items = Array.from({ length: 30 }, (_, i) => `Item ${i + 1}`);
    const t = setup([{ type: 'list', items, showErrorMessage: true }]);
    (byId(t.render(), 'dv-list-button')[0].props.onClick as () => void)();
    let tree = t.render();
    (byId(tree, 'dv-listbox')[0].props.onWheel as (e: unknown) => void)({ deltaY: 100 });
    tree = t.render();
    key(byId(tree, 'dv-listbox')[0], 'ArrowDown');
    tree = t.render();
    expect(byId(tree, 'dv-option').map((o) => textOf(o))).toEqual(items.slice(0, 8));
    expect(byId(tree, 'dv-listbox')[0].props['aria-activedescendant']).toBe('dv-option-1');
  });

  it('moves with the arrows, Home and End, and chooses with Enter: the cell is given the value and the list closes', () => {
    const t = setup([LIST]);
    (byId(t.render(), 'dv-list-button')[0].props.onClick as () => void)();
    let tree = t.render();
    const [box] = byId(tree, 'dv-listbox');
    expect(key(box, 'ArrowDown').preventDefault).toHaveBeenCalled();
    tree = t.render();
    expect(byId(tree, 'dv-listbox')[0].props['aria-activedescendant']).toBe('dv-option-1');
    key(byId(tree, 'dv-listbox')[0], 'End');
    tree = t.render();
    expect(byId(tree, 'dv-listbox')[0].props['aria-activedescendant']).toBe('dv-option-2');
    key(byId(tree, 'dv-listbox')[0], 'Home');
    tree = t.render();
    expect(byId(tree, 'dv-listbox')[0].props['aria-activedescendant']).toBe('dv-option-0');
    key(byId(tree, 'dv-listbox')[0], 'ArrowDown');
    tree = t.render();
    const enter = key(byId(tree, 'dv-listbox')[0], 'Enter');
    expect(enter.stopPropagation).toHaveBeenCalled();
    expect(t.picked).toEqual([[{ row: 1, col: 0 }, 'Banana']]);
    expect(byId(t.render(), 'dv-listbox')).toEqual([]);
  });

  it('closes on Escape without choosing, and a Tab closes it and leaves the key to the browser', () => {
    const t = setup([LIST]);
    (byId(t.render(), 'dv-list-button')[0].props.onClick as () => void)();
    expect(key(byId(t.render(), 'dv-listbox')[0], 'Escape').preventDefault).toHaveBeenCalled();
    expect(byId(t.render(), 'dv-listbox')).toEqual([]);
    expect(t.picked).toEqual([]);
    (byId(t.render(), 'dv-list-button')[0].props.onClick as () => void)();
    const tab = key(byId(t.render(), 'dv-listbox')[0], 'Tab');
    expect(tab.preventDefault).not.toHaveBeenCalled();
    expect(byId(t.render(), 'dv-listbox')).toEqual([]);
    // a key it does not use is left alone
    (byId(t.render(), 'dv-list-button')[0].props.onClick as () => void)();
    const other = key(byId(t.render(), 'dv-listbox')[0], 'F5');
    expect(other.preventDefault).not.toHaveBeenCalled();
    expect(byId(t.render(), 'dv-listbox')).toHaveLength(1);
  });

  it('finds an option by typing, and chooses the one found', () => {
    const t = setup([LIST]);
    (byId(t.render(), 'dv-list-button')[0].props.onClick as () => void)();
    key(byId(t.render(), 'dv-listbox')[0], 'c');
    const tree = t.render();
    expect(byId(tree, 'dv-listbox')[0].props['aria-activedescendant']).toBe('dv-option-2');
    key(byId(tree, 'dv-listbox')[0], 'Enter');
    expect(t.picked).toEqual([[{ row: 1, col: 0 }, 'Cherry']]);
  });

  it('chooses an option on a click, and keeps the focus where it is on a press (the grid is not left)', () => {
    const t = setup([LIST]);
    (byId(t.render(), 'dv-list-button')[0].props.onClick as () => void)();
    const tree = t.render();
    const press = { preventDefault: jest.fn() };
    (byId(tree, 'dv-option')[0].props.onMouseDown as (e: unknown) => void)(press);
    expect(press.preventDefault).toHaveBeenCalled();
    (byId(tree, 'dv-list-button')[0].props.onMouseDown as (e: unknown) => void)(press);
    (byId(tree, 'dv-option')[2].props.onClick as () => void)();
    expect(t.picked).toEqual([[{ row: 1, col: 0 }, 'Cherry']]);
    expect(byId(t.render(), 'dv-listbox')).toEqual([]);
  });

  it('shows a window of eight options of a long list that moves with the active one, with positions that say where it is', () => {
    const t = setup([{ type: 'list', items: ['a', 'b', 'c', 'd', 'e', 'f', 'g', 'h', 'i', 'j', 'k', 'l'], showErrorMessage: true }]);
    (byId(t.render(), 'dv-list-button')[0].props.onClick as () => void)();
    let tree = t.render();
    expect(byId(tree, 'dv-option')).toHaveLength(8);
    key(byId(tree, 'dv-listbox')[0], 'End');
    tree = t.render();
    const shown = byId(tree, 'dv-option');
    expect(shown.map((o) => o.props['aria-posinset'])).toEqual([5, 6, 7, 8, 9, 10, 11, 12]);
    expect(shown[7].props['aria-selected']).toBe(true);
    expect(shown[0].props['aria-setsize']).toBe(12);
  });

  it('closes when the active cell is another', () => {
    const t = setup([LIST]);
    (byId(t.render(), 'dv-list-button')[0].props.onClick as () => void)();
    expect(byId(t.render(), 'dv-listbox')).toHaveLength(1);
    expect(byId(t.render({ activeCell: { row: 2, col: 0 } }), 'dv-listbox')).toEqual([]);
  });

  it('closes when the focus leaves it, and not when it moves inside it', () => {
    const t = setup([LIST]);
    (byId(t.render(), 'dv-list-button')[0].props.onClick as () => void)();
    const [box] = byId(t.render(), 'dv-listbox');
    (box.props.onBlur as (e: unknown) => void)({ currentTarget: { contains: () => true }, relatedTarget: {} });
    expect(byId(t.render(), 'dv-listbox')).toHaveLength(1);
    (box.props.onBlur as (e: unknown) => void)({ currentTarget: { contains: () => false }, relatedTarget: null });
    expect(byId(t.render(), 'dv-listbox')).toEqual([]);
  });

  it('shows the note of a list the checker cut, as text, with how many it shows of how many, and none for a list it shows whole', () => {
    const wb = new WorkbookImpl('b', 'B');
    const sheet = wb.getSheet() as SheetImpl;
    for (let i = 0; i < 1100; i++) wb.setCellValue(undefined, i, 5, `v${i}`);
    const corner = { rowId: sheet.ensureRowId(0), colId: sheet.ensureColId(5), rowAbsolute: true, colAbsolute: true };
    const end = { ...corner, rowId: sheet.ensureRowId(1099) };
    wb.setDataValidations(sheet.id, [{ id: 'v00001', ranges: [range(sheet, 0, 0, 9, 0)], type: 'list', formula1: { text: '$F$1:$F$1100', ast: { type: 'range', rangeRef: { start: corner, end } } as never } }]);
    const t = settle(<DataValidationOverlay workbook={wb} sheet={sheet} activeCell={{ row: 1, col: 0 }} editing={false} onPick={() => undefined} scrollTop={0} scrollLeft={0} headerWidth={50} headerHeight={24} width={850} height={424} />);
    (byId(t, 'dv-list-button')[0].props.onClick as () => void)();
    const tree = settle(<DataValidationOverlay workbook={wb} sheet={sheet} activeCell={{ row: 1, col: 0 }} editing={false} onPick={() => undefined} scrollTop={0} scrollLeft={0} headerWidth={50} headerHeight={24} width={850} height={424} />);
    expect(textOf(byId(tree, 'dv-truncated')[0])).toBe('Showing the first 1,000 of 1,100 values; type the value to enter one that is not shown.');
    expect(byId(tree, 'dv-truncated')[0].props.role).toBe('note');
    expect(byId(tree, 'dv-option')[0].props['aria-setsize']).toBe(1000);
    const whole = setup([LIST]);
    (byId(whole.render(), 'dv-list-button')[0].props.onClick as () => void)();
    expect(byId(whole.render(), 'dv-truncated')).toEqual([]);
  });
});

describe('the alert', () => {
  const ask = (style: 'stop' | 'warning' | 'information') => ({ style, title: 'Title <i>x</i>', message: 'Message & more' });
  const outcomes: string[] = [];
  const tree = (style: 'stop' | 'warning' | 'information') => settle(<DataValidationAlert ask={ask(style)} onOutcome={(o) => outcomes.push(o)} />);

  it('is a modal alert dialog named by its title and described by its message, both as text', () => {
    const t = tree('stop');
    const [dialog] = byId(t, 'dv-alert');
    expect(dialog.props.role).toBe('alertdialog');
    expect(dialog.props['aria-modal']).toBe('true');
    expect(dialog.props['aria-labelledby']).toBe('dv-alert-title');
    expect(dialog.props['aria-describedby']).toBe('dv-alert-message');
    expect(textOf(findAll(t, (e) => e.props.id === 'dv-alert-title')[0])).toBe('Title <i>x</i>');
    expect(textOf(findAll(t, (e) => e.props.id === 'dv-alert-message')[0])).toBe('Message & more');
  });

  it.each([
    ['stop', ['retry', 'cancel'], ['keepEditing', 'discard']],
    ['warning', ['no', 'yes', 'cancel'], ['keepEditing', 'commit', 'discard']],
    ['information', ['ok', 'cancel'], ['commit', 'discard']],
  ] as const)('%s has the buttons %j and each does what it says', (style, ids, results) => {
    const t = tree(style);
    outcomes.length = 0;
    ids.forEach((id) => (byId(t, `dv-alert-${id}`)[0].props.onClick as () => void)());
    expect(outcomes).toEqual(results);
    expect(textOf(byId(t, `dv-alert-${ids[0]}`)[0]).length).toBeGreaterThan(0);
  });

  it('gives Escape as Cancel, and goes round its buttons with Tab (no DOM here: the buttons are not found, and the key is still its own)', () => {
    const t = tree('warning');
    const [dialog] = byId(t, 'dv-alert');
    outcomes.length = 0;
    const esc = { key: 'Escape', preventDefault: jest.fn(), stopPropagation: jest.fn() };
    (dialog.props.onKeyDown as (e: unknown) => void)(esc);
    expect(esc.preventDefault).toHaveBeenCalled();
    expect(outcomes).toEqual(['discard']);
    const tab = { key: 'Tab', shiftKey: false, preventDefault: jest.fn() };
    (dialog.props.onKeyDown as (e: unknown) => void)(tab);
    expect(tab.preventDefault).not.toHaveBeenCalled();
    const other = { key: 'a', preventDefault: jest.fn() };
    (dialog.props.onKeyDown as (e: unknown) => void)(other);
    expect(other.preventDefault).not.toHaveBeenCalled();
  });
});

describe('the notice', () => {
  it('is an empty status element, visually hidden, when there is nothing to tell, and the text (with a button that dismisses it) when there is', () => {
    const dismissed: string[] = [];
    const empty = settle(<DataValidationNotice text={undefined} onDismiss={() => dismissed.push('x')} />);
    const [status] = byId(empty, 'dv-notice');
    expect(status.props.role).toBe('status');
    expect(status.props['aria-live']).toBe('polite');
    expect(status.props.style).toMatchObject({ width: 1, height: 1 });
    expect(byId(empty, 'dv-notice-dismiss')).toEqual([]);
    const shown = settle(<DataValidationNotice text="2 values were not pasted <b>x</b>" onDismiss={() => dismissed.push('x')} />);
    expect(textOf(byId(shown, 'dv-notice')[0])).toBe('2 values were not pasted <b>x</b>×');
    expect(byId(shown, 'dv-notice')[0].props.style).toMatchObject({ position: 'absolute' });
    const button = byId(shown, 'dv-notice-dismiss')[0];
    expect(button.props['aria-label']).toBe('Dismiss this message');
    (button.props.onClick as () => void)();
    expect(dismissed).toEqual(['x']);
  });
});
