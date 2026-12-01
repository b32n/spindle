import React from 'react';
import { WorkbookImpl } from '@b32nio/spindle-sheets-core';
import { findAll, mockHooks, reset, settle, textOf, type MiniElement } from './miniReact';

// The name manager by keyboard and by buttons (no DOM under node: the hooks are miniReact's and the elements that take focus are stand-ins).

jest.mock('react', () => {
  const actual = jest.requireActual('react');
  // eslint-disable-next-line @typescript-eslint/no-require-imports
  const merged = { ...actual, ...require('./miniReact').mockHooks };
  return { __esModule: true, ...merged, default: merged };
});

import { NameManagerModal } from './NameManagerModal';

const activeElement: { current: unknown } = { current: null };
/** The keydown listeners the dialog has on the document: [listener, capture]. */
const documentListeners: Array<[(e: unknown) => void, boolean]> = [];
beforeAll(() => {
  (globalThis as unknown as { document: unknown }).document = {
    get activeElement() { return activeElement.current; },
    addEventListener: (type: string, fn: (e: unknown) => void, capture: boolean) => { if (type === 'keydown') documentListeners.push([fn, capture]); },
    removeEventListener: (type: string, fn: (e: unknown) => void, capture: boolean) => {
      const at = documentListeners.findIndex(([f, c]) => type === 'keydown' && f === fn && c === capture);
      if (at >= 0) documentListeners.splice(at, 1);
    },
  };
  void mockHooks;
  jest.useFakeTimers();
});
afterAll(() => jest.useRealTimers());
afterEach(() => {
  reset();
  documentListeners.length = 0;
  activeElement.current = null;
});

const byId = (tree: unknown, id: string) => findAll(tree, (el) => el.props['data-testid'] === id);
const one = (tree: unknown, id: string) => byId(tree, id)[0];
const rowsOf = (tree: unknown) => byId(tree, 'name-row');
const names = (tree: unknown) => rowsOf(tree).map((r) => r.props['data-name']);
const selected = (tree: unknown) => rowsOf(tree).filter((r) => r.props['aria-selected'] === true).map((r) => r.props['data-name']);
const call = (el: MiniElement, handler: string, event: unknown = { preventDefault: () => {}, stopPropagation: () => {} }) => (el.props[handler] as (e: unknown) => void)(event);
function key(k: string, extra: { shiftKey?: boolean } = {}) {
  const log = { prevented: 0, stopped: 0 };
  return { event: { key: k, shiftKey: extra.shiftKey ?? false, preventDefault: () => log.prevented++, stopPropagation: () => log.stopped++ }, log };
}
const press = (el: MiniElement, k: string, extra: { shiftKey?: boolean } = {}) => {
  const { event, log } = key(k, extra);
  call(el, 'onKeyDown', event);
  return log;
};
/** A key that reaches the document (what the dialog hears wherever the focus is, even on the grid's canvas behind it). */
const pressOnDocument = (k: string) => {
  const { event, log } = key(k);
  for (const [fn] of [...documentListeners]) fn(event);
  return log;
};
const type = (tree: unknown, id: string, value: string) => call(one(tree, id), 'onChange', { target: { value } });

function setup(props: { initialReference?: string; readOnly?: boolean } = {}) {
  const wb = new WorkbookImpl('w', 'W');
  const s2 = wb.addSheet('Data').id;
  wb.addDefinedName({ name: 'Alpha', refersTo: 'Sheet1!$A$1', comment: 'first' });
  wb.addDefinedName({ name: 'Beta', refersTo: '2' });
  wb.addDefinedName({ name: 'Local', refersTo: 'Data!$B$2', scope: s2 });
  wb.addDefinedName({ name: 'Hidden_', refersTo: '9', hidden: true });
  const closed: number[] = [];
  const root = <NameManagerModal workbook={wb} onClose={() => closed.push(1)} {...props} />;
  return { wb, s2, root, closed, tree: () => settle(root) };
}

describe('the name manager: the list', () => {
  it('is a labelled modal dialog with a listbox of the names (hidden ones not listed), the first selected, and one tab stop on the list', () => {
    const { tree } = setup();
    const t = tree();
    const dialog = one(t, 'name-manager');
    expect(dialog.props.role).toBe('dialog');
    expect(dialog.props['aria-modal']).toBe('true');
    expect(textOf(findAll(t, (el) => el.props.id === dialog.props['aria-labelledby'])[0])).toBe('Name manager');
    const list = one(t, 'name-manager-list');
    expect(list.props.role).toBe('listbox');
    expect(list.props.tabIndex).toBe(0);
    expect(list.props['aria-activedescendant']).toBe('name-row-0');
    expect(names(t)).toEqual(['Alpha', 'Beta', 'Local']);
    expect(selected(t)).toEqual(['Alpha']);
    expect(rowsOf(t).every((r) => r.props.role === 'option')).toBe(true);
    expect(textOf(rowsOf(t)[0])).toContain('Sheet1!$A$1');
    expect(textOf(rowsOf(t)[2])).toContain('Data');
    expect(textOf(rowsOf(t)[0])).not.toContain('not calculated');
  });

  it('marks a name the editor keeps as text (it cannot calculate it)', () => {
    const wb = new WorkbookImpl('w', 'W');
    wb.setData({ ...wb.getData(), names: [{ name: 'Odd', refersTo: 'SUM(T[c])' }] });
    const t = settle(<NameManagerModal workbook={wb} onClose={() => {}} />);
    expect(textOf(rowsOf(t)[0])).toContain('not calculated');
  });

  it('arrows, Home and End move the selection (wrapping), and Enter, Delete and other keys do what they say', () => {
    const { wb, tree } = setup();
    let t = tree();
    const list = () => one(t, 'name-manager-list');
    const step = (k: string) => {
      const log = press(list(), k);
      t = tree();
      return log.prevented;
    };
    expect(step('ArrowDown')).toBe(1);
    expect(selected(t)).toEqual(['Beta']);
    step('ArrowDown');
    step('ArrowDown');
    expect(selected(t)).toEqual(['Alpha']);
    step('ArrowUp');
    expect(selected(t)).toEqual(['Local']);
    step('Home');
    expect(selected(t)).toEqual(['Alpha']);
    step('End');
    expect(selected(t)).toEqual(['Local']);
    expect(step('x')).toBe(0);
    // Delete removes the selected name; the selection stays in the list
    step('Delete');
    expect(names(t)).toEqual(['Alpha', 'Beta']);
    expect(selected(t)).toEqual(['Beta']);
    expect(wb.getDefinedName('Local')).toBeUndefined();
    jest.runAllTimers();
    // Enter opens the form of the selected name
    step('Enter');
    expect(one(t, 'name-input').props.value).toBe('Beta');
    expect(one(t, 'name-refers-to').props.value).toBe('2');
    expect(one(t, 'name-scope').props.disabled).toBe(true);
  });

  it('clicking selects a row and double-clicking opens it; the buttons act on the selected name', () => {
    const { wb, tree } = setup();
    let t = tree();
    call(rowsOf(t)[1], 'onClick');
    t = tree();
    expect(selected(t)).toEqual(['Beta']);
    call(one(t, 'name-edit'), 'onClick');
    t = tree();
    expect(one(t, 'name-input').props.value).toBe('Beta');
    call(one(t, 'name-cancel'), 'onClick');
    t = tree();
    expect(byId(t, 'name-input')).toHaveLength(0);
    call(rowsOf(t)[0], 'onDoubleClick');
    t = tree();
    expect(one(t, 'name-input').props.value).toBe('Alpha');
    call(one(t, 'name-cancel'), 'onClick');
    t = tree();
    call(rowsOf(t)[1], 'onClick');
    call(one(tree(), 'name-delete'), 'onClick');
    expect(wb.getDefinedName('Beta')).toBeUndefined();
    t = tree();
    call(one(t, 'name-close'), 'onClick');
  });

  it('an empty list says so, and Edit and Delete have nothing to act on', () => {
    const wb = new WorkbookImpl('w', 'W');
    const root = <NameManagerModal workbook={wb} onClose={() => {}} />;
    let t = settle(root);
    expect(textOf(one(t, 'name-manager-list'))).toContain('No names yet');
    expect(one(t, 'name-edit').props.disabled).toBe(true);
    expect(one(t, 'name-delete').props.disabled).toBe(true);
    expect(one(t, 'name-manager-list').props['aria-activedescendant']).toBeUndefined();
    press(one(t, 'name-manager-list'), 'Delete');
    press(one(t, 'name-manager-list'), 'Enter');
    press(one(t, 'name-manager-list'), 'ArrowDown');
    t = settle(root);
    expect(byId(t, 'name-input')).toHaveLength(0);
  });
});

describe('the name manager: adding and editing', () => {
  it('New opens an empty form on the workbook; Save adds the name and selects it; Enter in a field submits the form', () => {
    const { wb, tree, s2 } = setup();
    let t = tree();
    call(one(t, 'name-new'), 'onClick');
    t = tree();
    expect(one(t, 'name-input').props.value).toBe('');
    expect(one(t, 'name-scope').props.value).toBe('');
    expect(one(t, 'name-scope').props.disabled).toBe(false);
    type(t, 'name-input', 'Total');
    type(tree(), 'name-refers-to', 'Sheet1!$A$1:$B$2');
    type(tree(), 'name-comment', 'a note');
    call(one(tree(), 'name-scope'), 'onChange', { target: { value: s2 } });
    t = tree();
    expect(one(t, 'name-scope').props.value).toBe(s2);
    // (the form's onSubmit is what Enter in a field reaches)
    const form = findAll(t, (el) => el.props['aria-label'] === 'New name')[0];
    let prevented = false;
    call(form, 'onSubmit', { preventDefault: () => (prevented = true) });
    expect(prevented).toBe(true);
    expect(wb.getDefinedName('Total', s2)).toMatchObject({ refersTo: 'Data!$A$1:$B$2'.replace('Data', 'Sheet1'), comment: 'a note' });
    t = tree();
    expect(byId(t, 'name-input')).toHaveLength(0);
    expect(selected(t)).toEqual(['Total']);
  });

  it('a refused save shows the sentence in an alert tied to the field, keeps the form open and clears the error when the field changes', () => {
    const { wb, tree } = setup();
    let t = tree();
    call(one(t, 'name-new'), 'onClick');
    type(tree(), 'name-input', 'A1');
    type(tree(), 'name-refers-to', '1');
    call(one(tree(), 'name-save').props.type === 'submit' ? findAll(tree(), (el) => el.props['aria-label'] === 'New name')[0] : one(tree(), 'name-save'), 'onSubmit', { preventDefault: () => {} });
    t = tree();
    const alert = one(t, 'name-error');
    expect(alert.props.role).toBe('alert');
    expect(textOf(alert)).toMatch(/cell reference/);
    expect(one(t, 'name-input').props['aria-invalid']).toBe(true);
    expect(one(t, 'name-refers-to').props['aria-invalid']).toBeUndefined();
    expect(one(t, 'name-input').props['aria-describedby']).toBe(alert.props.id);
    expect(wb.getDefinedName('A1')).toBeUndefined();
    type(t, 'name-input', 'Fine');
    t = tree();
    expect(byId(t, 'name-error')).toHaveLength(0);
    expect(one(t, 'name-input').props['aria-invalid']).toBeUndefined();
    // a refusal about the definition marks that field
    type(t, 'name-refers-to', '1+');
    call(findAll(tree(), (el) => el.props['aria-label'] === 'New name')[0], 'onSubmit', { preventDefault: () => {} });
    t = tree();
    expect(one(t, 'name-refers-to').props['aria-invalid']).toBe(true);
  });

  it('Edit changes a name, its definition and its comment; a built-in keeps its name (read-only field)', () => {
    const { wb, tree, s2 } = setup();
    wb.setPrintArea(s2, 'Data!$A$1:$B$2');
    let t = tree();
    call(rowsOf(t)[0], 'onDoubleClick');
    type(tree(), 'name-input', 'Alpha_2');
    type(tree(), 'name-refers-to', 'Sheet1!$B$2');
    call(findAll(tree(), (el) => el.props['aria-label'] === 'Edit name')[0], 'onSubmit', { preventDefault: () => {} });
    expect(wb.getDefinedName('Alpha')).toBeUndefined();
    expect(wb.getDefinedName('Alpha_2')?.refersTo).toBe('Sheet1!$B$2');
    t = tree();
    const print = rowsOf(t).find((r) => r.props['data-name'] === '_xlnm.Print_Area') as MiniElement;
    call(print, 'onDoubleClick');
    t = tree();
    expect(one(t, 'name-input').props.readOnly).toBe(true);
  });

  it('opens on the New form with the selection as its reference when it is given one', () => {
    const { tree } = setup({ initialReference: 'Sheet1!$C$3:$D$4' });
    const t = tree();
    expect(one(t, 'name-refers-to').props.value).toBe('Sheet1!$C$3:$D$4');
    expect(one(t, 'name-input').props.value).toBe('');
    // after Cancel, New offers the same reference again
    call(one(t, 'name-cancel'), 'onClick');
    call(one(tree(), 'name-new'), 'onClick');
    expect(one(tree(), 'name-refers-to').props.value).toBe('Sheet1!$C$3:$D$4');
  });

  it('focuses the name field of a new name, the definition of an edited one and the list otherwise', () => {
    const { tree } = setup();
    let t = tree();
    const focusLog: string[] = [];
    const stub = (id: string) => ({ focus: () => focusLog.push(id) });
    const refOf = (id: string) => one(t, id).props.ref as { current: unknown };
    refOf('name-manager-list').current = stub('list');
    call(one(t, 'name-new'), 'onClick');
    t = tree(); // the form (its refs exist now, and are given stand-ins for the next time the effect runs)
    refOf('name-input').current = stub('name');
    refOf('name-refers-to').current = stub('refers');
    call(one(t, 'name-cancel'), 'onClick');
    t = tree();
    // (in the same commit as the change, not on a timer: the element that had the focus is gone, and the next key must reach the dialog)
    expect(focusLog).toEqual(['list']);
    call(one(t, 'name-new'), 'onClick');
    t = tree();
    expect(focusLog).toEqual(['list', 'name']);
    call(one(t, 'name-cancel'), 'onClick');
    t = tree();
    call(rowsOf(t)[0], 'onDoubleClick');
    t = tree();
    expect(focusLog).toEqual(['list', 'name', 'list', 'refers']);
  });
});

describe('the name manager: keys of the dialog', () => {
  it('Escape leaves the form first, then closes the dialog, and every key is kept from the grid behind', () => {
    const { tree, closed } = setup();
    let t = tree();
    call(one(t, 'name-new'), 'onClick');
    t = tree();
    const first = pressOnDocument('Escape');
    expect(first).toEqual({ prevented: 1, stopped: 1 });
    t = tree();
    expect(byId(t, 'name-input')).toHaveLength(0);
    expect(closed).toEqual([]);
    pressOnDocument('Escape');
    expect(closed).toEqual([1]);
    // a key that is none of its own is still kept from the grid, and not prevented
    expect(press(one(t, 'name-manager'), 'z')).toEqual({ prevented: 0, stopped: 1 });
    // (and the dialog itself no longer handles Escape: the document does, once)
    expect(press(one(t, 'name-manager'), 'Escape')).toEqual({ prevented: 0, stopped: 1 });
    expect(closed).toEqual([1]);
  });

  it('Escape is heard at the document in the capture phase, only while the dialog is open: a key that is not Escape is left alone, and the listener goes when the dialog is gone', () => {
    const { tree, closed } = setup();
    tree();
    expect(documentListeners).toHaveLength(1);
    expect(documentListeners[0][1]).toBe(true);
    expect(pressOnDocument('a')).toEqual({ prevented: 0, stopped: 0 });
    expect(closed).toEqual([]);
    // the focus is on the grid's canvas, not in the dialog (the grid took it back in a frame): Escape still closes the dialog
    activeElement.current = { tagName: 'CANVAS' };
    expect(pressOnDocument('Escape')).toEqual({ prevented: 1, stopped: 1 });
    expect(closed).toEqual([1]);
    reset();
    expect(documentListeners).toHaveLength(0);
  });

  it('clicking the backdrop closes; clicking inside does not', () => {
    const { tree, closed } = setup();
    const t = tree() as MiniElement;
    call(t, 'onClick');
    expect(closed).toEqual([1]);
    let stopped = false;
    call(one(t, 'name-manager'), 'onClick', { stopPropagation: () => (stopped = true) });
    expect(stopped).toBe(true);
    expect(closed).toEqual([1]);
  });

  it('Tab goes round inside the dialog: from the last control to the first, and Shift+Tab from the first to the last', () => {
    const { tree } = setup();
    const t = tree();
    const dialog = one(t, 'name-manager');
    const focused: number[] = [];
    const items = [0, 1, 2].map((i) => ({ focus: () => focused.push(i) }));
    (dialog.props.ref as { current: unknown }).current = { querySelectorAll: () => items };
    activeElement.current = items[2];
    expect(press(dialog, 'Tab').prevented).toBe(1);
    expect(focused).toEqual([0]);
    activeElement.current = items[0];
    expect(press(dialog, 'Tab', { shiftKey: true }).prevented).toBe(1);
    expect(focused).toEqual([0, 2]);
    // inside the dialog Tab is left to the browser; so is Tab with nothing to cycle
    activeElement.current = items[1];
    expect(press(dialog, 'Tab').prevented).toBe(0);
    expect(press(dialog, 'Tab', { shiftKey: true }).prevented).toBe(0);
    activeElement.current = null;
    (dialog.props.ref as { current: unknown }).current = { querySelectorAll: () => [] };
    expect(press(dialog, 'Tab').prevented).toBe(0);
    (dialog.props.ref as { current: unknown }).current = null;
    expect(press(dialog, 'Tab').prevented).toBe(0);
  });
});

describe('the name manager: a workbook that cannot be changed', () => {
  it('disables New, Edit and Delete, opens on the list even when given a reference, and Enter, Delete and double-click do nothing', () => {
    const { wb, tree } = setup({ readOnly: true, initialReference: 'Sheet1!$A$1' });
    let t = tree();
    expect(byId(t, 'name-input')).toHaveLength(0);
    for (const id of ['name-new', 'name-edit', 'name-delete']) expect(one(t, id).props.disabled).toBe(true);
    const list = one(t, 'name-manager-list');
    press(list, 'Enter');
    press(list, 'Delete');
    call(one(t, 'name-new'), 'onClick');
    call(one(t, 'name-edit'), 'onClick');
    call(one(t, 'name-delete'), 'onClick');
    call(rowsOf(t)[0], 'onDoubleClick');
    t = tree();
    expect(byId(t, 'name-input')).toHaveLength(0);
    expect(wb.getDefinedNames().map((n) => n.name)).toContain('Alpha');
    expect(wb.getDefinedName('Alpha')).toBeDefined();
  });
});

describe('the name manager with many names', () => {
  function many(n: number) {
    const wb = new WorkbookImpl('w', 'W');
    wb.setData({ ...wb.getData(), names: Array.from({ length: n }, (_, i) => ({ name: `n_${i}`, refersTo: `Sheet1!$A$${(i % 1000) + 1}` })) });
    const closed: number[] = [];
    const root = <NameManagerModal workbook={wb} onClose={() => closed.push(1)} />;
    return { wb, closed, root, tree: () => settle(root) };
  }

  it('puts at most 200 rows in the page of 20,000 names, says how many there are, and has a filter box with a label', () => {
    const { tree } = many(20_000);
    const t = tree();
    expect(rowsOf(t)).toHaveLength(200);
    expect(names(t)[0]).toBe('n_0');
    expect(textOf(one(t, 'name-count'))).toBe('Showing the first 200 of 20,000 names: type in the filter to narrow the list.');
    expect(one(t, 'name-count').props.role).toBe('status');
    const filter = one(t, 'name-filter');
    expect(filter.props['aria-label']).toBe('Filter the names');
    expect(filter.props.type).toBe('search');
  });

  it('the filter narrows the list (any case, several words), selects its first row, and says so when nothing matches', () => {
    const { tree } = many(20_000);
    let t = tree();
    type(t, 'name-filter', 'N_1999');
    t = tree();
    expect(names(t)).toEqual(['n_1999', 'n_19990', 'n_19991', 'n_19992', 'n_19993', 'n_19994', 'n_19995', 'n_19996', 'n_19997', 'n_19998', 'n_19999']);
    expect(selected(t)).toEqual(['n_1999']);
    expect(textOf(one(t, 'name-count'))).toBe('11 of 20,000 names.');
    type(t, 'name-filter', 'zzz');
    t = tree();
    expect(names(t)).toEqual([]);
    expect(textOf(one(t, 'name-manager-list'))).toContain('No name matches the filter.');
    type(t, 'name-filter', '');
    t = tree();
    expect(rowsOf(t)).toHaveLength(200);
  });

  it('a keystroke in the form or in the filter does not make the list of names again (only a change of a name does)', () => {
    const { wb, tree } = many(19_000);
    const spy = jest.spyOn(wb, 'getDefinedNames');
    let t = tree();
    expect(spy).toHaveBeenCalledTimes(1);
    call(one(t, 'name-new'), 'onClick');
    t = tree();
    for (const text of ['A', 'Ab', 'Abc', 'Abcd']) {
      type(t, 'name-input', text);
      t = tree();
    }
    type(t, 'name-refers-to', 'Sheet1!$A$1');
    t = tree();
    type(t, 'name-filter', 'n_5');
    t = tree();
    expect(spy).toHaveBeenCalledTimes(1);
    call(one(t, 'name-cancel'), 'onClick');
    t = tree();
    call(one(t, 'name-new'), 'onClick');
    t = tree();
    type(t, 'name-input', 'Added');
    t = tree();
    type(t, 'name-refers-to', '1');
    t = tree();
    call(findAll(t, (el) => el.type === 'form')[0], 'onSubmit');
    t = tree();
    expect(spy).toHaveBeenCalledTimes(2); // the name was added: the list is made again, once
    expect(names(t)).toContain('Added');
  });

  it('a name saved past the rows shown is made visible by filtering on it, and is the selected one', () => {
    const { wb, tree } = many(500);
    let t = tree();
    call(one(t, 'name-new'), 'onClick');
    t = tree();
    type(t, 'name-input', 'Zed');
    t = tree();
    type(t, 'name-refers-to', '3');
    t = tree();
    const form = findAll(t, (el) => el.type === 'form')[0];
    call(form, 'onSubmit');
    t = tree();
    expect(wb.getDefinedName('Zed')).toBeDefined();
    expect(names(t)).toEqual(['Zed']);
    expect(selected(t)).toEqual(['Zed']);
    expect((one(t, 'name-filter').props as { value: string }).value).toBe('Zed');
  });

  it('a name saved under a filter it does not match clears the filter; one that matches keeps it', () => {
    const { tree } = many(50);
    let t = tree();
    type(t, 'name-filter', 'n_4');
    t = tree();
    call(one(t, 'name-new'), 'onClick');
    t = tree();
    type(t, 'name-input', 'Other');
    t = tree();
    type(t, 'name-refers-to', '3');
    t = tree();
    call(findAll(t, (el) => el.type === 'form')[0], 'onSubmit');
    t = tree();
    expect((one(t, 'name-filter').props as { value: string }).value).toBe('');
    expect(selected(t)).toEqual(['Other']);
    type(t, 'name-filter', 'n_4');
    t = tree();
    call(one(t, 'name-new'), 'onClick');
    t = tree();
    type(t, 'name-input', 'N_4x');
    t = tree();
    type(t, 'name-refers-to', '3');
    t = tree();
    call(findAll(t, (el) => el.type === 'form')[0], 'onSubmit');
    t = tree();
    expect((one(t, 'name-filter').props as { value: string }).value).toBe('n_4');
    expect(selected(t)).toEqual(['N_4x']);
  });

  it('with few names there is no filter box; a name kept as text is marked with the reason on hover', () => {
    const { tree } = setup();
    expect(byId(tree(), 'name-filter')).toHaveLength(0);
    reset(); // (a second dialog: its own state)
    const wb = new WorkbookImpl('w', 'W');
    wb.setData({ ...wb.getData(), names: [{ name: 'Rel', refersTo: 'Sheet1!A1' }] });
    const t = settle(<NameManagerModal workbook={wb} onClose={() => {}} />);
    const note = findAll(t, (el) => typeof el.props.title === 'string')[0];
    expect(textOf(note)).toBe('not calculated');
    expect(note.props.title).toContain('relative reference');
  });
});
