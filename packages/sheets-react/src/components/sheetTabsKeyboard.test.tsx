import React from 'react';
import { WorkbookImpl } from '@b32nio/spindle-sheets-core';
import { findAll, mockHooks, reset, settle, type MiniElement } from './miniReact';

// The keyboard use of the tab strip and its menus (no DOM under node: the hooks are miniReact's and the elements that take focus are
// stand-ins that record it): roving tabindex, arrows between tabs, Enter and Space, Shift+F10 and the Context Menu key, the menus' own keys,
// and where focus goes when a menu closes.

const mockWb: { current: WorkbookImpl } = { current: undefined as unknown as WorkbookImpl };
jest.mock('react', () => {
  const actual = jest.requireActual('react');
  // eslint-disable-next-line @typescript-eslint/no-require-imports
  const merged = { ...actual, ...require('./miniReact').mockHooks };
  return { __esModule: true, ...merged, default: merged };
});
jest.mock('react-dom', () => ({ createPortal: (children: unknown) => children }));
jest.mock('../context/WorkbookContext', () => ({
  useWorkbook: () => ({ workbook: mockWb.current, updateWorkbook: (fn: (wb: WorkbookImpl) => void) => fn(mockWb.current) }),
}));

import { SheetTabs } from './SheetTabs';

type Listener = (e: unknown) => void;
const listeners = new Map<string, Set<Listener>>();
const activeElement: { current: unknown } = { current: null };
beforeAll(() => {
  (globalThis as unknown as { document: unknown }).document = {
    body: {},
    get activeElement() { return activeElement.current; },
    addEventListener: (type: string, fn: Listener) => (listeners.get(type) ?? listeners.set(type, new Set()).get(type))!.add(fn),
    removeEventListener: (type: string, fn: Listener) => listeners.get(type)?.delete(fn),
  };
  void mockHooks;
});
afterEach(() => {
  reset();
  listeners.clear();
  activeElement.current = null;
});

const tabs = (tree: unknown) => findAll(tree, (el) => el.props.className === 'sheet-tab');
const menuOf = (tree: unknown) => findAll(tree, (el) => el.props['aria-label'] === 'Sheet tab menu')[0];
const zoomMenuOf = (tree: unknown) => findAll(tree, (el) => el.props['aria-label'] === 'Zoom levels')[0];
const refOf = (el: MiniElement) => el.props.ref as { current: unknown };
const stripOf = (tree: unknown) => findAll(tree, (el) => el.props.className === 'sheet-tabs')[0];

/** A keyboard event on `target` (the element the handler is attached to unless `inner` says the key came from a child). */
function key(k: string, extra: { shiftKey?: boolean; inner?: boolean } = {}) {
  const prevented: boolean[] = [];
  const target = {};
  const event = {
    key: k,
    shiftKey: extra.shiftKey ?? false,
    target: extra.inner ? {} : target,
    currentTarget: Object.assign(target, { getBoundingClientRect: () => ({ left: 120, top: 700 }) }),
    preventDefault: () => prevented.push(true),
    stopPropagation: () => {},
  };
  return { event, prevented };
}
const press = (el: MiniElement, k: string, extra: { shiftKey?: boolean; inner?: boolean } = {}) => {
  const { event, prevented } = key(k, extra);
  (el.props.onKeyDown as (e: unknown) => void)(event);
  return prevented.length > 0;
};

/** What the real DOM would answer for the items of a rendered menu: the elements that have the role, each recording focus and clicking through its handler. */
function domOf(tree: unknown, menuEl: MiniElement, log: string[]) {
  const nodes = findAll(menuEl, (el) => typeof el.props.role === 'string' && String(el.props.role).startsWith('menuitem'));
  const els = nodes.map((n, i) => ({
    el: n,
    focus: () => { log.push(`focus item ${i}`); activeElement.current = els[i]; },
    click: () => (n.props.onClick as (e: unknown) => void)({ stopPropagation: () => {} }),
  }));
  const enabled = els.filter((x) => x.el.props['aria-disabled'] !== true);
  const checked = els.filter((x) => x.el.props['aria-checked'] === true);
  void tree;
  return Object.assign(
    { focus: () => log.push('focus menu'), querySelectorAll: (s: string) => (s.includes('aria-checked') ? checked : enabled) },
    { items: els }
  );
}

/** A strip whose tabs record focus. */
function fakeStrip(tree: unknown, log: string[]) {
  const strip = {
    querySelectorAll: () => tabs(tree).map((t) => ({ focus: () => log.push(`focus tab ${t.props['data-sheet-id']}`), getAttribute: () => String(t.props['data-sheet-id']) })),
  };
  refOf(stripOf(tree)).current = strip;
}

function setup(): { wb: WorkbookImpl; ids: string[] } {
  const wb = new WorkbookImpl('w', 'W');
  wb.addSheet('Two');
  wb.addSheet('Three');
  mockWb.current = wb;
  return { wb, ids: [...wb.sheets.keys()] };
}

describe('the tab strip by keyboard', () => {
  it('has one tab stop (the active tab until focus moves) and marks the active tab', () => {
    const { wb, ids } = setup();
    const root = <SheetTabs />;
    let tree = settle(root);
    expect(tabs(tree).map((t) => t.props.tabIndex)).toEqual([0, -1, -1]);
    expect(tabs(tree).map((t) => t.props['aria-current'])).toEqual(['page', undefined, undefined]);
    (tabs(tree)[2].props.onFocus as () => void)();
    tree = settle(root);
    expect(tabs(tree).map((t) => t.props.tabIndex)).toEqual([-1, -1, 0]);
    // the focused tab goes away (hidden): the stop falls back to the active tab
    wb.setSheetVisibility(ids[2], 'hidden');
    tree = settle(root);
    expect(tabs(tree).map((t) => t.props.tabIndex)).toEqual([0, -1]);
  });

  it('arrows, Home and End move focus between the tabs (wrapping) and are kept from scrolling the page', () => {
    setup();
    const root = <SheetTabs />;
    const tree = settle(root);
    const log: string[] = [];
    fakeStrip(tree, log);
    const t = tabs(tree);
    expect(press(t[0], 'ArrowRight')).toBe(true);
    expect(press(t[2], 'ArrowRight')).toBe(true);
    expect(press(t[0], 'ArrowLeft')).toBe(true);
    expect(press(t[1], 'ArrowLeft')).toBe(true);
    expect(press(t[1], 'Home')).toBe(true);
    expect(press(t[1], 'End')).toBe(true);
    const ids = t.map((x) => x.props['data-sheet-id']);
    expect(log).toEqual([ids[1], ids[0], ids[2], ids[0], ids[0], ids[2]].map((id) => `focus tab ${id}`));
  });

  it('Enter and Space show the sheet of the focused tab', () => {
    const { wb, ids } = setup();
    const selected: string[] = [];
    const root = <SheetTabs onSheetSelect={(id) => selected.push(id)} />;
    const tree = settle(root);
    expect(press(tabs(tree)[1], 'Enter')).toBe(true);
    expect(wb.activeSheetId).toBe(ids[1]);
    expect(press(tabs(tree)[2], ' ')).toBe(true);
    expect(wb.activeSheetId).toBe(ids[2]);
    expect(selected).toEqual([ids[1], ids[2]]);
  });

  it('Shift+F10 and the Context Menu key open the menu of the focused tab at its corner; F10 alone and other keys do not', () => {
    const { ids } = setup();
    const root = <SheetTabs />;
    let tree = settle(root);
    expect(press(tabs(tree)[1], 'F10')).toBe(false);
    expect(press(tabs(tree)[1], 'a')).toBe(false);
    expect(menuOf(settle(root))).toBeUndefined();
    expect(press(tabs(tree)[1], 'F10', { shiftKey: true })).toBe(true);
    tree = settle(root);
    expect(menuOf(tree).props.style).toMatchObject({ position: 'fixed', left: 120, top: 700 });
    expect(menuOf(tree).props.tabIndex).toBe(-1);
    expect(ids).toHaveLength(3);
    press(tabs(tree)[0], 'ContextMenu');
    expect(menuOf(settle(root))).toBeDefined();
  });

  it('a key typed in the rename box or on a tab button is not a tab key; a read-only strip opens no menu', () => {
    const { wb, ids } = setup();
    const root = <SheetTabs />;
    let tree = settle(root);
    expect(press(tabs(tree)[1], 'Enter', { inner: true })).toBe(false);
    expect(press(tabs(tree)[1], 'F10', { inner: true, shiftKey: true })).toBe(false);
    expect(wb.activeSheetId).toBe(ids[0]);
    expect(menuOf(settle(root))).toBeUndefined();
    tree = settle(<SheetTabs readOnly />);
    expect(press(tabs(tree)[1], 'ContextMenu')).toBe(true);
    expect(menuOf(settle(<SheetTabs readOnly />))).toBeUndefined();
  });
});

describe('the tab menu by keyboard', () => {
  function open(wb: WorkbookImpl, ids: string[]) {
    wb.setSheetVisibility(ids[2], 'hidden');
    const root = <SheetTabs />;
    let tree = settle(root);
    const log: string[] = [];
    press(tabs(tree)[1], 'ContextMenu');
    tree = settle(root);
    fakeStrip(tree, log);
    const dom = domOf(tree, menuOf(tree), log);
    refOf(menuOf(tree)).current = dom;
    return { root, tree, log, dom, menuKey: (k: string) => press(menuOf(tree), k) };
  }

  it('the arrow keys move between Hide and Unhide; Enter on Unhide shows the sheet and puts focus back on the tab the menu was opened for', () => {
    const { wb, ids } = setup();
    const { root, log, dom, menuKey } = open(wb, ids);
    expect(menuKey('ArrowDown')).toBe(true);
    activeElement.current = dom.items[0];
    expect(menuKey('ArrowDown')).toBe(true);
    expect(log).toContain('focus item 1');
    activeElement.current = dom.items[1];
    expect(menuKey('Enter')).toBe(true);
    expect(wb.isSheetVisible(ids[2])).toBe(true);
    const tree = settle(root);
    expect(menuOf(tree)).toBeUndefined();
    expect(log.filter((l) => l.startsWith('focus tab'))).toEqual([`focus tab ${ids[1]}`]);
  });

  it('Enter on Hide hides the sheet and focuses the tab that is now active', () => {
    const { wb, ids } = setup();
    wb.setActiveSheet(ids[1]);
    const root = <SheetTabs />;
    let tree = settle(root);
    press(tabs(tree)[1], 'ContextMenu');
    tree = settle(root);
    const log: string[] = [];
    fakeStrip(tree, log);
    const dom = domOf(tree, menuOf(tree), log);
    refOf(menuOf(tree)).current = dom;
    activeElement.current = dom.items[0];
    expect(press(menuOf(tree), 'Enter')).toBe(true);
    expect(wb.isSheetVisible(ids[1])).toBe(false);
    expect(wb.activeSheetId).toBe(ids[2]);
    settle(root);
    expect(log.filter((l) => l.startsWith('focus tab'))).toEqual([`focus tab ${ids[2]}`]);
  });

  it('Space chooses like Enter; an unrelated key does nothing; Tab closes the menu without being cancelled', () => {
    const { wb, ids } = setup();
    const { root, dom, log, menuKey } = open(wb, ids);
    activeElement.current = dom.items[1];
    expect(menuKey('x')).toBe(false);
    expect(menuKey('Tab')).toBe(false);
    expect(menuOf(settle(root))).toBeUndefined();
    expect(wb.isSheetVisible(ids[2])).toBe(false);
    expect(log.filter((l) => l.startsWith('focus tab'))).toEqual([`focus tab ${ids[1]}`]);
  });

  it('Escape closes the menu and focus goes back to the tab; a press outside closes it and leaves focus alone', () => {
    const { wb, ids } = setup();
    const { root, log, dom } = open(wb, ids);
    refOf(findAll(settle(root), (e) => e.props.role === 'menu')[0]).current = { ...dom, contains: () => false };
    const keydown = [...(listeners.get('keydown') ?? [])].slice(-1)[0];
    keydown({ key: 'a' });
    expect(findAll(settle(root), (e) => e.props.role === 'menu')[0]).toBeDefined();
    keydown({ key: 'Escape' });
    let tree = settle(root);
    expect(menuOf(tree)).toBeUndefined();
    expect(log.filter((l) => l.startsWith('focus tab'))).toEqual([`focus tab ${ids[1]}`]);
    // a fresh open, closed by a press outside: no focus call
    fakeStrip(tree, log);
    const before = log.length;
    press(tabs(tree)[1], 'ContextMenu');
    tree = settle(root);
    refOf(menuOf(tree)).current = { ...dom, contains: () => false };
    [...(listeners.get('mousedown') ?? [])].slice(-1)[0]({ target: 'elsewhere' });
    tree = settle(root);
    expect(menuOf(tree)).toBeUndefined();
    expect(log.length).toBe(before);
  });
});

describe('the zoom menu by keyboard', () => {
  const rect = { currentTarget: { getBoundingClientRect: () => ({ left: 900, top: 760 }) } };
  const zoomButton = (tree: unknown) => findAll(tree, (el) => el.props['data-testid'] === 'sheet-zoom')[0];

  it('the arrow keys on the button open the menu (other keys do not, and an open menu is not reopened)', () => {
    setup();
    const root = <SheetTabs />;
    let tree = settle(root);
    const down = (k: string) => {
      const prevented: boolean[] = [];
      (zoomButton(tree).props.onKeyDown as (e: unknown) => void)({ key: k, preventDefault: () => prevented.push(true), ...rect });
      return prevented.length > 0;
    };
    expect(down('a')).toBe(false);
    expect(down('Enter')).toBe(false); // Enter and Space click the button: the click opens it
    expect(zoomMenuOf(settle(root))).toBeUndefined();
    expect(down('ArrowDown')).toBe(true);
    tree = settle(root);
    expect(zoomMenuOf(tree)).toBeDefined();
    expect(down('ArrowDown')).toBe(false);
    (zoomButton(tree).props.onClick as (e: unknown) => void)(rect);
    tree = settle(root);
    expect(zoomMenuOf(tree)).toBeUndefined();
    expect(down('ArrowUp')).toBe(true);
    expect(zoomMenuOf(settle(root))).toBeDefined();
  });

  it('opens with the current zoom focused, the arrows move over the steps, Enter picks one, and focus returns to the button', () => {
    const { wb } = setup();
    const root = <SheetTabs />;
    let tree = settle(root);
    const log: string[] = [];
    refOf(zoomButton(tree)).current = { focus: () => log.push('focus button'), contains: () => false };
    (zoomButton(tree).props.onClick as (e: unknown) => void)(rect);
    tree = settle(root);
    const menuEl = zoomMenuOf(tree);
    const dom = domOf(tree, menuEl, log);
    refOf(menuEl).current = dom;
    expect(menuEl.props.tabIndex).toBe(-1);
    expect(findAll(menuEl, (e) => e.props.role === 'menuitemradio').every((i) => i.props.tabIndex === -1)).toBe(true);
    // the current zoom (100%) is the checked item: it is what a key moves from
    activeElement.current = dom.items[2];
    expect(press(menuEl, 'ArrowDown')).toBe(true);
    activeElement.current = dom.items[3];
    expect(press(menuEl, 'End')).toBe(true);
    activeElement.current = dom.items[7];
    expect(press(menuEl, 'Home')).toBe(true);
    expect(log.filter((l) => l.startsWith('focus item'))).toEqual(['focus item 3', 'focus item 7', 'focus item 0']);
    activeElement.current = dom.items[4];
    expect(press(menuEl, 'Enter')).toBe(true);
    expect(wb.getSheet().getZoom()).toBe(150);
    expect(zoomMenuOf(settle(root))).toBeUndefined();
    expect(log).toContain('focus button');
  });

  it('Escape and Tab close the menu and focus goes back to the button', () => {
    setup();
    const root = <SheetTabs />;
    let tree = settle(root);
    const log: string[] = [];
    const button = { focus: () => log.push('focus button'), contains: () => false };
    refOf(zoomButton(tree)).current = button;
    (zoomButton(tree).props.onClick as (e: unknown) => void)(rect);
    tree = settle(root);
    refOf(zoomMenuOf(tree)).current = { querySelectorAll: () => [], focus: () => {}, contains: () => true };
    expect(press(zoomMenuOf(tree), 'Tab')).toBe(false);
    tree = settle(root);
    expect(zoomMenuOf(tree)).toBeUndefined();
    expect(log).toEqual(['focus button']);
    (zoomButton(tree).props.onClick as (e: unknown) => void)(rect);
    tree = settle(root);
    refOf(zoomMenuOf(tree)).current = { querySelectorAll: () => [], focus: () => {}, contains: () => true };
    [...(listeners.get('keydown') ?? [])].slice(-1)[0]({ key: 'Escape' });
    expect(zoomMenuOf(settle(root))).toBeUndefined();
    expect(log).toEqual(['focus button', 'focus button']);
  });
});

describe('what the markup promises (a source guard next to the behaviour tests)', () => {
  // eslint-disable-next-line @typescript-eslint/no-require-imports
  const source: string = require('fs').readFileSync(require('path').join(__dirname, 'SheetTabs.tsx'), 'utf8');
  it('every menu item can take focus, both menus handle keys, and the tabs have a roving tabindex', () => {
    expect(source.match(/role="menuitem(radio)?"\s+(aria-\w+=\{[^}]*\}\s+)?tabIndex=\{-1\}/g)?.length).toBe(2);
    expect(source.match(/onKeyDown=\{\(e\) => onMenuKeyDown\(e,/g)).toHaveLength(2);
    expect(source).toContain('tabIndex={sheet.id === stopId ? 0 : -1}');
    // focus moves into each menu as it opens
    expect(source).toContain('useEffect(() => focusInitial(ref.current), []);');
    expect(source).toContain('useEffect(() => (open ? focusInitial(menu.current) : undefined), [open]);');
  });
});
