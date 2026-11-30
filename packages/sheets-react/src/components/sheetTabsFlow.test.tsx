import React from 'react';
import { WorkbookImpl } from '@b32nio/spindle-sheets-core';
import { findAll, flushEffects, mockHooks, reset, settle, textOf, type MiniElement } from './miniReact';

// The sheet tabs driven through their handlers, with the hooks stood in by miniReact (no DOM under node): hide and unhide from the tab menu,
// the tab strip following the workbook's events, the menu closing, and the zoom control.

const mockWb: { current: WorkbookImpl } = { current: undefined as unknown as WorkbookImpl };
jest.mock('react', () => {
  const actual = jest.requireActual('react');
  // eslint-disable-next-line @typescript-eslint/no-require-imports
  const merged = { ...actual, ...require('./miniReact').mockHooks };
  return { __esModule: true, ...merged, default: merged };
});
// (the menus are drawn into document.body: a portal is its children here)
jest.mock('react-dom', () => ({ createPortal: (children: unknown) => children }));
jest.mock('../context/WorkbookContext', () => ({
  useWorkbook: () => ({ workbook: mockWb.current, updateWorkbook: (fn: (wb: WorkbookImpl) => void) => fn(mockWb.current) }),
}));

import { SheetTabs } from './SheetTabs';

type Listener = (e: unknown) => void;
const listeners = new Map<string, Set<Listener>>();
beforeAll(() => {
  (globalThis as unknown as { document: unknown }).document = {
    body: {},
    addEventListener: (type: string, fn: Listener) => (listeners.get(type) ?? listeners.set(type, new Set()).get(type))!.add(fn),
    removeEventListener: (type: string, fn: Listener) => listeners.get(type)?.delete(fn),
  };
  void mockHooks;
});
afterEach(() => {
  reset();
  listeners.clear();
});

const noEvent = { preventDefault: () => {}, stopPropagation: () => {} };
const tabs = (tree: unknown) => findAll(tree, (el) => el.props.className === 'sheet-tab');
const menuOf = (tree: unknown) => findAll(tree, (el) => el.props.role === 'menu')[0];
const items = (tree: unknown) => findAll(tree, (el) => el.props.role === 'menuitem');
const click = (el: MiniElement, extra: Record<string, unknown> = {}) => (el.props.onClick as (e: unknown) => void)({ ...noEvent, ...extra });

function setup(): { wb: WorkbookImpl; ids: string[] } {
  const wb = new WorkbookImpl('w', 'W');
  wb.addSheet('Two');
  wb.addSheet('Three');
  mockWb.current = wb;
  return { wb, ids: [...wb.sheets.keys()] };
}
const names = (tree: unknown) => tabs(tree).map((t) => textOf(t.props.children).replace('×', ''));

describe('SheetTabs flow', () => {
  it('lists the tabs, follows hide and unhide events, and shows the colour', () => {
    const { wb, ids } = setup();
    wb.getSheet(ids[0]).setTabColor('#00b050');
    const root = <SheetTabs />;
    let tree = settle(root);
    expect(names(tree)).toEqual(['Sheet1', 'Two', 'Three']);
    expect((tabs(tree)[0].props.style as Record<string, unknown>).borderBottom).toBe('3px solid #00b050');
    wb.setSheetVisibility(ids[1], 'hidden');
    tree = settle(root);
    expect(names(tree)).toEqual(['Sheet1', 'Three']);
    wb.renameSheet(ids[2], 'Renamed');
    expect(names(settle(root))).toEqual(['Sheet1', 'Renamed']);
  });

  it('right-click opens the menu; Unhide brings a hidden sheet back and closes the menu', () => {
    const { wb, ids } = setup();
    wb.setSheetVisibility(ids[1], 'hidden');
    wb.setSheetVisibility(ids[2], 'veryHidden');
    const root = <SheetTabs />;
    let tree = settle(root);
    expect(menuOf(tree)).toBeUndefined();
    (tabs(tree)[0].props.onContextMenu as (e: unknown) => void)({ ...noEvent, clientX: 30, clientY: 400 });
    tree = settle(root);
    expect(textOf(menuOf(tree))).toBe('HideUnhide Two');
    // a click inside the menu does not reach the strip underneath
    let stopped = false;
    (menuOf(tree).props.onClick as (e: unknown) => void)({ stopPropagation: () => (stopped = true) });
    expect(stopped).toBe(true);
    expect(items(tree)[0].props['aria-disabled']).toBe(true); // the only tab
    click(items(tree)[1]);
    tree = settle(root);
    expect(wb.isSheetVisible(ids[1])).toBe(true);
    expect(wb.getSheet(ids[2]).getVisibility()).toBe('veryHidden');
    expect(menuOf(tree)).toBeUndefined();
    expect(names(tree)).toEqual(['Sheet1', 'Two']);
  });

  it('Hide hides the tab, moves the view to another sheet and tells onSheetSelect; a disabled Hide does nothing', () => {
    const { wb, ids } = setup();
    const selected: string[] = [];
    const root = <SheetTabs onSheetSelect={(id) => selected.push(id)} />;
    let tree = settle(root);
    wb.setActiveSheet(ids[1]);
    (tabs(tree)[1].props.onContextMenu as (e: unknown) => void)({ ...noEvent, clientX: 0, clientY: 0 });
    tree = settle(root);
    expect(items(tree)[0].props['aria-disabled']).toBe(false);
    click(items(tree)[0]);
    tree = settle(root);
    expect(names(tree)).toEqual(['Sheet1', 'Three']);
    expect(wb.activeSheetId).toBe(ids[2]);
    expect(selected).toEqual([ids[2]]);
    // a menu on the last two tabs: hide one, then Hide is disabled on the other and its click does nothing
    (tabs(tree)[0].props.onContextMenu as (e: unknown) => void)({ ...noEvent, clientX: 0, clientY: 0 });
    tree = settle(root);
    click(items(tree)[0]);
    tree = settle(root);
    (tabs(tree)[0].props.onContextMenu as (e: unknown) => void)({ ...noEvent, clientX: 0, clientY: 0 });
    tree = settle(root);
    expect(items(tree)[0].props['aria-disabled']).toBe(true);
    click(items(tree)[0]);
    expect(wb.getVisibleSheetIds()).toHaveLength(1);
  });

  it('a read-only strip opens no menu, and a menu already open does nothing once it is read-only', () => {
    const { wb, ids } = setup();
    wb.setSheetVisibility(ids[1], 'hidden');
    let tree = settle(<SheetTabs readOnly />);
    (tabs(tree)[0].props.onContextMenu as (e: unknown) => void)({ ...noEvent, clientX: 0, clientY: 0 });
    expect(menuOf(settle(<SheetTabs readOnly />))).toBeUndefined();
    tree = settle(<SheetTabs />);
    (tabs(tree)[0].props.onContextMenu as (e: unknown) => void)({ ...noEvent, clientX: 0, clientY: 0 });
    tree = settle(<SheetTabs />);
    const open = items(tree);
    tree = settle(<SheetTabs readOnly />);
    const [hide, unhide] = [findAll(tree, (el) => el.props.role === 'menuitem')[0], findAll(tree, (el) => el.props.role === 'menuitem')[1]];
    click(hide);
    click(unhide);
    expect(open).toHaveLength(2);
    expect(wb.isSheetVisible(ids[1])).toBe(false);
  });

  it('the menu closes on Escape and on a press outside, and stays open on a press inside', () => {
    const { ids } = setup();
    void ids;
    const root = <SheetTabs />;
    let tree = settle(root);
    (tabs(tree)[0].props.onContextMenu as (e: unknown) => void)({ ...noEvent, clientX: 0, clientY: 0 });
    tree = settle(root);
    // the menu element's ref: pretend the press target is inside it or not
    const menu = menuOf(tree) as MiniElement & { ref?: { current: unknown } };
    // (React 19 keeps `ref` among the props, earlier versions beside them)
    const ref = (menu.props.ref ?? menu.ref) as { current: unknown };
    ref.current = { contains: (t: unknown) => t === 'inside' };
    const down = [...(listeners.get('mousedown') ?? [])][0];
    const key = [...(listeners.get('keydown') ?? [])][0];
    down({ target: 'inside' });
    expect(menuOf(settle(root))).toBeDefined();
    key({ key: 'Enter' });
    expect(menuOf(settle(root))).toBeDefined();
    down({ target: 'outside' });
    expect(menuOf(settle(root))).toBeUndefined();
    (tabs(tree)[0].props.onContextMenu as (e: unknown) => void)({ ...noEvent, clientX: 0, clientY: 0 });
    tree = settle(root);
    [...(listeners.get('keydown') ?? [])][0]({ key: 'Escape' });
    expect(menuOf(settle(root))).toBeUndefined();
  });

  it('removes its listeners when the menu goes away', () => {
    setup();
    const root = <SheetTabs />;
    let tree = settle(root);
    (tabs(tree)[0].props.onContextMenu as (e: unknown) => void)({ ...noEvent, clientX: 0, clientY: 0 });
    tree = settle(root);
    expect(listeners.get('mousedown')?.size).toBe(1);
    reset();
    expect(listeners.get('mousedown')?.size).toBe(0);
    expect(listeners.get('keydown')?.size).toBe(0);
    void flushEffects;
  });

  const rect = { currentTarget: { getBoundingClientRect: () => ({ left: 900, top: 760 }) } };

  it('the zoom button opens a menu of steps (with the sheet\'s own value among them); choosing one sets the zoom and closes it', () => {
    const { wb } = setup();
    const root = <SheetTabs />;
    let tree = settle(root);
    const zoomButton = () => findAll(tree, (el) => el.props['data-testid'] === 'sheet-zoom')[0];
    const zoomMenu = () => findAll(tree, (el) => el.props.role === 'menu' && el.props['aria-label'] === 'Zoom levels')[0];
    const press = () => (zoomButton().props.onClick as (e: unknown) => void)(rect);
    expect(textOf(zoomButton())).toBe('100%');
    expect(zoomButton().props['aria-label']).toBe('Zoom 100%');
    expect(zoomMenu()).toBeUndefined();
    press();
    tree = settle(root);
    expect(zoomButton().props['aria-expanded']).toBe(true);
    // anchored above the button, in the page (fixed), not inside the strip
    expect(zoomMenu().props.style).toMatchObject({ position: 'fixed', left: 900, top: 760, transform: 'translateY(-100%)' });
    const steps = findAll(tree, (el) => el.props.role === 'menuitemradio');
    expect(steps.map((e) => textOf(e))).toEqual(['50%', '75%', '100%', '125%', '150%', '200%', '300%', '400%']);
    expect(steps.map((e) => e.props['aria-checked'])).toEqual([false, false, true, false, false, false, false, false]);
    click(steps[4]);
    expect(wb.getSheet().getZoom()).toBe(150);
    tree = settle(root);
    expect(zoomMenu()).toBeUndefined();
    expect(textOf(zoomButton())).toBe('150%');
    wb.getSheet().setZoom(90);
    press();
    tree = settle(root);
    expect(findAll(tree, (el) => el.props.role === 'menuitemradio').map((e) => textOf(e))).toContain('90%');
    // the button toggles the menu
    press();
    tree = settle(root);
    expect(zoomMenu()).toBeUndefined();
  });

  it('the zoom menu closes on a press outside or Escape, and not on a press on the button or inside the menu', () => {
    setup();
    const root = <SheetTabs />;
    let tree = settle(root);
    const zoomButton = () => findAll(tree, (el) => el.props['data-testid'] === 'sheet-zoom')[0];
    const open = () => {
      (zoomButton().props.onClick as (e: unknown) => void)(rect);
      tree = settle(root);
      (zoomButton().props.ref as { current: unknown }).current = { contains: (t: unknown) => t === 'button', focus: () => {} };
      const menu = findAll(tree, (el) => el.props['aria-label'] === 'Zoom levels')[0];
      (menu.props.ref as { current: unknown }).current = { contains: (t: unknown) => t === 'inside', querySelectorAll: () => [], focus: () => {} };
    };
    const isOpen = () => findAll(tree, (el) => el.props['aria-label'] === 'Zoom levels').length === 1;
    const last = (type: string): Listener => [...(listeners.get(type) ?? [])].slice(-1)[0];
    open();
    last('mousedown')({ target: 'inside' });
    tree = settle(root);
    expect(isOpen()).toBe(true);
    last('mousedown')({ target: 'button' });
    tree = settle(root);
    expect(isOpen()).toBe(true);
    last('mousedown')({ target: 'outside' });
    tree = settle(root);
    expect(isOpen()).toBe(false);
    open();
    last('keydown')({ key: 'Enter' });
    expect(isOpen()).toBe(true);
    last('keydown')({ key: 'Escape' });
    tree = settle(root);
    expect(isOpen()).toBe(false);
  });

  it('adds, renames and deletes sheets through the tab strip (the pre-existing handlers keep working with the filtered list)', () => {
    const { wb, ids } = setup();
    wb.setSheetVisibility(ids[2], 'hidden');
    const added: boolean[] = [];
    const root = <SheetTabs onSheetAdd={() => added.push(true)} onSheetDelete={() => added.push(false)} />;
    let tree = settle(root);
    const add = findAll(tree, (el) => el.props.title === 'Add new sheet')[0];
    (add.props.onClick as () => void)();
    expect(wb.sheets.size).toBe(4);
    tree = settle(root);
    const del = findAll(tree, (el) => el.props.title === 'Delete sheet')[0];
    (del.props.onClick as (e: unknown) => void)(noEvent);
    expect(added).toEqual([true, false]);
    expect(wb.sheets.size).toBe(3);
  });

  it('the add button names the sheet over every sheet: a hidden Sheet2 is not taken for free (no second Sheet2)', () => {
    const wb = new WorkbookImpl('w', 'W');
    const hidden = wb.addSheet('Sheet2').id;
    const veryHidden = wb.addSheet('sheet3').id;
    wb.setSheetVisibility(hidden, 'hidden');
    wb.setSheetVisibility(veryHidden, 'veryHidden');
    mockWb.current = wb;
    const root = <SheetTabs />;
    const add = () => (findAll(settle(root), (el) => el.props.title === 'Add new sheet')[0].props.onClick as () => void)();
    add();
    add();
    expect(wb.getSheetNames()).toEqual(['Sheet1', 'Sheet2', 'sheet3', 'Sheet4', 'Sheet5']);
  });

  const rename = (root: React.ReactElement, tabIndex: number, name: string): void => {
    let tree = settle(root);
    const tab = tabs(tree)[tabIndex];
    const sheetId = tab.props['data-sheet-id'] as string;
    (tab.props.onDoubleClick as () => void)();
    tree = settle(root);
    const input = findAll(tree, (el) => el.props.type === 'text')[0];
    (input.props.onChange as (e: unknown) => void)({ target: { value: name } });
    tree = settle(root);
    (findAll(tree, (el) => el.props.type === 'text')[0].props.onKeyDown as (e: unknown) => void)({ key: 'Enter' });
    void sheetId;
  };

  it('renaming a tab to a name another sheet has (hidden ones and other cases too) keeps the name and the sheet list; a free name renames', () => {
    const { wb, ids } = setup();
    wb.setSheetVisibility(ids[2], 'hidden');
    const renamed: string[] = [];
    const root = <SheetTabs onSheetRename={(_id, name) => renamed.push(name)} />;
    rename(root, 0, 'three');
    rename(root, 0, 'TWO');
    expect(wb.getSheetNames()).toEqual(['Sheet1', 'Two', 'Three']);
    expect(renamed).toEqual([]);
    expect(findAll(settle(root), (el) => el.props.type === 'text')).toHaveLength(0);
    rename(root, 0, 'SHEET1');
    rename(root, 0, 'Free');
    expect(wb.getSheetNames()).toEqual(['Free', 'Two', 'Three']);
    expect(renamed).toEqual(['SHEET1', 'Free']);
  });

  it('an open menu keeps one subscription on the document through any number of renders (the refs array is new each render)', () => {
    setup();
    const root = <SheetTabs />;
    let tree = settle(root);
    (tabs(tree)[0].props.onContextMenu as (e: unknown) => void)({ ...noEvent, clientX: 0, clientY: 0 });
    const added: Record<string, number> = { mousedown: 0, keydown: 0 };
    const doc = (globalThis as unknown as { document: { addEventListener: (type: string, fn: Listener) => void } }).document;
    const addEventListener = doc.addEventListener;
    doc.addEventListener = (type, fn) => {
      added[type] = (added[type] ?? 0) + 1;
      addEventListener(type, fn);
    };
    for (let i = 0; i < 5; i++) tree = settle(root);
    doc.addEventListener = addEventListener;
    expect(menuOf(tree)).toBeDefined();
    expect(listeners.get('mousedown')?.size).toBe(1);
    expect(listeners.get('keydown')?.size).toBe(1);
    expect(added).toEqual({ mousedown: 1, keydown: 1 }); // subscribed once by the first settle, not again by the next four
  });
});
