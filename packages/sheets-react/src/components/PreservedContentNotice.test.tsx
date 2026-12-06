import React from 'react';
import { MAX_KEPT_WARNINGS, type PreservedContent } from '@b32nio/spindle-sheets-core';
import { findAll, mockHooks, reset, settle, textOf, type MiniElement } from './miniReact';

jest.mock('react', () => {
  const actual = jest.requireActual('react');
  // eslint-disable-next-line @typescript-eslint/no-require-imports
  const merged = { ...actual, ...require('./miniReact').mockHooks };
  return { __esModule: true, ...merged, default: merged };
});

import { PreservedContentNotice } from './PreservedContentNotice';

beforeAll(() => void mockHooks);
afterEach(() => reset());

const content = (over: Partial<PreservedContent> = {}): PreservedContent => ({
  workbook: [{ label: 'external links', count: 1 }],
  sheets: [{ sheetId: 'a', name: 'Data', items: [{ label: 'drawing (charts, shapes, images)', count: 1 }], keptInPlace: false, told: [] }, { sheetId: 'b', name: 'Other', items: [{ label: 'tables', count: 1 }], keptInPlace: false, told: [] }],
  parts: 3,
  bytes: 9,
  told: [],
  ...over,
});
const byId = (tree: unknown, id: string) => findAll(tree, (el) => el.props['data-testid'] === id)[0] as MiniElement | undefined;
const root = (c: PreservedContent, sheet = 'a') => <PreservedContentNotice content={c} activeSheetId={sheet} />;
const call = (el: MiniElement | undefined, handler: string, event: unknown = {}) => (el?.props[handler] as (e: unknown) => void)(event);

describe('PreservedContentNotice', () => {
  it('is nothing when the workbook keeps nothing, and a button that is closed when it does', () => {
    expect(settle(root({ workbook: [], sheets: [], parts: 0, bytes: 0, told: [] }))).toBeNull();
    const tree = settle(root(content()));
    const button = byId(tree, 'preserved-content-button');
    expect(button?.type).toBe('button');
    expect(textOf(button)).toBe('Preserved content (3)');
    expect(button?.props['aria-expanded']).toBe(false);
    expect(byId(tree, 'preserved-content-panel')).toBeUndefined();
  });

  it('opens a list of what is kept, by the button (a native button: Tab, Enter and Space are its own), and closes with the button or Close', () => {
    const r = root(content());
    let tree = settle(r);
    call(byId(tree, 'preserved-content-button'), 'onClick');
    tree = settle(r);
    const panel = byId(tree, 'preserved-content-panel');
    expect(panel?.props.role).toBe('region');
    expect(panel?.props['aria-label']).toBe('Preserved content');
    expect(byId(tree, 'preserved-content-button')?.props['aria-expanded']).toBe(true);
    expect(byId(tree, 'preserved-content-button')?.props['aria-controls']).toBe(panel?.props.id);
    expect(textOf(byId(tree, 'preserved-workbook'))).toBe('external links');
    expect(textOf(byId(tree, 'preserved-sheet'))).toBe('drawing (charts, shapes, images)');
    expect(textOf(byId(tree, 'preserved-others'))).toBe('Other: tables');
    expect(byId(tree, 'preserved-in-place')).toBeUndefined();
    call(byId(tree, 'preserved-content-close'), 'onClick');
    expect(byId(settle(r), 'preserved-content-panel')).toBeUndefined();
    // the button opens it again, and shuts it
    call(byId(settle(r), 'preserved-content-button'), 'onClick');
    expect(byId(settle(r), 'preserved-content-panel')).toBeDefined();
    call(byId(settle(r), 'preserved-content-button'), 'onClick');
    expect(byId(settle(r), 'preserved-content-panel')).toBeUndefined();
  });

  it('Escape closes the list and puts the focus back on the button; another key does nothing', () => {
    const r = root(content());
    let tree = settle(r);
    const focus = jest.fn();
    (byId(tree, 'preserved-content-button')?.props.ref as { current: unknown }).current = { focus };
    call(byId(tree, 'preserved-content-button'), 'onClick');
    tree = settle(r);
    const stop = jest.fn();
    call(byId(tree, 'preserved-content'), 'onKeyDown', { key: 'a', stopPropagation: stop });
    expect(byId(settle(r), 'preserved-content-panel')).toBeDefined();
    expect(focus).not.toHaveBeenCalled();
    call(byId(tree, 'preserved-content'), 'onKeyDown', { key: 'Escape', stopPropagation: stop });
    expect(stop).toHaveBeenCalledTimes(1);
    expect(focus).toHaveBeenCalledTimes(1);
    expect(byId(settle(r), 'preserved-content-panel')).toBeUndefined();
    // closed: Escape does nothing (it is not the notice's key then)
    call(byId(settle(r), 'preserved-content'), 'onKeyDown', { key: 'Escape', stopPropagation: stop });
    expect(stop).toHaveBeenCalledTimes(1);
  });

  it('says so, as a status, when content stayed in place after rows or columns moved, and leaves out the parts that are empty', () => {
    const r = root(content({ workbook: [], sheets: [{ sheetId: 'a', name: 'Data', items: [{ label: 'tables', count: 1 }], keptInPlace: true, told: ['xlsx.package.keptAnchor: sheet "Data", extensions: F2: x.'] }] }));
    let tree = settle(r);
    call(byId(tree, 'preserved-content-button'), 'onClick');
    tree = settle(r);
    expect(byId(tree, 'preserved-in-place')?.props.role).toBe('status');
    expect(textOf(byId(tree, 'preserved-in-place'))).toMatch(/did not follow the rows or columns.*xlsx\.package\.keptAnchor: sheet "Data"/);
    expect(findAll(tree, (el) => el.props['data-testid'] === 'preserved-told')).toHaveLength(1);
    expect(byId(tree, 'preserved-workbook')).toBeUndefined();
    expect(byId(tree, 'preserved-others')).toBeUndefined();
    // a sheet that keeps nothing: only the others
    reset();
    const other = root(content(), 'zzz');
    let t2 = settle(other);
    call(byId(t2, 'preserved-content-button'), 'onClick');
    t2 = settle(other);
    expect(byId(t2, 'preserved-sheet')).toBeUndefined();
    expect(textOf(byId(t2, 'preserved-others'))).toContain('Data: drawing');
  });
});

describe('a hostile file with thousands of anchors that did not follow', () => {
  const many = (n: number): string[] => Array.from({ length: n }, (_, i) => `xlsx.package.keptAnchor: sheet "Data", extensions: F${i + 1}: x.`);
  const lis = (tree: unknown, id: string): MiniElement[] => findAll(byId(tree, id), (el) => el.type === 'li') as MiniElement[];

  it('lists the first 20 of the sheet\'s lines and one that counts the rest, as the export does; the buttons are still there', () => {
    const r = root(content({ sheets: [{ sheetId: 'a', name: 'Data', items: [{ label: 'tables', count: 1 }], keptInPlace: true, told: many(20_000) }] }));
    call(byId(settle(r), 'preserved-content-button'), 'onClick');
    const tree = settle(r);
    const items = lis(tree, 'preserved-told');
    expect(items).toHaveLength(MAX_KEPT_WARNINGS + 1);
    expect(textOf(items[0])).toContain('F1:');
    expect(textOf(items[MAX_KEPT_WARNINGS - 1])).toContain('F20:');
    expect(textOf(items[MAX_KEPT_WARNINGS])).toBe('19980 more of the 20000 that did not follow, told in the same way');
    expect(byId(tree, 'preserved-content-close')).toBeDefined();
    expect(byId(tree, 'preserved-content-button')?.props['aria-expanded']).toBe(true);
  });

  it('does the same for the workbook\'s own, and lists exactly 20 with no count line', () => {
    const r = root(content({ told: many(20_000) }));
    call(byId(settle(r), 'preserved-content-button'), 'onClick');
    const tree = settle(r);
    const own = findAll(byId(tree, 'preserved-workbook-told'), (el) => el.type === 'li');
    expect(own).toHaveLength(MAX_KEPT_WARNINGS + 1);
    reset();
    const exact = root(content({ told: many(MAX_KEPT_WARNINGS) }));
    call(byId(settle(exact), 'preserved-content-button'), 'onClick');
    expect(findAll(byId(settle(exact), 'preserved-workbook-told'), (el) => el.type === 'li')).toHaveLength(MAX_KEPT_WARNINGS);
  });
});

// (the canvas mounting the notice is run in workbookCanvasPreserved.test.tsx)

describe('the workbook\'s own kept content that did not follow the rows and columns', () => {
  it('lists the lines under the workbook\'s content, with the sentence, and only when there are some', () => {
    const r = root(content({ told: ['xlsx.package.keptAnchor: part xl/pivotCache/pivotCacheDefinition1.xml, pivot cache Data: x.'] }));
    call(byId(settle(r), 'preserved-content-button'), 'onClick');
    const tree = settle(r);
    expect(textOf(byId(tree, 'preserved-workbook-told'))).toMatch(/did not follow the rows or columns.*pivot cache Data/);
    reset();
    const plain = root(content());
    call(byId(settle(plain), 'preserved-content-button'), 'onClick');
    expect(byId(settle(plain), 'preserved-workbook-told')).toBeUndefined();
  });
});

describe('lines that are the same', () => {
  it('are all listed (two sparkline groups over the same data tell the same range twice)', () => {
    const line = 'xlsx.package.keptAnchor: sheet "Data", extensions Sparks!B2:E2: x.';
    const r = root(content({ sheets: [{ sheetId: 'a', name: 'Data', items: [{ label: 'extensions', count: 1 }], keptInPlace: true, told: [line, line] }] }));
    call(byId(settle(r), 'preserved-content-button'), 'onClick');
    const lines = findAll(byId(settle(r), 'preserved-told'), (el) => el.type === 'li');
    expect(lines.map((li) => textOf(li))).toEqual([line, line]);
  });
});
