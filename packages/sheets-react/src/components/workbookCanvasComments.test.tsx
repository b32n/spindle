import React from 'react';
import { WorkbookImpl } from '@b32nio/spindle-sheets-core';
import { findAll, flushEffects, mockHooks, reset, settle, type MiniElement } from './miniReact';

// WorkbookCanvas mounted with the mini renderer (no DOM under node), its children that draw on a canvas or open dialogs stood in by nothing and the
// comments panel real: the Shift+F2 branch of its global key handler and the `onClose` it gives the panel, run as the browser would run them.

jest.mock('react', () => {
  const actual = jest.requireActual('react');
  // eslint-disable-next-line @typescript-eslint/no-require-imports
  const merged = { ...actual, ...require('./miniReact').mockHooks };
  return { __esModule: true, ...merged, default: merged };
});
jest.mock('lucide-react', () => ({ X: () => null, Check: () => null, RotateCcw: () => null, Trash2: () => null, MessageSquare: () => null }));
const mockWb: { current: WorkbookImpl } = { current: undefined as unknown as WorkbookImpl };
jest.mock('../context/WorkbookContext', () => ({ useWorkbook: () => ({ workbook: mockWb.current, mentionableUsers: [] }) }));
jest.mock('../hooks/useComments', () => ({
  useComments: () => ({
    threads: [],
    getThreadsForCell: () => [],
    cellLabelForThread: () => 'A1',
    addThreadAtCell: () => {},
    addReply: () => {},
    editComment: () => {},
    deleteComment: () => {},
    deleteThread: () => {},
    resolveThread: () => {},
    reopenThread: () => {},
  }),
}));
jest.mock('../hooks/useFormulaAssist', () => ({ useFormulaAssist: () => ({}) }));
jest.mock('@b32nio/spindle-shared/react', () => ({ useImportConfirm: () => ({ confirm: async () => true, dialog: null }), downloadFile: () => {} }));
jest.mock('./CanvasGrid', () => ({ CanvasGrid: () => null }));
jest.mock('./EditOverlay', () => ({ EditOverlay: () => null }));
jest.mock('./FormulaAutocomplete', () => ({ FormulaAutocomplete: () => null }));
jest.mock('./FormulaSignatureHint', () => ({ FormulaSignatureHint: () => null }));
jest.mock('./FormulaBar', () => ({ FormulaBar: () => null }));
jest.mock('./Toolbar', () => ({ Toolbar: () => null }));
jest.mock('./SheetTabs', () => ({ SheetTabs: () => null }));
jest.mock('./ContextMenu', () => ({ ContextMenu: () => null }));
jest.mock('./HeaderContextMenu', () => ({ HeaderContextMenu: () => null }));
jest.mock('./FilterModal', () => ({ FilterModal: () => null }));
jest.mock('./FormatCellsModal', () => ({ FormatCellsModal: () => null }));
jest.mock('./FindReplaceModal', () => ({ FindReplaceModal: () => null }));
jest.mock('./NameManagerModal', () => ({ NameManagerModal: () => null }));
jest.mock('./nameManager', () => ({ ...jest.requireActual('./nameManager'), focusGridCanvas: jest.fn() }));

import { WorkbookCanvas } from './WorkbookCanvas';
import { focusGridCanvas } from './nameManager';

void mockHooks;
type Listener = (e: unknown) => void;
const listeners = new Map<string, Set<Listener>>();
beforeAll(() => {
  (globalThis as unknown as { document: unknown }).document = {
    body: {},
    documentElement: {},
    activeElement: null,
    addEventListener: (type: string, fn: Listener) => (listeners.get(type) ?? listeners.set(type, new Set()).get(type))!.add(fn),
    removeEventListener: (type: string, fn: Listener) => listeners.get(type)?.delete(fn),
  };
});
afterEach(() => {
  reset();
  listeners.clear();
  jest.clearAllMocks();
});

const panelOf = (tree: unknown): MiniElement | undefined => findAll(tree, (el) => el.props.role === 'complementary' && el.props['aria-label'] === 'Comments')[0];
const closeButton = (tree: unknown): MiniElement => findAll(tree, (el) => el.props['aria-label'] === 'Close comments')[0];

/** The canvas mounted, its container given the few members of an element the key handler asks (`contains`, `querySelector`). */
function mount(props: { readOnly?: boolean } = {}) {
  mockWb.current = new WorkbookImpl('w', 'W');
  const panelFocus = jest.fn();
  const root = <WorkbookCanvas {...props} />;
  let tree = settle(root);
  const refs = findAll(tree, (el) => el.props.ref !== undefined).map((el) => el.props.ref as { current: unknown });
  // the container is the outermost element with a ref (first in document order); the grid's wrapper is the next
  const container = refs[0];
  const grid = refs[1];
  const gridElement = { querySelector: () => null };
  container.current = { contains: () => true, querySelector: () => (panelOf(tree) ? { focus: panelFocus } : null) };
  grid.current = gridElement;
  flushEffects();
  const press = (e: Record<string, unknown>) => {
    const event = { key: 'F2', shiftKey: true, ctrlKey: false, metaKey: false, altKey: false, target: { tagName: 'DIV', isContentEditable: false }, ...e };
    const prevented = jest.fn();
    for (const fn of listeners.get('keydown') ?? []) fn({ ...event, preventDefault: prevented });
    tree = settle(root);
    return prevented;
  };
  return { press, tree: () => tree, panelFocus, gridElement };
}

describe('WorkbookCanvas comments panel keyboard and close', () => {
  it('Shift+F2 opens the comments panel', () => {
    const m = mount();
    expect(panelOf(m.tree())).toBeUndefined();
    const prevented = m.press({});
    expect(prevented).toHaveBeenCalled();
    expect(panelOf(m.tree())).toBeDefined();
  });

  it('Shift+F2 with the panel open puts the keyboard in it instead of opening another', () => {
    const m = mount();
    m.press({});
    expect(m.panelFocus).not.toHaveBeenCalled();
    m.press({});
    expect(m.panelFocus).toHaveBeenCalledTimes(1);
    expect(findAll(m.tree(), (el) => el.props.role === 'complementary')).toHaveLength(1);
  });

  it('plain F2 does not open the panel', () => {
    const m = mount();
    const prevented = m.press({ shiftKey: false });
    expect(prevented).not.toHaveBeenCalled();
    expect(panelOf(m.tree())).toBeUndefined();
  });

  it('Shift+F2 in a read-only workbook opens nothing', () => {
    const m = mount({ readOnly: true });
    m.press({});
    expect(panelOf(m.tree())).toBeUndefined();
  });

  it('Shift+F2 in a text field is left to the field', () => {
    const m = mount();
    m.press({ target: { tagName: 'INPUT', isContentEditable: false } });
    m.press({ target: { tagName: 'TEXTAREA', isContentEditable: false } });
    m.press({ target: { tagName: 'DIV', isContentEditable: true } });
    expect(panelOf(m.tree())).toBeUndefined();
  });

  it('closing the panel from its close button hides it and puts the keyboard back on the grid', () => {
    const m = mount();
    m.press({});
    expect(focusGridCanvas).not.toHaveBeenCalled();
    (closeButton(m.tree()).props.onClick as () => void)();
    expect(focusGridCanvas).toHaveBeenCalledTimes(1);
    expect(focusGridCanvas).toHaveBeenCalledWith(m.gridElement);
    // the next render drops the panel
    const root = <WorkbookCanvas />;
    expect(panelOf(settle(root))).toBeUndefined();
  });
});
