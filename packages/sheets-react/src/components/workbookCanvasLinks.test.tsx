import React from 'react';
import { WorkbookImpl } from '@b32nio/spindle-sheets-core';
import { findAll, flushEffects, mockHooks, reset, settle, type MiniElement } from './miniReact';

// WorkbookCanvas mounted with the mini renderer (no DOM under node) for the links of S10: the link bar, the Alt+Enter branch of its global key handler, the
// click of the grid area, and the link dialog's `onHyperlink`, run as the browser would run them. The grid and the toolbar are stood in by functions that
// keep the props they were given, so the test can do what they would (select a cell, hand over `navigate`, confirm the link dialog).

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
const gridProps: { current: Record<string, (...a: unknown[]) => void> } = { current: {} };
jest.mock('./CanvasGrid', () => ({
  CanvasGrid: (props: Record<string, (...a: unknown[]) => void>) => {
    gridProps.current = props;
    return null;
  },
}));
jest.mock('./EditOverlay', () => ({ EditOverlay: () => null }));
jest.mock('./FormulaAutocomplete', () => ({ FormulaAutocomplete: () => null }));
jest.mock('./FormulaSignatureHint', () => ({ FormulaSignatureHint: () => null }));
jest.mock('./FormulaBar', () => ({ FormulaBar: () => null }));
const toolbarProps: { current: Record<string, (...a: unknown[]) => void> } = { current: {} };
jest.mock('./Toolbar', () => ({
  Toolbar: (props: Record<string, (...a: unknown[]) => void>) => {
    toolbarProps.current = props;
    return null;
  },
}));
jest.mock('./SheetTabs', () => ({ SheetTabs: () => null }));
jest.mock('./ContextMenu', () => ({ ContextMenu: () => null }));
jest.mock('./HeaderContextMenu', () => ({ HeaderContextMenu: () => null }));
jest.mock('./FilterModal', () => ({ FilterModal: () => null }));
jest.mock('./FormatCellsModal', () => ({ FormatCellsModal: () => null }));
jest.mock('./FindReplaceModal', () => ({ FindReplaceModal: () => null }));
jest.mock('./NameManagerModal', () => ({ NameManagerModal: () => null }));
jest.mock('./nameManager', () => ({ ...jest.requireActual('./nameManager'), focusGridCanvas: jest.fn() }));

import { WorkbookCanvas } from './WorkbookCanvas';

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

const linkBar = (tree: unknown): MiniElement | undefined => findAll(tree, (el) => el.props['data-testid'] === 'link-bar')[0];
const clickable = (tree: unknown): MiniElement | undefined => findAll(tree, (el) => typeof el.props.onClick === 'function' && el.props.style !== undefined && (el.props.style as { position?: string }).position === 'relative')[0];

/** The canvas mounted: `at` selects a cell as the grid would, `navigate` is what the grid hands over, `key` presses a key on the document. */
function mount() {
  mockWb.current = new WorkbookImpl('w', 'W');
  const root = <WorkbookCanvas />;
  let tree = settle(root);
  const refs = findAll(tree, (el) => el.props.ref !== undefined).map((el) => el.props.ref as { current: unknown });
  refs[0].current = { contains: () => true, querySelector: () => null, addEventListener: () => undefined, removeEventListener: () => undefined };
  refs[1].current = { querySelector: () => null };
  flushEffects();
  const navigated: Array<{ row: number; col: number }> = [];
  const render = () => (tree = settle(root));
  gridProps.current.onNavigateReady((cell: { row: number; col: number }) => void navigated.push(cell));
  const at = (row: number, col: number) => {
    gridProps.current.onActiveCellChange({ row, col });
    return render();
  };
  const key = (e: Record<string, unknown>) => {
    const prevented = jest.fn();
    const event = { key: 'Enter', altKey: true, shiftKey: false, ctrlKey: false, metaKey: false, target: { tagName: 'DIV', isContentEditable: false }, ...e };
    for (const fn of listeners.get('keydown') ?? []) fn({ ...event, preventDefault: prevented });
    render();
    return prevented;
  };
  return { wb: mockWb.current, tree: () => tree, at, key, render, navigated };
}

describe('WorkbookCanvas links (S10)', () => {
  it('shows the link bar for the active cell when it has a link, with where it goes, and not otherwise', () => {
    const m = mount();
    expect(linkBar(m.tree())).toBeUndefined();
    m.wb.setCell(undefined, 1, 1, { value: 'x', hyperlink: { url: 'https://a.com/', tooltip: 'tip' } });
    expect(linkBar(m.at(0, 0))).toBeUndefined();
    const bar = linkBar(m.at(1, 1)) as MiniElement;
    expect(bar.props['aria-label']).toBe('Link of the selected cell');
    expect(JSON.stringify(m.tree())).toContain('https://a.com/');
    expect(JSON.stringify(m.tree())).toContain('tip');
    expect(linkBar(m.at(0, 1))).toBeUndefined();
  });

  it('hides the link bar while the cell is being edited', () => {
    const m = mount();
    m.wb.setCell(undefined, 1, 1, { value: 'x', hyperlink: 'https://a.com/' });
    expect(linkBar(m.at(1, 1))).toBeDefined();
    gridProps.current.onCellEdit({ row: 1, col: 1 }, 'x');
    expect(linkBar(m.render())).toBeUndefined();
  });

  it('Alt+Enter follows an internal link of the active cell: the grid is told to move there, and the key does not do anything else', () => {
    const m = mount();
    m.wb.setCell(undefined, 1, 1, { value: 'x', hyperlink: { location: 'C5' } });
    m.at(1, 1);
    const prevented = m.key({});
    expect(prevented).toHaveBeenCalled();
    expect(m.navigated).toEqual([{ row: 4, col: 2 }]);
  });

  it('Alt+Enter on a cell with no link, or without Alt, does nothing', () => {
    const m = mount();
    m.at(0, 0);
    expect(m.key({})).not.toHaveBeenCalled();
    m.wb.setCell(undefined, 1, 1, { value: 'x', hyperlink: { location: 'C5' } });
    m.at(1, 1);
    expect(m.key({ altKey: false })).not.toHaveBeenCalled();
    expect(m.navigated).toEqual([]);
  });

  it('the link bar says what is missing when the place is not there, and the selection does not move', () => {
    const m = mount();
    m.wb.setCell(undefined, 1, 1, { value: 'x', hyperlink: { location: 'Nowhere!A1' } });
    m.at(1, 1);
    m.key({});
    expect(m.navigated).toEqual([]);
    expect(JSON.stringify(m.tree())).toContain('The sheet \\"Nowhere\\" is not in this workbook.');
  });

  it('the follow button of the link bar follows the link', () => {
    const m = mount();
    m.wb.setCell(undefined, 1, 1, { value: 'x', hyperlink: { location: 'B2' } });
    m.at(1, 1);
    const bar = linkBar(m.tree()) as MiniElement;
    const button = findAll(bar, (el) => el.props['data-testid'] === 'link-bar-follow')[0];
    (button.props.onClick as () => void)();
    expect(m.navigated).toEqual([{ row: 1, col: 1 }]);
  });

  it('Ctrl or Cmd with a click on the canvas follows the link of the cell it lands on; a plain click does not', () => {
    const m = mount();
    m.wb.setCell(undefined, 1, 1, { value: 'x', hyperlink: { location: 'D4' } });
    m.at(1, 1);
    const click = (over: Record<string, unknown>) => (clickable(m.tree())!.props.onClick as (e: unknown) => void)({ button: 0, ctrlKey: false, metaKey: false, shiftKey: false, altKey: false, target: { tagName: 'CANVAS' }, ...over });
    click({});
    expect(m.navigated).toEqual([]);
    click({ ctrlKey: true });
    expect(m.navigated).toEqual([{ row: 3, col: 3 }]);
    click({ metaKey: true, target: { tagName: 'DIV' } });
    expect(m.navigated).toHaveLength(1);
  });

  it('the link dialog sets an internal link from #Place and an address, refuses a script, and shows the text in an empty cell', () => {
    const m = mount();
    const dialog = (url: string, row: number, col: number) => {
      m.wb.setSelection({ ranges: [{ startRow: row, endRow: row, startCol: col, endCol: col }], activeCell: { row, col } });
      toolbarProps.current.onHyperlink(url);
    };
    dialog('#Sheet1!B2', 0, 0);
    expect(m.wb.getCell(undefined, 0, 0)).toMatchObject({ hyperlink: { location: 'Sheet1!B2' }, value: '#Sheet1!B2' });
    dialog('https://example.org', 1, 0);
    expect(m.wb.getCell(undefined, 1, 0)).toMatchObject({ hyperlink: 'https://example.org', value: 'https://example.org' });
    m.wb.setCell(undefined, 2, 0, { value: 'text' });
    dialog('javascript:alert(1)', 2, 0);
    expect(m.wb.getCell(undefined, 2, 0)).toMatchObject({ value: 'text' });
    expect(m.wb.getCell(undefined, 2, 0)?.hyperlink).toBeUndefined();
    dialog('', 0, 0);
    expect(m.wb.getCell(undefined, 0, 0)?.hyperlink).toBeUndefined();
  });
});
