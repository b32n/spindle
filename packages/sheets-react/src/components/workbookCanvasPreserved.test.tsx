import React from 'react';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { WorkbookImpl, importFromXlsx } from '@b32nio/spindle-sheets-core';
import { findAll, flushEffects, mockHooks, reset, settle, textOf, type MiniElement } from './miniReact';

// WorkbookCanvas mounted with the mini renderer (no DOM under node, as the other canvas tests) with a workbook that keeps content from a real file (S15):
// the canvas shows the preserved-content button, a click opens the list of what is kept, and a workbook that keeps nothing has no button. The grid, the
// toolbar and the rest of the editor are stood in by functions that render nothing; the notice itself is the real component.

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
beforeAll(() => {
  (globalThis as unknown as { document: unknown }).document = {
    body: {},
    documentElement: {},
    activeElement: null,
    addEventListener: () => undefined,
    removeEventListener: () => undefined,
  };
});
afterEach(() => {
  reset();
  jest.clearAllMocks();
});

const byId = (tree: unknown, id: string): MiniElement | undefined => findAll(tree, (el) => el.props['data-testid'] === id)[0];
const fixture = (name: string): Uint8Array => new Uint8Array(readFileSync(resolve(__dirname, '../../../../fixtures/xlsx', name)));

/** The canvas mounted on `wb`, with its refs given what the effects ask of them. */
function mount(wb: WorkbookImpl) {
  mockWb.current = wb;
  const root = <WorkbookCanvas />;
  const tree = settle(root);
  const refs = findAll(tree, (el) => el.props.ref !== undefined && el.props['data-testid'] === undefined).map((el) => el.props.ref as { current: unknown });
  refs[0].current = { contains: () => true, querySelector: () => null, addEventListener: () => undefined, removeEventListener: () => undefined };
  refs[1].current = { querySelector: () => null };
  flushEffects();
  return { render: () => settle(root) };
}

describe('WorkbookCanvas shows the preserved content (S15)', () => {
  it('has a button that lists what the file kept, opened by a click, for a workbook read from a file', async () => {
    const wb = new WorkbookImpl('w', 'W');
    await importFromXlsx(fixture('charts.xlsx'), wb);
    const m = mount(wb);
    let tree = m.render();
    const button = byId(tree, 'preserved-content-button') as MiniElement;
    expect(button.type).toBe('button');
    expect(textOf(button)).toMatch(/^Preserved content \(\d+\)$/);
    expect(byId(tree, 'preserved-content-panel')).toBeUndefined();
    (button.props.onClick as () => void)();
    tree = m.render();
    expect(byId(tree, 'preserved-content-panel')?.props['aria-label']).toBe('Preserved content');
    const kept = wb.getPreservedContent();
    const listed = textOf(byId(tree, 'preserved-content-panel'));
    for (const item of [...kept.workbook, ...kept.sheets.flatMap((s) => s.items)]) expect(listed).toContain(item.label);
    expect(kept.sheets.length + kept.workbook.length).toBeGreaterThan(0);
    expect(byId(tree, 'preserved-not-shared')).toBeUndefined();
  });

  it('has no button for a workbook that keeps nothing', () => {
    const m = mount(new WorkbookImpl('w', 'W'));
    expect(byId(m.render(), 'preserved-content')).toBeUndefined();
  });
});
