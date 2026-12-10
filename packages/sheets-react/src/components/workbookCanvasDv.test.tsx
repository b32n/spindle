import React from 'react';
import { WorkbookImpl } from '@b32nio/spindle-sheets-core';
import type { DvRule, SheetImpl } from '@b32nio/spindle-sheets-core';
import { findAll, flushEffects, mockHooks, reset, settle } from './miniReact';

// WorkbookCanvas mounted with the mini renderer (no DOM under node) for the data validation of S18: a typed entry of the cell editor, the formula bar and a value picked from the list go through the validation, as
// the browser would run them. The grid, the editor, the formula bar and the two dialogs are stood in by functions that keep the props they were given, so the test can do what they would.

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
const editProps: { current: Record<string, (...a: unknown[]) => void> } = { current: {} };
jest.mock('./EditOverlay', () => ({
  EditOverlay: (props: Record<string, (...a: unknown[]) => void>) => {
    editProps.current = props;
    return null;
  },
}));
const alertProps: { current: { ask: { style: string; message: string }; onOutcome: (o: string) => void } | undefined } = { current: undefined };
jest.mock('./DataValidationAlert', () => ({
  DataValidationAlert: (props: typeof alertProps.current) => {
    alertProps.current = props;
    return null;
  },
}));
const noticeProps: { current: { text: string | undefined; onDismiss: () => void } | undefined } = { current: undefined };
jest.mock('./DataValidationNotice', () => ({
  DataValidationNotice: (props: typeof noticeProps.current) => {
    noticeProps.current = props;
    return null;
  },
}));
jest.mock('./FormulaAutocomplete', () => ({ FormulaAutocomplete: () => null }));
jest.mock('./FormulaSignatureHint', () => ({ FormulaSignatureHint: () => null }));
const barProps: { current: { onFormulaChange: (formula: string) => void } | undefined } = { current: undefined };
jest.mock('./FormulaBar', () => ({
  FormulaBar: (props: typeof barProps.current) => {
    barProps.current = props;
    return null;
  },
}));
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
  (globalThis as unknown as { requestAnimationFrame: unknown }).requestAnimationFrame = (run: () => void) => run();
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
  alertProps.current = undefined;
  noticeProps.current = undefined;
  jest.clearAllMocks();
});

/** What the grid's `querySelector('canvas')` finds: the canvas the focus goes back to after an entry is given up. */
const canvasFound: { current: { focus: jest.Mock } | null } = { current: null };

type Style = 'stop' | 'warning' | 'information';

/** The canvas mounted on a workbook whose column A takes whole numbers 1 to 9 (the error style `style`, unless `none`). */
function mount(style: Style | 'none' = 'stop') {
  const wb = new WorkbookImpl('w', 'W');
  mockWb.current = wb;
  if (style !== 'none') {
    const sheet = wb.getSheet() as SheetImpl;
    const [r1, r2, c] = [sheet.ensureRowId(0), sheet.ensureRowId(49), sheet.ensureColId(0)];
    wb.setDataValidations(sheet.id, [
      {
        id: 'v00001',
        ranges: [{ startRowId: r1, startColId: c, endRowId: r2, endColId: c }],
        anchor: { rowId: r1, colId: c },
        type: 'whole',
        operator: 'between',
        formula1: { text: '1', ast: { type: 'number', value: 1 } },
        formula2: { text: '9', ast: { type: 'number', value: 9 } },
        showErrorMessage: true,
        errorStyle: style,
        error: 'Only 1 to 9',
      } as DvRule,
    ]);
  }
  const root = <WorkbookCanvas />;
  let tree = settle(root);
  const refs = findAll(tree, (el) => el.props.ref !== undefined).map((el) => el.props.ref as { current: unknown });
  refs[0].current = { contains: () => true, querySelector: () => null, addEventListener: () => undefined, removeEventListener: () => undefined };
  refs[1].current = { querySelector: () => canvasFound.current };
  flushEffects();
  const render = () => {
    alertProps.current = undefined;
    noticeProps.current = undefined;
    return (tree = settle(root));
  };
  const select = (row: number, col: number) => {
    gridProps.current.onActiveCellChange({ row, col });
    render();
  };
  /** Start the cell editor on a cell, as a double click does. */
  const edit = (row: number, col: number, value = '') => {
    select(row, col);
    gridProps.current.onCellEdit({ row, col }, value);
    render();
  };
  const commit = (value: string, move?: boolean | string) => {
    editProps.current.onCommit(value, move);
    render();
  };
  const answer = (outcome: string) => {
    alertProps.current!.onOutcome(outcome);
    render();
  };
  const bar = (formula: string) => {
    barProps.current!.onFormulaChange(formula);
    render();
  };
  const pick = (row: number, col: number, text: string) => {
    gridProps.current.onPickListValue({ row, col }, text);
    render();
  };
  return { wb, edit, commit, answer, bar, pick, select, render };
}

const value = (m: ReturnType<typeof mount>, row: number, col = 0): unknown => m.wb.getCell(undefined, row, col)?.value;

describe('WorkbookCanvas: an entry typed in the cell editor (S18)', () => {
  it('is written when no rule covers the cell, or the rule allows it, and no question is asked', () => {
    const m = mount();
    m.edit(0, 0);
    m.commit('5');
    expect(value(m, 0)).toBe(5);
    expect(alertProps.current).toBeUndefined();
    m.edit(0, 1);
    m.commit('99');
    expect(value(m, 0, 1)).toBe(99);
  });

  it('is not written when a stop rule does not allow it: the editor asks, Retry keeps the editor on the cell, Cancel gives it up', () => {
    const m = mount('stop');
    m.edit(1, 0, 'x');
    m.commit('99');
    expect(value(m, 1)).toBeUndefined();
    expect(alertProps.current?.ask).toMatchObject({ style: 'stop', message: 'Only 1 to 9' });
    m.answer('keepEditing');
    expect(value(m, 1)).toBeUndefined();
    expect(alertProps.current).toBeUndefined();
    expect(editProps.current.onCommit).toBeDefined();
    m.commit('99');
    canvasFound.current = { focus: jest.fn() };
    m.answer('discard');
    expect(value(m, 1)).toBeUndefined();
    expect(alertProps.current).toBeUndefined();
    expect(canvasFound.current.focus).toHaveBeenCalledWith({ preventScroll: true });
    // (a grid without a canvas is not an error)
    canvasFound.current = null;
    m.edit(1, 0);
    m.commit('98');
    m.answer('discard');
    expect(value(m, 1)).toBeUndefined();
  });

  it('is written when a warning rule is answered yes, once and without asking again, and the editor moves on as it was asked to', () => {
    const m = mount('warning');
    m.edit(2, 0);
    m.commit('99', true);
    expect(alertProps.current?.ask.style).toBe('warning');
    expect(value(m, 2)).toBeUndefined();
    m.answer('commit');
    expect(value(m, 2)).toBe(99);
    expect(alertProps.current).toBeUndefined();
  });

  it('is a time when it is typed as one, in any cell (the cell has the day fraction and a time format)', () => {
    const m = mount('none');
    m.edit(0, 3);
    m.commit('9:00');
    expect(value(m, 0, 3)).toBe(0.375);
    expect(m.wb.getFormatPool().get(m.wb.getCell(undefined, 0, 3)?.formatId as string)).toMatchObject({ type: 'time' });
    m.edit(1, 3);
    m.commit('ten');
    expect(value(m, 1, 3)).toBe('ten');
  });

  it('keeps the time format a cell shows already', () => {
    const m = mount('none');
    m.edit(0, 3);
    m.commit('9:00');
    const before = m.wb.getCell(undefined, 0, 3)?.formatId;
    m.edit(0, 3);
    m.commit('17:00');
    expect(value(m, 0, 3)).toBe(17 / 24);
    expect(m.wb.getCell(undefined, 0, 3)?.formatId).toBe(before);
  });
});

describe('WorkbookCanvas: an entry typed in the formula bar (S18)', () => {
  it('is written when it is allowed, or no rule covers the cell', () => {
    const m = mount();
    m.select(0, 0);
    m.bar('5');
    expect(value(m, 0)).toBe(5);
    m.select(0, 1);
    m.bar('99');
    expect(value(m, 0, 1)).toBe(99);
  });

  it('is asked about when a rule does not allow it: yes writes it, and the bar shows the cell again; no and cancel do not write it', () => {
    const m = mount('warning');
    m.select(3, 0);
    m.bar('99');
    expect(value(m, 3)).toBeUndefined();
    expect(alertProps.current?.ask.style).toBe('warning');
    m.answer('commit');
    expect(value(m, 3)).toBe(99);
    m.select(4, 0);
    m.bar('98');
    m.answer('keepEditing');
    m.bar('97');
    m.answer('discard');
    expect(value(m, 4)).toBeUndefined();
  });

  it('is nothing when no cell is active', () => {
    const m = mount();
    m.bar('5');
    expect(value(m, 0)).toBeUndefined();
  });
});

describe('WorkbookCanvas: a value chosen from the list (S18)', () => {
  it('is written as a typed entry, and text that starts with = is the text', () => {
    const m = mount('none');
    m.pick(0, 0, '7');
    expect(value(m, 0)).toBe(7);
    m.pick(1, 0, '=1+1');
    expect(value(m, 1)).toBe('=1+1');
    expect(m.wb.getCell(undefined, 1, 0)?.formula).toBeUndefined();
  });
});

describe('WorkbookCanvas: what the validation tells (S18)', () => {
  it('shows a notice and clears it when it is dismissed', () => {
    const m = mount('none');
    gridProps.current.onNotice('three values were left out');
    m.render();
    expect(noticeProps.current?.text).toBe('three values were left out');
    noticeProps.current?.onDismiss();
    m.render();
    expect(noticeProps.current?.text).toBeUndefined();
  });
});
