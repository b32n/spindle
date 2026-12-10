import React from 'react';
import { WorkbookImpl } from '@b32nio/spindle-sheets-core';
import type { DvRule, SheetImpl } from '@b32nio/spindle-sheets-core';
import { flushEffects, reset, settle } from './miniReact';

// CanvasGrid mounted with the mini renderer (no DOM under node) for the glue of S18: the paste of text from outside the grid goes through the data validation and what it tells is handed to `onNotice`
// (when there is one), and the overlay of the list is given the grid's state and hands a picked value to `onPickListValue` (when there is one). The overlay and the painter hook are stood in by functions that keep their props.

jest.mock('react', () => {
  const actual = jest.requireActual('react');
  // eslint-disable-next-line @typescript-eslint/no-require-imports
  const merged = { ...actual, ...require('./miniReact').mockHooks };
  return { __esModule: true, ...merged, default: merged };
});
const mockWb: { current: WorkbookImpl } = { current: undefined as unknown as WorkbookImpl };
jest.mock('../context/WorkbookContext', () => ({ useWorkbook: () => ({ workbook: mockWb.current }) }));
const overlayProps: { current: Record<string, unknown> & { onPick: (cell: { row: number; col: number }, text: string) => void } } = { current: undefined as never };
jest.mock('./DataValidationOverlay', () => ({
  DataValidationOverlay: (props: typeof overlayProps.current) => {
    overlayProps.current = props;
    return null;
  },
}));
jest.mock('./ObjectOverlay', () => ({ ObjectOverlay: () => null }));
jest.mock('./RemoteSelectionOverlay', () => ({ RemoteSelectionOverlay: () => null }));
jest.mock('./useCfPainter', () => ({ useCfPainter: () => ({}) }));

// eslint-disable-next-line @typescript-eslint/no-require-imports
const { CanvasGrid } = require('./CanvasGrid') as typeof import('./CanvasGrid');

type Handlers = { paste: (target?: { row: number; col: number }) => Promise<void> };
let clipboardText = '';

beforeAll(() => {
  Object.defineProperty(globalThis, 'window', { configurable: true, value: { devicePixelRatio: 1, addEventListener: () => undefined, removeEventListener: () => undefined } });
  Object.defineProperty(globalThis, 'navigator', { configurable: true, value: { clipboard: { readText: async () => clipboardText } } });
});
afterEach(() => {
  reset();
  jest.clearAllMocks();
});

/** The grid mounted on a workbook whose column A takes whole numbers 1 to 9; returns the paste it offers and the callbacks it was given. */
function mount(extra: { onNotice?: (text: string | undefined) => void; onPickListValue?: (cell: { row: number; col: number }, text: string) => void; editing?: { row: number; col: number } | null; noActive?: boolean } = {}) {
  const wb = new WorkbookImpl('w', 'W');
  mockWb.current = wb;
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
      errorStyle: 'stop',
      error: 'Only 1 to 9',
    } as DvRule,
  ]);
  let handlers: Handlers | undefined;
  const onContentChange = jest.fn();
  const root = (
    <CanvasGrid
      width={400}
      height={300}
      activeCell={extra.noActive ? null : { row: 0, col: 0 }}
      editingCell={extra.editing}
      onContentChange={onContentChange}
      onClipboardReady={(h: Handlers) => {
        handlers = h;
      }}
      onNotice={extra.onNotice}
      onPickListValue={extra.onPickListValue}
    />
  );
  settle(root);
  flushEffects();
  return { wb, sheet, handlers: handlers as Handlers, onContentChange };
}

describe('the paste of text from outside the grid', () => {
  it('writes the cells the validation allows and hands what it tells to onNotice', async () => {
    const onNotice = jest.fn();
    const { sheet, handlers, onContentChange } = mount({ onNotice });
    clipboardText = '5\n50';
    await handlers.paste();
    expect(sheet.getCell(0, 0)?.value).toBe(5);
    expect(sheet.getCell(1, 0)?.value).toBeUndefined();
    expect(onNotice).toHaveBeenCalledTimes(1);
    expect(typeof onNotice.mock.calls[0][0]).toBe('string');
    expect(onContentChange).toHaveBeenCalledTimes(1);
  });

  it('hands undefined to onNotice when nothing is refused', async () => {
    const onNotice = jest.fn();
    const { sheet, handlers } = mount({ onNotice });
    clipboardText = '7';
    await handlers.paste();
    expect(sheet.getCell(0, 0)?.value).toBe(7);
    expect(onNotice).toHaveBeenCalledWith(undefined);
  });

  it('still writes and reports the change when no onNotice is given', async () => {
    const { sheet, handlers, onContentChange } = mount();
    clipboardText = '3\t4';
    await handlers.paste();
    expect([sheet.getCell(0, 0)?.value, sheet.getCell(0, 1)?.value]).toEqual([3, 4]);
    expect(onContentChange).toHaveBeenCalledTimes(1);
  });
});

describe('the overlay of the list', () => {
  it('is given the grid\'s state and hands a picked value to onPickListValue', () => {
    const onPickListValue = jest.fn();
    const { sheet } = mount({ onPickListValue });
    expect(overlayProps.current.sheet).toBe(sheet);
    expect(overlayProps.current.activeCell).toEqual({ row: 0, col: 0 });
    expect(overlayProps.current.editing).toBe(false);
    expect(overlayProps.current.readOnly).toBe(false);
    overlayProps.current.onPick({ row: 0, col: 0 }, 'x');
    expect(onPickListValue).toHaveBeenCalledWith({ row: 0, col: 0 }, 'x');
  });

  it('is given no active cell as null, and a cell not being edited as not editing', () => {
    mount({ noActive: true, editing: null });
    expect(overlayProps.current.activeCell).toBeNull();
    expect(overlayProps.current.editing).toBe(false);
  });

  it('takes a pick without onPickListValue as nothing, and knows the cell being edited', () => {
    mount({ editing: { row: 0, col: 0 } });
    expect(overlayProps.current.editing).toBe(true);
    expect(() => overlayProps.current.onPick({ row: 0, col: 0 }, 'x')).not.toThrow();
  });
});

