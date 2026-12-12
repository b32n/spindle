import React from 'react';
import { WorkbookImpl } from '@b32nio/spindle-sheets-core';
import type { SheetImpl } from '@b32nio/spindle-sheets-core';
import { flushEffects, reset, settle } from './miniReact';

// CanvasGrid mounted with the mini renderer and a stand-in for the canvas renderer: the grid hands the renderer the heights of the rows that are not the default
// (`rowHeightOverrides`), which is an empty map for a sheet that sets no height of its own (the grid does not walk its rows) and the rows' own heights otherwise.

jest.mock('react', () => {
  const actual = jest.requireActual('react');
  // eslint-disable-next-line @typescript-eslint/no-require-imports
  const { mockHooks } = require('./miniReact');
  // (a ref that starts empty starts with a canvas, so the grid makes its renderer: the stand-in below)
  const merged = {
    ...actual,
    ...mockHooks,
    useRef: (initial: unknown) =>
      mockHooks.useRef(
        initial === null ? { addEventListener() {}, removeEventListener() {} } : initial
      ),
  };
  return { __esModule: true, ...merged, default: merged };
});
const mockWb: { current: WorkbookImpl } = { current: undefined as unknown as WorkbookImpl };
jest.mock('../context/WorkbookContext', () => ({
  useWorkbook: () => ({ workbook: mockWb.current }),
}));
const heardHeights: Array<Map<number, number>> = [];
jest.mock('@b32nio/spindle-sheets-core', () => {
  const actual = jest.requireActual('@b32nio/spindle-sheets-core');
  class FakeRenderer {
    calculateVisibleRangeForDimensions(
      _rows: number,
      _cols: number,
      rowHeights: Map<number, number>
    ) {
      heardHeights.push(rowHeights);
    }
    getViewport() {
      return { startRow: 0, endRow: 0, startCol: 0, endCol: 0 };
    }
    setState() {}
    setPixelRatio() {}
    resize() {}
    setViewport() {}
    destroy() {}
  }
  return { ...actual, CanvasRenderer: FakeRenderer };
});
jest.mock('./DataValidationOverlay', () => ({ DataValidationOverlay: () => null }));
jest.mock('./ObjectOverlay', () => ({ ObjectOverlay: () => null }));
jest.mock('./RemoteSelectionOverlay', () => ({ RemoteSelectionOverlay: () => null }));
jest.mock('./useCfPainter', () => ({ useCfPainter: () => ({}) }));

// eslint-disable-next-line @typescript-eslint/no-require-imports
const { CanvasGrid } = require('./CanvasGrid') as typeof import('./CanvasGrid');

beforeAll(() => {
  Object.defineProperty(globalThis, 'window', {
    configurable: true,
    value: {
      devicePixelRatio: 1,
      addEventListener: () => undefined,
      removeEventListener: () => undefined,
    },
  });
});
afterEach(() => {
  reset();
  heardHeights.length = 0;
});

function mountOn(wb: WorkbookImpl): void {
  mockWb.current = wb;
  settle(<CanvasGrid width={400} height={300} activeCell={{ row: 0, col: 0 }} />);
  flushEffects();
}

describe('the heights of the rows the grid hands its renderer', () => {
  it('are none for a sheet that sets no row height', () => {
    mountOn(new WorkbookImpl('w', 'W'));
    expect(heardHeights.length).toBeGreaterThan(0);
    expect(heardHeights[heardHeights.length - 1].size).toBe(0);
  });

  it('are the rows that have one of their own', () => {
    const wb = new WorkbookImpl('w', 'W');
    (wb.getSheet() as SheetImpl).setRowHeight(3, 55);
    mountOn(wb);
    expect(heardHeights[heardHeights.length - 1].get(3)).toBe(55);
  });
});
