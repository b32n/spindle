import { CanvasRenderer } from './renderer';
import { TextRenderer } from './text-renderer';
import { DEFAULT_THEME, type RenderState } from './types';
import type { Cell, CellStyle } from '../types';

// An empty cell shows the default format of its row, or else of its column: the editor draws a formatted column's fill and borders
// where nothing has been typed.

const ctx = new Proxy({} as Record<string, unknown>, {
  get: (t, k: string) => (k in t ? t[k] : () => ({ width: 10, actualBoundingBoxAscent: 8 })),
  set: (t, k: string, v) => {
    t[k] = v;
    return true;
  },
}) as unknown as CanvasRenderingContext2D;

function renderer(): { drawn: Array<{ cell: Cell | undefined; style: CellStyle | undefined }>; run: (state: Partial<RenderState>) => void } {
  const canvas = { getContext: () => ctx, getBoundingClientRect: () => ({ width: 300, height: 200 }), width: 300, height: 200, style: {} } as unknown as HTMLCanvasElement;
  const r = new CanvasRenderer({ canvas, devicePixelRatio: 1, defaultRowHeight: 20, defaultColWidth: 100, headerHeight: 20, headerWidth: 40 });
  const drawn: Array<{ cell: Cell | undefined; style: CellStyle | undefined }> = [];
  const inner = r as unknown as { cellRenderer: { renderContent: (...a: unknown[]) => void }; collectCells: (...a: unknown[]) => number; paintCells: (...a: unknown[]) => void; paintItems: unknown[] };
  inner.cellRenderer.renderContent = (_ctx, cell, _bounds, style) => drawn.push({ cell: cell as Cell | undefined, style: style as CellStyle | undefined });
  const run = (partial: Partial<RenderState>): void => {
    const state = { cells: new Map(), styles: new Map(), formats: new Map(), rowHeights: new Map(), colWidths: new Map(), rowCount: 5, colCount: 5, selection: null, activeCell: null, editingCell: null, ...partial } as RenderState;
    inner.paintCells(inner.paintItems, state, 'content', inner.collectCells(state, 0, 2, 0, 3, 0, 0, 'main'));
  };
  return { drawn, run };
}

const colStyle: CellStyle = { backgroundColor: '#00ff00' };
const rowStyle: CellStyle = { backgroundColor: '#ff0000' };

describe('empty cells in a formatted column or row', () => {
  beforeAll(() => {
    (globalThis as unknown as { document: unknown }).document = { createElement: () => ({ getContext: () => ctx }) };
    void TextRenderer;
    void DEFAULT_THEME;
  });

  it('draw the default format of their row, else of their column, else none', () => {
    const { drawn, run } = renderer();
    run({ colFormats: new Map([[1, { style: colStyle }]]), rowFormats: new Map([[0, { style: rowStyle }]]) });
    // cells are visited row by row: (0,0) (0,1) (0,2) (1,0) (1,1) (1,2)
    expect(drawn.map((d) => d.style)).toEqual([rowStyle, rowStyle, rowStyle, undefined, colStyle, undefined]);
  });

  it('keep the style of a cell that exists, and a cell without a style draws none of the line formats', () => {
    const { drawn, run } = renderer();
    const own: CellStyle = { bold: true };
    run({
      cells: new Map([['0:1', { value: 1, styleId: 's1' }], ['1:1', { value: 2 }]]) as RenderState['cells'],
      styles: new Map([['s1', own]]),
      colFormats: new Map([[1, { style: colStyle }]]),
      rowFormats: new Map([[0, { style: rowStyle }]]),
    });
    expect(drawn[1].style).toBe(own);
    expect(drawn[4].style).toBeUndefined();
  });

  it('draw nothing special when the sheet has no line formats', () => {
    const { drawn, run } = renderer();
    run({});
    expect(drawn.every((d) => d.style === undefined)).toBe(true);
    expect(drawn).toHaveLength(6);
  });
});
