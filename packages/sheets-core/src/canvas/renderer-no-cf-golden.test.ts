import { CanvasRenderer } from './renderer';
import type { RenderState } from './types';
import type { Cell, CellStyle } from '../types';
import { recorder } from '../test-support/recorder';

// The sequence of calls a frame makes on the 2D context when the sheet has no conditional format (`RenderState.conditional` absent), recorded BEFORE S17 changed the renderer and kept as a snapshot: the CF paths add one
// undefined check and nothing else, so this sequence must stay byte for byte what it was (the S-FIO cold-paint and perf scenarios rely on it).

const styles = new Map<string, CellStyle>([
  ['b', { borderRight: '3px solid #0000ff', borderBottom: '2px dashed #00ff00', backgroundColor: '#ffff00', bold: true }],
  ['m', { backgroundColor: '#abcdef', fontColor: '#112233', textAlign: 'center' }],
  ['p', { fillPattern: 'darkGrid', patternColor: '#000000', backgroundColor: '#ffffff', italic: true, textDecoration: 'underline' }],
  ['w', { textWrap: true, indent: 1 }],
]);
const cells = new Map<string, Cell>([
  ['0:0', { value: 'alpha', styleId: 'b' }],
  ['0:1', { value: 12.5, formatId: 'f' }],
  ['1:1', { value: 'merged text', styleId: 'm' }],
  ['2:3', { value: 'c', styleId: 'b' }],
  ['3:3', { value: null, styleId: 'p' }],
  ['4:4', { value: 'wrapped words in a cell', styleId: 'w' }],
  ['5:0', { value: true }],
  ['0:2', { value: 'editing', styleId: 'b' }],
]) as RenderState['cells'];

function frame(partial: Partial<RenderState>): string[] {
  const { ctx, log } = recorder();
  const canvas = { getContext: () => ctx, getBoundingClientRect: () => ({ width: 300, height: 200 }), width: 300, height: 200, style: {} } as unknown as HTMLCanvasElement;
  const r = new CanvasRenderer({ canvas, devicePixelRatio: 1, defaultRowHeight: 20, defaultColWidth: 60, headerHeight: 20, headerWidth: 40 });
  const state = {
    cells,
    styles,
    formats: new Map([['f', { type: 'number', decimalPlaces: 2 }]]),
    rowHeights: new Map([[2, 30]]),
    colWidths: new Map([[1, 90]]),
    rowCount: 8,
    colCount: 6,
    selection: null,
    activeCell: null,
    editingCell: { row: 0, col: 2 },
    mergedRegions: [{ startRow: 1, startCol: 1, endRow: 2, endCol: 2 }],
    commentedCells: new Set(['2:3']),
    hiddenRows: new Set([6]),
    ...partial,
  } as RenderState;
  r.setViewport(10, 5);
  r.calculateVisibleRangeForDimensions(state.rowCount, state.colCount, state.rowHeights, state.colWidths, state.hiddenRows, state.hiddenCols, state.frozenRows ?? 0, state.frozenCols ?? 0);
  r.setState(state);
  r.renderNow();
  r.destroy();
  return log;
}

describe('a frame with no conditional format', () => {
  beforeAll(() => {
    Object.assign(globalThis, { requestAnimationFrame: () => 1, cancelAnimationFrame: () => undefined });
    (globalThis as unknown as { document: unknown }).document = { createElement: () => ({ getContext: () => recorder().ctx }) };
  });

  it('makes the calls it always made, in the same order (scrolled, merged, with a comment marker, an editing cell and a hidden row)', () => {
    expect(frame({}).join('\n')).toMatchSnapshot();
  });

  it('makes the calls it always made with frozen rows and columns', () => {
    expect(frame({ frozenRows: 1, frozenCols: 1 }).join('\n')).toMatchSnapshot();
  });
});
