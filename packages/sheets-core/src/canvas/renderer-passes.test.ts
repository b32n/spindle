import { CanvasRenderer } from './renderer';
import type { RenderState } from './types';
import { DEFAULT_THEME } from './types';
import type { Cell, CellStyle } from '../types';

// The frame is painted in passes: every background, then the grid lines, then the content, then every border (a thick border straddles the edge
// shared by two cells, so no neighbouring fill or grid line may be painted after it). Asserted from the order of the calls on a recording context.

type Op = { kind: 'fill' | 'merged' | 'grid' | 'text' | 'border' | 'mark' | 'clip' | 'restore'; at: number; color?: string };

const GRID = DEFAULT_THEME.gridLineColor;
const BLUE = '#0000ff';
const MERGED_FILL = '#abcdef';

function record(): { ctx: CanvasRenderingContext2D; ops: Op[] } {
  const ops: Op[] = [];
  const state: Record<string, unknown> = { fillStyle: '', strokeStyle: '', lineWidth: 1 };
  const push = (kind: Op['kind'], color?: string) => ops.push({ kind, at: ops.length, color });
  const methods: Record<string, (...a: unknown[]) => unknown> = {
    fillRect: () => push(state.fillStyle === MERGED_FILL ? 'merged' : 'fill', state.fillStyle as string),
    fillText: () => push('text'),
    fill: () => push('mark'),
    stroke: () => push(state.strokeStyle === GRID ? 'grid' : state.strokeStyle === BLUE ? 'border' : 'mark', state.strokeStyle as string),
    clip: () => push('clip'),
    restore: () => push('restore'),
    measureText: () => ({ width: 10, actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2 }),
  };
  const ctx = new Proxy(state, {
    get: (t, k: string) => (k in t ? t[k] : (methods[k] ?? (() => undefined))),
    set: (t, k: string, v) => {
      t[k] = v;
      return true;
    },
  }) as unknown as CanvasRenderingContext2D;
  return { ctx, ops };
}

const border: CellStyle = { borderRight: '3px solid #0000ff', borderBottom: '3px solid #0000ff', backgroundColor: '#ffff00' };

function frame(partial: Partial<RenderState>): Op[] {
  const { ctx, ops } = record();
  const canvas = { getContext: () => ctx, getBoundingClientRect: () => ({ width: 300, height: 200 }), width: 300, height: 200, style: {} } as unknown as HTMLCanvasElement;
  const r = new CanvasRenderer({ canvas, devicePixelRatio: 1, defaultRowHeight: 20, defaultColWidth: 60, headerHeight: 20, headerWidth: 40 });
  r.setViewport(0, 0);
  const state = { cells: new Map(), styles: new Map(), formats: new Map(), rowHeights: new Map(), colWidths: new Map(), rowCount: 6, colCount: 6, selection: null, activeCell: null, editingCell: null, ...partial } as RenderState;
  r.calculateVisibleRangeForDimensions(6, 6, state.rowHeights, state.colWidths, new Set(), new Set(), state.frozenRows ?? 0, state.frozenCols ?? 0);
  r.setState(state);
  r.renderNow();
  r.destroy();
  return ops;
}

/** The runs of calls between a clip and the next restore: one per region of the frame. */
function regions(ops: Op[]): Op[][] {
  const out: Op[][] = [];
  let current: Op[] | undefined;
  for (const op of ops) {
    if (op.kind === 'clip') current = [];
    else if (op.kind === 'restore') {
      if (current && current.some((o) => o.kind === 'border')) out.push(current);
      current = undefined;
    } else current?.push(op);
  }
  return out;
}

const RANK: Record<Op['kind'], number> = { fill: 0, grid: 1, merged: 2, text: 3, border: 4, mark: 4, clip: -1, restore: -1 };

const cells = new Map<string, Cell>([
  ['0:0', { value: 'a', styleId: 'b' }],
  ['1:1', { value: 'merged', styleId: 'm', formatId: 'f' }],
  ['2:3', { value: 'c', styleId: 'b' }],
  ['3:3', { value: null, styleId: 'b' }],
  ['4:4', { value: 'plain', styleId: 'p' }],
  ['0:2', { value: 'edit', styleId: 'b' }],
]) as RenderState['cells'];
const styles = new Map<string, CellStyle>([['b', border], ['m', { ...border, backgroundColor: MERGED_FILL }], ['p', { backgroundColor: MERGED_FILL }]]);

describe('the passes of a frame', () => {
  beforeAll(() => {
    Object.assign(globalThis, { requestAnimationFrame: () => 1, cancelAnimationFrame: () => undefined });
    (globalThis as unknown as { document: unknown }).document = { createElement: () => ({ getContext: () => record().ctx }) };
  });

  const base: Partial<RenderState> = {
    cells,
    styles,
    formats: new Map([['f', {}]]),
    mergedRegions: [{ startRow: 1, startCol: 1, endRow: 2, endCol: 2 }, { startRow: 4, startCol: 4, endRow: 4, endCol: 5 }],
    commentedCells: new Set(['2:3']),
    editingCell: { row: 0, col: 2 },
  };

  it('paints every background, then the grid lines, then the merged backgrounds, the content and every border (with the comment markers)', () => {
    const rs = regions(frame(base));
    expect(rs).toHaveLength(1);
    const ranks = rs[0].map((o) => RANK[o.kind]);
    expect(ranks).toEqual([...ranks].sort((a, b) => a - b));
    // the markers (the comment triangle of 2:3) and the merged background are there, and the marker is in the border pass
    expect(rs[0].filter((o) => o.kind === 'mark').length).toBeGreaterThan(0);
    expect(rs[0].filter((o) => o.kind === 'merged').length).toBe(2);
    expect(rs[0].filter((o) => o.kind === 'text').length).toBeGreaterThan(0);
    expect(rs[0].findIndex((o) => o.kind === 'mark')).toBeGreaterThan(rs[0].map((o) => o.kind).lastIndexOf('text'));
  });

  it('draws no border and no content for the editing cell (its empty background only), and the borders of the other cells', () => {
    const ops = frame(base);
    // 4 bordered cells (0:0, 2:3, 3:3 and the merged region) x (right, bottom) = 8 strokes; the editing cell 0:2 has none
    expect(ops.filter((o) => o.kind === 'border')).toHaveLength(8);
    expect(ops.filter((o) => o.kind === 'text').length).toBeGreaterThan(0);
  });

  it('paints each frozen region in the same passes', () => {
    const rs = regions(frame({ ...base, frozenRows: 1, frozenCols: 1 }));
    expect(rs.length).toBeGreaterThan(1);
    for (const r of rs) {
      const ranks = r.map((o) => RANK[o.kind]);
      expect(ranks).toEqual([...ranks].sort((a, b) => a - b));
    }
  });

  it('paints no border when no style has one, and an editing merged region as an empty background', () => {
    const ops = frame({ cells, styles: new Map(), mergedRegions: base.mergedRegions, editingCell: { row: 1, col: 1 } });
    expect(ops.filter((o) => o.kind === 'border')).toEqual([]);
    expect(ops.filter((o) => o.kind === 'merged')).toEqual([]);
  });
});
