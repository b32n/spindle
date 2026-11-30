import { CanvasRenderer } from './renderer';
import type { RenderState } from './types';
import { DEFAULT_THEME } from './types';
import type { Cell, CellStyle } from '../types';

// The frame is painted in passes: every background, then the grid lines, then the content, then every border (a thick border straddles the edge
// shared by two cells, so no neighbouring fill or grid line may be painted after it). Asserted from the order of the calls on a recording context.

type Op = { kind: 'fill' | 'merged' | 'grid' | 'text' | 'border' | 'mark' | 'clip' | 'restore'; at: number; color?: string; rect?: number[] };

const GRID = DEFAULT_THEME.gridLineColor;
const BLUE = '#0000ff';
const MERGED_FILL = '#abcdef';

function record(): { ctx: CanvasRenderingContext2D; ops: Op[] } {
  const ops: Op[] = [];
  const state: Record<string, unknown> = { fillStyle: '', strokeStyle: '', lineWidth: 1 };
  const push = (kind: Op['kind'], color?: string, rect?: number[]) => ops.push({ kind, at: ops.length, color, rect });
  const methods: Record<string, (...a: unknown[]) => unknown> = {
    fillRect: (...a) => push(state.fillStyle === MERGED_FILL ? 'merged' : 'fill', state.fillStyle as string, a as number[]),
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

// The merged regions of a frame are resolved once per freeze region, and only those that overlap its visible range.
describe('the merged regions and the item pools of a frame', () => {
  beforeAll(() => {
    Object.assign(globalThis, { requestAnimationFrame: () => 1, cancelAnimationFrame: () => undefined });
    (globalThis as unknown as { document: unknown }).document = { createElement: () => ({ getContext: () => record().ctx }) };
  });

  type Range = { startRow: number; startCol: number; endRow: number; endCol: number };
  const styles2 = new Map<string, CellStyle>([['m', { backgroundColor: MERGED_FILL, borderRight: '3px solid #0000ff' }]]);

  /** Render one frame of a 100x30-cell sheet; return the ops, the bounds lookups and the renderer. */
  function render(merges: Range[], options: { frozen?: number; scrollTop?: number; scrollLeft?: number; width?: number; height?: number; cells?: RenderState['cells']; extra?: Partial<RenderState> } = {}) {
    const { ctx, ops } = record();
    let rect = { width: options.width ?? 300, height: options.height ?? 200 };
    const canvas = { getContext: () => ctx, getBoundingClientRect: () => rect, width: rect.width, height: rect.height, style: {} } as unknown as HTMLCanvasElement;
    const r = new CanvasRenderer({ canvas, devicePixelRatio: 1, defaultRowHeight: 20, defaultColWidth: 60, headerHeight: 20, headerWidth: 40 });
    const frozen = options.frozen ?? 0;
    const spy = jest.spyOn(r, 'getCellBounds');
    const cells = options.cells ?? (new Map(merges.map((m) => [`${m.startRow}:${m.startCol}`, { value: 'm', styleId: 'm' }])) as RenderState['cells']);
    const state = { cells, styles: styles2, formats: new Map(), rowHeights: new Map(), colWidths: new Map(), rowCount: 100, colCount: 30, selection: null, activeCell: null, editingCell: null, mergedRegions: merges, frozenRows: frozen, frozenCols: frozen, ...options.extra } as unknown as RenderState;
    const draw = () => {
      r.setViewport(options.scrollTop ?? 0, options.scrollLeft ?? 0);
      r.calculateVisibleRangeForDimensions(100, 30, state.rowHeights, state.colWidths, new Set(), new Set(), frozen, frozen);
      r.setState(state);
      r.renderNow();
    };
    draw();
    return { ops, spy, r, draw, resize: (w: number, h: number) => { rect = { width: w, height: h }; r.resize(w, h); } };
  }
  const mergedFills = (ops: Op[]) => ops.filter((o) => o.kind === 'merged').length;

  it('looks up the bounds of the merges in view only, however many the sheet has', () => {
    const far: Range[] = [];
    for (let i = 0; i < 2000; i++) far.push({ startRow: 50 + (i % 40), startCol: 10 + (i % 15), endRow: 50 + (i % 40), endCol: 11 + (i % 15) });
    const near: Range = { startRow: 1, startCol: 1, endRow: 2, endCol: 2 };
    const { ops, spy } = render([...far, near]);
    expect(mergedFills(ops)).toBe(1);
    expect(spy).toHaveBeenCalledTimes(2); // the top-left and the bottom-right cell of the one merge in view
  });

  it('draws a merge that is only partly in view, on every side', () => {
    // 300x200 view scrolled 100 px down and 120 px right: rows 5.. and columns 2.. (header 20/40 px): merges that start before and end after the edges
    const { ops } = render([{ startRow: 3, startCol: 3, endRow: 6, endCol: 4 }, { startRow: 3, startCol: 0, endRow: 6, endCol: 2 }, { startRow: 10, startCol: 2, endRow: 20, endCol: 3 }, { startRow: 90, startCol: 3, endRow: 95, endCol: 4 }], { scrollTop: 100, scrollLeft: 120 });
    expect(mergedFills(ops)).toBe(3);
  });

  it('paints a merge that crosses the freeze line in each region it reaches, and nothing for one that scrolled under the frozen rows', () => {
    const crossing = render([{ startRow: 0, startCol: 0, endRow: 2, endCol: 2 }], { frozen: 1 });
    expect(mergedFills(crossing.ops)).toBe(4); // main, left, top and top-left
    // row 2 scrolled up to the frozen row: only the scrolling region has it (it is clipped away there), the frozen top region no longer paints it over the frozen row
    const under = render([{ startRow: 2, startCol: 3, endRow: 2, endCol: 4 }], { frozen: 1, scrollTop: 40 });
    expect(mergedFills(under.ops)).toBe(1);
  });

  it('paints no merged region when the sheet has none, and none whose first or last cell is hidden or that has no size', () => {
    expect(mergedFills(render([]).ops)).toBe(0);
    expect(mergedFills(render([], { extra: { mergedRegions: undefined } }).ops)).toBe(0);
    const merge = { startRow: 1, startCol: 1, endRow: 2, endCol: 2 };
    expect(mergedFills(render([merge]).ops)).toBe(1);
    expect(mergedFills(render([merge], { extra: { hiddenRows: new Set([1]) } }).ops)).toBe(0);
    expect(mergedFills(render([merge], { extra: { hiddenCols: new Set([2]) } }).ops)).toBe(0);
    // a region whose columns are 0 px wide has no area to paint
    expect(mergedFills(render([merge], { extra: { colWidths: new Map([[1, 0], [2, 0]]) } }).ops)).toBe(0);
  });

  it('leaves nothing of a frame in the pools: no cell, style or format is kept, and destroy empties them', () => {
    const { r } = render([{ startRow: 1, startCol: 1, endRow: 2, endCol: 2 }]);
    const pools = r as unknown as { paintItems: Array<{ cell: unknown; style: unknown; format: unknown }>; mergedItems: Array<{ cell: unknown; style: unknown; format: unknown }> };
    expect(pools.paintItems.length).toBeGreaterThan(0);
    expect(pools.mergedItems.length).toBe(1);
    for (const item of [...pools.paintItems, ...pools.mergedItems]) expect([item.cell, item.style, item.format]).toEqual([undefined, undefined, undefined]);
    r.destroy();
    expect(pools.paintItems).toEqual([]);
    expect(pools.mergedItems).toEqual([]);
  });

  it('cuts the pools back when the viewport has stayed much smaller for a second of frames, not for one small frame', () => {
    const merges: Range[] = [];
    for (let i = 0; i < 3000; i++) merges.push({ startRow: i % 100, startCol: 2 * (i % 15), endRow: i % 100, endCol: 2 * (i % 15) + 1 });
    const { r, draw, resize } = render(merges, { width: 1000, height: 1400 });
    const pools = r as unknown as { paintItems: unknown[]; mergedItems: unknown[] };
    const big = pools.paintItems.length;
    const bigMerged = pools.mergedItems.length;
    expect(big).toBeGreaterThan(600);
    expect(bigMerged).toBeGreaterThan(1000);
    resize(1000, 1360); // about the same: nothing is released
    draw();
    expect(pools.paintItems.length).toBeGreaterThan(big / 2);
    resize(100, 60);
    for (let frame = 0; frame < 59; frame++) draw();
    expect(pools.paintItems.length).toBe(big); // 60 frames in a row are needed
    // a frame that needs a big pool again in between starts the count again
    resize(1000, 1400);
    draw();
    resize(100, 60);
    for (let frame = 0; frame < 59; frame++) draw();
    expect(pools.paintItems.length).toBe(big);
    draw();
    expect(pools.paintItems.length).toBeLessThan(40);
    expect(pools.mergedItems.length).toBeLessThan(bigMerged / 4); // about 120 of the 3000 merges reach the small viewport
    // and it grows again when the viewport does
    resize(1000, 1400);
    draw();
    expect(pools.paintItems.length).toBeGreaterThan(600);
  });

  describe('with many merges in view', () => {
    const many = (n: number): Range[] => Array.from({ length: n }, (_, i) => ({ startRow: 2 + (i % 20), startCol: 1 + (i % 6), endRow: 2 + (i % 20) + (i % 3), endCol: 1 + (i % 6) + (i % 2) }));

    it('looks up no bounds one by one, and paints each merge where getCellBounds puts it, whatever the sizes, hidden rows and columns, freeze and scroll', () => {
      const configs: Array<Parameters<typeof render>[1] & { shift?: number }> = [
        {},
        { frozen: 2, shift: 2 }, // merges that start in the frozen rows and columns
        { frozen: 2, shift: 2, scrollTop: 130, scrollLeft: 50 },
        { scrollTop: 90, scrollLeft: 70 },
        { frozen: 2, scrollTop: 130, scrollLeft: 50 },
        { frozen: 1, extra: { rowHeights: new Map([[3, 33.5], [5, 7.25]]), colWidths: new Map([[2, 80.5], [4, 12]]), hiddenRows: new Set([4, 9]), hiddenCols: new Set([3]) }, scrollTop: 41.5, scrollLeft: 3.25 },
        { extra: { hiddenRows: new Set([2, 5]), rowHeights: new Map([[0, 31]]) } },
      ];
      for (const { shift = 0, ...config } of configs) {
        const merges = many(60).map((m) => ({ startRow: m.startRow - shift, endRow: m.endRow - shift, startCol: Math.max(m.startCol - shift, 0), endCol: Math.max(m.endCol - shift, 0) }));
        const options = { width: 700, height: 600, ...config };
        const { ops, spy, r } = render(merges, options);
        spy.mockClear();
        const merged = ops.filter((o) => o.kind === 'merged');
        expect(merged.length).toBeGreaterThan(0);
        // every painted rect is the union of the bounds getCellBounds gives the merge's first and last cell (one of a region's passes)
        const expected = new Set<string>();
        for (const m of merges) {
          const tl = r.getCellBounds(m.startRow, m.startCol);
          const br = r.getCellBounds(m.endRow, m.endCol);
          if (tl && br && br.x + br.width - tl.x > 0 && br.y + br.height - tl.y > 0) expected.add([tl.x, tl.y, br.x + br.width - tl.x, br.y + br.height - tl.y].join(','));
        }
        for (const op of merged) expect(expected).toContain(op.rect?.join(','));
        const painted = new Set(merged.map((o) => o.rect?.join(',')));
        expect(painted.size).toBeGreaterThan(0);
        // and an unfrozen frame of them asks for no bounds at all (a frozen region sees only a few of them: it looks them up one by one)
        const again = render(merges, options);
        if (!config.frozen) expect(again.spy).not.toHaveBeenCalled();
        expect(again.ops.filter((o) => o.kind === 'merged').map((o) => o.rect)).toEqual(merged.map((o) => o.rect));
      }
    });

    it('puts the scrolling indexes where getCellBounds does to the last bit (it adds the frozen extent to the header, not each frozen size)', () => {
      // 20 + 0.3 + 0.6 is not 20 + (0.3 + 0.6) in floating point, nor is 40 + 0.1 + 0.7 the sum of the frozen widths added to 40
      const extra = { rowHeights: new Map([[0, 0.3], [1, 0.6]]), colWidths: new Map([[0, 0.1], [1, 0.7]]) };
      const merges = many(60).map((m) => ({ ...m, startRow: m.startRow + 2, endRow: m.endRow + 2 }));
      const { ops, r } = render(merges, { frozen: 2, width: 700, height: 600, extra });
      const merged = ops.filter((o) => o.kind === 'merged');
      expect(merged.length).toBeGreaterThan(0);
      const expected = new Set<string>();
      for (const m of merges) {
        const tl = r.getCellBounds(m.startRow, m.startCol);
        const br = r.getCellBounds(m.endRow, m.endCol);
        if (tl && br) expected.add([tl.x, tl.y, br.x + br.width - tl.x, br.y + br.height - tl.y].join(','));
      }
      for (const op of merged) expect(expected).toContain(op.rect?.join(','));
    });

    it('does not paint a merge whose first or last cell is hidden or that has no size, as with a few merges', () => {
      const merges = many(30);
      const { ops } = render(merges, { width: 700, height: 600, extra: { hiddenRows: new Set([2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21]) } });
      expect(mergedFills(ops)).toBe(0);
      const cols = render(merges, { width: 700, height: 600, extra: { hiddenCols: new Set([1, 2, 3, 4, 5, 6, 7, 8]) } });
      expect(mergedFills(cols.ops)).toBe(0);
      const flat = render(merges, { width: 700, height: 600, extra: { colWidths: new Map([1, 2, 3, 4, 5, 6, 7, 8].map((c) => [c, 0])) } });
      expect(mergedFills(flat.ops)).toBe(0);
    });

    it('falls back to one lookup per cell for a merge that ends beyond the largest sheet (no table of that length)', () => {
      const merges = [...many(10), { startRow: 3, startCol: 1, endRow: 2_000_000, endCol: 1 }];
      const { ops, spy } = render(merges, { width: 700, height: 600 });
      expect(spy).toHaveBeenCalled();
      expect(mergedFills(ops)).toBeGreaterThan(0);
    });

    it('uses a table only above a few merges in view', () => {
      const view = { width: 700, height: 600 };
      expect(render(many(4), view).spy).toHaveBeenCalledTimes(8);
      expect(render(many(5), view).spy).not.toHaveBeenCalled();
    });
  });

  describe('the cells a merge covers', () => {
    const covered = (r: CanvasRenderer) => (r as unknown as { mergedCellSet: Set<string> }).mergedCellSet;

    it('are the ones a region shows only, so a merge of a million rows or columns costs what its visible part does (and does not throw)', () => {
      const small = render([{ startRow: 0, startCol: 0, endRow: 99, endCol: 20 }], { width: 700, height: 600 });
      const huge = render([{ startRow: 0, startCol: 0, endRow: 1_500_000, endCol: 21 }, { startRow: 2, startCol: 25, endRow: 2, endCol: 5_000_000 }], { width: 700, height: 600 });
      expect(covered(small.r).size).toBeGreaterThan(50);
      expect(covered(huge.r).size).toBe(covered(small.r).size); // the same visible cells
      expect(covered(huge.r).size).toBeLessThan(500);
      expect(mergedFills(huge.ops)).toBeGreaterThan(0);
    });

    it('include the frozen rows and columns and the visible range, and no others', () => {
      const { r } = render([{ startRow: 0, startCol: 0, endRow: 60, endCol: 60 }], { frozen: 2, scrollTop: 400, scrollLeft: 300, width: 300, height: 200 });
      const keys = covered(r);
      expect(keys).toContain('0:0');
      expect(keys).toContain('1:1');
      expect(keys).toContain('1:9'); // frozen row, scrolling column in view
      expect(keys).toContain('22:1'); // scrolling row in view, frozen column
      expect(keys).toContain('25:8'); // the main region
      expect(keys).not.toContain('2:2'); // scrolled away
      expect(keys).not.toContain('50:50');
      const view = r.getViewport();
      for (const key of keys) {
        const [row, col] = key.split(':').map(Number);
        expect(row < 2 || (row >= view.startRow && row < view.endRow)).toBe(true);
        expect(col < 2 || (col >= view.startCol && col < view.endCol)).toBe(true);
      }
    });
  });
});
