import { CanvasRenderer } from './renderer';
import type { RenderState } from './types';

// Sheet properties the canvas honours (S7), through the real renderer and a recording 2D context: grid lines off, the 1904 date system in
// displayed dates, and the pixel ratio a zoomed sheet is drawn at.

interface Call { name: string; args: unknown[] }

function recording(): { ctx: CanvasRenderingContext2D; calls: Call[] } {
  const calls: Call[] = [];
  const props: Record<string, unknown> = {};
  const ctx = new Proxy(props, {
    get: (t, k: string) => (k in t ? t[k] : (...args: unknown[]) => { calls.push({ name: k, args }); return { width: 10, actualBoundingBoxAscent: 8 }; }),
    set: (t, k: string, v) => { t[k] = v; return true; },
  }) as unknown as CanvasRenderingContext2D;
  return { ctx, calls };
}

function make(dpr = 1) {
  const { ctx, calls } = recording();
  const canvas = { getContext: () => ctx, getBoundingClientRect: () => ({ width: 300, height: 200 }), width: 300, height: 200, style: {} } as unknown as HTMLCanvasElement;
  const renderer = new CanvasRenderer({ canvas, devicePixelRatio: dpr, defaultRowHeight: 20, defaultColWidth: 100, headerHeight: 20, headerWidth: 40 });
  const state = (extra: Partial<RenderState>): RenderState => ({
    cells: new Map([['0:0', { value: 0 }]]) as RenderState['cells'],
    styles: new Map(),
    formats: new Map([['f', { type: 'date', dateFormat: 'YYYY-MM-DD' }]]) as RenderState['formats'],
    rowHeights: new Map(), colWidths: new Map(), rowCount: 3, colCount: 3, selection: null, activeCell: null, editingCell: null, ...extra,
  });
  return { renderer, calls, canvas, state };
}

beforeAll(() => {
  (globalThis as unknown as { requestAnimationFrame: () => number }).requestAnimationFrame = () => 1;
  (globalThis as unknown as { cancelAnimationFrame: () => void }).cancelAnimationFrame = () => undefined;
  (globalThis as unknown as { document: unknown }).document = { createElement: () => ({ getContext: () => recording().ctx }) };
});

const inner = (r: CanvasRenderer) => r as unknown as { renderGridLinesInRegion: (...a: unknown[]) => void };

/** A whole frame through the real renderer: the texts it draws. */
function paintedTexts(renderer: CanvasRenderer, calls: Call[], s: RenderState): string[] {
  renderer.setViewport(0, 0);
  renderer.calculateVisibleRangeForDimensions(3, 3, s.rowHeights, s.colWidths, new Set(), new Set(), 0, 0);
  renderer.setState(s);
  renderer.renderNow();
  return calls.filter((c) => c.name === 'fillText').map((c) => String(c.args[0]));
}

describe('grid lines', () => {
  it('are drawn by default and not when the sheet has them turned off', () => {
    for (const [showGridLines, expected] of [[undefined, true], [true, true], [false, false]] as const) {
      const { renderer, calls, state } = make();
      calls.length = 0;
      inner(renderer).renderGridLinesInRegion(state({ showGridLines }), 0, 2, 0, 2, 0, 0, 'main');
      expect(calls.some((c) => c.name === 'stroke')).toBe(expected);
    }
  });
});

describe('the date system of displayed dates', () => {
  const shown = (dateSystem: 1900 | 1904 | undefined): string[] => {
    const { renderer, calls, state } = make();
    const s = state({ dateSystem });
    s.cells = new Map([['0:0', { value: 0, formatId: 'f' }]]) as RenderState['cells'];
    return paintedTexts(renderer, calls, s);
  };

  it('serial 0 is 1904-01-01 in a 1904 workbook and 1900-01-00 in the 1900 one', () => {
    expect(shown(1904)).toContain('1904-01-01');
    expect(shown(undefined).join()).not.toContain('1904');
    expect(shown(1900).join()).not.toContain('1904');
  });
});

describe('the date system reaches merged regions and cells without a format', () => {
  it('draws a merged region\'s date in the 1904 system', () => {
    const { renderer, calls, state } = make();
    const s = state({ dateSystem: 1904, mergedRegions: [{ startRow: 0, endRow: 0, startCol: 0, endCol: 1 }] });
    s.cells = new Map([['0:0', { value: 0, formatId: 'f' }]]) as RenderState['cells'];
    expect(paintedTexts(renderer, calls, s)).toContain('1904-01-01');
  });

  it('shows a number without a format as it is', () => {
    const { renderer, calls, state } = make();
    const s = state({ dateSystem: 1904 });
    s.cells = new Map([['0:0', { value: 5 }]]) as RenderState['cells'];
    expect(paintedTexts(renderer, calls, s)).toContain('5');
  });
});

describe('setPixelRatio', () => {
  it('changes the backing store of the next resize, and ignores a ratio that is not a positive number', () => {
    const { renderer, canvas } = make(1);
    renderer.setPixelRatio(2.5);
    renderer.resize(100, 50);
    expect([canvas.width, canvas.height]).toEqual([250, 125]);
    for (const bad of [0, -1, NaN, Infinity]) renderer.setPixelRatio(bad);
    renderer.resize(100, 50);
    expect(canvas.width).toBe(250);
  });
});
