import { TextRenderer } from './text-renderer';
import { DEFAULT_THEME } from './types';

// The frame paints every background before any content, so wrapped text that does not fit its cell must be clipped to it (it used to be covered
// by the next cell's background). Only the cells that overflow pay for a clip.

/** A context that records the clip rectangles around each fillText; every character is 10 px wide. */
function recording() {
  const calls: string[] = [];
  const rects: number[][] = [];
  const ctx = {
    font: '',
    fillStyle: '',
    textAlign: '',
    save: () => calls.push('save'),
    restore: () => calls.push('restore'),
    beginPath: () => calls.push('beginPath'),
    rect: (...r: number[]) => {
      rects.push(r);
      calls.push('rect');
    },
    clip: () => calls.push('clip'),
    fillText: (t: string) => calls.push(`text:${t}`),
    measureText: (t: string) => ({ width: t.length * 10, actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2 }),
  } as unknown as CanvasRenderingContext2D;
  return { ctx, calls, rects };
}

describe('wrapped text that does not fit its cell', () => {
  let renderer: TextRenderer;
  beforeAll(() => {
    (globalThis as unknown as { document: unknown }).document = { createElement: () => ({ getContext: () => recording().ctx }) };
  });
  beforeEach(() => {
    renderer = new TextRenderer(DEFAULT_THEME);
  });

  const bounds = { x: 100, y: 40, width: 100, height: 60 };

  it('is clipped to the cell when a word is wider than the cell (a long unbreakable word)', () => {
    const { ctx, calls, rects } = recording();
    renderer.renderWrappedText(ctx, 'a supercalifragilistic b', bounds, {});
    expect(rects).toEqual([[100, 40, 100, 60]]);
    expect(calls.slice(0, 4)).toEqual(['save', 'beginPath', 'rect', 'clip']);
    expect(calls[calls.length - 1]).toBe('restore');
    expect(calls.filter((c) => c.startsWith('text:'))).toContain('text:supercalifragilistic');
  });

  it('is clipped when the first word alone is wider than the cell', () => {
    const { ctx, calls } = recording();
    renderer.renderWrappedText(ctx, 'supercalifragilistic', bounds, {});
    expect(calls).toContain('clip');
  });

  it('is clipped when the wrapped lines are taller than the cell', () => {
    const { ctx, calls } = recording();
    renderer.renderWrappedText(ctx, 'one two three four five six seven eight nine ten', { ...bounds, height: 20 }, {});
    expect(calls).toContain('clip');
    expect(calls[calls.length - 1]).toBe('restore');
  });

  it('is clipped when the lines run above the cell (bottom aligned text taller than the cell)', () => {
    const { ctx, calls } = recording();
    renderer.renderWrappedText(ctx, 'one two three four five six seven eight nine ten', { ...bounds, height: 20 }, { verticalAlign: 'bottom' });
    expect(calls).toContain('clip');
  });

  it('is not clipped, and draws every line, when it fits (no save, clip or restore)', () => {
    const { ctx, calls } = recording();
    renderer.renderWrappedText(ctx, 'abc def ghi', bounds, {});
    expect(calls.filter((c) => !c.startsWith('text:'))).toEqual([]);
    expect(calls.filter((c) => c.startsWith('text:')).length).toBeGreaterThan(0);
  });

  it('is not clipped when a word fits the cell exactly after a wrap', () => {
    const { ctx, calls } = recording();
    // 92 px available: "aaaa bbbb" is 90 px (fits), the next word of 9 characters is 90 px alone: fits too
    renderer.renderWrappedText(ctx, 'aaaa bbbb ccccccccc', { x: 0, y: 0, width: 100, height: 60 }, {});
    expect(calls).not.toContain('clip');
  });
});
