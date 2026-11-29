import { TextRenderer } from './text-renderer';
import { CellRenderer } from './cell-renderer';
import { DEFAULT_THEME } from './types';

// The frame paints every background before any content, so single-line text that is still wider (or taller) than its cell after truncation
// must be clipped to the cell (the next cell's background used to cover the spill). Text that fits is never clipped.

/** A context that records the calls in order, with the clip rectangles; every character is 10 px wide. */
function recording() {
  const calls: string[] = [];
  const rects: number[][] = [];
  const ctx = {
    font: '',
    fillStyle: '',
    strokeStyle: '',
    textAlign: '',
    lineWidth: 1,
    save: () => calls.push('save'),
    restore: () => calls.push('restore'),
    beginPath: () => calls.push('beginPath'),
    moveTo: () => calls.push('moveTo'),
    lineTo: () => calls.push('lineTo'),
    closePath: () => calls.push('closePath'),
    fill: () => calls.push('fill'),
    stroke: () => calls.push('stroke'),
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

describe('single-line text that does not fit its cell', () => {
  let renderer: TextRenderer;
  beforeAll(() => {
    (globalThis as unknown as { document: unknown }).document = { createElement: () => ({ getContext: () => recording().ctx }) };
  });
  beforeEach(() => {
    renderer = new TextRenderer(DEFAULT_THEME);
  });

  const cell = { x: 100, y: 40, width: 8, height: 20 };

  it('is clipped to the cell when even the ellipsis plus the padding is wider than it (an 8 px column)', () => {
    const { ctx, calls, rects } = recording();
    renderer.renderText(ctx, 'hello', cell, {});
    expect(rects).toEqual([[100, 40, 8, 20]]);
    expect(calls).toEqual(['save', 'beginPath', 'rect', 'clip', 'text:…', 'restore']);
  });

  it('is clipped for every alignment, so no fragment is drawn outside the cell rect', () => {
    for (const textAlign of ['left', 'center', 'right'] as const) {
      const { ctx, calls, rects } = recording();
      renderer.renderText(ctx, 'hello', cell, { textAlign });
      expect(rects).toEqual([[100, 40, 8, 20]]);
      const first = calls.indexOf('clip');
      const text = calls.findIndex((c) => c.startsWith('text:'));
      expect(first).toBeGreaterThanOrEqual(0);
      expect(text).toBeGreaterThan(first);
      expect(calls.lastIndexOf('restore')).toBeGreaterThan(text);
    }
  });

  it('is clipped, decoration included, and restored after the decoration', () => {
    const { ctx, calls } = recording();
    renderer.renderText(ctx, 'hello', cell, { textDecoration: 'underline' });
    expect(calls[calls.length - 1]).toBe('restore');
    expect(calls.indexOf('stroke')).toBeGreaterThan(calls.indexOf('clip'));
  });

  it('is clipped when the row is lower than a line of text', () => {
    const { ctx, calls } = recording();
    renderer.renderText(ctx, 'ab', { x: 0, y: 0, width: 100, height: 9 }, {});
    expect(calls).toEqual(['save', 'beginPath', 'rect', 'clip', 'text:ab', 'restore']);
  });

  it('is not clipped when the text fits', () => {
    const { ctx, calls } = recording();
    renderer.renderText(ctx, 'abc', { x: 0, y: 0, width: 100, height: 20 }, {});
    expect(calls).toEqual(['text:abc']);
  });

  it('is not clipped when it is truncated to fit (an ellipsis inside the padding)', () => {
    const { ctx, calls } = recording();
    // 60 px cell, 52 px available: "abcd" + ellipsis is 50 px
    renderer.renderText(ctx, 'abcdefghij', { x: 0, y: 0, width: 60, height: 20 }, {});
    expect(calls).toEqual(['text:abcd…']);
  });
});

describe('the comment marker in a cell smaller than the marker', () => {
  const cr = () => new CellRenderer(DEFAULT_THEME, new TextRenderer(DEFAULT_THEME));
  beforeAll(() => {
    (globalThis as unknown as { document: unknown }).document = { createElement: () => ({ getContext: () => recording().ctx }) };
  });

  it('is clipped to a cell narrower than the marker', () => {
    const { ctx, calls, rects } = recording();
    cr().renderCommentIndicator(ctx, { x: 100, y: 40, width: 4, height: 20 });
    expect(rects).toEqual([[100, 40, 4, 20]]);
    expect(calls[0]).toBe('save');
    expect(calls.indexOf('fill')).toBeGreaterThan(calls.indexOf('clip'));
    expect(calls[calls.length - 1]).toBe('restore');
  });

  it('is clipped to a cell lower than the marker', () => {
    const { ctx, calls } = recording();
    cr().renderCommentIndicator(ctx, { x: 100, y: 40, width: 40, height: 3 });
    expect(calls).toContain('clip');
  });

  it('is not clipped in a normal cell', () => {
    const { ctx, calls } = recording();
    cr().renderCommentIndicator(ctx, { x: 100, y: 40, width: 40, height: 20 });
    expect(calls).not.toContain('clip');
    expect(calls).not.toContain('save');
  });
});
