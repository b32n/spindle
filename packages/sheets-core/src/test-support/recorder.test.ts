import { recorder } from './recorder';

// The recording 2D context the renderer tests read: every call with its arguments, every property set, text measured by a fixed width.

describe('recorder', () => {
  it('records calls (numbers rounded to a thousandth, strings quoted, arrays by element, others as they are) and sets (a string without its quotes), and gives back what was set', () => {
    const { ctx, log } = recorder();
    ctx.fillRect(1.23456, 2, 3, 4);
    ctx.setLineDash([1, 2]);
    ctx.fillText('a b', 0, 0);
    (ctx as unknown as { custom(a: unknown, b: unknown): void }).custom(null, undefined);
    ctx.fillStyle = '#ff0000';
    ctx.globalAlpha = 0.5;
    expect(ctx.fillStyle).toBe('#ff0000');
    expect(ctx.globalAlpha).toBe(0.5);
    expect(log).toEqual(['fillRect(1.235,2,3,4)', 'setLineDash([1,2])', 'fillText("a b",0,0)', 'custom(null,undefined)', 'fillStyle=#ff0000', 'globalAlpha=0.5']);
  });

  it('measures a text as six per character, with a fixed ascent and descent', () => {
    const { ctx, log } = recorder();
    expect(ctx.measureText('abcd')).toEqual({ width: 24, actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2 });
    expect(log).toEqual([]);
  });
});
