import { CellRenderer, LINK_COLOR, linkTextStyle } from './cell-renderer';
import { TextRenderer } from './text-renderer';
import { DEFAULT_THEME } from './types';
import type { Cell } from '../types';

/** A canvas context that records what is drawn (the colour in force at each text and each stroke). */
function recorder() {
  const calls: Array<[string, ...unknown[]]> = [];
  const state: Record<string, unknown> = { font: '', textAlign: '', fillStyle: '', strokeStyle: '' };
  const ctx = new Proxy(state, {
    get: (t, k: string) =>
      k in t
        ? t[k]
        : (...args: unknown[]) => {
            calls.push([k, ...args, k === 'fillText' ? t.fillStyle : k === 'stroke' ? t.strokeStyle : undefined]);
            return k === 'measureText' ? { width: 10 * String(args[0]).length, actualBoundingBoxAscent: 8 } : undefined;
          },
    set: (t, k: string, v) => {
      t[k] = v;
      return true;
    },
  }) as unknown as CanvasRenderingContext2D;
  return { ctx, calls, named: (n: string) => calls.filter((c) => c[0] === n) };
}

beforeAll(() => {
  (globalThis as unknown as { document: unknown }).document = { createElement: () => ({ getContext: () => recorder().ctx }) };
});

const colorOf = (call: unknown[]): unknown => call[call.length - 1];
const linked = (hyperlink: Cell['hyperlink']): Cell => ({ value: 'click', hyperlink });

describe('linkTextStyle', () => {
  it('gives a link the link colour and an underline', () => {
    expect(linkTextStyle(linked('https://a.example'), {})).toEqual({ color: LINK_COLOR, textDecoration: 'underline' });
    expect(linkTextStyle(linked({ location: 'A1' }), { fontSize: 12 })).toEqual({ fontSize: 12, color: LINK_COLOR, textDecoration: 'underline' });
    expect(linkTextStyle(linked({ url: 'https://a.example', tooltip: 't' }), {})).toMatchObject({ color: LINK_COLOR });
    expect(LINK_COLOR).toBe('#1a73e8');
  });

  it('keeps a colour or a decoration the cell style sets, and fills the other', () => {
    expect(linkTextStyle(linked('https://a.example'), { color: '#ff0000' })).toEqual({ color: '#ff0000', textDecoration: 'underline' });
    expect(linkTextStyle(linked('https://a.example'), { textDecoration: 'line-through' })).toEqual({ color: LINK_COLOR, textDecoration: 'line-through' });
    expect(linkTextStyle(linked('https://a.example'), { textDecoration: 'none' })).toEqual({ color: LINK_COLOR, textDecoration: 'none' });
    expect(linkTextStyle(linked('https://a.example'), { color: '#00ff00', textDecoration: 'none' })).toEqual({ color: '#00ff00', textDecoration: 'none' });
  });

  it('does not change the style it is given', () => {
    const base = { fontSize: 10 };
    linkTextStyle(linked('https://a.example'), base);
    expect(base).toEqual({ fontSize: 10 });
  });

  it('a cell with no link gets the very same object back', () => {
    const base = { color: '#123456' };
    expect(linkTextStyle({ value: 'x' }, base)).toBe(base);
    expect(linkTextStyle({ value: 'x', hyperlink: undefined }, base)).toBe(base);
  });
});

describe('CellRenderer.renderContent of a cell with a link', () => {
  const bounds = { x: 0, y: 0, width: 200, height: 20 };
  const renderer = () => new CellRenderer(DEFAULT_THEME, new TextRenderer(DEFAULT_THEME));

  it('draws the text in the link colour with an underline', () => {
    const { ctx, named } = recorder();
    renderer().renderContent(ctx, linked('https://a.example'), bounds, undefined, undefined);
    expect(named('fillText')).toHaveLength(1);
    expect(named('fillText')[0][named('fillText')[0].length - 1]).toBe(LINK_COLOR);
    expect(named('stroke').length).toBeGreaterThanOrEqual(1);
    expect(named('moveTo').length).toBeGreaterThanOrEqual(1);
  });

  it('an internal link and a link with a tooltip look the same', () => {
    for (const link of [{ location: 'Sheet2!A1' }, { url: 'https://a.example', tooltip: 'tip' }]) {
      const { ctx, named } = recorder();
      renderer().renderContent(ctx, linked(link), bounds, undefined, undefined);
      expect(colorOf(named('fillText')[0])).toBe(LINK_COLOR);
      expect(named('stroke').length).toBeGreaterThanOrEqual(1);
    }
  });

  it('a cell without a link is drawn in the text colour with no underline', () => {
    const { ctx, named } = recorder();
    renderer().renderContent(ctx, { value: 'plain' }, bounds, undefined, undefined);
    expect(colorOf(named('fillText')[0])).toBe(DEFAULT_THEME.cellTextColor);
    expect(named('stroke')).toHaveLength(0);
  });

  it('the cell style colour wins over the link colour; the underline stays', () => {
    const { ctx, named } = recorder();
    renderer().renderContent(ctx, linked('https://a.example'), bounds, { fontColor: '#ff0000' }, undefined);
    expect(colorOf(named('fillText')[0])).toBe('#ff0000');
    expect(named('stroke').length).toBeGreaterThanOrEqual(1);
  });

  it('a cell style that sets a decoration (none) is not underlined', () => {
    const { ctx, named } = recorder();
    renderer().renderContent(ctx, linked('https://a.example'), bounds, { textDecoration: 'none' }, undefined);
    expect(colorOf(named('fillText')[0])).toBe(LINK_COLOR);
    expect(named('stroke')).toHaveLength(0);
  });

  it('wrapped text of a link is drawn in the link colour too', () => {
    const { ctx, named } = recorder();
    renderer().renderContent(ctx, linked('https://a.example'), bounds, { textWrap: true }, undefined);
    expect(named('fillText').length).toBeGreaterThanOrEqual(1);
    for (const call of named('fillText')) expect(colorOf(call)).toBe(LINK_COLOR);
  });
});
