import React from 'react';
import type { ResolvedObject, Sheet, SheetObject } from '@b32nio/spindle-sheets-core';
import { findAll, mockHooks, reset, settle, textOf, type MiniElement } from './miniReact';

jest.mock('react', () => {
  const actual = jest.requireActual('react');
  // eslint-disable-next-line @typescript-eslint/no-require-imports
  const merged = { ...actual, ...require('./miniReact').mockHooks };
  return { __esModule: true, ...merged, default: merged };
});

import { ObjectOverlay, type ObjectOverlayProps } from './ObjectOverlay';
import { MAX_PLACED } from './objectLayout';

beforeAll(() => void mockHooks);
afterEach(() => reset());

const HASH = 'b'.repeat(64);
const be32 = (n: number): number[] => [(n >>> 24) & 255, (n >>> 16) & 255, (n >>> 8) & 255, n & 255];
const PNG = Uint8Array.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, ...be32(13), 0x49, 0x48, 0x44, 0x52, ...be32(2), ...be32(2), 8, 6, 0, 0, 0, 0, 0, 0, 0]);
const SVG = new TextEncoder().encode('<svg xmlns="http://www.w3.org/2000/svg"><script>window.__ran = true;</script></svg>');

const obj = (over: Partial<SheetObject>): SheetObject => ({ id: 'o1', kind: 'shape', anchor: { type: 'twoCell' }, partRefs: [], drawing: 'd', spans: {}, ...over });
const at = (row: number, col: number, o: Partial<SheetObject>): ResolvedObject => ({ object: obj(o), from: { row, col, rowOff: 0, colOff: 0 }, to: { row: row + 2, col: col + 2, rowOff: 0, colOff: 0 } });

function props(resolved: ResolvedObject[], over: Partial<ObjectOverlayProps> = {}): ObjectOverlayProps {
  const sheet = { getResolvedObjects: () => resolved, getFrozenRows: () => 0, getFrozenCols: () => 0, getRowHeight: () => 20, getColWidth: () => 100, isRowHidden: () => false, isColHidden: () => false } as unknown as Sheet;
  return { sheet, getPart: (hash) => (hash === HASH ? PNG : hash === 'c'.repeat(64) ? SVG : undefined), scrollTop: 0, scrollLeft: 0, headerWidth: 50, headerHeight: 24, width: 850, height: 424, ...over };
}
const render = (p: ObjectOverlayProps) => settle(<ObjectOverlay {...p} />);
const objects = (tree: unknown) => findAll(tree, (el) => el.props['data-testid'] === 'grid-object') as MiniElement[];

describe('ObjectOverlay', () => {
  it('is nothing for a sheet without objects', () => {
    expect(render(props([]))).toBeNull();
  });

  it('is a labelled group over the cells, with no pointer events and nothing to focus, so the grid is used as it was', () => {
    const tree = render(props([at(1, 1, {})]));
    const group = findAll(tree, (el) => el.props['data-testid'] === 'grid-objects')[0];
    expect(group.props.role).toBe('group');
    expect(group.props['aria-label']).toBe('Objects on the sheet');
    const style = group.props.style as Record<string, unknown>;
    expect(style).toMatchObject({ position: 'absolute', top: 24, left: 50, width: 800, height: 400, pointerEvents: 'none' });
    for (const el of findAll(tree, () => true)) {
      expect(el.props.tabIndex).toBeUndefined();
      expect(el.props.onClick).toBeUndefined();
      expect(el.props.onKeyDown).toBeUndefined();
    }
  });

  it('draws a picture as an image element with the alternative text of the file and a data URL (never markup), and a cropped one inside a box that clips it', () => {
    const picture = at(1, 1, { id: 'p', kind: 'image', alt: 'A red square', partRefs: [{ name: 'a.png', hash: HASH }], image: { format: 'png', shown: true }, crop: { l: 0.1, t: 0, r: 0.1, b: 0 } });
    const svg = at(5, 1, { id: 's', kind: 'image', alt: 'Hostile', partRefs: [{ name: 'b.svg', hash: 'c'.repeat(64) }], image: { format: 'svg', shown: true } });
    const tree = render(props([picture, svg]));
    const imgs = findAll(tree, (el) => el.type === 'img') as MiniElement[];
    expect(imgs.map((i) => i.props.alt)).toEqual(['A red square', 'Hostile']);
    expect(imgs[0].props.src).toMatch(/^data:image\/png;base64,/);
    expect(imgs[1].props.src).toMatch(/^data:image\/svg\+xml;base64,/);
    expect((imgs[0].props.style as Record<string, string>).position).toBe('absolute');
    expect(imgs[0].props.draggable).toBe(false);
    // nothing in the page holds the markup of the SVG
    expect(JSON.stringify(tree)).not.toContain('<script');
    expect(findAll(tree, (el) => 'dangerouslySetInnerHTML' in el.props)).toEqual([]);
    expect(objects(tree).map((el) => (el.props.style as Record<string, unknown>).overflow)).toEqual(['hidden', 'hidden']);
  });

  it('draws a chart, a shape and a picture that is not drawn as placeholders whose label is text, with the name or alternative text as a title', () => {
    const tree = render(props([at(1, 1, { id: 'c', kind: 'chart', alt: 'Sales by region' }), at(5, 1, { id: 'sh', kind: 'shape' }), at(9, 1, { id: 'e', kind: 'image', image: { format: 'emf', shown: false } })]));
    const boxes = objects(tree);
    expect(boxes.map((b) => textOf(b))).toEqual(['Chart (kept, not editable)', 'Shape (kept, not editable)', 'Picture (kept, not drawn)']);
    expect(boxes.map((b) => b.props['data-kind'])).toEqual(['chart', 'shape', 'image']);
    expect(boxes[0].props.title).toBe('Sales by region');
    expect(boxes[1].props.title).toBeUndefined();
    expect(findAll(tree, (el) => el.type === 'img')).toEqual([]);
  });

  it('places each object by its cells and the scroll, and tells how many in view it did not draw past the cap, in a status', () => {
    const tree = render(props([at(2, 1, { id: 'a', kind: 'chart' })], { scrollTop: 10, scrollLeft: 20 }));
    expect(objects(tree)[0].props.style).toMatchObject({ left: 80, top: 30, width: 200, height: 40 });
    const many = Array.from({ length: MAX_PLACED + 3 }, (_, i) => at(i % 10, 0, { id: `m${i}` }));
    const big = render(props(many));
    expect(objects(big)).toHaveLength(MAX_PLACED);
    const status = findAll(big, (el) => el.props['data-testid'] === 'grid-objects-omitted')[0];
    expect(status.props.role).toBe('status');
    expect(textOf(status)).toBe('3 more objects in view are not drawn');
    expect(findAll(tree, (el) => el.props['data-testid'] === 'grid-objects-omitted')).toEqual([]);
  });

  it('draws nothing in a view with no area', () => {
    const tree = render(props([at(1, 1, {})], { width: 10, height: 10 }));
    expect(objects(tree)).toEqual([]);
  });
});
