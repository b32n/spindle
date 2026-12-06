import React from 'react';
import { WorkbookImpl, type ResolvedObject, type SheetImpl, type SheetObject } from '@b32nio/spindle-sheets-core';
import { findAll, isDirty, mockHooks, reset, settle, textOf, type MiniElement } from './miniReact';

jest.mock('react', () => {
  const actual = jest.requireActual('react');
  // eslint-disable-next-line @typescript-eslint/no-require-imports
  const merged = { ...actual, ...require('./miniReact').mockHooks };
  return { __esModule: true, ...merged, default: merged };
});

import { ObjectOverlay, type ObjectOverlayProps } from './ObjectOverlay';
import { MAX_DRAW_BYTES, MAX_DRAW_TOTAL } from './objectImages';
import { MAX_PLACED } from './objectLayout';

beforeAll(() => void mockHooks);
afterEach(() => reset());

const HASH = 'b'.repeat(64);
const be32 = (n: number): number[] => [(n >>> 24) & 255, (n >>> 16) & 255, (n >>> 8) & 255, n & 255];
const PNG = Uint8Array.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, ...be32(13), 0x49, 0x48, 0x44, 0x52, ...be32(2), ...be32(2), 8, 6, 0, 0, 0, 0, 0, 0, 0]);
const SVG = new TextEncoder().encode('<svg xmlns="http://www.w3.org/2000/svg"><rect width="1" height="1"/></svg>');
const HOSTILE_SVG = new TextEncoder().encode('<svg xmlns="http://www.w3.org/2000/svg"><script>window.__ran = true;</script></svg>');

const obj = (over: Partial<SheetObject>): SheetObject => ({ id: 'o1', kind: 'shape', anchor: { type: 'twoCell' }, partRefs: [], drawing: 'd', spans: {}, ...over });
const at = (row: number, col: number, o: Partial<SheetObject>): ResolvedObject => ({ object: obj(o), from: { row, col, rowOff: 0, colOff: 0 }, to: { row: row + 2, col: col + 2, rowOff: 0, colOff: 0 } });

/** What the overlay takes of a workbook: its kept parts, and the changes it tells of (`emit`). */
function fakeWorkbook(parts: Array<[string, Uint8Array]>) {
  const opaqueParts = new Map(parts.map(([hash, bytes]) => [hash, { name: `xl/media/${hash.slice(0, 4)}`, hash, bytes }]));
  const listeners = new Set<() => void>();
  const workbook = { opaqueParts, date1904: false, getFormatPool: () => new Map(), on: (_event: string, handler: () => void) => (listeners.add(handler), () => listeners.delete(handler)) };
  return { workbook: workbook as unknown as WorkbookImpl, opaqueParts, listeners, emit: () => listeners.forEach((h) => h()) };
}

function props(resolved: ResolvedObject[], over: Partial<ObjectOverlayProps> = {}): ObjectOverlayProps {
  const sheet = { getResolvedObjects: () => resolved, getFrozenRows: () => 0, getFrozenCols: () => 0, getRowHeight: () => 20, getColWidth: () => 100, isRowHidden: () => false, isColHidden: () => false, getFilters: () => new Map() } as unknown as SheetImpl;
  return { sheet, workbook: fakeWorkbook([[HASH, PNG], ['c'.repeat(64), SVG]]).workbook, scrollTop: 0, scrollLeft: 0, headerWidth: 50, headerHeight: 24, width: 850, height: 424, ...over };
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

  it('asks the sheet for the objects with the rows the filters hide (the one set the layout is given too), so an object is where the file will put it', () => {
    const resolved = [at(1, 1, {})];
    const p = props(resolved);
    const asked: unknown[] = [];
    (p.sheet as unknown as { getResolvedObjects: (f?: unknown) => ResolvedObject[] }).getResolvedObjects = (f) => (asked.push(f), resolved);
    render(p);
    expect(asked).toHaveLength(1);
    expect(asked[0]).toBeInstanceOf(Set);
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
    expect(JSON.stringify(tree)).not.toContain('<rect');
    expect(findAll(tree, (el) => 'dangerouslySetInnerHTML' in el.props)).toEqual([]);
    expect(objects(tree).map((el) => (el.props.style as Record<string, unknown>).overflow)).toEqual(['hidden', 'hidden']);
  });

  it('does not draw an SVG that holds a script or another image: it is a placeholder, and the page never holds its markup', () => {
    const HASH_H = '9'.repeat(64);
    const nested = new TextEncoder().encode(`<svg xmlns="http://www.w3.org/2000/svg"><image href="data:image/png;base64,${Buffer.from(PNG).toString('base64')}"/></svg>`);
    const { workbook } = fakeWorkbook([[HASH_H, HOSTILE_SVG], ['8'.repeat(64), nested]]);
    const hostile = at(1, 1, { id: 'h', kind: 'image', alt: 'Hostile', partRefs: [{ name: 'h.svg', hash: HASH_H }], image: { format: 'svg', shown: true } });
    const wrapped = at(5, 1, { id: 'n', kind: 'image', partRefs: [{ name: 'n.svg', hash: '8'.repeat(64) }], image: { format: 'svg', shown: true } });
    const tree = render(props([hostile, wrapped], { workbook }));
    expect(findAll(tree, (el) => el.type === 'img')).toEqual([]);
    expect(objects(tree).map((el) => textOf(el))).toEqual(['Picture (kept, not drawn)', 'Picture (kept, not drawn)']);
    expect(JSON.stringify(tree)).not.toContain('<script');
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

  it('draws a picture again when its part arrives after the objects (a joining peer): the overlay is told by the workbook, and lets go of it when it goes', () => {
    const { workbook, opaqueParts, listeners, emit } = fakeWorkbook([]);
    const LATE = 'e'.repeat(64);
    const picture = at(1, 1, { id: 'p', kind: 'image', alt: 'A red square', partRefs: [{ name: 'a.png', hash: LATE }], image: { format: 'png', shown: true } });
    const p = props([picture], { workbook });
    const before = render(p);
    expect(objects(before).map((el) => textOf(el))).toEqual(['Picture (kept, not drawn)']);
    expect(listeners.size).toBe(1);
    // the part arrives and the workbook says so: the overlay has a change to draw (a repaint is due), and draws the picture
    opaqueParts.set(LATE, { name: 'xl/media/a.png', hash: LATE, bytes: PNG });
    emit();
    expect(isDirty()).toBe(true);
    const after = render(p);
    expect(findAll(after, (el) => el.type === 'img').map((i) => i.props.alt)).toEqual(['A red square']);
    expect(objects(after).map((el) => el.props['data-kind'])).toEqual(['image']);
    reset();
    expect(listeners.size).toBe(0);
  });

  it('draws only as many data URL characters as one view holds: 20,000 objects that name one 16 MiB part give one picture and placeholders for the rest, and a smaller limit can be given', () => {
    const big = new Uint8Array(MAX_DRAW_BYTES);
    big.set(PNG);
    const BIG = 'd'.repeat(64);
    const same = (n: number): ResolvedObject[] => Array.from({ length: n }, (_, i) => at(1, 1, { id: `p${i}`, kind: 'image', partRefs: [{ name: 'a.png', hash: BIG }], image: { format: 'png', shown: true } }));
    const wb = fakeWorkbook([[BIG, big]]).workbook;
    const tree = render(props(same(20_000), { workbook: wb }));
    const drawn = findAll(tree, (el) => el.type === 'img');
    expect(drawn).toHaveLength(1);
    expect(objects(tree)).toHaveLength(MAX_PLACED);
    expect(objects(tree).filter((el) => textOf(el).startsWith('Picture (kept, not drawn: more pictures'))).toHaveLength(MAX_PLACED - 1);
    expect(drawn.reduce((n, i) => n + (i.props.src as string).length, 0)).toBeLessThanOrEqual(MAX_DRAW_TOTAL);
    // the limit is a prop
    const small = render(props(same(3), { workbook: fakeWorkbook([[BIG, PNG]]).workbook, drawLimit: 1 }));
    expect(findAll(small, (el) => el.type === 'img')).toEqual([]);
    expect(objects(small).map((el) => textOf(el))).toEqual(Array(3).fill('Picture (kept, not drawn: more pictures than one view holds)'));
  });

  it('puts an object below a row a filter hides where the grid draws its cells, with a real workbook and filter', () => {
    const wb = new WorkbookImpl('w', 'W');
    const sheet = wb.getSheet();
    wb.setCellValue(undefined, 0, 0, 'H');
    [1, 2, 1, 2].forEach((value, i) => wb.setCellValue(undefined, i + 1, 0, value));
    const corner = (row: number, col: number) => ({ rowId: sheet.ensureRowId(row), colId: sheet.ensureColId(col), rowOff: 0, colOff: 0, row, col });
    sheet.setObjects([obj({ id: 'c', kind: 'chart', anchor: { type: 'twoCell', from: corner(6, 1), to: corner(8, 3) } })]);
    const rowH = sheet.getRowHeight(0);
    const place = () => (objects(render({ ...props([]), sheet, workbook: wb }))[0].props.style as { top: number; height: number });
    expect(place()).toMatchObject({ top: 6 * rowH, height: 2 * rowH });
    // the filter keeps the rows that are 1: rows 2 and 4 are hidden, and the object is two rows higher
    wb.setFilter(0, { column: 0, type: 'text', criteria: { type: 'custom', values: new Set(['1']) } });
    expect(place()).toMatchObject({ top: 4 * rowH, height: 2 * rowH });
    // a hidden row of the sheet counts too, with the filter's
    sheet.hideRow(0);
    expect(place()).toMatchObject({ top: 3 * rowH, height: 2 * rowH });
  });

  it('draws nothing in a view with no area', () => {
    const tree = render(props([at(1, 1, {})], { width: 10, height: 10 }));
    expect(objects(tree)).toEqual([]);
  });
});
