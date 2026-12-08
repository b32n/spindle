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
import { MAX_DRAW_BYTES } from './objectImages';
import { MAX_PLACED } from './objectLayout';
import { SvgRasters } from './svgRaster';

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
const tick = (): Promise<void> => new Promise((r) => setTimeout(r, 0));
/** A rasterizer that gives a bitmap at once (a microtask later), and records what it was asked. */
function bitmaps() {
  const asked: Array<[string, number, number]> = [];
  const rasters = new SvgRasters((src, w, h) => (asked.push([src, w, h]), Promise.resolve(`data:image/png;base64,${asked.length}`)));
  return { rasters, asked };
}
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

  it('draws a picture as an image element with the alternative text of the file and a data URL (never markup), and a cropped one inside a box that clips it; an SVG is the bitmap it is painted into', async () => {
    const picture = at(1, 1, { id: 'p', kind: 'image', alt: 'A red square', partRefs: [{ name: 'a.png', hash: HASH }], image: { format: 'png', shown: true }, crop: { l: 0.1, t: 0, r: 0.1, b: 0 } });
    const svg = at(5, 1, { id: 's', kind: 'image', alt: 'Logo', partRefs: [{ name: 'b.svg', hash: 'c'.repeat(64) }], image: { format: 'svg', shown: true } });
    const { rasters, asked } = bitmaps();
    const p = props([picture, svg], { rasters });
    // (the SVG is a placeholder until its bitmap is made)
    const first = render(p);
    expect(objects(first).map((el) => textOf(el))).toEqual(['', 'Picture (SVG, being drawn): Logo']);
    await tick();
    expect(isDirty()).toBe(true);
    const tree = render(p);
    const imgs = findAll(tree, (el) => el.type === 'img') as MiniElement[];
    expect(imgs.map((i) => i.props.alt)).toEqual(['A red square', 'Logo']);
    expect(imgs[0].props.src).toMatch(/^data:image\/png;base64,/);
    // (a PNG too: the bitmap of the SVG, never the SVG)
    expect(imgs[1].props.src).toBe('data:image/png;base64,1');
    expect(asked).toHaveLength(1);
    expect(asked[0][0]).toMatch(/^data:image\/svg\+xml;base64,/);
    expect(asked[0].slice(1)).toEqual([197, 39]);
    expect((imgs[0].props.style as Record<string, string>).position).toBe('absolute');
    expect(imgs[0].props.draggable).toBe(false);
    // nothing in the page holds the markup of the SVG
    expect(JSON.stringify(tree)).not.toContain('<rect');
    expect(JSON.stringify(tree)).not.toContain('image/svg+xml');
    expect(findAll(tree, (el) => 'dangerouslySetInnerHTML' in el.props)).toEqual([]);
    expect(objects(tree).map((el) => (el.props.style as Record<string, unknown>).overflow)).toEqual(['hidden', 'hidden']);
  });

  it('paints an SVG once: a scroll, a move and a redraw show the bitmap again, a change of size paints once more, and 200 objects that name one part paint it once', async () => {
    const { rasters, asked } = bitmaps();
    const one = (id: string, row: number): ResolvedObject => at(row, 1, { id, kind: 'image', partRefs: [{ name: 'b.svg', hash: 'c'.repeat(64) }], image: { format: 'svg', shown: true } });
    const p = props([one('a', 1)], { rasters });
    render(p);
    await tick();
    render(p);
    expect(asked).toHaveLength(1);
    // scrolled: the object is where the scroll puts it, the same bitmap
    for (const scrollTop of [10, 20, 30, 40]) expect(findAll(render({ ...p, scrollTop }), (el) => el.type === 'img')).toHaveLength(1);
    // moved: another row
    const moved = props([one('a', 3)], { rasters, workbook: p.workbook });
    expect(findAll(render(moved), (el) => el.type === 'img')).toHaveLength(1);
    expect(asked).toHaveLength(1);
    // a bigger box (a bigger bitmap) paints it again, once, and the bitmap of the old size is shown meanwhile
    const wide = { ...one('a', 1), to: { row: 5, col: 5, rowOff: 0, colOff: 0 } };
    const resized = props([wide], { rasters, workbook: p.workbook });
    expect(findAll(render(resized), (el) => el.type === 'img')).toHaveLength(1);
    await tick();
    render(resized);
    expect(asked).toHaveLength(2);
    // 200 objects that name the part, at the size of the first: painted once for all of them (the 44 the budget holds are drawn, the others are placeholders)
    const many = Array.from({ length: 200 }, (_, i) => one(`m${i}`, 1 + (i % 15)));
    const crowd = props(many, { rasters, workbook: p.workbook });
    render(crowd);
    await tick();
    const tree = render(crowd);
    expect(asked.length).toBeLessThanOrEqual(3);
    expect(findAll(tree, (el) => el.type === 'img').length).toBeGreaterThan(0);
  });

  it('paints each of 64 distinct SVGs in view once however often the view is drawn, at one size that fits what the cache holds, and the CPU goes idle (the view budget of pixels counts an SVG as a megapixel, so 64 are the most a view draws)', async () => {
    const hashes = Array.from({ length: 64 }, (_, i) => i.toString(16).padStart(64, '0'));
    const { workbook } = fakeWorkbook(hashes.map((h): [string, Uint8Array] => [h, SVG]));
    const svgs = hashes.map((h, i) => at(1 + (i % 12), 1 + Math.floor(i / 12), { id: `s${i}`, kind: 'image', alt: `S${i}`, partRefs: [{ name: `${i}.svg`, hash: h }], image: { format: 'svg', shown: true } }));
    const asked: Array<[string, number, number]> = [];
    // a cache that holds 64 bitmaps of 12 x 3 px and no more of the 197 x 39 the boxes are
    const rasters = new SvgRasters((src, w, h) => (asked.push([src, w, h]), Promise.resolve(`data:image/png;base64,${asked.length}`)), 64 * 12 * 3 * 4);
    const p = props(svgs, { rasters, workbook });
    let tree = render(p);
    for (let i = 0; i < 100; i++) {
      await tick();
      tree = render(p);
    }
    expect(rasters.painted).toBe(64);
    expect(asked).toHaveLength(64);
    // (one size for all, taken down together: far under the box)
    expect(new Set(asked.map((a) => a.slice(1).join('x'))).size).toBe(1);
    expect(asked[0][1]).toBeLessThan(197);
    expect(findAll(tree, (el) => el.type === 'img')).toHaveLength(64);
    // idle: the redraws after it settled paint nothing more
    for (let i = 0; i < 100; i++) render(p);
    await tick();
    expect(rasters.painted).toBe(64);
  });

  it('tells an SVG over the paint budget as a placeholder with the loss id, and paints nothing for it', async () => {
    const heavy = new TextEncoder().encode(`<svg xmlns="http://www.w3.org/2000/svg">${'<rect width="9" height="9"/>'.repeat(2000)}</svg>`);
    const H = 'f'.repeat(64);
    const { workbook } = fakeWorkbook([[H, heavy]]);
    const { rasters, asked } = bitmaps();
    const big = { ...at(1, 1, { id: 'h', kind: 'image', alt: 'Heavy', partRefs: [{ name: 'h.svg', hash: H }], image: { format: 'svg', shown: true } }), to: { row: 20, col: 6, rowOff: 0, colOff: 0 } };
    const tree = render(props([big], { workbook, rasters }));
    await tick();
    expect(objects(tree).map((el) => textOf(el))).toEqual(['Picture (kept, not drawn: too costly to draw, an SVG over the paint budget of one picture, xlsx.images.svgOverBudget): Heavy']);
    expect(asked).toEqual([]);
  });

  it('gives a picture the alternative text of the file only: one the file did not describe has an empty alt (decorative), never its name', () => {
    const named = at(1, 1, { id: 'n', kind: 'image', name: 'Picture 12', partRefs: [{ name: 'a.png', hash: HASH }], image: { format: 'png', shown: true } });
    const tree = render(props([named]));
    const [img] = findAll(tree, (el) => el.type === 'img') as MiniElement[];
    expect(img.props.alt).toBe('');
    expect(JSON.stringify(tree)).not.toContain('Picture 12');
  });

  it('does not draw an SVG that holds a script or another image: it is a placeholder, and the page never holds its markup', () => {
    const HASH_H = '9'.repeat(64);
    const nested = new TextEncoder().encode(`<svg xmlns="http://www.w3.org/2000/svg"><image href="data:image/png;base64,${Buffer.from(PNG).toString('base64')}"/></svg>`);
    const { workbook } = fakeWorkbook([[HASH_H, HOSTILE_SVG], ['8'.repeat(64), nested]]);
    const hostile = at(1, 1, { id: 'h', kind: 'image', alt: 'Hostile', partRefs: [{ name: 'h.svg', hash: HASH_H }], image: { format: 'svg', shown: true } });
    const wrapped = at(5, 1, { id: 'n', kind: 'image', partRefs: [{ name: 'n.svg', hash: '8'.repeat(64) }], image: { format: 'svg', shown: true } });
    const tree = render(props([hostile, wrapped], { workbook }));
    expect(findAll(tree, (el) => el.type === 'img')).toEqual([]);
    expect(objects(tree).map((el) => textOf(el))).toEqual(['Picture (kept, not drawn: an SVG that loads other content or is too large): Hostile', 'Picture (kept, not drawn: an SVG that loads other content or is too large)']);
    expect(JSON.stringify(tree)).not.toContain('<script');
  });

  it('draws a chart, a shape and a picture that is not drawn as placeholders whose label is text, with the alternative text of the file as text after it (and never the name)', () => {
    const tree = render(props([at(1, 1, { id: 'c', kind: 'chart', alt: 'Sales by region' }), at(5, 1, { id: 'sh', kind: 'shape' }), at(9, 1, { id: 'e', kind: 'image', image: { format: 'emf', shown: false } })]));
    const boxes = objects(tree);
    expect(boxes.map((b) => textOf(b))).toEqual(['Chart (kept, not editable): Sales by region', 'Shape (kept, not editable)', 'Picture (kept, not drawn)']);
    expect(boxes.map((b) => b.props['data-kind'])).toEqual(['chart', 'shape', 'image']);
    expect(boxes.map((b) => b.props.title)).toEqual([undefined, undefined, undefined]);
    expect(findAll(tree, (el) => el.type === 'img')).toEqual([]);
  });

  it('places each object by its cells and the scroll, and tells how many in view it did not draw past the cap, in a status', () => {
    const tree = render(props([at(2, 1, { id: 'a', kind: 'chart' })], { scrollTop: 10, scrollLeft: 20 }));
    expect(objects(tree)[0].props.style).toMatchObject({ left: 80, top: 30, width: 200, height: 40 });
    const many = Array.from({ length: MAX_PLACED + 3 }, (_, i) => at(i % 10, 0, { id: `m${i}` }));
    const big = render(props(many));
    expect(objects(big)).toHaveLength(MAX_PLACED);
    const status = findAll(big, (el) => el.props['data-testid'] === 'grid-objects-omitted')[0];
    // (not a live region: the count changes as the view scrolls, and a screen reader is not told of each change)
    expect(status.props.role).toBeUndefined();
    expect(status.props['aria-live']).toBeUndefined();
    expect(textOf(status)).toBe('3 more objects in view are not drawn');
    expect(findAll(tree, (el) => el.props['data-testid'] === 'grid-objects-omitted')).toEqual([]);
  });

  it('draws a picture again when its part arrives after the objects (a joining peer): the overlay is told by the workbook, and lets go of it when it goes', () => {
    const { workbook, opaqueParts, listeners, emit } = fakeWorkbook([]);
    const LATE = 'e'.repeat(64);
    const picture = at(1, 1, { id: 'p', kind: 'image', alt: 'A red square', partRefs: [{ name: 'a.png', hash: LATE }], image: { format: 'png', shown: true } });
    const p = props([picture], { workbook });
    const before = render(p);
    expect(objects(before).map((el) => textOf(el))).toEqual(['Picture (kept, not drawn): A red square']);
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

  it('charges a picture once however many objects show it, and draws only as many data URL characters as one view holds: 20,000 objects that name one 16 MiB part are all that picture, three different ones give one picture and placeholders, and a smaller limit can be given', () => {
    const big = (n: number): Uint8Array => {
      const b = new Uint8Array(MAX_DRAW_BYTES);
      b.set(PNG);
      b[26] = n;
      return b;
    };
    const BIG = 'd'.repeat(64);
    const same = (n: number): ResolvedObject[] => Array.from({ length: n }, (_, i) => at(1, 1, { id: `p${i}`, kind: 'image', partRefs: [{ name: 'a.png', hash: BIG }], image: { format: 'png', shown: true } }));
    const tree = render(props(same(20_000), { workbook: fakeWorkbook([[BIG, big(0)]]).workbook }));
    const drawn = findAll(tree, (el) => el.type === 'img');
    // (one 16 MiB picture is 22 million characters, in the 33 million of one view: it is paid for once, and every object that shows it draws it)
    expect(drawn).toHaveLength(MAX_PLACED);
    expect(new Set(drawn.map((i) => i.props.src)).size).toBe(1);
    // three different 16 MiB pictures: the first fits, the others are placeholders with their own label
    const hashes = ['1', '2', '3'].map((c) => c.repeat(64));
    const objectsOf = hashes.map((h, i) => at(1 + i * 4, 1, { id: `d${i}`, kind: 'image', partRefs: [{ name: `${i}.png`, hash: h }], image: { format: 'png', shown: true } }));
    const many = render(props(objectsOf, { workbook: fakeWorkbook(hashes.map((h, i): [string, Uint8Array] => [h, big(i + 1)])).workbook }));
    expect(findAll(many, (el) => el.type === 'img')).toHaveLength(1);
    expect(objects(many).filter((el) => textOf(el).startsWith('Picture (kept, not drawn: more pictures than one view holds)'))).toHaveLength(2);
    // the limit is a prop
    const small = render(props(same(3), { workbook: fakeWorkbook([[BIG, PNG]]).workbook, drawLimit: 1 }));
    expect(findAll(small, (el) => el.type === 'img')).toEqual([]);
    expect(objects(small).map((el) => textOf(el))).toEqual(Array(3).fill('Picture (kept, not drawn: more pictures than one view holds)'));
  });

  it('decodes only as many pixels as one view is given: 200 different pictures of 6,000 x 6,000 give as many as the pixel limit holds and placeholders for the rest, and the limit is a prop', () => {
    const png6k = (n: number): Uint8Array => {
      const b = Uint8Array.from(PNG);
      b.set(be32(6000), 16);
      b.set(be32(6000), 20);
      b[26] = n & 255;
      b[27] = n >> 8;
      return b;
    };
    const hash = (n: number): string => `a${n.toString(16)}`.padStart(64, '0');
    const parts = Array.from({ length: 200 }, (_, n): [string, Uint8Array] => [hash(n), png6k(n)]);
    const list = Array.from({ length: 200 }, (_, n) => at(n % 10, 1, { id: `m${n}`, kind: 'image', partRefs: [{ name: `${n}.png`, hash: hash(n) }], image: { format: 'png', shown: true } }));
    const tree = render(props(list, { workbook: fakeWorkbook(parts).workbook }));
    // (36,000,000 pixels each: one is in 64,000,000, the second is not)
    expect(findAll(tree, (el) => el.type === 'img')).toHaveLength(1);
    expect(objects(tree).filter((el) => textOf(el).startsWith('Picture (kept, not drawn: more pixels than one view decodes)'))).toHaveLength(199);
    const roomy = render(props(list.slice(0, 5), { workbook: fakeWorkbook(parts).workbook, pixelLimit: 5 * 36_000_000 }));
    expect(findAll(roomy, (el) => el.type === 'img')).toHaveLength(5);
  });

  it('draws the panes of frozen rows and columns, each its own box that clips what is in it, and an object that spans panes in each of them: a picture that has scrolled does not paint over the frozen cells', () => {
    const spans = at(0, 0, { id: 'w', kind: 'chart', alt: 'Wide' });
    const wide = { ...spans, to: { row: 12, col: 12, rowOff: 0, colOff: 0 } };
    const p = props([wide], { scrollTop: 100, scrollLeft: 300 });
    (p.sheet as unknown as { getFrozenRows: () => number; getFrozenCols: () => number }).getFrozenRows = () => 2;
    (p.sheet as unknown as { getFrozenRows: () => number; getFrozenCols: () => number }).getFrozenCols = () => 1;
    const tree = render(p);
    const panes = findAll(tree, (el) => el.props['data-testid'] === 'grid-objects-pane') as MiniElement[];
    // (frozen: rows 0 and 1, 40 px; column 0, 100 px; the area is 800 x 400)
    expect(panes.map((el) => [el.props['data-pane'], (el.props.style as Record<string, unknown>).left, (el.props.style as Record<string, unknown>).top, (el.props.style as Record<string, unknown>).width, (el.props.style as Record<string, unknown>).height])).toEqual([
      ['corner', 0, 0, 100, 40],
      ['rows', 100, 0, 700, 40],
      ['cols', 0, 40, 100, 360],
      ['body', 100, 40, 700, 360],
    ]);
    for (const el of panes) expect((el.props.style as Record<string, unknown>).overflow).toBe('hidden');
    // each pane holds its part of the one chart, the label as text in each
    expect(objects(tree).map((el) => [el.props['data-pane'], textOf(el)])).toEqual(['corner', 'rows', 'cols', 'body'].map((n) => [n, 'Chart (kept, not editable): Wide']));
    const inBody = objects(tree).find((el) => el.props['data-pane'] === 'body') as MiniElement;
    // (the box is the whole sheet from 0 to 1,200 across and 0 to 240 down; the cells that scroll show it from 400 across and 140 down: 700 wide, the 100 left of it down; and it is the same box in every pane)
    expect(inBody.props.style).toMatchObject({ left: 0, top: 0, width: 700, height: 100 });
    const whole = findAll(inBody, (el) => 'width' in (el.props.style as Record<string, unknown> ?? {}) && (el.props.style as Record<string, unknown>).left === -400) as MiniElement[];
    expect(whole.map((el) => el.props.style)).toEqual([expect.objectContaining({ left: -400, top: -140, width: 1200, height: 240 })]);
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
