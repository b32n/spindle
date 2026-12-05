import { MAX_HEIR_ENTRIES, MAX_HEIR_LINES, cornerIds, heirKey, heirsForDelete, resolveLine, sanitizeHeirs, sanitizeLineHeirs, type KeptHeirs, type LineAccess } from './kept-heirs';
import type { OpaqueAnchorData, OpaqueRefData } from './opaque-refs';

// Lines of a sheet as an array of ids (`L0`, `L1`...): what a delete is given, and what the order maps hold after it.
const sheet = (ids: Array<string | undefined>): LineAccess & { made: string[] } => {
  const made: string[] = [];
  return {
    made,
    size: ids.length,
    idAt: (i) => ids[i],
    ensure: (i) => {
      if (ids[i] === undefined) {
        ids[i] = `N${i}`;
        made.push(`N${i}`);
      }
      return ids[i] as string;
    },
    indexOf: (id) => {
      const i = ids.indexOf(id);
      return i < 0 ? undefined : i;
    },
  };
};
const lines = (n: number): string[] => Array.from({ length: n }, (_, i) => `L${i}`);

describe('heirKey and the sanitizing of heirs', () => {
  it('keys a row r: and a column c:', () => {
    expect(heirKey('row', 'x')).toBe('r:x');
    expect(heirKey('col', 'x')).toBe('c:x');
  });

  it('rebuilds the heirs of one corner: only ids, at most MAX_HEIR_LINES a side, nothing for a value that is none', () => {
    expect(sanitizeLineHeirs({ a: ['x', 'y'], b: ['z'], extra: 1 })).toEqual({ a: ['x', 'y'], b: ['z'] });
    expect(sanitizeLineHeirs({ a: lines(20) })?.a).toHaveLength(MAX_HEIR_LINES);
    expect(sanitizeLineHeirs({ a: ['', 3, '__proto__', 'x'.repeat(65), 'ok'] })).toEqual({ a: ['ok'] });
    expect(sanitizeLineHeirs({ b: ['z'] })).toEqual({ b: ['z'] });
    for (const bad of [undefined, null, 5, 'x', [], {}, { a: 'x' }, { a: [], b: [1] }]) expect(sanitizeLineHeirs(bad)).toBeUndefined();
  });

  it('rebuilds the heirs of a sheet from entries: well-formed keys and lists only, bounded', () => {
    const out = sanitizeHeirs([['r:x', { a: ['y'] }], ['c:z', { b: ['w'] }], ['q:x', { a: ['y'] }], ['r:', { a: ['y'] }], [5, {}], ['r:v', 'no'], 'no', ['r:__proto__', { a: ['y'] }]]);
    expect([...(out as KeptHeirs)]).toEqual([['r:x', { a: ['y'] }], ['c:z', { b: ['w'] }]]);
    expect(sanitizeHeirs([['q:x', { a: ['y'] }]])).toBeUndefined();
    expect(sanitizeHeirs('no')).toBeUndefined();
    const many = Array.from({ length: MAX_HEIR_ENTRIES + 5 }, (_, i) => [`r:${i}`, { a: ['y'] }]);
    expect(sanitizeHeirs(many)?.size).toBe(MAX_HEIR_ENTRIES);
  });
});

describe('resolveLine', () => {
  const ids = ['A', 'B', 'C', 'D', 'E'];
  const indexOf = (gone: string[]) => (id: string): number | undefined => (gone.includes(id) ? undefined : ids.indexOf(id) < 0 ? undefined : ids.indexOf(id));
  const heirs = (entries: Array<[string, { a?: string[]; b?: string[] }]>): KeptHeirs => new Map(entries);

  it('a line that stays is where it is; a gone one is the first heir toward the side that stays, nearest first', () => {
    const h = heirs([['c:B', { a: ['C', 'D'], b: ['A'] }]]);
    expect(resolveLine(h, 'col', 'B', 'after', indexOf([]))).toBe(1);
    expect(resolveLine(h, 'col', 'B', 'after', indexOf(['B']))).toBe(2);
    expect(resolveLine(h, 'col', 'B', 'after', indexOf(['B', 'C']))).toBe(3);
    expect(resolveLine(h, 'col', 'B', 'before', indexOf(['B']))).toBe(0);
  });

  it('follows the heirs of an heir that is gone too, and gives up when nothing stays, there are no heirs, or the heirs loop', () => {
    const h = heirs([['c:B', { a: ['C'] }], ['c:C', { a: ['D'] }], ['c:D', { a: ['B'] }]]);
    expect(resolveLine(h, 'col', 'B', 'after', indexOf(['B', 'C']))).toBe(3);
    expect(resolveLine(h, 'col', 'B', 'after', indexOf(['B', 'C', 'D']))).toBeUndefined();
    expect(resolveLine(h, 'col', 'B', 'before', indexOf(['B']))).toBeUndefined();
    expect(resolveLine(undefined, 'col', 'B', 'after', indexOf(['B']))).toBeUndefined();
    // rows and columns do not share keys
    expect(resolveLine(h, 'row', 'B', 'after', indexOf(['B']))).toBeUndefined();
  });

  it('stops after a bounded number of steps', () => {
    const chain = new Map<string, { a: string[] }>();
    for (let i = 0; i < 200; i++) chain.set(`c:G${i}`, { a: [`G${i + 1}`] });
    expect(resolveLine(chain, 'col', 'G0', 'after', () => undefined)).toBeUndefined();
  });
});

describe('cornerIds', () => {
  const ref = (over: Partial<OpaqueRefData>): OpaqueRefData => ({ text: 'x', form: 'range', r1: 'r2', c1: 'c2', r2: 'r5', c2: 'c5', at: [1, 1, 4, 4], ...over });
  const anchor = (...refs: OpaqueRefData[]): OpaqueAnchorData => ({ start: 0, end: 1, refs });

  it('collects the ids at the corners of the ranges on the sheet, of the axis, whatever the text is of; open sides, other sheets and anchors without ranges add none', () => {
    const into = new Set<string>();
    const list = [anchor(ref({}), ref({ sheet: 'T', r1: 'x1' }), ref({ r2: undefined }), ref({ sheet: 'S', r1: 'y1', r2: 'y2' })), { start: 2, end: 3, sheet: 'S' }];
    cornerIds(list, 'S', 'S', 'row', into);
    expect([...into].sort()).toEqual(['r2', 'r5', 'y1', 'y2']);
    const cols = new Set<string>();
    cornerIds(list, 'S', 'S', 'col', cols);
    expect([...cols].sort()).toEqual(['c2', 'c5']);
    const other = new Set<string>();
    cornerIds(list, 'U', 'T', 'row', other);
    expect([...other]).toEqual(['x1', 'r5']);
  });
});

describe('heirsForDelete', () => {
  const corners = (...ids: string[]): ReadonlySet<string> => new Set(ids);

  it('a deleted corner gets the lines after the whole deleted block and the lines before it, nearest first; a line that is no corner gets nothing', () => {
    const l = sheet(lines(12));
    const out = heirsForDelete(undefined, corners('L3', 'L9'), 'col', 3, 4, l);
    expect(out.size).toBe(1);
    expect(out.get('c:L3')).toEqual({ a: ['L7', 'L8', 'L9', 'L10', 'L11'], b: ['L2', 'L1', 'L0'] });
  });

  it('lists at most MAX_HEIR_LINES lines a side, makes ids for lines that have none yet, and leaves a side out when the block is at the edge', () => {
    const ids: Array<string | undefined> = [undefined, 'L1', 'L2', ...Array.from({ length: 30 }, () => undefined)];
    const l = sheet(ids);
    const out = heirsForDelete(undefined, corners('L1'), 'row', 1, 1, l);
    const heirs = out.get('r:L1');
    expect(heirs?.a).toHaveLength(MAX_HEIR_LINES);
    expect(heirs?.a?.[0]).toBe('L2');
    expect(heirs?.b).toEqual(['N0']);
    expect(l.made).toContain('N0');
    const edge = heirsForDelete(undefined, corners('L0'), 'row', 0, 1, sheet(lines(3)));
    expect(edge.get('r:L0')).toEqual({ a: ['L1', 'L2'] });
    const last = heirsForDelete(undefined, corners('L2'), 'row', 2, 1, sheet(lines(3)));
    expect(last.get('r:L2')).toEqual({ b: ['L1', 'L0'] });
    const all = heirsForDelete(undefined, corners('L0'), 'row', 0, 3, sheet(lines(3)));
    expect(all.get('r:L0')).toEqual({});
  });

  it('a delete of lines that have no ids, or with no corner among them and no heirs before, writes nothing', () => {
    expect(heirsForDelete(undefined, corners('Z'), 'row', 0, 2, sheet(lines(5))).size).toBe(0);
    expect(heirsForDelete(undefined, corners('L1'), 'row', 3, 1, sheet([undefined, undefined, undefined, undefined, undefined])).size).toBe(0);
  });

  it('writes no more entries than MAX_HEIR_ENTRIES on a sheet; an entry that is rewritten does not count again', () => {
    const existing: KeptHeirs = new Map();
    for (let i = 0; i < MAX_HEIR_ENTRIES; i++) existing.set(`r:old${i}`, { a: ['q'] });
    expect(heirsForDelete(existing, corners('L1'), 'row', 1, 1, sheet(lines(4))).size).toBe(0);
    // (a corner that already has an entry is rewritten when the table is full; a new one is not, until there is room)
    const full: KeptHeirs = new Map(existing);
    full.set('r:L1', { a: ['L9'] });
    full.delete('r:old0');
    expect([...heirsForDelete(full, corners('L1', 'L2'), 'row', 1, 2, sheet(lines(6))).keys()]).toEqual(['r:L1']);
    full.delete('r:old1');
    expect([...heirsForDelete(full, corners('L1', 'L2'), 'row', 1, 2, sheet(lines(6))).keys()].sort()).toEqual(['r:L1', 'r:L2']);
  });

  it('a corner deleted earlier whose heirs a later delete took some of gets its list again without them and with the lines that follow, so deleting one line after another still finds a line that stays', () => {
    let ids = lines(14);
    let heirs: KeptHeirs | undefined;
    const del = (start: number): void => {
      const out = heirsForDelete(heirs, start === 1 ? corners('L1') : corners(), 'col', start, 1, sheet(ids));
      heirs = new Map([...(heirs ?? []), ...out]);
      ids = [...ids.slice(0, start), ...ids.slice(start + 1)];
    };
    del(1);
    expect(heirs?.get('c:L1')?.a).toEqual(['L2', 'L3', 'L4', 'L5', 'L6', 'L7', 'L8', 'L9']);
    // eleven more lines deleted one at a time, always the one that was next to the corner: only L13 is left after it
    for (let n = 0; n < 11; n++) del(1);
    const indexOf = (id: string): number | undefined => (ids.indexOf(id) < 0 ? undefined : ids.indexOf(id));
    expect(resolveLine(heirs, 'col', 'L1', 'after', indexOf)).toBe(1);
    expect(ids[1]).toBe('L13');
  });

  it('refills a list that lost every line from the edge of the block, extends a list from its farthest line that stays, and refills the before side the same way', () => {
    const ids = lines(20);
    const existing: KeptHeirs = new Map([
      ['c:X', { a: ['L5', 'L6'], b: ['L4', 'L3'] }],
      ['c:Y', { a: ['L2', 'L3'], b: ['L9', 'L8'] }],
      ['c:Z', { a: ['L14'] }],
      ['r:W', { a: ['L5'] }],
    ]);
    const out = heirsForDelete(existing, corners(), 'col', 5, 2, sheet(ids));
    // (X lost both of its after-lines: it starts again after the block; its before-lines stay)
    expect(out.get('c:X')).toEqual({ a: ['L7', 'L8', 'L9', 'L10', 'L11', 'L12', 'L13', 'L14'], b: ['L4', 'L3'] });
    expect(out.has('c:Y')).toBe(false);
    expect(out.has('c:Z')).toBe(false);
    expect(out.has('r:W')).toBe(false);
    const behind: KeptHeirs = new Map([['c:V', { b: ['L6', 'L5', 'L2'] }], ['c:U', { a: ['L5'], b: ['L7'] }]]);
    const back = heirsForDelete(behind, corners(), 'col', 5, 2, sheet(lines(20)));
    expect(back.get('c:V')).toEqual({ b: ['L2', 'L1', 'L0'] });
    // (the farthest line that stays is found whatever the order of the list)
    const order = heirsForDelete(new Map([['c:S', { a: ['L8', 'L7', 'L9', 'L6'], b: ['L4', 'L3', 'L5'] }], ['c:R', { a: ['L7', 'L8', 'L6'], b: ['L3', 'L4', 'L5'] }]]), corners(), 'col', 5, 2, sheet(lines(20)));
    expect(order.get('c:S')?.a?.slice(0, 5)).toEqual(['L8', 'L7', 'L9', 'L10', 'L11']);
    expect(order.get('c:S')?.b).toEqual(['L4', 'L3', 'L2', 'L1', 'L0']);
    expect(order.get('c:R')?.a?.slice(0, 4)).toEqual(['L7', 'L8', 'L9', 'L10']);
    expect(order.get('c:R')?.b).toEqual(['L3', 'L4', 'L2', 'L1', 'L0']);
    // (an heir that is not in the order maps at all is kept in the list, and does not set where the new lines start)
    const unknown = heirsForDelete(new Map([['c:T', { a: ['Q', 'L5'] }]]), corners(), 'col', 5, 2, sheet(lines(20)));
    expect(unknown.get('c:T')?.a).toEqual(['Q', 'L7', 'L8', 'L9', 'L10', 'L11', 'L12', 'L13']);
    expect(back.get('c:U')).toEqual({ a: ['L7', 'L8', 'L9', 'L10', 'L11', 'L12', 'L13', 'L14'], b: ['L7'] });
  });

  it('keeps a list as it is when the sheet has no line left to refill it with', () => {
    const existing: KeptHeirs = new Map([['c:X', { a: ['L2'] }]]);
    expect(heirsForDelete(existing, corners(), 'col', 2, 1, sheet(lines(3))).size).toBe(0);
    const half: KeptHeirs = new Map([['c:X', { a: ['L1', 'L2'] }]]);
    expect(heirsForDelete(half, corners(), 'col', 2, 1, sheet(lines(3))).get('c:X')).toEqual({ a: ['L1'] });
  });
});
