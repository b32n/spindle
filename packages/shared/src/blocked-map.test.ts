import { BLOCKED_MAP_BLOCK, BLOCKED_MAP_THRESHOLD, BlockedMap } from './blocked-map';

const BIG = BLOCKED_MAP_THRESHOLD + 3 * BLOCKED_MAP_BLOCK + 10;

function filled(n: number, map: Map<string, number> = new BlockedMap<number>()): Map<string, number> {
  for (let i = 0; i < n; i++) map.set(`${i}:${i % 7}`, i);
  return map;
}

function same(a: Map<string, number>, b: Map<string, number>): void {
  expect(a.size).toBe(b.size);
  expect([...a]).toEqual([...b]);
  expect([...a.keys()]).toEqual([...b.keys()]);
  expect([...a.values()]).toEqual([...b.values()]);
}

describe('BlockedMap', () => {
  it('is a Map: below the threshold it is one, and keeps the order of a Map', () => {
    const map = new BlockedMap<number>([['a', 1], ['b', 2]]);
    expect(map).toBeInstanceOf(Map);
    map.set('a', 3).set('c', 4);
    map.delete('b');
    expect(map.delete('zz')).toBe(false);
    expect([...map]).toEqual([['a', 3], ['c', 4]]);
    expect(map.get('a')).toBe(3);
    expect(map.has('b')).toBe(false);
    expect(new BlockedMap<number>(null).size).toBe(0);
    expect([...map.keys()]).toEqual(['a', 'c']);
    expect([...map.values()]).toEqual([3, 4]);
  });

  it('splits past the threshold with the same size, lookups and order as a Map', () => {
    const blocked = filled(BIG);
    const plain = filled(BIG, new Map());
    same(blocked, plain);
    expect(blocked.get('5:5')).toBe(5);
    expect(blocked.get('nope')).toBeUndefined();
    expect(blocked.has('7:0')).toBe(true);
    expect(blocked.has('nope')).toBe(false);
    // a key longer than what the hash reads is told by its first characters, and found
    const long = 'rowrowrowrow:columncolumn';
    blocked.set(long, 9);
    plain.set(long, 9);
    expect(blocked.get(long)).toBe(9);
    // a key set again keeps its place and takes the new value, before and after the split
    blocked.set('1:1', -1);
    plain.set('1:1', -1);
    same(blocked, plain);
  });

  it('keeps the order of a Map through deletes and sets again, and a value that is undefined is held', () => {
    const blocked = filled(BIG);
    const plain = filled(BIG, new Map());
    for (const map of [blocked, plain]) {
      map.delete('3:3');
      map.delete('9:2');
      map.set('3:3', 1);
      map.set('undef', undefined as unknown as number);
      map.delete('9:2');
    }
    expect(blocked.has('undef')).toBe(true);
    expect(blocked.get('undef')).toBeUndefined();
    same(blocked, plain);
    expect([...blocked.keys()].slice(-2)).toEqual(['3:3', 'undef']);
  });

  it('visits what an iteration deletes and adds as a Map does, and calls forEach with the map', () => {
    const blocked = filled(BIG);
    const plain = filled(BIG, new Map());
    const seen: string[][] = [[], []];
    [blocked, plain].forEach((map, n) => {
      for (const [key] of map) {
        seen[n].push(key);
        if (seen[n].length === 3) map.delete('10:3');
        if (seen[n].length === 4) map.set('added', 1);
        if (seen[n].length === 5) {
          map.delete('20:6');
          map.set('20:6', 2);
        }
      }
    });
    expect(seen[0]).toEqual(seen[1]);
    same(blocked, plain);
    const calls: unknown[] = [];
    const that = {};
    blocked.forEach(function (this: unknown, value, key, m) {
      if (calls.length === 0) calls.push(this, value, key, m);
    }, that);
    expect(calls[0]).toBe(that);
    expect(calls[3]).toBe(blocked);
  });

  it('lets go of the blocks the walk has taken and deleted, and still walks what is left in order', () => {
    const blocked = filled(BIG) as BlockedMap<number>;
    const taken: string[] = [];
    const cut = BLOCKED_MAP_BLOCK * 2 + 5;
    for (const [key] of blocked) {
      taken.push(key);
      if (taken.length <= cut) blocked.delete(key);
    }
    expect(taken).toHaveLength(BIG);
    expect(blocked.size).toBe(BIG - cut);
    // two whole blocks are gone (the third is a few gone, and stays as it is)
    expect(blocked.keysOf(0)).toBeUndefined();
    expect(blocked.keysOf(1)).toBeUndefined();
    expect(blocked.keysOf(2)).toHaveLength(BLOCKED_MAP_BLOCK);
    expect([...blocked.keys()][0]).toBe(`${cut}:${cut % 7}`);
    expect(blocked.get(`${cut}:${cut % 7}`)).toBe(cut);
  });

  it('packs a block that is half gone, in order, and does not while a walk is under way', () => {
    const blocked = filled(BIG) as BlockedMap<number>;
    const plain = filled(BIG, new Map());
    const dead = (i: number) => i % 3 !== 0 && i < BLOCKED_MAP_BLOCK * 3;
    for (let i = 0; i < BLOCKED_MAP_BLOCK * 3; i++) {
      if (dead(i)) {
        blocked.delete(`${i}:${i % 7}`);
        plain.delete(`${i}:${i % 7}`);
      }
    }
    expect(blocked.keysOf(0)!.length).toBeLessThan(BLOCKED_MAP_BLOCK);
    same(blocked, plain);
    // under a walk the blocks keep their size until it ends
    const under = filled(BIG) as BlockedMap<number>;
    const iterator = under.keys();
    iterator.next();
    for (let i = 0; i < BLOCKED_MAP_BLOCK; i++) if (i % 3 !== 0) under.delete(`${i}:${i % 7}`);
    expect(under.keysOf(0)).toHaveLength(BLOCKED_MAP_BLOCK);
    iterator.return!();
    expect(under.keysOf(0)!.length).toBeLessThan(BLOCKED_MAP_BLOCK);
    expect(under.get('3:3')).toBe(3);
    expect(under.get('4:4')).toBeUndefined();
  });

  it('counts a walk from its first step to its end, and an iterator that never took a step, or was ended twice, counts for nothing', () => {
    const blocked = filled(BIG) as BlockedMap<number>;
    const walks = () => (blocked as unknown as { walks: number }).walks;
    const idle = blocked.values();
    expect(walks()).toBe(0);
    idle.return!();
    expect(idle.next().done).toBe(true);
    expect(walks()).toBe(0);
    const it = blocked.entries();
    expect(it[Symbol.iterator]()).toBe(it);
    it.next();
    expect(walks()).toBe(1);
    it.return!();
    it.return!();
    expect(walks()).toBe(0);
    expect(it.next().done).toBe(true);
    // a walk to its end counts out by itself
    for (const _ of blocked) break;
    expect(walks()).toBe(0);
    expect([...blocked.values()]).toHaveLength(blocked.size);
    expect(walks()).toBe(0);
  });

  it('walks past a block that is let go while another walk is under way', () => {
    const blocked = filled(BIG);
    let inner: string[] = [];
    let n = 0;
    for (const [key] of blocked) {
      blocked.delete(key);
      if (++n === BLOCKED_MAP_BLOCK + 2) inner = [...blocked.keys()];
    }
    expect(n).toBe(BIG);
    expect(inner).toHaveLength(BIG - (BLOCKED_MAP_BLOCK + 2));
    expect(blocked.size).toBe(0);
  });

  it('keeps a block that has only gone keys at its end (the one entries are added to), and adds to it', () => {
    const blocked = filled(BLOCKED_MAP_THRESHOLD + 1) as BlockedMap<number>;
    const last = blocked.blockCount() - 1;
    for (let i = 0; i <= BLOCKED_MAP_THRESHOLD; i++) blocked.delete(`${i}:${i % 7}`);
    expect(blocked.size).toBe(0);
    expect(blocked.keysOf(last)).toBeDefined();
    blocked.set('x', 1).set('y', 2);
    expect([...blocked]).toEqual([['x', 1], ['y', 2]]);
  });

  it('is empty after clear and can fill and split again', () => {
    const blocked = filled(BIG);
    blocked.clear();
    expect(blocked.size).toBe(0);
    expect([...blocked]).toEqual([]);
    expect(blocked.has('1:1')).toBe(false);
    same(filled(BIG, blocked), filled(BIG, new Map()));
  });

  it('agrees with a Map over a long run of random operations', () => {
    let seed = 12345;
    const next = (n: number) => {
      seed = (Math.imul(seed, 1103515245) + 12345) & 0x7fffffff;
      return seed % n;
    };
    const blocked = filled(BIG);
    const plain = filled(BIG, new Map());
    for (let step = 0; step < 30000; step++) {
      const key = `${next(BIG + 2000)}:${next(7)}`;
      const op = next(10);
      for (const map of [blocked, plain]) {
        if (op < 5) map.delete(key);
        else map.set(key, step);
      }
      if (step % 7000 === 0) same(blocked, plain);
    }
    same(blocked, plain);
    for (const key of [...plain.keys()]) {
      expect(blocked.get(key)).toBe(plain.get(key));
    }
  });

  describe('an iteration that is under way while the map changes (as the iterator of a Map does)', () => {
    it('goes on over the entries added past the threshold during it (every key, none twice)', () => {
      for (const pick of ['keys', 'values', 'entries', 'iterator', 'forEach'] as const) {
        const blocked = filled(BLOCKED_MAP_THRESHOLD - 2);
        const plain = filled(BLOCKED_MAP_THRESHOLD - 2, new Map());
        const seen: unknown[][] = [[], []];
        [blocked, plain].forEach((map, n) => {
          const visit = (x: unknown) => {
            seen[n].push(x);
            if (seen[n].length === 3) for (let i = 0; i < 20; i++) map.set(`add${i}`, -i);
          };
          if (pick === 'forEach') map.forEach((value, key) => visit([key, value]));
          else if (pick === 'iterator') for (const e of map) visit(e);
          else for (const e of map[pick]()) visit(e);
        });
        expect(seen[1]).toHaveLength(BLOCKED_MAP_THRESHOLD + 18);
        expect(seen[0]).toEqual(seen[1]);
        same(blocked, plain);
      }
    });

    it('goes on from the right place when the split comes at the end of the iteration, and from the right one when the walk had not begun', () => {
      const blocked = filled(BLOCKED_MAP_THRESHOLD);
      const plain = filled(BLOCKED_MAP_THRESHOLD, new Map());
      const first = [blocked.keys(), plain.keys()];
      const idle = [blocked.values(), plain.values()];
      const last = [blocked.entries(), plain.entries()];
      for (const map of [blocked, plain]) {
        for (let i = 0; i < BLOCKED_MAP_THRESHOLD - 1; i++) (map === blocked ? last[0] : last[1]).next();
        map.set('past', 1);
      }
      expect([...first[0]]).toEqual([...first[1]]);
      expect([...idle[0]]).toEqual([...idle[1]]);
      // two entries are left of the last walk: the one that was there and the one added past the threshold
      expect([...last[0]]).toEqual([...last[1]]);
      expect(blocked.size).toBe(BLOCKED_MAP_THRESHOLD + 1);
    });

    it('goes on past the end of the last block when the entries it has taken are all there is', () => {
      const blocked = filled(BLOCKED_MAP_THRESHOLD);
      const plain = filled(BLOCKED_MAP_THRESHOLD, new Map());
      const its = [blocked.keys(), plain.keys()];
      for (const it of its) for (let i = 0; i < BLOCKED_MAP_THRESHOLD; i++) it.next();
      for (const map of [blocked, plain]) map.set('past', 1);
      expect([...its[0]]).toEqual(['past']);
      expect([...its[1]]).toEqual(['past']);
    });

    it('does not visit what is deleted during it, across the threshold', () => {
      const blocked = filled(BLOCKED_MAP_THRESHOLD - 2);
      const plain = filled(BLOCKED_MAP_THRESHOLD - 2, new Map());
      const seen: string[][] = [[], []];
      [blocked, plain].forEach((map, n) => {
        for (const [key] of map) {
          seen[n].push(key);
          if (seen[n].length === 2) {
            for (let i = 0; i < 5; i++) map.set(`add${i}`, i);
            // (gone before the walk gets there: one of the old, one of the new, and the one it has just given)
            map.delete('100:2');
            map.delete('add3');
            map.delete(key);
          }
        }
      });
      expect(seen[0]).toEqual(seen[1]);
      expect(seen[0]).not.toContain('100:2');
      expect(seen[0]).not.toContain('add3');
      same(blocked, plain);
    });

    it('ends when the map is cleared, and visits what is added after, as a Map does', () => {
      for (const size of [10, BIG]) {
        const blocked = filled(size);
        const plain = filled(size, new Map());
        const out: string[][] = [[], []];
        [blocked, plain].forEach((map, n) => {
          const it = map.keys();
          out[n].push(it.next().value as string);
          map.clear();
          expect(it.next().done).toBe(true);
          // (an iterator that has not taken a step since the clear goes on with what is added after)
          filled(size, map);
          const again = map.keys();
          out[n].push(again.next().value as string);
          map.clear();
          map.set('x', 1).set('y', 2);
          out[n].push(...(again as Iterable<string>));
          out[n].push(...(it as Iterable<string>));
        });
        expect(out[0]).toEqual(out[1]);
        expect(out[1]).toEqual([expect.any(String), expect.any(String), 'x', 'y']);
      }
    });

    it('goes on over what is added after a clear, past the threshold again', () => {
      const blocked = filled(BIG);
      const plain = filled(BIG, new Map());
      const its = [blocked.keys(), plain.keys()];
      for (const it of its) it.next();
      for (const map of [blocked, plain]) {
        map.clear();
        filled(BIG, map);
      }
      const rest = its.map((it) => [...it]);
      expect(rest[0]).toEqual(rest[1]);
      expect(rest[0]).toHaveLength(BIG);
      same(blocked, plain);
    });

    it('clear, then add, then split during a walk that began on the Map (the clear first, the split after)', () => {
      const blocked = filled(10);
      const plain = filled(10, new Map());
      const its = [blocked.keys(), plain.keys()];
      for (const it of its) it.next();
      for (const map of [blocked, plain]) {
        map.clear();
        filled(BLOCKED_MAP_THRESHOLD + 5, map);
      }
      const rest = its.map((it) => [...it]);
      expect(rest[0]).toEqual(rest[1]);
      expect(rest[0]).toHaveLength(BLOCKED_MAP_THRESHOLD + 5);
    });

    it('agrees with a Map over random runs of operations and iterations that interleave them', () => {
      let seed = 987654321;
      const next = (n: number) => {
        seed = (Math.imul(seed, 1103515245) + 12345) & 0x7fffffff;
        return (seed >>> 8) % n;
      };
      const starts = [0, 5, BLOCKED_MAP_THRESHOLD - 3, BLOCKED_MAP_THRESHOLD, BLOCKED_MAP_THRESHOLD + 1, BLOCKED_MAP_BLOCK * 3 - 2];
      for (let trial = 0; trial < 90; trial++) {
        const start = starts[trial % starts.length];
        const blocked = filled(start);
        const plain = filled(start, new Map());
        const pairs: Array<[Iterator<unknown>, Iterator<unknown>]> = [];
        let fresh = start;
        for (let step = 0; step < 400; step++) {
          const op = next(100);
          if (op < 30) {
            // a new key (it goes to the end), a few at a time so that the threshold and the block ends are crossed
            for (let n = 1 + next(40); n > 0; n--) {
              const key = `n${fresh++}`;
              blocked.set(key, step);
              plain.set(key, step);
            }
          } else if (op < 40) {
            const key = `${next(start + 20)}:${next(7)}`;
            blocked.set(key, step);
            plain.set(key, step);
          } else if (op < 60) {
            for (let n = 1 + next(30); n > 0; n--) {
              const key = next(2) === 0 ? `${next(start + 20)}:${next(7)}` : `n${next(fresh + 1)}`;
              expect(blocked.delete(key)).toBe(plain.delete(key));
            }
          } else if (op < 62) {
            blocked.clear();
            plain.clear();
          } else if (op < 70 && pairs.length < 4) {
            const kind = next(4);
            pairs.push(kind === 0 ? [blocked.keys(), plain.keys()] : kind === 1 ? [blocked.values(), plain.values()] : kind === 2 ? [blocked.entries(), plain.entries()] : [blocked[Symbol.iterator](), plain[Symbol.iterator]()]);
          } else if (pairs.length > 0) {
            const at = next(pairs.length);
            for (let n = 1 + next(500); n > 0; n--) {
              const a = pairs[at][0].next();
              const b = pairs[at][1].next();
              expect(a).toEqual(b);
              if (a.done) {
                pairs.splice(at, 1);
                break;
              }
            }
          }
          expect(blocked.size).toBe(plain.size);
        }
        for (const [a, b] of pairs) expect([...(a as unknown as Iterable<unknown>)]).toEqual([...(b as unknown as Iterable<unknown>)]);
        same(blocked, plain);
      }
    });
  });
});
