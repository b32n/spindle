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

  it('packs a block that is half gone, in order, and an iteration that is in it goes on from the entry it was at', () => {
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
    // under a walk the blocks are packed all the same, and the walk finds its place again
    const under = filled(BIG) as BlockedMap<number>;
    const reference = filled(BIG, new Map());
    const its = [under.keys(), reference.keys()];
    const taken: string[][] = [[], []];
    for (let n = 0; n < 5; n++) its.forEach((it, i) => taken[i].push(it.next().value as string));
    for (const map of [under, reference]) for (let i = 0; i < BLOCKED_MAP_BLOCK; i++) if (i % 3 !== 0) map.delete(`${i}:${i % 7}`);
    expect(under.keysOf(0)!.length).toBeLessThan(BLOCKED_MAP_BLOCK);
    its.forEach((it, i) => taken[i].push(...(it as Iterable<string>)));
    expect(taken[0]).toEqual(taken[1]);
    expect(under.get('3:3')).toBe(3);
    expect(under.get('4:4')).toBeUndefined();
  });

  it('follows its entry through more than one packing, and finds the entries that are added after it in the last block', () => {
    for (const kind of ['keys', 'values', 'entries'] as const) {
      const blocked = filled(BIG) as BlockedMap<number>;
      const plain = filled(BIG, new Map());
      const its = [blocked[kind](), plain[kind]()] as Array<Iterator<unknown>>;
      const out: unknown[][] = [[], []];
      for (let n = 0; n < 1000; n++) its.forEach((it, i) => out[i].push(it.next().value));
      for (const map of [blocked, plain]) {
        // a packing of the block the walk is in, then a second one, then an entry added to the last block
        for (let i = 0; i < 2100; i++) map.delete(`${i}:${i % 7}`);
        for (let i = 2100; i < 3200; i++) map.delete(`${i}:${i % 7}`);
        map.set('late', 1);
      }
      expect(blocked.packs).toBeGreaterThan(1);
      its.forEach((it, i) => out[i].push(...(it as unknown as Iterable<unknown>)));
      expect(out[0]).toEqual(out[1]);
      same(blocked, plain);
    }
  });

  it('packs after most of the entries are deleted although an iterator that was started is alive, above the threshold', () => {
    const blocked = filled(20000) as BlockedMap<number>;
    const plain = filled(20000, new Map());
    // (started, taken a step, and never finished: as the code that stops at the first entry it wants does)
    const abandoned = [blocked.entries(), blocked.keys(), blocked.values()];
    for (const it of abandoned) it.next();
    const kept = (i: number) => i % 10 === 0;
    for (let i = 0; i < 20000; i++) {
      if (!kept(i)) {
        blocked.delete(`${i}:${i % 7}`);
        plain.delete(`${i}:${i % 7}`);
      }
    }
    const sizes = Array.from({ length: blocked.blockCount() }, (_, b) => blocked.keysOf(b)?.length ?? 0);
    expect(sizes.every((n) => n <= BLOCKED_MAP_BLOCK / 8 + 1)).toBe(true);
    same(blocked, plain);
    // and the iterators that were left go on with what is there
    expect([...(abandoned[1] as Iterable<string>)]).toEqual([...plain.keys()].slice(1));
  });

  it('keeps nothing about iterators that were started and never finished, below the threshold and above', () => {
    // (what the map holds in its own fields, as sizes: a registry of the iterators would grow with them)
    const held = (map: BlockedMap<number>) =>
      Object.values(map).reduce((n: number, field) => n + (field instanceof Set || field instanceof Map ? field.size : Array.isArray(field) ? field.length : 0), 0);
    const small = filled(100) as BlockedMap<number>;
    const before = held(small);
    for (let i = 0; i < 200000; i++) small.keys().next();
    expect(held(small)).toBe(before);
    // the split with such iterators about is no slower for them, and they go on with what is there
    const some = [small.keys(), small.entries()];
    for (const it of some) it.next();
    filled(BLOCKED_MAP_THRESHOLD + 10, small);
    expect(small.size).toBe(BLOCKED_MAP_THRESHOLD + 10);
    expect([...some[0]]).toHaveLength(BLOCKED_MAP_THRESHOLD + 9);
    const big = filled(BIG) as BlockedMap<number>;
    const bigBefore = held(big);
    for (let i = 0; i < 100000; i++) big.values().next();
    expect(held(big)).toBe(bigBefore);
  });

  it('splits at the end of a block (the entries added after the split begin in a block of their own)', () => {
    expect(BLOCKED_MAP_THRESHOLD % BLOCKED_MAP_BLOCK).toBe(0);
    const blocked = filled(BLOCKED_MAP_THRESHOLD) as BlockedMap<number>;
    blocked.set('first-after', 1);
    expect(blocked.tailBlock).toBe(BLOCKED_MAP_THRESHOLD / BLOCKED_MAP_BLOCK);
    expect(blocked.keysOf(blocked.tailBlock)).toEqual(['first-after']);
  });

  it('is done after return, also for an iterator that never took a step, and is its own iterable', () => {
    const blocked = filled(BIG);
    const idle = blocked.values();
    idle.return!();
    expect(idle.next().done).toBe(true);
    const it = blocked.entries();
    expect(it[Symbol.iterator]()).toBe(it);
    it.next();
    it.return!();
    it.return!();
    expect(it.next().done).toBe(true);
  });

  it('keeps the keys of the Map it split from for the iterations that began on it, and drops them with the entries', () => {
    const blocked = filled(BLOCKED_MAP_THRESHOLD) as BlockedMap<number>;
    const plain = filled(BLOCKED_MAP_THRESHOLD, new Map());
    const its = [blocked.entries(), plain.entries()];
    for (const it of its) it.next();
    for (const map of [blocked, plain]) {
      map.set('past', 1); // splits
      map.set('7:0', -7); // a value set again is the one the iteration gives
      map.delete('9:2'); // gone from the Map the iteration began on
      map.delete('11:4');
      map.set('11:4', 4); // goes to the end
    }
    const rest = its.map((it) => [...(it as Iterable<unknown>)]);
    expect(rest[0]).toEqual(rest[1]);
    expect(rest[0]).toContainEqual(['7:0', -7]);
    same(blocked, plain);
    // the Map keeps no more than keys: the values it had are let go at the split
    expect([...Map.prototype.values.call(blocked)].every((v) => v === undefined)).toBe(true);
    blocked.clear();
    expect(Map.prototype.entries.call(blocked).next().done).toBe(true);
  });

  it('goes on from the place where the entries added after the split begin when the blocks before it are packed', () => {
    const blocked = filled(BLOCKED_MAP_THRESHOLD) as BlockedMap<number>;
    const plain = filled(BLOCKED_MAP_THRESHOLD, new Map());
    const its = [blocked.keys(), plain.keys()];
    for (const it of its) it.next();
    for (const map of [blocked, plain]) {
      map.set('first-after', 1);
      // the last block of the split is more than half gone: it is packed
      for (let i = BLOCKED_MAP_BLOCK; i < BLOCKED_MAP_BLOCK + 3000; i++) map.delete(`${i}:${i % 7}`);
      map.set('second-after', 2);
    }
    expect(blocked.packs).toBeGreaterThan(0);
    const rest = its.map((it) => [...(it as Iterable<string>)]);
    expect(rest[0]).toEqual(rest[1]);
    expect(rest[0].slice(-2)).toEqual(['first-after', 'second-after']);
  });

  describe('getOrInsert and getOrInsertComputed (where the engine has them)', () => {
    const proto = Map.prototype as unknown as Record<string, unknown>;
    /** Runs `body` with the two methods on `Map.prototype` as a simulation of an engine that has them (`present`), or with them taken off one that has. */
    function withEngine(present: boolean, body: () => void): void {
      const names = ['getOrInsert', 'getOrInsertComputed'];
      const saved = names.map((name) => Object.getOwnPropertyDescriptor(Map.prototype, name));
      try {
        for (const name of names) {
          if (present) Object.defineProperty(Map.prototype, name, { value: function () {}, configurable: true, writable: true });
          else delete proto[name];
        }
        body();
      } finally {
        names.forEach((name, i) => {
          if (saved[i]) Object.defineProperty(Map.prototype, name, saved[i]!);
          else delete proto[name];
        });
      }
    }

    it('put the entry where the map looks for it, in order, below the threshold and past it, once', () => {
      withEngine(true, () => {
        for (const size of [10, BIG]) {
          const blocked = filled(size) as BlockedMap<number>;
          const plain = filled(size, new Map());
          expect(blocked.getOrInsert('new', 5)).toBe(5);
          expect(blocked.getOrInsert('new', 6)).toBe(5);
          expect(blocked.getOrInsert('1:1', 6)).toBe(1);
          plain.set('new', 5);
          let calls = 0;
          expect(blocked.getOrInsertComputed('computed', (key) => (calls++, key.length))).toBe(8);
          expect(blocked.getOrInsertComputed('computed', () => (calls++, 0))).toBe(8);
          expect(calls).toBe(1);
          plain.set('computed', 8);
          expect(blocked.get('new')).toBe(5);
          expect(blocked.has('computed')).toBe(true);
          expect(blocked.size).toBe(size + 2);
          same(blocked, plain);
          // a value that is undefined is held, and not computed again
          expect(blocked.getOrInsert('undef', undefined as unknown as number)).toBeUndefined();
          expect(blocked.getOrInsertComputed('undef', () => 1)).toBeUndefined();
          expect(() => blocked.getOrInsertComputed('x', 3 as never)).toThrow(TypeError);
        }
      });
    });

    it('go through set, so a subclass that watches set sees the entry', () => {
      withEngine(true, () => {
        class Watched extends BlockedMap<number> {
          sets: string[] = [];
          override set(key: string, value: number): this {
            this.sets.push(key);
            return super.set(key, value);
          }
        }
        const watched = new Watched();
        watched.getOrInsert('a', 1);
        watched.getOrInsertComputed('b', () => 2);
        watched.getOrInsert('a', 3);
        expect(watched.sets).toEqual(['a', 'b']);
      });
    });

    it('are as missing as they are in the engine that lacks them', () => {
      withEngine(false, () => {
        const blocked = filled(3) as BlockedMap<number>;
        expect(() => blocked.getOrInsert('x', 1)).toThrow(TypeError);
        expect(() => blocked.getOrInsertComputed('x', () => 1)).toThrow(TypeError);
        expect(blocked.has('x')).toBe(false);
      });
    });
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

    // (`mass`: the share of the deletes that take a run of consecutive keys, which packs the blocks while iterations are under way)
    const randomRuns = (seed0: number, trials: number, mass: number) => {
      let seed = seed0;
      const next = (n: number) => {
        seed = (Math.imul(seed, 1103515245) + 12345) & 0x7fffffff;
        return (seed >>> 8) % n;
      };
      const starts = [0, 5, BLOCKED_MAP_THRESHOLD - 3, BLOCKED_MAP_THRESHOLD, BLOCKED_MAP_THRESHOLD + 1, BLOCKED_MAP_BLOCK * 3 - 2];
      for (let trial = 0; trial < trials; trial++) {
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
          } else if (op < 60 && next(100) < mass) {
            const from = next(start + 20);
            for (let n = 100 + next(1600); n > 0; n--) {
              const key = `${from + n}:${(from + n) % 7}`;
              if (blocked.delete(key) !== plain.delete(key)) throw new Error(`delete ${key} differs`);
            }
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
    };

    it('agrees with a Map over random runs of operations and iterations that interleave them', () => {
      randomRuns(987654321, 90, 0);
    });

    it('agrees with a Map over random runs in which runs of keys are deleted, so blocks are packed under iterations', () => {
      randomRuns(24681357, 40, 60);
    });
  });
});
