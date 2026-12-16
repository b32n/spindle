import { BLOCKED_MAP_PARTS, BLOCKED_MAP_THRESHOLD, BLOCKED_MAP_TABLE_MAX, BlockedMap, blockedMapHash, blockedMapPart } from './blocked-map';

// The tables of places of a split `BlockedMap` are typed arrays that hold no keys (L10-D1). What they answer is pinned by the model test and the suites of the keys; these tests pin what they cost: a small table is small,
// a table that loses its keys goes back down, a map that is written and deleted over and over does not grow, a key of any length is found, and two keys that agree in all 32 bits of the hash are two keys.

const ids = (n: number, from = 0): string[] => Array.from({ length: n }, (_, i) => `r${String(from + i).padStart(7, '0')}:c${(from + i) % 97}`);

describe('the tables of places of a BlockedMap', () => {
  it('has none before the map splits, and a few slots for each key after: 3 to 12 for the cells of a sheet', () => {
    const map = new BlockedMap<number>();
    for (const key of ids(BLOCKED_MAP_THRESHOLD)) map.set(key, 1);
    expect(map.placeSlots()).toBe(0);
    for (const key of ids(1, BLOCKED_MAP_THRESHOLD)) map.set(key, 1);
    expect(map.placeSlots()).toBeGreaterThan(0);
    const big = new BlockedMap<number>();
    for (const key of ids(200_000)) big.set(key, 1);
    expect(big.placeSlots() / big.size).toBeGreaterThan(1.3);
    expect(big.placeSlots() / big.size).toBeLessThan(6);
  });

  it('is small for a map that has just split: at most a few thousand slots for the 8,193 keys, not a table of a size to hold a million', () => {
    const map = new BlockedMap<number>();
    for (const key of ids(BLOCKED_MAP_THRESHOLD + 1)) map.set(key, 1);
    expect(map.placeSlots()).toBeLessThan(8 * map.size);
  });

  it('goes back down when the keys are deleted: a map that held 200,000 keys and keeps 100 has the tables of 100', () => {
    const map = new BlockedMap<number>();
    const keys = ids(200_000);
    for (const key of keys) map.set(key, 1);
    const full = map.placeSlots();
    for (let i = 100; i < keys.length; i++) map.delete(keys[i]);
    expect(map.size).toBe(100);
    expect(map.placeSlots()).toBeLessThan(full / 100);
    expect(map.placeSlots()).toBeLessThan(BLOCKED_MAP_PARTS * 64);
    for (let i = 0; i < 100; i++) expect(map.get(keys[i])).toBe(1);
    for (let i = 0; i < 100; i++) map.delete(keys[i]);
    expect(map.size).toBe(0);
    expect([...map]).toEqual([]);
    expect(map.placeSlots()).toBeLessThanOrEqual(BLOCKED_MAP_PARTS * 16);
  });

  it('does not grow when keys are set and deleted over and over at a steady size (the deleted slots are made again, not kept)', () => {
    const map = new BlockedMap<number>();
    const live = 20_000;
    for (const key of ids(live)) map.set(key, 1);
    const start = map.placeSlots();
    for (let round = 1; round <= 40; round++) {
      const old = ids(live, (round - 1) * live);
      const next = ids(live, round * live);
      for (const key of next) map.set(key, round);
      for (const key of old) map.delete(key);
      expect(map.size).toBe(live);
    }
    expect(map.placeSlots()).toBeLessThan(start * 3);
    expect([...map.keys()]).toEqual(ids(live, 40 * live));
    for (const key of ids(live, 40 * live)) expect(map.get(key)).toBe(40);
    expect(map.has(ids(1, 0)[0])).toBe(false);
  });

  it('finds a key of any length, and keeps the keys of 64 and 65 characters apart from their neighbours', () => {
    const map = new BlockedMap<number>();
    for (const key of ids(BLOCKED_MAP_THRESHOLD + 10)) map.set(key, 0);
    const lengths = [0, 1, 2, 3, 11, 12, 13, 63, 64, 65, 66, 128, 400, 5000];
    for (const n of lengths) {
      const key = 'w'.repeat(n);
      const other = 'w'.repeat(n) + 'v';
      expect(map.has(key)).toBe(false);
      map.set(key, n);
      expect(map.get(key)).toBe(n);
      expect(map.has(other)).toBe(false);
      map.set(other, -n);
      map.set(key, n + 1);
      expect(map.get(key)).toBe(n + 1);
      expect(map.get(other)).toBe(-n);
    }
    const size = map.size;
    for (const n of lengths) {
      expect(map.delete('w'.repeat(n))).toBe(true);
      expect(map.delete('w'.repeat(n))).toBe(false);
      expect(map.has('w'.repeat(n))).toBe(false);
      expect(map.get('w'.repeat(n) + 'v')).toBe(-n);
    }
    expect(map.size).toBe(size - lengths.length);
  });

  it('counts the long keys of a table in its size: a table of 400-character keys spills past BLOCKED_MAP_TABLE_MAX of them, in the one place, as a table of short keys does', () => {
    const map = new BlockedMap<number>();
    for (let i = 0; i < BLOCKED_MAP_TABLE_MAX + 3000; i++) map.set(`${'k'.repeat(200)}${i}${'z'.repeat(200)}`, i);
    expect(map.spilledTables()).toBe(1);
    for (let i = 0; i < BLOCKED_MAP_TABLE_MAX + 3000; i += 997) expect(map.get(`${'k'.repeat(200)}${i}${'z'.repeat(200)}`)).toBe(i);
    expect(map.delete(`${'k'.repeat(200)}5${'z'.repeat(200)}`)).toBe(true);
    expect(map.delete(`${'k'.repeat(200)}${BLOCKED_MAP_TABLE_MAX + 100}${'z'.repeat(200)}`)).toBe(true);
    expect(map.size).toBe(BLOCKED_MAP_TABLE_MAX + 3000 - 2);
  });

  it('counts the slots of the tables a spill has as well, and they go back down as its keys are deleted', () => {
    const map = new BlockedMap<number>();
    const keys = Array.from({ length: BLOCKED_MAP_TABLE_MAX + 5000 }, (_, i) => `abcdefghijkl-${i}`);
    for (const key of keys) map.set(key, 1);
    expect(map.spilledTables()).toBe(1);
    const full = map.placeSlots();
    expect(full).toBeGreaterThan(keys.length);
    for (let i = 10; i < keys.length; i++) map.delete(keys[i]);
    expect(map.size).toBe(10);
    expect(map.placeSlots()).toBeLessThan(full / 20);
    expect([...map.keys()]).toEqual(keys.slice(0, 10));
  });

  describe('two keys that agree in all 32 bits of the hash', () => {
    afterEach(() => jest.restoreAllMocks());

    it('are two keys: each is found, set, deleted and iterated as its own', () => {
      // (the seed of a table is a number drawn at random: fixed here, so that the hash is one the test can search)
      jest.spyOn(Math, 'random').mockReturnValue(0.25);
      const seed = (0.25 * 0x100000000) | 0;
      const prefix = 'sheetprefix1:';
      const seen = new Map<number, string>();
      let pair: [string, string] | undefined;
      for (let i = 0; pair === undefined; i++) {
        const key = `${prefix}${i}`;
        const h = blockedMapHash(key, seed);
        const before = seen.get(h);
        if (before !== undefined) pair = [before, key];
        else seen.set(h, key);
      }
      const [a, b] = pair;
      expect(blockedMapPart(a)).toBe(blockedMapPart(b));
      const map = new BlockedMap<number>();
      for (const key of ids(BLOCKED_MAP_THRESHOLD + 50)) map.set(key, 0);
      expect(map.has(a)).toBe(false);
      expect(map.has(b)).toBe(false);
      map.set(a, 1);
      expect(map.has(b)).toBe(false);
      expect(map.get(b)).toBeUndefined();
      expect(map.delete(b)).toBe(false);
      map.set(b, 2);
      expect([map.get(a), map.get(b)]).toEqual([1, 2]);
      map.set(a, 3);
      expect([map.get(a), map.get(b)]).toEqual([3, 2]);
      expect([...map.keys()].slice(-2)).toEqual([a, b]);
      expect(map.delete(a)).toBe(true);
      expect(map.has(a)).toBe(false);
      expect(map.get(b)).toBe(2);
      map.set(a, 4);
      expect([map.get(a), map.get(b)]).toEqual([4, 2]);
      expect([...map.keys()].slice(-2)).toEqual([b, a]);
      expect(map.delete(b)).toBe(true);
      expect([map.has(a), map.has(b)]).toEqual([true, false]);
    });
  });
});
