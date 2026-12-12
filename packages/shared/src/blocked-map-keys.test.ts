import { BLOCKED_MAP_PARTS, BLOCKED_MAP_TABLE_MAX, BLOCKED_MAP_THRESHOLD, BlockedMap, blockedMapPart } from './blocked-map';

// The table of a key is read off four of its characters (L10c), so what a key looks like decides where it goes and never what a lookup answers. These tests run the map against a native `Map` for keys that fit
// that (a cell's key: the ids of its row and column, or their numbers) and for keys that do not (short ones, odd characters, long ones, a set that agrees in every character that is read).

const ALPHABET = '0123456789ABCDEFGHJKMNPQRSTVWXYZ';
const BIG = BLOCKED_MAP_THRESHOLD + 3000;

/** A small deterministic generator (the tests are the same on every run). */
function random(seed0: number): (n: number) => number {
  let seed = seed0;
  return (n) => {
    seed = (Math.imul(seed, 1103515245) + 12345) & 0x7fffffff;
    return (seed >>> 8) % n;
  };
}

function id(next: (n: number) => number): string {
  let out = '';
  for (let i = 0; i < 12; i++) out += ALPHABET[next(32)];
  return out;
}

/** Twenty characters, of which the four that are read (the first, the fourth, the seventh and the twelfth) are the same in every key and the others are digits of the number. */
function fixedKey(i: number): string {
  const digits = String(i).padStart(16, '0');
  let at = 0;
  const chars: string[] = [];
  for (let p = 0; p < 20; p++) chars.push(p === 0 ? 'a' : p === 3 ? 'b' : p === 6 ? 'c' : p === 11 ? 'd' : digits[at++]);
  return chars.join('');
}

/** A generator with a long period (the ids of 16,384 columns have to differ). */
const mulberry = (seed0: number): ((n: number) => number) => {
  let a = seed0;
  return (n) => {
    a = (a + 0x6d2b79f5) | 0;
    let t = Math.imul(a ^ (a >>> 15), 1 | a);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return Math.floor(((t ^ (t >>> 14)) >>> 0) / 4294967296 * n);
  };
};

/** The keys that spill a table are more than `BLOCKED_MAP_TABLE_MAX` of them in one table. */
const SPILLING = BLOCKED_MAP_TABLE_MAX + 4000;

type Family = { name: string; make: (i: number) => string; size?: number; spills?: boolean };

function families(): Family[] {
  const next = random(777);
  const rows = Array.from({ length: 400 }, () => id(next));
  const cols = Array.from({ length: 40 }, () => id(next));
  return [
    { name: 'ids of a row and a column', make: (i) => `${rows[i % 400]}:${cols[((i / 400) | 0) % 40]}` },
    { name: 'numbers of a row and a column', make: (i) => `${i % 5000}:${(i / 5000) | 0}` },
    { name: 'numbers, one column', make: (i) => `${i}:0` },
    // (the characters that are read are the same in each: the first, the fourth, the seventh and the twelfth; the rest of the key differs)
    { name: 'keys that agree in every character that is read', make: (i) => fixedKey(i) },
    { name: 'a common prefix of twelve characters or more', make: (i) => `sheet-1/cell-${i}` },
    { name: 'keys of fewer than three characters, and a few more', make: (i) => ['', 'a', 'ab', 'é', '\ud800', '😀', ':', '0:', 'abc', 'ab:', `${i % 97}`, `${i % 13}:${i % 11}`][i % 12] + (i % 12 > 9 ? `${i}` : '') },
    { name: 'long keys that differ in one character', make: (i) => `${'k'.repeat(300)}${i}${'z'.repeat(300)}` },
    { name: 'characters beyond the first plane and lone surrogates', make: (i) => `${String.fromCodePoint(0x1f600 + (i % 50))}${i % 7 === 0 ? '\udc00' : ''}${i}\u0000${i % 3}` },
    // (one character repeated, as many times as it takes to be a different key)
    { name: 'one character repeated', make: (i) => String.fromCodePoint(0x4e00 + (i % 3000)).repeat(1 + Math.floor(i / 3000)) },
    // (the table of these passes `BLOCKED_MAP_TABLE_MAX` and spills: the hash of the whole key shares out what the four characters could not)
    { name: 'keys that agree in every character that is read, past the size of a table', make: (i) => fixedKey(i), size: SPILLING, spills: true },
    { name: 'a common prefix, past the size of a table', make: (i) => `sheet-1/cell-${i}`, size: SPILLING, spills: true },
    { name: 'keys that differ only in the characters after the twelfth, odd ones among them, past the size of a table', make: (i) => `abcdefghijkl${i % 5 === 0 ? '\ud800' : ''}${'x'.repeat(i % 3 === 0 ? 40 : 1)}${i}`, size: SPILLING, spills: true },
  ];
}

function same(a: Map<string, unknown>, b: Map<string, unknown>): void {
  expect(a.size).toBe(b.size);
  expect([...a]).toEqual([...b]);
  expect([...a.keys()]).toEqual([...b.keys()]);
  expect([...a.values()]).toEqual([...b.values()]);
}

describe('BlockedMap for keys of every shape', () => {
  for (const family of families()) {
    it(`agrees with a Map over random operations: ${family.name}`, () => {
      const next = random(family.name.length * 7919);
      const big = family.size ?? BIG;
      const blocked = new BlockedMap<number>();
      const plain = new Map<string, number>();
      for (let i = 0; i < big; i++) {
        blocked.set(family.make(i), i);
        plain.set(family.make(i), i);
      }
      same(blocked, plain);
      expect(blocked.spilledTables() > 0).toBe(family.spills === true);
      for (let step = 0; step < 6000; step++) {
        const key = family.make(next(big + 500));
        const op = next(100);
        if (op < 25) {
          expect(blocked.delete(key)).toBe(plain.delete(key));
        } else if (op < 60) {
          expect(blocked.set(key, step)).toBe(blocked);
          plain.set(key, step);
        } else if (op < 85) {
          expect(blocked.get(key)).toBe(plain.get(key));
          expect(blocked.has(key)).toBe(plain.has(key));
        } else if (op < 87) {
          // (a clear, and a fill past the threshold again)
          blocked.clear();
          plain.clear();
          for (let i = 0; i < BLOCKED_MAP_THRESHOLD + 50; i++) {
            blocked.set(family.make(i), -i);
            plain.set(family.make(i), -i);
          }
        } else if (op < 97) {
          const a = [blocked.keys(), plain.keys()];
          for (let n = next(30); n > 0; n--) expect(a[0].next()).toEqual(a[1].next());
        } else {
          // (an iteration that adds and deletes as it goes: what is added is visited, what is deleted before it is reached is not)
          const seen: string[][] = [[], []];
          [blocked, plain].forEach((map, n) => {
            let taken = 0;
            for (const [k] of map) {
              seen[n].push(k);
              if (++taken === 3) {
                map.set(family.make(big + 1000), 1);
                map.set(family.make(big + 1001), 2);
                map.delete(family.make(big + 1001));
                map.delete(family.make(10));
              }
              if (taken > 40) break;
            }
          });
          expect(seen[0]).toEqual(seen[1]);
        }
        expect(blocked.size).toBe(plain.size);
      }
      same(blocked, plain);
      const calls: Array<[string, string]> = [];
      blocked.forEach((value, key, map) => {
        expect(map).toBe(blocked);
        calls.push([key, String(value)]);
      });
      expect(calls).toEqual([...plain].map(([key, value]) => [key, String(value)]));
    });
  }

  it('is a Map for a key that is any string at all: the one of no characters, of one, and of a lot', () => {
    const blocked = new BlockedMap<string>();
    for (let i = 0; i < BLOCKED_MAP_THRESHOLD + 10; i++) blocked.set(`fill${i}`, 'x');
    const odd = ['', 'a', 'ab', 'abc', '\ud800', '\0', 'x'.repeat(100000), `${'y'.repeat(50000)}:${'z'.repeat(50000)}`];
    for (const key of odd) {
      expect(blocked.has(key)).toBe(false);
      expect(blocked.get(key)).toBeUndefined();
      blocked.set(key, `v${key.length}`);
      expect(blocked.has(key)).toBe(true);
      expect(blocked.get(key)).toBe(`v${key.length}`);
    }
    expect(blocked.size).toBe(BLOCKED_MAP_THRESHOLD + 10 + odd.length);
    for (const key of odd) expect(blocked.delete(key)).toBe(true);
    expect(blocked.size).toBe(BLOCKED_MAP_THRESHOLD + 10);
    expect(blocked.has('')).toBe(false);
  });

  describe('where the keys go (the speed of growth, not the answers)', () => {
    const spread = (keys: string[]): { max: number; min: number } => {
      const counts = new Array<number>(BLOCKED_MAP_PARTS).fill(0);
      for (const key of keys) counts[blockedMapPart(key)]++;
      const mean = keys.length / BLOCKED_MAP_PARTS;
      return { max: Math.max(...counts) / mean, min: Math.min(...counts) / mean };
    };

    it('spreads the keys of a cell over the tables, so none grows far past the others', () => {
      const next = random(4242);
      const rows = Array.from({ length: 1000 }, () => id(next));
      const cols = Array.from({ length: 1000 }, () => id(next));
      const cells: string[][] = [[], [], [], []];
      for (let r = 0; r < 1000; r++) for (let c = 0; c < 100; c++) cells[0].push(`${rows[r]}:${cols[c]}`);
      for (let i = 0; i < 100000; i++) cells[1].push(`${i}:${i % 17}`);
      for (let r = 0; r < 100; r++) for (let c = 0; c < 1000; c++) cells[2].push(`${r}:${c}`);
      for (let i = 0; i < 100000; i++) cells[3].push(`${id(next)}:${cols[i % 5]}`);
      for (const keys of cells) {
        const { max, min } = spread(keys);
        expect(max).toBeLessThan(2.5);
        expect(min).toBeGreaterThan(0.1);
      }
    });

    it('keeps the cells of a row, with ids of twelve characters, in one table (a row that is filled in order stays in one)', () => {
      const next = random(99);
      const row = id(next);
      const parts = new Set<number>();
      for (let c = 0; c < 500; c++) parts.add(blockedMapPart(`${row}:${id(next)}`));
      expect(parts.size).toBe(1);
    });

    it('puts the keys that agree in every character that is read in one table, and a key of fewer than three characters in the table of its length', () => {
      const fixed = families()[3];
      expect(new Set(Array.from({ length: 2000 }, (_, i) => blockedMapPart(fixed.make(i)))).size).toBe(1);
      expect([blockedMapPart(''), blockedMapPart('a'), blockedMapPart('é\u0000'.slice(0, 2))]).toEqual([0, 1, 2]);
      expect(blockedMapPart('abc')).toBeLessThan(BLOCKED_MAP_PARTS);
      expect(blockedMapPart('😀')).toBe(2);
    });
  });

  describe('a table that passes its size (hostile keys: a table spills into 64 picked by a hash of the whole key)', () => {
    it('spills the one table the keys fall in, once, and answers from the old keys and the new alike', () => {
      const blocked = new BlockedMap<number>();
      const fixed = families()[3];
      for (let i = 0; i < BLOCKED_MAP_TABLE_MAX; i++) blocked.set(fixed.make(i), i);
      expect(blocked.spilledTables()).toBe(0);
      for (let i = BLOCKED_MAP_TABLE_MAX; i < BLOCKED_MAP_TABLE_MAX + 3000; i++) blocked.set(fixed.make(i), i);
      expect(blocked.spilledTables()).toBe(1);
      // (a key of the old table, one of the new ones, and one that is in neither)
      for (const i of [0, 5, BLOCKED_MAP_TABLE_MAX - 1, BLOCKED_MAP_TABLE_MAX, BLOCKED_MAP_TABLE_MAX + 2999]) {
        expect(blocked.has(fixed.make(i))).toBe(true);
        expect(blocked.get(fixed.make(i))).toBe(i);
      }
      expect(blocked.has(fixed.make(BLOCKED_MAP_TABLE_MAX + 3000))).toBe(false);
      expect(blocked.get(fixed.make(BLOCKED_MAP_TABLE_MAX + 3000))).toBeUndefined();
      // (a set of a key of the old table changes its value in place, one of the new ones too, and neither moves in the order)
      blocked.set(fixed.make(7), -7);
      blocked.set(fixed.make(BLOCKED_MAP_TABLE_MAX + 7), -8);
      expect(blocked.get(fixed.make(7))).toBe(-7);
      expect(blocked.get(fixed.make(BLOCKED_MAP_TABLE_MAX + 7))).toBe(-8);
      expect([...blocked.keys()].slice(6, 9)).toEqual([6, 7, 8].map((i) => fixed.make(i)));
      // (a key of the old table that is deleted and set again is a new entry, at the end, and is found)
      expect(blocked.delete(fixed.make(7))).toBe(true);
      expect(blocked.delete(fixed.make(7))).toBe(false);
      expect(blocked.has(fixed.make(7))).toBe(false);
      blocked.set(fixed.make(7), 70);
      expect(blocked.get(fixed.make(7))).toBe(70);
      expect([...blocked.keys()].pop()).toBe(fixed.make(7));
      expect(blocked.delete(fixed.make(BLOCKED_MAP_TABLE_MAX + 7))).toBe(true);
      expect(blocked.size).toBe(BLOCKED_MAP_TABLE_MAX + 3000 - 1);
    });

    it('answers for keys that agree in the characters that are read and are very long or hold lone surrogates', () => {
      const blocked = new BlockedMap<number>();
      for (let i = 0; i < SPILLING; i++) blocked.set(fixedKey(i), i);
      const odd = [`a00b00c0000d${'x'.repeat(100000)}`, 'a00b00c1111d\ud800\udc00\udc00', 'a00b00czzzzd'];
      odd.forEach((key, n) => {
        expect(blocked.has(key)).toBe(false);
        blocked.set(key, 1000000 + n);
        expect(blocked.get(key)).toBe(1000000 + n);
      });
      expect(blocked.spilledTables()).toBe(1);
      expect(odd.map((key) => blockedMapPart(key))).toEqual(Array(3).fill(blockedMapPart(fixedKey(0))));
      for (const key of odd) expect(blocked.delete(key)).toBe(true);
      expect(blocked.size).toBe(SPILLING);
    });

    it('does not spill for the keys of cells, ids or numbers, in a sheet of 200,000 cells that is 1,000 columns wide', () => {
      const next = random(31337);
      const rows = Array.from({ length: 100 }, () => id(next));
      const blocked = new BlockedMap<number>();
      for (let i = 0; i < 100000; i++) blocked.set(`${rows[Math.floor(i / 1000)]}:${i % 1000}`, i);
      for (let i = 0; i < 100000; i++) blocked.set(`${Math.floor(i / 1000)}:${i % 1000}`, i);
      expect(blocked.size).toBe(200000);
      expect(blocked.spilledTables()).toBe(0);
    });

    it('spills for cells of a sheet 16,384 columns wide (the model\'s width), where the rows that share a table are more than two, and answers as a Map does', () => {
      // (the first 62 row ids of the seed, then 16,384 column ids: four of them are in one table, so that table holds 65,536 cells, and two others)
      const next = mulberry(2);
      const rows = Array.from({ length: 62 }, () => id(next));
      const cols = Array.from({ length: 16384 }, () => id(next));
      const byPart = new Map<number, string[]>();
      for (const row of rows) byPart.set(blockedMapPart(`${row}:`), [...(byPart.get(blockedMapPart(`${row}:`)) ?? []), row]);
      const crowded = [...byPart.values()].sort((a, b) => b.length - a.length)[0];
      expect(crowded.length).toBeGreaterThanOrEqual(3);
      const chosen = [...crowded, ...rows.filter((row) => !crowded.includes(row)).slice(0, 2)];
      const blocked = new BlockedMap<number>();
      const plain = new Map<string, number>();
      let n = 0;
      let step = 0;
      for (const row of chosen) {
        for (const col of cols) {
          const before = blocked.spilledTables();
          blocked.set(`${row}:${col}`, n);
          plain.set(`${row}:${col}`, n++);
          // (a spill is a step of its own: it does not move the entries of the table, so it adds none to the one before)
          if (blocked.spilledTables() !== before) step++;
        }
      }
      expect(blocked.size).toBe(chosen.length * 16384);
      expect(step).toBe(1);
      expect(blocked.spilledTables()).toBe(1);
      same(blocked, plain);
      for (let i = 0; i < n; i += 997) {
        const key = `${chosen[Math.floor(i / 16384)]}:${cols[i % 16384]}`;
        expect(blocked.get(key)).toBe(plain.get(key));
      }
      expect(blocked.has(`${crowded[0]}:NOT-A-COLUMN`)).toBe(false);
    });

    it('goes back to plain tables when the map is cleared, and a map that has not split has none', () => {
      const blocked = new BlockedMap<number>();
      expect(blocked.spilledTables()).toBe(0);
      for (let i = 0; i < SPILLING; i++) blocked.set(fixedKey(i), i);
      expect(blocked.spilledTables()).toBe(1);
      blocked.clear();
      expect(blocked.spilledTables()).toBe(0);
      for (let i = 0; i < BLOCKED_MAP_THRESHOLD + 10; i++) blocked.set(fixedKey(i), i);
      expect(blocked.spilledTables()).toBe(0);
      expect(blocked.get(fixedKey(5))).toBe(5);
    });

    it('packs the blocks whose keys are in a spilled table, and a walk that is in one goes on', () => {
      const blocked = new BlockedMap<number>();
      for (let i = 0; i < SPILLING; i++) blocked.set(fixedKey(i), i);
      const walk = blocked.entries();
      walk.next();
      // (deleting most of the first blocks packs them: the places of the keys that are left are set again in the spilled table)
      for (let i = 1; i < 3000; i++) if (i % 10 !== 0) blocked.delete(fixedKey(i));
      for (let i = 0; i < 3000; i += 10) expect(blocked.get(fixedKey(i))).toBe(i);
      expect(walk.next().value).toEqual([fixedKey(10), 10]);
      expect(blocked.size).toBe(SPILLING - 2700);
    });
  });

  describe('what a split map does not keep of a Map (listed in documentation/sheets/TODO.md)', () => {
    it('has iterators without the iterator helpers', () => {
      const blocked = new BlockedMap<number>();
      for (let i = 0; i < BLOCKED_MAP_THRESHOLD + 5; i++) blocked.set(`k${i}`, i);
      const it = blocked.keys() as unknown as Record<string, unknown>;
      expect([it.filter, it.take, it.drop, it.toArray, it.flatMap]).toEqual([undefined, undefined, undefined, undefined, undefined]);
      expect(typeof it.next).toBe('function');
      expect([...(it as unknown as Iterable<string>)]).toHaveLength(BLOCKED_MAP_THRESHOLD + 5);
    });

    it('is cloned by structuredClone as the plain Map it was before it split: its first keys, without values', () => {
      const blocked = new BlockedMap<number>();
      for (let i = 0; i < BLOCKED_MAP_THRESHOLD + 5; i++) blocked.set(`k${i}`, i);
      const clone = structuredClone(blocked);
      expect(clone).not.toBeInstanceOf(BlockedMap);
      expect(clone.size).toBe(BLOCKED_MAP_THRESHOLD);
      expect(clone.get('k5')).toBeUndefined();
      // (and a map that has not split is cloned whole)
      const small = new BlockedMap<number>([['a', 1]]);
      expect(structuredClone(small).get('a')).toBe(1);
    });
  });
});
