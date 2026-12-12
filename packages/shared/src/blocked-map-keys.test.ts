import { BLOCKED_MAP_PARTS, BLOCKED_MAP_THRESHOLD, BlockedMap, blockedMapPart } from './blocked-map';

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

type Family = { name: string; make: (i: number) => string };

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
      const blocked = new BlockedMap<number>();
      const plain = new Map<string, number>();
      for (let i = 0; i < BIG; i++) {
        blocked.set(family.make(i), i);
        plain.set(family.make(i), i);
      }
      same(blocked, plain);
      for (let step = 0; step < 6000; step++) {
        const key = family.make(next(BIG + 500));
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
                map.set(family.make(BIG + 1000), 1);
                map.set(family.make(BIG + 1001), 2);
                map.delete(family.make(BIG + 1001));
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
});
