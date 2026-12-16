import { BLOCKED_MAP_THRESHOLD, BlockedMap } from './blocked-map';

// A model-based test of `BlockedMap` (L10-D1): seeded random sequences of operations run on a `BlockedMap` and on a native `Map` (the reference: insertion order, a key set again keeps its place, one deleted and set
// again goes to the end), and every answer is compared. The operations are `set`, `get`, `has`, `delete`, `clear`, `size`, `forEach`, `keys`, `values`, `entries`, `[Symbol.iterator]` and the steps of iterators that are
// held open while the map changes (a walk that is in a block when it is packed, a walk over a map that is cleared). The key sets are the ones the store has to answer for: the ids of cells, numbers, the empty key, keys of
// four hundred characters that differ in one place, lone surrogates, `__proto__` and the names of `Object.prototype`, keys that agree in every character the table is picked from, and a set of one table's worth.
// The tests that pin how the tables are built (growth, spill, packing) are in the other `blocked-map` suites; this one is about the answers, whatever the tables are.

const ALPHABET = '0123456789ABCDEFGHJKMNPQRSTVWXYZ';

function rng(seed0: number): (n: number) => number {
  let a = seed0 | 0;
  return (n) => {
    a = (a + 0x6d2b79f5) | 0;
    let t = Math.imul(a ^ (a >>> 15), 1 | a);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return Math.floor((((t ^ (t >>> 14)) >>> 0) / 4294967296) * n);
  };
}

function id(next: (n: number) => number): string {
  let out = '';
  for (let i = 0; i < 12; i++) out += ALPHABET[next(32)];
  return out;
}

type Keys = { name: string; make: (i: number) => string };

const HOSTILE = ['', 'a', 'ab', '__proto__', 'constructor', 'toString', 'hasOwnProperty', 'prototype', '0', '-0', '1e3', 'NaN', 'undefined', 'null', '\ud800', '\udc00', '𐀀', '😀', 'é', '\u0000', '\u0000\u0000', ' ', '__proto__:__proto__', '12:__proto__'];

function keySets(): Keys[] {
  const next = rng(4242);
  const rows = Array.from({ length: 300 }, () => id(next));
  const cols = Array.from({ length: 40 }, () => id(next));
  const pad = (i: number, p: number): string => String(i).padStart(p, '0');
  return [
    { name: 'ids of a row and a column', make: (i) => `${rows[i % 300]}:${cols[Math.floor(i / 300) % 40]}` },
    { name: 'numbers of a row and a column', make: (i) => `${i % 4000}:${Math.floor(i / 4000)}` },
    { name: 'numeric-like strings', make: (i) => [String(i), `${i}.0`, `-${i}`, `0${i}`, `${i}e0`][i % 5] },
    { name: 'keys that agree in every character that is read', make: (i) => `a${pad(i, 2).slice(-2)}b${pad(i, 3).slice(-3)}c${pad(i, 4).slice(-4)}d${pad(i, 12)}` },
    { name: 'long keys that differ in one place', make: (i) => `${'k'.repeat(190 + (i % 7))}${i}${'z'.repeat(210)}` },
    { name: 'long keys that differ at the very start or the very end', make: (i) => (i % 2 === 0 ? `${i}${'q'.repeat(420)}` : `${'q'.repeat(420)}${i}`) },
    { name: 'keys around the length where a table stops hashing the characters (63 to 66)', make: (i) => `${'b'.repeat(60 + (i % 7))}${i}` },
    { name: 'a common prefix', make: (i) => `sheet-1/cell-${i}` },
    { name: 'odd characters, the empty key and the names of Object.prototype', make: (i) => (i % 3 === 0 ? HOSTILE[(i / 3) % HOSTILE.length | 0] : `${HOSTILE[i % HOSTILE.length]}${i}`) },
    { name: 'one character repeated', make: (i) => String.fromCodePoint(0x4e00 + (i % 500)).repeat(1 + Math.floor(i / 500)) },
    { name: 'a mix of all of them', make: (i) => { const all = ['x', `${i}:${i % 9}`, `${rows[i % 300]}:${cols[i % 40]}`, `${'m'.repeat(401)}${i}`, HOSTILE[i % HOSTILE.length], `${i}`]; return all[i % all.length] + (i % 6 === 0 ? '' : String(i)); } },
  ];
}

/** A failed comparison throws at once (`expect` costs more than the operation it checks, over a million of them). */
function agree(a: unknown, b: unknown, what: string): void {
  if (!Object.is(a, b)) throw new Error(`${what}: ${JSON.stringify(a)?.slice(0, 80)} is not ${JSON.stringify(b)?.slice(0, 80)}`);
}

function agreeList(a: unknown[], b: unknown[], what: string): void {
  agree(a.length, b.length, `${what} (length)`);
  for (let i = 0; i < a.length; i++) {
    const x = a[i];
    const y = b[i];
    if (Array.isArray(x) && Array.isArray(y)) {
      agree(x[0], y[0], `${what}[${i}] key`);
      agree(x[1], y[1], `${what}[${i}] value`);
    } else {
      agree(x, y, `${what}[${i}]`);
    }
  }
}

type Probe = { kind: 0 | 1 | 2; mine: Iterator<unknown>; reference: Iterator<unknown> };

class Pair {
  readonly mine = new BlockedMap<number>();
  readonly reference = new Map<string, number>();
  readonly probes: Probe[] = [];
  steps = 0;

  constructor(readonly universe: number, readonly make: (i: number) => string) {}

  set(key: string, value: number): void {
    agree(this.mine.set(key, value), this.mine, 'set returns the map');
    this.reference.set(key, value);
  }

  delete(key: string): void {
    agree(this.mine.delete(key), this.reference.delete(key), `delete ${key.slice(0, 20)}`);
  }

  get(key: string): void {
    agree(this.mine.get(key), this.reference.get(key), `get ${key.slice(0, 20)}`);
    agree(this.mine.has(key), this.reference.has(key), `has ${key.slice(0, 20)}`);
  }

  clear(): void {
    this.mine.clear();
    this.reference.clear();
  }

  open(kind: 0 | 1 | 2): void {
    if (this.probes.length >= 4) this.probes.shift();
    const m = kind === 0 ? this.mine.keys() : kind === 1 ? this.mine.values() : this.mine.entries();
    const r = kind === 0 ? this.reference.keys() : kind === 1 ? this.reference.values() : this.reference.entries();
    this.probes.push({ kind, mine: m, reference: r });
  }

  advance(index: number, times: number): void {
    const probe = this.probes[index % this.probes.length];
    for (let t = 0; t < times; t++) {
      const a = probe.mine.next();
      const b = probe.reference.next();
      agree(a.done, b.done, 'a walk is done');
      if (Array.isArray(b.value)) agreeList([a.value], [b.value], 'a step of a walk');
      else agree(a.value, b.value, 'a step of a walk');
      if (b.done) break;
    }
  }

  /** Every way of reading the map gives what the reference gives, in the same order. */
  whole(): void {
    agree(this.mine.size, this.reference.size, 'size');
    agreeList([...this.mine.keys()], [...this.reference.keys()], 'keys');
    agreeList([...this.mine.values()], [...this.reference.values()], 'values');
    agreeList([...this.mine.entries()], [...this.reference.entries()], 'entries');
    agreeList([...this.mine], [...this.reference], 'iterator');
    const seen: unknown[] = [];
    const thisArg = {};
    this.mine.forEach(function (this: unknown, value, key, map) {
      agree(this, thisArg, 'forEach this');
      agree(map.get(key), value, 'forEach map');
      seen.push([key, value]);
    }, thisArg);
    agreeList(seen, [...this.reference], 'forEach');
  }

  /** One random operation. `bias` is the share of the operations that add a key (out of 100); the rest read and delete. */
  step(next: (n: number) => number, bias: number): void {
    this.steps++;
    const key = this.make(next(this.universe));
    const p = next(1000);
    if (p < bias * 10) this.set(key, this.steps);
    else if (p < 700) this.get(key);
    else if (p < 985) this.delete(key);
    else if (p < 988) this.open(next(3) as 0 | 1 | 2);
    else if (p < 997 && this.probes.length > 0) this.advance(next(8), 1 + next(400));
    else if (p < 999) this.get(key + 'x');
    else if (next(40) === 0) this.clear();
    else this.delete(this.make(next(this.universe)));
  }
}

describe('BlockedMap against a Map: seeded random sequences of operations', () => {
  // Short sequences, most of them on the plain `Map` the store is below `BLOCKED_MAP_THRESHOLD`, any key.
  it('answers as a Map does over 3,000 short sequences on every key set (the small maps, no split)', () => {
    const sets = keySets();
    for (let run = 0; run < 3000; run++) {
      const next = rng(run + 1);
      const keys = sets[run % sets.length];
      const pair = new Pair(2 + next(60), keys.make);
      const steps = 20 + next(300);
      for (let s = 0; s < steps; s++) pair.step(next, 40 + next(40));
      pair.whole();
      agree(pair.mine.size < BLOCKED_MAP_THRESHOLD, true, 'a short sequence stays below the split');
    }
  });

  // Long sequences: the map is brought past the threshold (a split into blocks) with keys of one family, then grows, loses most of what it has (blocks let go and packed), grows again, is cleared once, and is read and
  // walked all the while, with iterators held open across the packing and the clear.
  const sets = keySets();
  it.each(sets.map((keys, i) => [keys.name, keys, i] as const))('answers as a Map does over long sequences that split, shrink, pack and refill: %s', (_name, keys, index) => {
    for (let round = 0; round < 6; round++) {
      const next = rng(1000 * (index + 1) + round);
      const universe = BLOCKED_MAP_THRESHOLD + 5000 + next(4000);
      const pair = new Pair(universe, keys.make);
      // (to the split)
      for (let i = 0; i < BLOCKED_MAP_THRESHOLD + 600 + next(800); i++) pair.set(keys.make(next(universe)), i);
      // (distinct keys can fall short of the threshold for a family of few keys: it still agrees with a Map then)
      pair.whole();
      pair.open(0);
      pair.open(2);
      pair.open(1);
      const phases: Array<[number, number]> = [[60, 5000], [8, 9000], [20, 4000], [70, 5000], [5, 12000], [60, 4000]];
      for (const [bias, count] of phases) {
        for (let s = 0; s < count; s++) pair.step(next, bias);
        pair.whole();
      }
      // (the walks held open since the start go on to the end over what is left)
      for (let p = 0; p < pair.probes.length; p++) pair.advance(p, 100000);
      pair.clear();
      for (let s = 0; s < 3000; s++) pair.step(next, 80);
      pair.whole();
    }
  });

  it('keeps the order of a key that is deleted and set again (it goes to the end), through a split map, for a hostile key set', () => {
    const pair = new Pair(0, (i) => `k${i}`);
    for (let i = 0; i < BLOCKED_MAP_THRESHOLD + 2000; i++) pair.set(`${'p'.repeat(400)}${i}`, i);
    for (let i = 0; i < 6000; i += 3) pair.delete(`${'p'.repeat(400)}${i}`);
    for (let i = 0; i < 6000; i += 6) pair.set(`${'p'.repeat(400)}${i}`, -i);
    for (const key of HOSTILE) pair.set(key, 1);
    for (const key of HOSTILE) pair.delete(key);
    for (const key of HOSTILE) pair.set(key, 2);
    pair.whole();
    for (const key of HOSTILE) pair.get(key);
  });
});
