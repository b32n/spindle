// A `Map<string, V>` whose growth is never one big step (L10b).
//
// A `Map` that passes a few hundred thousand entries is rebuilt in one step each time it doubles (about 40 ms in V8 for half a million entries, more in the other engines), and that step is a
// single task: the longest of a million-cell open. A `BlockedMap` is a plain `Map` up to `BLOCKED_MAP_THRESHOLD` entries (nothing changes for the sheets people type into); past it the entries
// live in blocks, in the order they were added (`BLOCKED_MAP_BLOCK` keys and values to a block), and `BLOCKED_MAP_PARTS` small tables, chosen by a hash of the key, tell where a key is. A
// table grows by one small part at a time (a millisecond or two at most for the sheets the import limits allow), a block is filled once and never moves, and an iteration walks the blocks.
// Everything a `Map` promises still holds: the same methods, `instanceof Map`, and iteration in insertion order (a key set again keeps its place, one deleted and set again goes to the end,
// a key added during an iteration is visited by it, one deleted during it is not). A block whose entries are all gone is let go (the caller that takes the cells and deletes them as it
// goes holds the keys no longer than the cells), and a block of which half is gone is packed again once nothing walks the map (packing keeps the order).

/** The entries a `BlockedMap` holds in the `Map` it is itself before it splits into blocks. */
export const BLOCKED_MAP_THRESHOLD = 8192;
/** The number of tables a split map has to find a key in (a power of two). */
export const BLOCKED_MAP_PARTS = 64;
/** The entries in one block (a power of two: a place is `block * BLOCKED_MAP_BLOCK + offset`). */
export const BLOCKED_MAP_BLOCK = 4096;
const SHIFT = 12;
const MASK = BLOCKED_MAP_BLOCK - 1;
/** A block with fewer entries than this is not packed again however empty it is. */
const PACK_MIN = 64;
/** How many characters of a key the hash reads (a cell's key is the ids of its row and column; the first characters tell them apart). */
const HASHED = 12;

/** The table of a key: cheap, and it spreads numeric keys (`12345:6`) and random ids alike. */
function partOf(key: string): number {
  let h = 0x811c9dc5;
  const n = key.length < HASHED ? key.length : HASHED;
  for (let i = 0; i < n; i++) h = Math.imul(h ^ key.charCodeAt(i), 0x01000193);
  return (h ^ (h >>> 15)) & (BLOCKED_MAP_PARTS - 1);
}

type Kind = 0 | 1 | 2;

/** @internal What the map asks of a walk that is on the `Map` it started as, when it splits. */
export interface PlainWalk {
  drain(): string | undefined;
  resume(place: number): void;
}

/**
 * An iterator over a map, a plain object (a generator costs more for each entry), counted as a walk from its first step until it is done, so the blocks are not packed beneath it. Until the map
 * splits it hands out what the `Map` it is gives; when the map splits, the walk finds the entry it would give next and goes on over the blocks from it;
 * when the map is cleared, it goes on with what is added after, as the iterator of a `Map` does.
 */
class Walk<V, T> implements IterableIterator<T>, PlainWalk {
  private native: Iterator<string | [string, V]> | undefined;
  private block = 0;
  private at = 0;
  private keys: Array<string | undefined> | undefined;
  private values: V[] | undefined;
  private epoch = 0;
  private started = false;
  private done = false;

  constructor(
    private readonly map: BlockedMap<V>,
    private readonly kind: Kind
  ) {}

  [Symbol.iterator](): this {
    return this;
  }

  next(): IteratorResult<T, undefined> {
    if (this.done) return { done: true, value: undefined };
    if (!this.started) {
      this.started = true;
      this.map.walking(1);
      this.enter();
    } else if (this.native === undefined && this.epoch !== this.map.epoch) {
      this.enter();
    }
    if (this.native !== undefined) {
      const step = this.native.next();
      if (step.done) return this.finish();
      return (this.kind === 1 ? { done: false, value: (step.value as [string, V])[1] } : step) as IteratorResult<T, undefined>;
    }
    for (;;) {
      if (this.keys === undefined) {
        // (read each turn: a block is added at the end while the walk goes on, and the walk then visits it)
        if (this.block >= this.map.blockCount()) return this.finish();
        this.keys = this.map.keysOf(this.block);
        this.values = this.map.valuesOf(this.block);
        if (this.keys === undefined) {
          this.block++;
          this.at = 0;
          continue;
        }
      }
      if (this.at < this.keys.length) {
        const i = this.at++;
        const key = this.keys[i];
        if (key === undefined) continue;
        const value = this.values![i];
        return { done: false, value: (this.kind === 0 ? key : this.kind === 1 ? value : [key, value]) as T };
      }
      this.keys = undefined;
      this.block++;
      this.at = 0;
    }
  }

  return(): IteratorResult<T, undefined> {
    return this.finish();
  }

  /** Where the walk is in the map as it is now: on the `Map` it is (the walk is then known to it), or at the start of the blocks. */
  private enter(): void {
    this.epoch = this.map.epoch;
    this.keys = undefined;
    this.block = 0;
    this.at = 0;
    this.native = this.map.nativeWalk(this, this.kind === 0 ? 0 : 2);
  }

  /** @internal The map splits: takes the next of the native iteration and returns its key (`undefined` when nothing is left), the place where the walk goes on over the blocks. */
  drain(): string | undefined {
    const step = this.native!.next();
    this.native = undefined;
    if (step.done) return undefined;
    return this.kind === 0 ? (step.value as string) : (step.value as [string, V])[0];
  }

  /** @internal The map has split: the walk goes on over the blocks from this place. */
  resume(place: number): void {
    this.epoch = this.map.epoch;
    this.keys = undefined;
    this.block = place >>> SHIFT;
    this.at = place & MASK;
  }

  private finish(): IteratorResult<T, undefined> {
    if (this.started && !this.done) {
      this.map.forget(this);
      this.map.walking(-1);
    }
    this.native = undefined;
    this.done = true;
    return { done: true, value: undefined };
  }
}

export class BlockedMap<V> extends Map<string, V> {
  /** Set once the map has split: where each key is (its block and offset), in the table the key's hash picks. */
  private places: Array<Map<string, number>> | undefined;
  /** The blocks: the keys (`undefined` in the place of one that is gone) and the values in the same places. A block that is all gone is `undefined`. */
  private keyBlocks: Array<Array<string | undefined> | undefined> = [];
  private valueBlocks: Array<V[] | undefined> = [];
  /** The entries of each block that are not gone. */
  private liveIn: number[] = [];
  private count = 0;
  private walks = 0;
  private sparse = false;
  /** The walks that are on the `Map` the map is until it splits (each takes what is left of its iteration then). */
  private readonly plainWalks = new Set<PlainWalk>();
  /** @internal Counts the clears: a walk over the blocks that sees it change goes on with what is added after. */
  epoch = 0;

  constructor(entries?: Iterable<readonly [string, V]> | null) {
    super();
    if (entries) for (const [key, value] of entries) this.set(key, value);
  }

  override get size(): number {
    return this.places === undefined ? super.size : this.count;
  }

  override get(key: string): V | undefined {
    if (this.places === undefined) return super.get(key);
    const at = this.places[partOf(key)].get(key);
    return at === undefined ? undefined : this.valueBlocks[at >>> SHIFT]![at & MASK];
  }

  override has(key: string): boolean {
    return this.places === undefined ? super.has(key) : this.places[partOf(key)].has(key);
  }

  override set(key: string, value: V): this {
    if (this.places === undefined) {
      if (super.size < BLOCKED_MAP_THRESHOLD || super.has(key)) return super.set(key, value);
      this.split();
    }
    const table = this.places![partOf(key)];
    const at = table.get(key);
    if (at !== undefined) {
      this.valueBlocks[at >>> SHIFT]![at & MASK] = value;
      return this;
    }
    table.set(key, this.append(key, value));
    this.count++;
    return this;
  }

  override delete(key: string): boolean {
    if (this.places === undefined) return super.delete(key);
    const table = this.places[partOf(key)];
    const at = table.get(key);
    if (at === undefined) return false;
    table.delete(key);
    this.count--;
    const block = at >>> SHIFT;
    const keys = this.keyBlocks[block]!;
    keys[at & MASK] = undefined;
    this.valueBlocks[block]![at & MASK] = undefined as V;
    const live = --this.liveIn[block];
    if (live === 0 && block !== this.keyBlocks.length - 1) {
      // (a walk that is in this block holds its arrays, which are all gone now)
      this.keyBlocks[block] = undefined;
      this.valueBlocks[block] = undefined;
    } else if (live * 2 < keys.length && keys.length >= PACK_MIN) {
      if (this.walks === 0) this.pack(block);
      else this.sparse = true;
    }
    return true;
  }

  override clear(): void {
    super.clear();
    this.epoch++;
    this.places = undefined;
    this.keyBlocks = [];
    this.valueBlocks = [];
    this.liveIn = [];
    this.count = 0;
    this.sparse = false;
  }

  override forEach(callback: (value: V, key: string, map: Map<string, V>) => void, thisArg?: unknown): void {
    for (const [key, value] of this.entries()) callback.call(thisArg, value, key, this);
  }

  override keys(): MapIterator<string> {
    return new Walk<V, string>(this, 0) as unknown as MapIterator<string>;
  }

  override values(): MapIterator<V> {
    return new Walk<V, V>(this, 1) as unknown as MapIterator<V>;
  }

  override entries(): MapIterator<[string, V]> {
    return new Walk<V, [string, V]>(this, 2) as unknown as MapIterator<[string, V]>;
  }

  override [Symbol.iterator](): MapIterator<[string, V]> {
    return this.entries();
  }

  /** @internal Walk bookkeeping: one more (or one less) iteration under way; when the last one ends, the blocks that went sparse meanwhile are packed. */
  walking(by: 1 | -1): void {
    this.walks += by;
    if (this.walks === 0 && this.sparse) {
      this.sparse = false;
      for (let block = 0; block < this.keyBlocks.length; block++) {
        const keys = this.keyBlocks[block];
        if (keys !== undefined && this.liveIn[block] * 2 < keys.length && keys.length >= PACK_MIN) this.pack(block);
      }
    }
  }

  /** @internal The native iteration (keys, or entries) for a walk while the map is the `Map` it started as, which then knows the walk; `undefined` once it has split. */
  nativeWalk(walk: PlainWalk, kind: 0 | 2): Iterator<string | [string, V]> | undefined {
    if (this.places !== undefined) return undefined;
    this.plainWalks.add(walk);
    return kind === 0 ? super.keys() : super.entries();
  }

  /** @internal A walk is done with the native iteration. */
  forget(walk: PlainWalk): void {
    this.plainWalks.delete(walk);
  }

  /** @internal The number of blocks (the ones let go included). */
  blockCount(): number {
    return this.keyBlocks.length;
  }

  /** @internal The keys of a block, `undefined` in the place of a key that is gone; the whole block `undefined` when it is let go. */
  keysOf(block: number): Array<string | undefined> | undefined {
    return this.keyBlocks[block];
  }

  /** @internal The values of a block, in the places of its keys. */
  valuesOf(block: number): V[] | undefined {
    return this.valueBlocks[block];
  }

  /** Puts an entry at the end of the last block (a new one when it is full) and returns its place. */
  private append(key: string, value: V): number {
    let block = this.keyBlocks.length - 1;
    let keys = this.keyBlocks[block];
    if (keys === undefined || keys.length >= BLOCKED_MAP_BLOCK) {
      keys = [];
      this.keyBlocks.push(keys);
      this.valueBlocks.push([]);
      this.liveIn.push(0);
      block++;
    }
    const at = block * BLOCKED_MAP_BLOCK + keys.length;
    keys.push(key);
    this.valueBlocks[block]!.push(value);
    this.liveIn[block]++;
    return at;
  }

  /** Moves the entries of the map itself into the blocks, in the order they have. */
  private split(): void {
    const places: Array<Map<string, number>> = [];
    for (let i = 0; i < BLOCKED_MAP_PARTS; i++) places.push(new Map());
    // (the walks on the `Map` find the entry they would give next, to go on over the blocks from it)
    const nexts = new Map<PlainWalk, string | undefined>();
    for (const walk of this.plainWalks) nexts.set(walk, walk.drain());
    this.plainWalks.clear();
    const entries = [...super.entries()];
    super.clear();
    this.places = places;
    for (const [key, value] of entries) places[partOf(key)].set(key, this.append(key, value));
    this.count = entries.length;
    const end = (this.keyBlocks.length - 1) * BLOCKED_MAP_BLOCK + this.keyBlocks[this.keyBlocks.length - 1]!.length;
    for (const [walk, next] of nexts) walk.resume(next === undefined ? end : places[partOf(next)].get(next)!);
  }

  /** Packs a block: the entries that are left, in their order, in a new pair of arrays (a walk holds the old ones, which is why nothing packs while one is under way). */
  private pack(block: number): void {
    const keys = this.keyBlocks[block]!;
    const values = this.valueBlocks[block]!;
    const packedKeys: string[] = [];
    const packedValues: V[] = [];
    for (let i = 0; i < keys.length; i++) {
      const key = keys[i];
      if (key === undefined) continue;
      this.places![partOf(key)].set(key, block * BLOCKED_MAP_BLOCK + packedKeys.length);
      packedKeys.push(key);
      packedValues.push(values[i]);
    }
    this.keyBlocks[block] = packedKeys;
    this.valueBlocks[block] = packedValues;
  }
}
