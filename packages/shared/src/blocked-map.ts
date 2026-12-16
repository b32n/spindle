// A `Map<string, V>` whose growth is never one big step (L10b, L10c).
//
// A `Map` that passes a few hundred thousand entries is rebuilt in one step each time it doubles (about 40 ms in V8 for half a million entries, more in the other engines), and that step is a
// single task: the longest of a million-cell open. A `BlockedMap` is a plain `Map` up to `BLOCKED_MAP_THRESHOLD` entries (nothing changes for the sheets people type into); past it the entries
// live in blocks, in the order they were added (`BLOCKED_MAP_BLOCK` keys and values to a block), and `BLOCKED_MAP_PARTS` small tables tell where a key is. The table of a key is not hashed: it is read
// off four characters of the key's first twelve (see `partOf`), so a lookup is that arithmetic, a few probes of two typed arrays in one small table (see `PlaceTable`), and two reads of an array. A table grows by one small part at a time (a
// millisecond or two at most for the sheets the import limits allow), a block is filled once and never moves, and an iteration walks the blocks.
// What the design assumes about keys: nothing for the answers, which are a `Map`'s for every string (the empty one, one of a character, a very long one, a lone surrogate). For the speed it assumes that the
// keys differ in the characters that are read, which a cell's key does: it is the id of its row (twelve random characters, or the row's number) and then the id of its column. Keys that agree in all of them
// (a hostile set of keys, or a naming scheme that fixes them) fall in one table, and a table that passes `BLOCKED_MAP_TABLE_MAX` entries spills (see `Spill`): the keys added after go to 64 tables picked by a hash of the
// whole key, so that no key a peer chooses makes one growth step big; a lookup in it is a pass over the key for the hash and the probes of one of those tables.
// Everything a `Map` promises still holds: the same methods, `instanceof Map`, and iteration in insertion order (a key set again keeps its place, one deleted and set again goes to the end,
// a key added during an iteration is visited by it, one deleted during it is not). A block whose entries are all gone is let go (the caller that takes the cells and deletes them as it
// goes holds the keys no longer than the cells), and a block of which half is gone is packed again at once (packing keeps the order, and an iteration that is in the block goes on from the same entry). An iteration is not registered anywhere: it keeps its own place, so one that is
// started and never finished pins nothing and holds nothing up.
// The tables hold no keys of their own (see `PlaceTable`): a slot holds the place of an entry, which is where its key is, so a million cells cost the tables about seventeen bytes each (2,097,152 slots at eight bytes for a million keys) instead of the forty or so of a native `Map` of strings.

/** The entries a `BlockedMap` holds in the `Map` it is itself before it splits into blocks. */
export const BLOCKED_MAP_THRESHOLD = 8192;
/** The number of tables a split map has to find a key in (a power of two). */
export const BLOCKED_MAP_PARTS = 64;
/** The entries in one block (a power of two: a place is `block * BLOCKED_MAP_BLOCK + offset`). */
export const BLOCKED_MAP_BLOCK = 4096;
const SHIFT = 12;
const MASK = BLOCKED_MAP_BLOCK - 1;
/** How many characters from the start of a key the choice of a table reads from (a cell's key begins with the id of its row, which is twelve characters). */
const HASHED = 12;
/** The entries a table of a split map may hold before the keys in it are shared out again by a hash of the whole key (a fair share of a million cells is about 16,000; a table kept as one `Map` past this grows in steps that double each time, tens of milliseconds at half a million entries). */
export const BLOCKED_MAP_TABLE_MAX = 32768;
/** A block with fewer entries than this is not packed again however empty it is. */
const PACK_MIN = 64;
/**
 * The table of a key, picked from four of the first twelve characters of the key (the first, the one a quarter of the way in, the middle one and the last) and not hashed: a loop over the key costs more than
 * the lookup it is for. It spreads random ids (`ABCDEFGHJKMN:PQRSTVWXYZ01`) and numeric keys (`12345:6`) alike, and, with ids of twelve characters, the cells of one row share a table (the characters are all
 * in the row's id), so a row that is filled or read in order stays in one table. A key of fewer than three characters is in the table of its length.
 */
function partOf(key: string): number {
  const n = key.length;
  if (n < 3) return n;
  const m = n < HASHED ? n : HASHED;
  const h = key.charCodeAt(0) * 31 + key.charCodeAt(m >> 2) * 17 + key.charCodeAt(m >> 1) * 7 + key.charCodeAt(m - 1);
  return (h ^ (h >>> 6)) & (BLOCKED_MAP_PARTS - 1);
}

/** @internal The counts a table keeps (`used`, `live`) beside the same counts made again from its slots, the slots whose key is not where its hash says it is, and the tables that have more than three quarters of their slots not empty (for the tests). */
export interface Audit {
  slots: number;
  used: number;
  live: number;
  filled: number;
  positive: number;
  misplaced: number;
  overloaded: number;
  size: number;
}

/** What a table of places answers to: a `PlaceTable`, or a `Spill` once the keys that were picked for it have passed `BLOCKED_MAP_TABLE_MAX`. */
interface Table {
  slotCount(): number;
  audit(): Audit;
  get(key: string): number | undefined;
  has(key: string): boolean;
  set(key: string, at: number): unknown;
  delete(key: string): boolean;
}

/** The slots of a table that is new (a power of two). A table grows by doubling and goes back by halving, so one that holds a few keys holds a few slots. */
const SLOTS_MIN = 16;
/** A key longer than this is not hashed by a pass over it (a table of 8,192 keys of four hundred characters is 3,000,000 turns of a loop, ten milliseconds in one `set`, the one that splits the map): a table keeps it in a native `Map`, which hashes a string once in native code. Cell keys are about 25 characters. */
const LONG_KEY = 64;
/**
 * 32 bits of a hash of the whole key, from a seed (a `PlaceTable` finds a key by it, and a `Spill` picks a table by it). Every bit of the seed has a say in which keys agree: the seed is mixed first (a bit of it
 * changes about half the bits of the state the key is hashed from), and each character is followed by a fold of the high half of the state into the low half, where the next character is mixed in (a multiply and an
 * xor carry bits only upward, so without the fold the high half of the seed would not tell keys of characters below 65,536 apart: keys that agree at one seed agreed at every seed with the same low half).
 */
function hashOf(key: string, seed: number): number {
  let h = Math.imul(seed ^ (seed >>> 16), 0x7feb352d);
  h = Math.imul(h ^ (h >>> 15), 0x846ca68b);
  h ^= h >>> 16;
  for (let i = 0; i < key.length; i++) {
    h = Math.imul(h ^ key.charCodeAt(i), 16777619);
    h ^= h >>> 15;
  }
  h = Math.imul(h ^ (h >>> 16), 0x85ebca6b);
  h = Math.imul(h ^ (h >>> 13), 0xc2b2ae35);
  return (h ^ (h >>> 16)) | 0;
}

/**
 * The places of the keys of one table, in typed arrays (open addressing, linear probing). It keeps no key: a slot holds the place of the entry plus one (0 is a slot never used, -1 one that was) and the 32 bits of the hash of
 * the key, and a key is found by comparing the hash and then the key itself with the one `keyAt` reads at the place the slot names (the blocks hold it). That is eight bytes a slot, at a load of 3/8 to 3/4, against forty a key
 * for a `Map` of strings, with the same answers. The hash is of the whole key with a 32-bit number of the table's own, chosen at random when the table is made: a peer who does not know it cannot choose keys that agree in the hash (every bit of the number matters, see `hashOf`: keys chosen to agree at one number agree at about none of the others). If keys agree in the hash anyway, a probe passes over them: the cost of an operation is at most a pass over the keys in the table (a table never holds more than `BLOCKED_MAP_TABLE_MAX`), seconds in all for a table filled with such keys, and the answers are not affected. The table grows by doubling when
 * three quarters of its slots have been used (a deleted one counts, until the table is made again) and halves when an eighth is in use, each step a pass over the slots with no hashing (the hash is kept), and a table never holds
 * more than `BLOCKED_MAP_TABLE_MAX` keys before it spills, so a step is at most one pass over about 64,000 slots. A key of more than `LONG_KEY` characters is not hashed by a loop over its characters: it is kept
 * in a `Map` of its own (made when the first one comes), so no step of the table is a pass over long keys, and the hash its long keys are found by is the engine's, which is seeded.
 */
class PlaceTable implements Table {
  private slots = new Int32Array(SLOTS_MIN);
  private hashes = new Int32Array(SLOTS_MIN);
  /** The slots that are not empty: the ones in use and the deleted ones. */
  private used = 0;
  /** The keys in the slots. */
  private live = 0;
  /** The keys of more than `LONG_KEY` characters, with their places. */
  private long: Map<string, number> | undefined;
  private readonly seed = (Math.random() * 0x100000000) | 0;

  constructor(private readonly keyAt: (place: number) => string | undefined) {}

  /** @internal The slots the table holds (for the tests). */
  slotCount(): number {
    return this.slots.length;
  }

  /** @internal What the slots hold, counted again from the arrays (for the tests: the counts the table keeps must equal these, and every key must be found at the slot it is in). */
  audit(): Audit {
    let filled = 0;
    let positive = 0;
    let misplaced = 0;
    for (let i = 0; i < this.slots.length; i++) {
      const slot = this.slots[i];
      filled += +(slot !== 0);
      if (slot > 0) {
        positive++;
        const key = this.keyAt(slot - 1) as string;
        misplaced += +(this.hashes[i] !== hashOf(key, this.seed) || this.find(key, this.hashes[i]) !== i);
      }
    }
    return { slots: this.slots.length, used: this.used, live: this.live, filled, positive, misplaced, overloaded: +(filled * 4 > this.slots.length * 3), size: this.size };
  }

  /** The slot of the key, or the complement of the empty slot where it would go. */
  private find(key: string, h: number): number {
    const slots = this.slots;
    const mask = slots.length - 1;
    for (let i = h & mask; ; i = (i + 1) & mask) {
      const slot = slots[i];
      if (slot === 0) return ~i;
      if (slot > 0 && this.hashes[i] === h && this.keyAt(slot - 1) === key) return i;
    }
  }

  /** The keys in the table. */
  get size(): number {
    return this.live + (this.long === undefined ? 0 : this.long.size);
  }

  get(key: string): number | undefined {
    if (key.length > LONG_KEY) return this.long?.get(key);
    const i = this.find(key, hashOf(key, this.seed));
    return i < 0 ? undefined : this.slots[i] - 1;
  }

  has(key: string): boolean {
    if (key.length > LONG_KEY) return this.long !== undefined && this.long.has(key);
    return this.find(key, hashOf(key, this.seed)) >= 0;
  }

  set(key: string, at: number): this {
    if (key.length > LONG_KEY) {
      (this.long ??= new Map()).set(key, at);
      return this;
    }
    const h = hashOf(key, this.seed);
    let i = this.find(key, h);
    if (i >= 0) {
      this.slots[i] = at + 1;
      return this;
    }
    if ((this.used + 1) * 4 > this.slots.length * 3) {
      this.remake();
      i = this.find(key, h);
    }
    i = ~i;
    this.slots[i] = at + 1;
    this.hashes[i] = h;
    this.used++;
    this.live++;
    return this;
  }

  delete(key: string): boolean {
    if (key.length > LONG_KEY) return this.long !== undefined && this.long.delete(key);
    const i = this.find(key, hashOf(key, this.seed));
    if (i < 0) return false;
    this.slots[i] = -1;
    this.live--;
    if (this.live * 8 < this.slots.length && this.slots.length > SLOTS_MIN) this.remake();
    return true;
  }

  /** The slots as they should be for the keys that are in: the deleted ones go, and the table has the size that holds them at half a load (a table that is full of deleted ones is made again at the same size). */
  private remake(): void {
    const old = this.slots;
    const oldHashes = this.hashes;
    let length = SLOTS_MIN;
    while (length < (this.live + 1) * 2) length *= 2;
    const slots = new Int32Array(length);
    const hashes = new Int32Array(length);
    const mask = length - 1;
    for (let j = 0; j < old.length; j++) {
      const slot = old[j];
      if (slot <= 0) continue;
      const h = oldHashes[j];
      let i = h & mask;
      while (slots[i] !== 0) i = (i + 1) & mask;
      slots[i] = slot;
      hashes[i] = h;
    }
    this.slots = slots;
    this.hashes = hashes;
    this.used = this.live;
  }
}

/**
 * A table that has more keys than a fair share (the keys agree in the characters `partOf` reads, as a hostile peer's may). The table as it is stays (moving its entries would be a step of its own) and the keys added
 * after go to one of 64 tables picked by a hash of the whole key. The hash starts from a 32-bit number chosen at random when the table spills, which a peer does not know and so cannot choose keys that agree in it; with it
 * the new keys are shared out as evenly as any and each table grows by a step as small as the tables of the cells do. A lookup is one in the old table and, for a key that is not there, the hash (a pass over the key) and one
 * lookup in a table. It does not go back to one table when keys are deleted: it goes when the map is cleared.
 */
class Spill implements Table {
  private readonly tables: PlaceTable[] = [];
  private readonly seed = (Math.random() * 0x100000000) | 0;

  constructor(
    private readonly old: Table,
    keyAt: (place: number) => string | undefined
  ) {
    for (let i = 0; i < BLOCKED_MAP_PARTS; i++) this.tables.push(new PlaceTable(keyAt));
  }

  get(key: string): number | undefined {
    const at = this.old.get(key);
    return at !== undefined ? at : this.tableOf(key).get(key);
  }

  has(key: string): boolean {
    return this.old.has(key) || this.tableOf(key).has(key);
  }

  set(key: string, at: number): this {
    if (this.old.has(key)) this.old.set(key, at);
    else this.tableOf(key).set(key, at);
    return this;
  }

  delete(key: string): boolean {
    return this.old.delete(key) || this.tableOf(key).delete(key);
  }

  /** @internal The slots of the tables (for the tests). */
  slotCount(): number {
    return this.old.slotCount() + this.tables.reduce((total, table) => total + table.slotCount(), 0);
  }

  /** @internal The audits of the tables, added up (for the tests). */
  audit(): Audit {
    return this.tables.reduce((total, table) => addAudits(total, table.audit()), this.old.audit());
  }

  private tableOf(key: string): PlaceTable {
    return this.tables[hashOf(key, this.seed) & (BLOCKED_MAP_PARTS - 1)];
  }
}

function addAudits(a: Audit, b: Audit): Audit {
  return { slots: a.slots + b.slots, used: a.used + b.used, live: a.live + b.live, filled: a.filled + b.filled, positive: a.positive + b.positive, misplaced: a.misplaced + b.misplaced, overloaded: a.overloaded + b.overloaded, size: a.size + b.size };
}

/** @internal The hash of a key a table uses, from the seed it was made with (for the tests: keys that agree in all 32 bits). */
export const blockedMapHash = hashOf;

/** @internal The table a key of a split map is in (for the tests: how the keys of a family spread). */
export const blockedMapPart = partOf;

type Kind = 0 | 1 | 2;

/** The methods of a `Map` that only some engines have yet (the compiler's library may not know them). */
interface MapInsert {
  getOrInsert?: unknown;
  getOrInsertComputed?: unknown;
}

/** What replaced the arrays of a block that was packed: a walk that holds the old ones follows it (held by the old arrays, so it goes with them). */
const packed = new WeakMap<Array<string | undefined>, { keys: Array<string | undefined>; values: unknown[] }>();

/** How many entries before `at` are not gone: where `at` is once the gone ones are taken out. */
function liveBefore(keys: Array<string | undefined>, at: number): number {
  let live = 0;
  for (let i = 0; i < at; i++) if (keys[i] !== undefined) live++;
  return live;
}

/**
 * An iterator over a map, a plain object (a generator costs more for each entry). It keeps its own place and is known to nobody, so one that is never finished pins nothing and holds nothing up. Until the map splits it
 * hands out what the `Map` it is gives (the map keeps the keys of that `Map` when it splits, so the iteration goes on over them, taking each value from the blocks, and then over the entries added since); over the blocks it
 * goes on from its place, and when a block it is in is packed it follows the entry to its new place; when the map is cleared, it goes on with what is added after, as the iterator of a `Map` does.
 */
class Walk<V, T> implements IterableIterator<T> {
  private native: Iterator<string | [string, V]> | undefined;
  private block = 0;
  private at = 0;
  private keys: Array<string | undefined> | undefined;
  private values: V[] | undefined;
  private epoch = 0;
  private packSeen = 0;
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
      this.enter();
    } else if (this.native === undefined && this.epoch !== this.map.epoch) {
      this.enter();
    }
    if (this.native !== undefined) {
      const step = this.native.next();
      if (!step.done) return this.give(step.value);
      this.native = undefined;
      // (the iteration of the `Map` is over: when the map has split meanwhile, the entries added since are in the blocks, from where it split; when it has not, there are no blocks, and the walk is done)
      this.epoch = this.map.epoch;
      this.keys = undefined;
      this.block = this.map.tailBlock;
      this.at = 0;
    }
    for (;;) {
      if (this.keys === undefined) {
        // (read each turn: a block is added at the end while the walk goes on, and the walk then visits it)
        if (this.block >= this.map.blockCount()) return this.finish();
        this.keys = this.map.keysOf(this.block);
        this.values = this.map.valuesOf(this.block);
        this.packSeen = this.map.packs;
        if (this.keys === undefined) {
          this.block++;
          this.at = 0;
          continue;
        }
      } else if (this.packSeen !== this.map.packs) {
        this.follow();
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

  /** What the iteration of the `Map` gave: once the map has split, the `Map` holds only keys, and the value is the one in the blocks. */
  private give(raw: string | [string, V]): IteratorResult<T, undefined> {
    if (!this.map.isSplit()) return { done: false, value: (this.kind === 1 ? (raw as [string, V])[1] : raw) as T };
    const key = this.kind === 0 ? (raw as string) : (raw as [string, V])[0];
    return { done: false, value: (this.kind === 0 ? key : this.kind === 1 ? this.map.get(key) : [key, this.map.get(key)]) as T };
  }

  /** Where the walk is in the map as it is now: on the `Map` it is, or at the start of the blocks. */
  private enter(): void {
    this.epoch = this.map.epoch;
    this.keys = undefined;
    this.block = 0;
    this.at = 0;
    this.native = this.map.nativeWalk(this.kind === 0 ? 0 : 2);
  }

  /** A block has been packed since the walk took its arrays: the same entry is at a new place in the arrays that replaced them (once for each packing, which leaves the old arrays as they were). */
  private follow(): void {
    this.packSeen = this.map.packs;
    for (let moved = packed.get(this.keys!); moved !== undefined; moved = packed.get(this.keys!)) {
      this.at = liveBefore(this.keys!, this.at);
      this.keys = moved.keys;
      this.values = moved.values as V[];
    }
  }

  private finish(): IteratorResult<T, undefined> {
    this.native = undefined;
    this.keys = undefined;
    this.values = undefined;
    this.done = true;
    return { done: true, value: undefined };
  }
}

export class BlockedMap<V> extends Map<string, V> {
  /** Set once the map has split: where each key is (its block and offset), in the table the key's hash picks. */
  private places: Table[] | undefined;
  /** The blocks: the keys (`undefined` in the place of one that is gone) and the values in the same places. A block that is all gone is `undefined`. */
  private keyBlocks: Array<Array<string | undefined> | undefined> = [];
  private valueBlocks: Array<V[] | undefined> = [];
  /** The entries of each block that are not gone. */
  private liveIn: number[] = [];
  private count = 0;
  /** @internal Counts the clears: a walk over the blocks that sees it change goes on with what is added after. */
  epoch = 0;
  /** @internal Counts the blocks packed: a walk that sees it change looks for its place again. */
  packs = 0;
  /** The key at a place, for the tables (they keep none): `undefined` where the entry is gone. A closure, so that the tables of a map that is cleared and split again read the blocks it has now. */
  private readonly keyAtPlace = (place: number): string | undefined => this.keyBlocks[place >>> SHIFT]?.[place & MASK];
  /** @internal The first block of the entries added after the split (the threshold is a whole number of blocks, so the entries the `Map` had end at the end of a block): the iterations that began on the `Map` go on from there once they have given its keys. */
  tailBlock = 0;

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
    const part = partOf(key);
    const table = this.places![part];
    const at = table.get(key);
    if (at !== undefined) {
      this.valueBlocks[at >>> SHIFT]![at & MASK] = value;
      return this;
    }
    table.set(key, this.append(key, value));
    if (table instanceof PlaceTable && table.size > BLOCKED_MAP_TABLE_MAX) this.places![part] = new Spill(table, this.keyAtPlace);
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
    // (the keys the `Map` kept at the split go as the entries do, so an iteration that began on it does not give a key that is gone)
    if (super.size !== 0) super.delete(key);
    const live = --this.liveIn[block];
    if (live === 0 && block !== this.keyBlocks.length - 1) {
      // (a walk that is in this block holds its arrays, which are all gone now)
      this.keyBlocks[block] = undefined;
      this.valueBlocks[block] = undefined;
    } else if (live * 2 < keys.length && keys.length >= PACK_MIN) {
      this.pack(block);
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
  }

  /** `Map.prototype.getOrInsert` of the engines that have it, through `get` and `set` (the entry goes where the blocks look for it, and a subclass that overrides `set` sees it). */
  getOrInsert(key: string, value: V): V {
    if (typeof (Map.prototype as MapInsert).getOrInsert !== 'function') throw new TypeError('map.getOrInsert is not a function');
    if (this.has(key)) return this.get(key) as V;
    this.set(key, value);
    return value;
  }

  /** `Map.prototype.getOrInsertComputed`, the same way (the callback is called only for a key that is not there, and its value is what is stored and returned). */
  getOrInsertComputed(key: string, callback: (key: string) => V): V {
    if (typeof (Map.prototype as MapInsert).getOrInsertComputed !== 'function') throw new TypeError('map.getOrInsertComputed is not a function');
    if (typeof callback !== 'function') throw new TypeError(`${String(callback)} is not a function`);
    if (this.has(key)) return this.get(key) as V;
    const value = callback(key);
    this.set(key, value);
    return value;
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

  /** @internal The map has split into blocks. */
  isSplit(): boolean {
    return this.places !== undefined;
  }

  /** @internal The native iteration (keys, or entries) for a walk while the map is the `Map` it started as (or its keys, after the split); `undefined` once it has split. */
  nativeWalk(kind: 0 | 2): Iterator<string | [string, V]> | undefined {
    if (this.places !== undefined) return undefined;
    return kind === 0 ? super.keys() : super.entries();
  }

  /** @internal How many of the tables have spilled (for the tests). */
  spilledTables(): number {
    return this.places === undefined ? 0 : this.places.filter((table) => table instanceof Spill).length;
  }

  /** @internal The slots of the tables of places, all of them (for the tests: what the tables cost, and that they go back down). */
  placeSlots(): number {
    return this.places === undefined ? 0 : this.places.reduce((total, table) => total + table.slotCount(), 0);
  }

  /** @internal The audits of all the tables of places, added up (for the tests: after any sequence of operations `used` equals `filled`, `live` equals `positive`, `misplaced` and `overloaded` are 0 and `size` is the size of the map). */
  placeAudit(): Audit {
    return (this.places ?? []).reduce((total, table) => addAudits(total, table.audit()), { slots: 0, used: 0, live: 0, filled: 0, positive: 0, misplaced: 0, overloaded: 0, size: 0 });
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

  /**
   * Moves the entries of the map itself into the blocks, in the order they have. The `Map` keeps its keys (the values are let go) until it is cleared: an iteration that began on it goes on over them in the
   * order it has, and a key deleted from the map is deleted from it, so nothing has to know the iterations that are under way.
   */
  private split(): void {
    const places: Table[] = [];
    for (let i = 0; i < BLOCKED_MAP_PARTS; i++) places.push(new PlaceTable(this.keyAtPlace));
    const entries = [...super.entries()];
    for (const [key] of entries) super.set(key, undefined as V);
    this.places = places;
    for (const [key, value] of entries) places[partOf(key)].set(key, this.append(key, value));
    this.count = entries.length;
    this.tailBlock = this.keyBlocks.length;
  }

  /** Packs a block: the entries that are left, in their order, in a new pair of arrays (a walk that holds the old ones, which stay as they are, finds its place in the new ones). */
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
    packed.set(keys, { keys: packedKeys, values: packedValues });
    this.packs++;
    this.keyBlocks[block] = packedKeys;
    this.valueBlocks[block] = packedValues;
  }
}
