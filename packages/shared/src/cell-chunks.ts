import { BlockedMap } from './blocked-map';

// The cells of a sheet that an import received in chunks, held as the chunks (L10).
//
// The worker hands a sheet's cells over in lists of `[key, cell]` pairs. Put in a `BlockedMap` as they come, a million of them cost the page about a
// second of hashing and a second copy of every key, and the editor's open reads them once, in order, to build its own model. So a sheet is given its
// cells as the list of chunks, and `sheet.cells` stays what its type says, a `Map`: it is made (a `BlockedMap` of the same entries in the same
// order) the first time anything reads it. The open itself asks for the chunks (`takeCellChunks`) and never makes the map.

/** One chunk of a sheet's cells, in the order the sheet has them. */
export type CellChunk<V> = Array<[string, V]>;

interface Held<V> {
  chunks: Array<CellChunk<V>>;
  count: number;
}

/** What each owner holds that has not been made into a map yet. */
const held = new WeakMap<object, Held<unknown>>();

/** Makes `owner.cells` an ordinary property again, holding `cells`. */
function settle<V>(owner: { cells: Map<string, V> }, cells: Map<string, V>): void {
  held.delete(owner);
  Object.defineProperty(owner, 'cells', { value: cells, writable: true, enumerable: true, configurable: true });
}

/**
 * Gives `owner.cells` (a property that is there already: it keeps its place among the keys of the owner) the chunks to hold. The chunks must hold no key
 * twice (the caller has checked: a `Map` would have one entry for it and the chunks two), and `count` is the number of their pairs. The first read of
 * `owner.cells` makes the `BlockedMap`; a write replaces what is held.
 */
export function holdCellChunks<V>(owner: { cells: Map<string, V> }, chunks: Array<CellChunk<V>>, count: number): void {
  held.set(owner, { chunks, count });
  Object.defineProperty(owner, 'cells', {
    configurable: true,
    enumerable: true,
    get(): Map<string, V> {
      const pending = held.get(owner) as Held<V>;
      const map = new BlockedMap<V>();
      for (const chunk of pending.chunks) for (const [key, cell] of chunk) map.set(key, cell);
      settle(owner, map);
      return map;
    },
    set(value: Map<string, V>): void {
      settle(owner, value);
    },
  });
}

/** How many cells the owner has, without making its map when it is held as chunks. */
export function cellCountOf(owner: { cells: Map<string, unknown> }): number {
  return held.get(owner)?.count ?? owner.cells.size;
}

/**
 * The chunks an owner holds, or `undefined` when its cells are a map (already read, or never held as chunks). The owner is left with an empty
 * `BlockedMap`: the caller has the cells now, and consumes them the way it would have taken them out of the map. The chunk list is the caller's to
 * let go of as it goes (a slot set to an empty list frees the chunk).
 */
export function takeCellChunks<V>(owner: { cells: Map<string, V> }): Array<CellChunk<V>> | undefined {
  const pending = held.get(owner) as Held<V> | undefined;
  if (pending === undefined) return undefined;
  settle(owner, new BlockedMap<V>());
  return pending.chunks;
}
