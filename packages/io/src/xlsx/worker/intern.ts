import { isMap } from './protocol';

// ---------------------------------------------------------------------------
// Long strings on the wire (S20). Structured clone writes a string each time it meets it: a result that holds one string many times over (a number format
// code of megabytes that 900 cell formats share, a shared string of 32,767 characters that a million cells name) costs the page the string times the number of
// places, where on the calling thread it costs the string once (the reader's result holds one string and many references to it). So a string of
// `MIN_INTERNED_CHARS` or more is sent once, in a `strings` message, and every place that holds it carries `{ "\0s": its number }`; the page side puts the one string back in
// each place, and the result is again one string and many references. Shorter strings go as they are: their repeats cost what the reader's own copies of them cost.
// ---------------------------------------------------------------------------

/** Strings of this many characters or more go through the table. */
export const MIN_INTERNED_CHARS = 1024;
/** The key of the object that stands for a table string: a NUL is not a character an XML name or a cell reference can hold. */
export const STRING_KEY = '\u0000s';
/** The most strings a table holds (the page side refuses a worker that sends more). */
export const MAX_TABLE_STRINGS = 1_048_576;
/** The most characters one `strings` message carries (one string longer than that goes alone; a string has `MIN_INTERNED_CHARS` or more, so that is at most 4,096 of them): a message stays a bounded clone however many strings the file holds. */
export const MAX_CHARS_PER_MESSAGE = 4_194_304;

type Container = unknown[] | Map<unknown, unknown> | Set<unknown> | Record<string, unknown>;

const isStandIn = (value: unknown): value is { [STRING_KEY]: number } => {
  if (typeof value !== 'object' || value === null || Array.isArray(value) || isMap(value)) return false;
  const keys = Object.keys(value);
  return keys.length === 1 && keys[0] === STRING_KEY;
};

/**
 * Walks `root` (arrays, `Map`s, `Set`s and plain objects, to any depth, each object once) and calls `visit(value)` for every value held in them, replacing it by what `visit` returns when that
 * is not the value itself. Iterative, so the depth of what a file builds cannot exhaust the stack; `Uint8Array`s and other things are left alone.
 */
function walk(root: unknown, visit: (value: unknown) => unknown): unknown {
  const top = visit(root);
  if (top !== root) return top;
  const seen = new Set<unknown>();
  const stack: Container[] = [];
  const push = (value: unknown): void => {
    if (typeof value !== 'object' || value === null || seen.has(value) || ArrayBuffer.isView(value)) return;
    seen.add(value);
    stack.push(value as Container);
  };
  push(root);
  while (stack.length > 0) {
    const container = stack.pop() as Container;
    if (Array.isArray(container)) {
      for (let i = 0; i < container.length; i++) {
        const next = visit(container[i]);
        if (next !== container[i]) container[i] = next;
        else push(next);
      }
    } else if (isMap(container)) {
      for (const [k, v] of container) {
        const next = visit(v);
        if (next !== v) container.set(k, next);
        else push(v);
      }
    } else if (Object.prototype.toString.call(container) === '[object Set]') {
      // (a set's members are strings and numbers: a long string in one is replaced by rebuilding the set)
      const set = container as Set<unknown>;
      const members = [...set];
      let changed = false;
      const mapped = members.map((m) => {
        const next = visit(m);
        if (next !== m) changed = true;
        else push(m);
        return next;
      });
      if (changed) {
        set.clear();
        for (const m of mapped) set.add(m);
      }
    } else {
      const object = container as Record<string, unknown>;
      for (const key of Object.keys(object)) {
        const next = visit(object[key]);
        if (next !== object[key]) object[key] = next;
        else push(next);
      }
    }
  }
  return root;
}

/** How deep a value may be before the table refuses it (the reader's trees stop at the XML depth limit, 256, and its objects are shallower still). */
const MAX_DEPTH = 1_000;

/** The sending side: gives each long string a number the first time it is met and remembers it. */
export class StringTable {
  private readonly ids = new Map<string, number>();
  private fresh: string[] = [];
  /** How many of `fresh` have been taken already. */
  private taken = 0;

  /**
   * `value` with each long string in it replaced by its stand-in. What holds none is returned as it is, and what holds one is copied (the reader's result has frozen objects, and
   * what is copied is only the path to the string): `value` is not changed. Throws on an object that already looks like a stand-in (nothing the reader makes does) and on a value deeper than `MAX_DEPTH`.
   */
  encode<T>(value: T): T {
    return this.copy(value, new Map(), 0) as T;
  }

  private copy(value: unknown, done: Map<object, unknown>, depth: number): unknown {
    if (typeof value === 'string') return value.length < MIN_INTERNED_CHARS ? value : this.standIn(value);
    if (typeof value !== 'object' || value === null || ArrayBuffer.isView(value)) return value;
    // an object held in many places (900 cell formats name one style) is looked at once
    if (done.has(value)) return done.get(value);
    if (depth > MAX_DEPTH) throw new Error('a value deeper than the table walks');
    if (isStandIn(value)) throw new Error('a value that looks like a table string');
    let out: unknown = value;
    if (Array.isArray(value)) {
      const items = value.map((item) => this.copy(item, done, depth + 1));
      if (items.some((item, i) => item !== value[i])) out = items;
    } else if (isMap(value)) {
      const before = [...value];
      const entries = before.map(([k, v]) => [k, this.copy(v, done, depth + 1)] as const);
      if (entries.some(([, v], i) => v !== before[i][1])) out = new Map(entries);
    } else if (Object.prototype.toString.call(value) === '[object Set]') {
      const members = [...(value as Set<unknown>)];
      const copies = members.map((m) => this.copy(m, done, depth + 1));
      if (copies.some((m, i) => m !== members[i])) out = new Set(copies);
    } else {
      const object = value as Record<string, unknown>;
      const keys = Object.keys(object);
      const copies = keys.map((k) => this.copy(object[k], done, depth + 1));
      if (copies.some((c, i) => c !== object[keys[i]])) {
        // (defined, not assigned: a key of `__proto__` is a property of the file's, not the object's prototype)
        const copy: Record<string, unknown> = {};
        keys.forEach((k, i) => Object.defineProperty(copy, k, { value: copies[i], enumerable: true, writable: true, configurable: true }));
        out = copy;
      }
    }
    done.set(value, out);
    return out;
  }

  private standIn(text: string): { [STRING_KEY]: number } {
    let id = this.ids.get(text);
    if (id === undefined) {
      id = this.ids.size;
      this.ids.set(text, id);
      this.fresh.push(text);
    }
    return { [STRING_KEY]: id };
  }

  /**
   * The next strings met and not yet taken, with the number of the first (undefined when there are none): up to `MAX_CHARS_PER_MESSAGE` characters of them
   * (one string at least), so call it until it returns undefined.
   */
  take(): { first: number; list: string[] } | undefined {
    if (this.taken >= this.fresh.length) {
      this.fresh = [];
      this.taken = 0;
      return undefined;
    }
    const first = this.ids.size - (this.fresh.length - this.taken);
    let end = this.taken;
    let chars = 0;
    while (end < this.fresh.length && (end === this.taken || chars + this.fresh[end].length <= MAX_CHARS_PER_MESSAGE)) {
      chars += this.fresh[end].length;
      end++;
    }
    const list = this.fresh.slice(this.taken, end);
    this.taken = end;
    return { first, list };
  }
}

/** The receiving side: holds the table and puts its strings back. */
export class StringRestorer {
  private readonly table: string[] = [];

  get size(): number {
    return this.table.length;
  }

  /** Adds `list` as the strings from number `first` on; false when it is not what the table expects next (a gap, a repeat, a non-string, too many). */
  add(first: unknown, list: unknown): boolean {
    if (first !== this.table.length || !Array.isArray(list) || list.length === 0 || this.table.length + list.length > MAX_TABLE_STRINGS) return false;
    if (!list.every((s) => typeof s === 'string')) return false;
    // (a loop: a spread of a list this long into a call exhausts the stack)
    for (const s of list as string[]) this.table.push(s);
    return true;
  }

  /** `value` with each stand-in (in place) replaced by its string; false-y `undefined` for the whole when a stand-in names a string the table does not have. */
  restore<T>(value: T): T | undefined {
    let missing = false;
    const result = walk(value, (v) => {
      if (!isStandIn(v)) return v;
      const id = (v as { [STRING_KEY]: unknown })[STRING_KEY];
      if (typeof id !== 'number' || !Number.isInteger(id) || id < 0 || id >= this.table.length) {
        missing = true;
        return v;
      }
      return this.table[id];
    });
    return missing ? undefined : (result as T);
  }
}
