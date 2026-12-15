// Stable ID generation for collab-safe row/column identity.
//
// 12 chars of Crockford base32 (0-9, A-Z minus I, L, O, U) gives 60 bits of
// entropy — collision-safe under the birthday bound for any realistic
// spreadsheet workload (>1e9 IDs before notable collision probability).
// IDs are generated client-side with no central coordination, so concurrent
// edits from different clients produce distinct IDs that the CRDT layer
// can merge deterministically.

const ALPHABET = '0123456789ABCDEFGHJKMNPQRSTVWXYZ';
const DEFAULT_LENGTH = 12;

/** The random bytes taken from the platform in one call: a row or column id needs 12, and a million-cell open makes 100,000 of them, so one call serves 341 ids. */
const POOL_BYTES = 4096;
const pool = new Uint8Array(POOL_BYTES);
/** Where the unused bytes of the pool begin (the pool starts spent). */
let used = POOL_BYTES;

/**
 * Generate a fresh stable ID. Default length is 12 chars (60 bits).
 * Uses crypto.getRandomValues — caller must run in a context where it exists
 * (every modern browser, Node 16+, Deno, Bun).
 * The bytes come from a pool that one call of `getRandomValues` fills; a byte is used for one character of one id and never again, so an id is
 * as random and as unlikely to repeat as one with a call of its own. A length that is not a whole number from 1 to the pool's size takes the call of its own.
 */
export function generateId(length: number = DEFAULT_LENGTH): string {
  let bytes: ArrayLike<number>;
  let at = 0;
  if (Number.isInteger(length) && length > 0 && length <= POOL_BYTES) {
    if (used + length > POOL_BYTES) {
      crypto.getRandomValues(pool);
      used = 0;
    }
    bytes = pool;
    at = used;
    used += length;
  } else {
    const own = new Uint8Array(length);
    crypto.getRandomValues(own);
    bytes = own;
  }
  let id = '';
  for (let i = 0; i < length; i++) {
    id += ALPHABET[bytes[at + i] & 31];
  }
  return id;
}
