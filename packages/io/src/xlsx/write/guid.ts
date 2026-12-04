// ---------------------------------------------------------------------------
// A GUID made from a text, the same one every time: the ids of threaded comments and persons are such names, so the package has no random
// part and the same workbook gives the same bytes. Four runs of FNV-1a (32 bits, each with its own basis) make the 128 bits; the version
// and variant bits are set as a version 4 GUID has them, which is what a reader that checks the form wants.
// ---------------------------------------------------------------------------

const BASES = [0x811c9dc5, 0x01000193, 0xcbf29ce4, 0x84222325];

function fnv(text: string, basis: number): number {
  let h = basis >>> 0;
  for (let i = 0; i < text.length; i++) {
    h ^= text.charCodeAt(i);
    h = Math.imul(h, 0x01000193) >>> 0;
  }
  return h >>> 0;
}

const hex = (n: number, width: number): string => n.toString(16).toUpperCase().padStart(width, '0');

/** `{XXXXXXXX-XXXX-4XXX-YXXX-XXXXXXXXXXXX}` for a seed: always the same GUID for the same seed. */
export function guid(seed: string): string {
  const [a, b, c, d] = BASES.map((basis, i) => fnv(`${i}:${seed}`, basis));
  const variant = 8 + (c >>> 28 & 3);
  return `{${hex(a, 8)}-${hex(b >>> 16, 4)}-4${hex(b & 0xfff, 3)}-${variant.toString(16).toUpperCase()}${hex(c & 0xfff, 3)}-${hex(d, 8)}${hex(c >>> 12 & 0xffff, 4)}}`;
}

/** A GUID in braces as the file writes them (any case). */
export const isGuid = (text: unknown): text is string => typeof text === 'string' && /^\{[0-9A-Fa-f]{8}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{12}\}$/.test(text);
