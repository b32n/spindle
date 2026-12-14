// ---------------------------------------------------------------------------
// The names of a zip's entries as they are written in the file, read without a zip library.
//
// JSZip resolves `.` and `..` segments and drops empty ones (`xl/../xl/workbook.xml` becomes `xl/workbook.xml`, `a//b` becomes `a/b`)
// when it loads an archive, so a name check made on the names it hands back never sees them, and an entry so named can replace a real
// part (the last entry of a name wins). JSZip also takes an entry's name from its LOCAL header (the central directory's copy is skipped)
// or from a Unicode-path extra field. So every name an entry can be loaded under is read here: the central directory's, the local
// header's and the Unicode-path field's, and an archive in which any of them has a dot segment, or two entries share a name, is unsafe.
//
// JSZip decodes a name as UTF-8 with its own decoder when it has no `Buffer` (a browser), and that decoder accepts overlong forms
// (`C0 AE` is `.`, `C0 AF` is `/`) which `Buffer` turns into U+FFFD. A name that is not strictly valid UTF-8 can therefore be listed
// as different names by two runtimes, and one the scan cannot see through, so it is unsafe too; for a valid one both decoders agree
// with the text read here. Folders JSZip lists come from entries of the file (the load does not create parent folders), so no prefix
// of a name is a name of its own.
//
// The walk mirrors where JSZip looks (the last end-of-central-directory signature, the zip64 records, the offset correction for data
// in front of the archive), so a file cannot show this scan one directory and JSZip another; `knownName` lets the caller prove it.
// The cost is one pass over the entries (at most `maxEntries`) and their names: no entry is inflated.
// ---------------------------------------------------------------------------

const SIG_EOCD = 0x06054b50;
const SIG_ZIP64_LOCATOR = 0x07064b50;
const SIG_ZIP64_EOCD = 0x06064b50;
const SIG_CENTRAL = 0x02014b50;
const SIG_LOCAL = 0x04034b50;
const MAX32 = 0xffffffff;
const MAX16 = 0xffff;

/** What the scan found: `unreadable` (the structure is not one it can follow), `too-many` entries, or the verdict on the names. */
export type ZipNames =
  | { kind: 'unreadable' }
  | { kind: 'too-many' }
  | {
      kind: 'names';
      /** A name has a `.`, `..` or empty inner segment or is not strictly valid UTF-8, or two entries can be loaded under the same name. */
      unsafe: boolean;
      /** Every name an entry can be loaded under, as text: what JSZip may list. */
      known: Set<string>;
      /** The number of entries read from the central directory: JSZip lists one name for each. */
      entries: number;
    };

/** The last place `sig` starts in `bytes` (as JSZip looks for it), or -1. */
function lastSignature(bytes: Uint8Array, view: DataView, sig: number): number {
  let at = bytes.length - 4;
  while (at >= 0) {
    at = bytes.lastIndexOf(0x50, at);
    if (at < 0) return -1;
    if (view.getUint32(at, true) === sig) return at;
    at--;
  }
  return -1;
}

/** Whether the name `bytes[from, to)` has a `.` or `..` segment, or an empty one that is neither first nor last (those are an absolute path and a folder). */
function hasDotSegment(bytes: Uint8Array, from: number, to: number): boolean {
  let start = from;
  for (let at = from; at <= to; at++) {
    if (at < to && bytes[at] !== 0x2f) continue;
    const length = at - start;
    if (length === 0 ? start !== from && at !== to : bytes[start] === 0x2e && (length === 1 || (length === 2 && bytes[start + 1] === 0x2e))) return true;
    start = at + 1;
  }
  return false;
}

const strictUtf8 = new TextDecoder('utf-8', { fatal: true, ignoreBOM: true });

/** The name `bytes[from, to)` as text, or `undefined` when it is not strictly valid UTF-8 (overlong forms, surrogates and stray bytes included). */
function decodeName(bytes: Uint8Array, from: number, to: number): string | undefined {
  try {
    return strictUtf8.decode(bytes.subarray(from, to));
  } catch {
    return undefined;
  }
}

/** The extra fields of `[from, to)` (as JSZip reads them: a field needs five bytes), by id, as `[start, length]`; `undefined` when one runs off the file. */
function extraFields(view: DataView, size: number, from: number, to: number): Map<number, [number, number]> | undefined {
  const fields = new Map<number, [number, number]>();
  let at = from;
  while (at + 4 < to) {
    const length = view.getUint16(at + 2, true);
    if (at + 4 + length > size) return undefined;
    fields.set(view.getUint16(at, true), [at + 4, length]);
    at += 4 + length;
  }
  return fields;
}

/**
 * Read every entry's names from the central directory and the local headers of `bytes`, without a zip library, and judge them. At most
 * `maxEntries` entries are walked.
 */
export function scanZipNames(bytes: Uint8Array, maxEntries: number): ZipNames {
  const unreadable: ZipNames = { kind: 'unreadable' };
  const size = bytes.length;
  const view = new DataView(bytes.buffer, bytes.byteOffset, size);

  const eocd = lastSignature(bytes, view, SIG_EOCD);
  if (eocd < 0 || eocd + 22 > size) return unreadable;
  let directorySize = view.getUint32(eocd + 12, true);
  let directoryOffset = view.getUint32(eocd + 16, true);
  let expectedEnd = directoryOffset + directorySize;
  const zip64 = [4, 6, 8, 10].some((at) => view.getUint16(eocd + at, true) === MAX16) || directorySize === MAX32 || directoryOffset === MAX32;
  if (zip64) {
    const locator = lastSignature(bytes, view, SIG_ZIP64_LOCATOR);
    if (locator < 0 || locator + 20 > size) return unreadable;
    let record = Number(view.getBigUint64(locator + 8, true));
    if (!(record + 56 <= size && view.getUint32(record, true) === SIG_ZIP64_EOCD)) record = lastSignature(bytes, view, SIG_ZIP64_EOCD);
    if (record < 0 || record + 56 > size) return unreadable;
    directorySize = Number(view.getBigUint64(record + 40, true));
    directoryOffset = Number(view.getBigUint64(record + 48, true));
    expectedEnd = directoryOffset + directorySize + 20 + 12 + Number(view.getBigUint64(record + 4, true));
  }
  // data in front of the archive moves every offset (JSZip's "zero"); `openSafeZip` refuses a prefixed (self-extractor) file earlier, at
  // its `PK` sniff, so this is only reached by calling the scan directly. Fewer bytes than the directory says is a damaged file
  const zero = eocd - expectedEnd;
  if (zero < 0) return unreadable;

  const known = new Set<string>();
  const owner = new Map<string, number>();
  let unsafe = false;
  let count = 0;
  let at = zero + directoryOffset;
  while (at + 4 <= size && view.getUint32(at, true) === SIG_CENTRAL) {
    if (count === maxEntries) return { kind: 'too-many' };
    if (at + 46 > size) return unreadable;
    const nameLength = view.getUint16(at + 28, true);
    const extraStart = at + 46 + nameLength;
    const extraEnd = extraStart + view.getUint16(at + 30, true);
    const next = extraEnd + view.getUint16(at + 32, true);
    if (next > size) return unreadable;
    const fields = extraFields(view, size, extraStart, extraEnd);
    if (fields === undefined) return unreadable;

    // the local header offset, from the zip64 field when the record says so (the sizes come first in it, as JSZip reads it)
    let localOffset = view.getUint32(at + 42, true);
    if (localOffset === MAX32) {
      const wide = fields.get(0x0001);
      if (wide === undefined) return unreadable;
      const skip = (view.getUint32(at + 24, true) === MAX32 ? 8 : 0) + (view.getUint32(at + 20, true) === MAX32 ? 8 : 0);
      if (skip + 8 > wide[1]) return unreadable;
      localOffset = Number(view.getBigUint64(wide[0] + skip, true));
    }
    const local = zero + localOffset;
    if (local + 30 > size || view.getUint32(local, true) !== SIG_LOCAL) return unreadable;
    const localNameLength = view.getUint16(local + 26, true);
    if (local + 30 + localNameLength > size) return unreadable;

    // every name this entry can be loaded under: the central one, the local one (the one JSZip uses) and the Unicode-path one
    const spans: Array<[number, number]> = [
      [at + 46, at + 46 + nameLength],
      [local + 30, local + 30 + localNameLength],
    ];
    const unicode = fields.get(0x7075);
    if (unicode !== undefined && unicode[1] >= 5 && bytes[unicode[0]] === 1) spans.push([unicode[0] + 5, unicode[0] + unicode[1]]);

    for (const [from, to] of spans) {
      if (hasDotSegment(bytes, from, to)) unsafe = true;
      const name = decodeName(bytes, from, to);
      if (name === undefined) {
        unsafe = true;
        continue;
      }
      const seen = owner.get(name);
      if (seen !== undefined && seen !== count) unsafe = true;
      owner.set(name, count);
      known.add(name);
    }
    count++;
    at = next;
  }
  return { kind: 'names', unsafe, known, entries: count };
}
