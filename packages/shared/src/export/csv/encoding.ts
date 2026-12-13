// Text encoding of a CSV file's bytes. A byte order mark decides; without one the text is UTF-8 unless the bytes
// are plainly UTF-16 (documented in documentation/import-loss.md). Nothing here throws: bytes that are not valid
// in the encoding become U+FFFD, as `File.text()` did before.

export type CsvEncoding = 'utf-8' | 'utf-16le' | 'utf-16be';

export interface DecodedCsv {
  text: string;
  encoding: CsvEncoding;
  /** The file began with a byte order mark (which is not part of `text`). */
  bom: boolean;
}

/** How many bytes are looked at to tell UTF-16 without a mark (the NULs of its ASCII characters show at once). */
const SNIFF_BYTES = 1024;

/**
 * UTF-16 without a byte order mark: an even number of bytes, NUL bytes at one parity only (the high byte of an ASCII
 * character: odd offsets for little endian, even for big endian), and at least a quarter of the byte pairs sampled
 * having one. A UTF-8 file with a stray NUL does not qualify (a few NULs, or both parities); a UTF-16 file with no ASCII
 * at all (only CJK, Cyrillic...) has no NUL to show and is read as UTF-8, which the documentation says.
 */
function sniffUtf16(bytes: Uint8Array): CsvEncoding | null {
  const end = Math.min(bytes.length, SNIFF_BYTES) & ~1;
  if (bytes.length % 2 !== 0 || end === 0) return null;
  let even = 0;
  let odd = 0;
  for (let i = 0; i < end; i += 2) {
    if (bytes[i] === 0) even++;
    if (bytes[i + 1] === 0) odd++;
  }
  const pairs = end / 2;
  if (odd * 4 >= pairs && even === 0) return 'utf-16le';
  if (even * 4 >= pairs && odd === 0) return 'utf-16be';
  return null;
}

/** The text of a CSV file's bytes, the encoding chosen and whether a byte order mark was dropped. */
export function decodeCsvBytes(bytes: Uint8Array): DecodedCsv {
  let encoding: CsvEncoding = 'utf-8';
  let offset = 0;
  if (bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) {
    offset = 3;
  } else if (bytes[0] === 0xff && bytes[1] === 0xfe) {
    // (FF FE 00 00 is UTF-32 LE in some files; it is read as UTF-16 LE then, as UTF-32 is not supported)
    encoding = 'utf-16le';
    offset = 2;
  } else if (bytes[0] === 0xfe && bytes[1] === 0xff) {
    encoding = 'utf-16be';
    offset = 2;
  } else {
    encoding = sniffUtf16(bytes) ?? 'utf-8';
  }
  const text = new TextDecoder(encoding, { fatal: false, ignoreBOM: true }).decode(bytes.subarray(offset));
  return { text, encoding, bom: offset > 0 };
}
