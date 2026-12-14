/**
 * The hostile-file builders of the L11 safety probes: a zip writer and a compound-file (OLE) writer of the harness's own, built on
 * `node:zlib` only. Nothing here imports an importer, JSZip or the importers' safe-zip helpers, so a probe is not judged by the code that
 * built it. Every byte is generated at run time; no bomb is ever committed.
 */
import { constants, deflateRawSync, inflateRawSync } from 'node:zlib';

const CRC_TABLE = Uint32Array.from({ length: 256 }, (_, n) => {
  let c = n;
  for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
  return c >>> 0;
});

const crcOf = (start: number, data: Uint8Array): number => {
  let c = start;
  for (const b of data) c = CRC_TABLE[(c ^ b) & 0xff] ^ (c >>> 8);
  return c;
};

/** CRC-32 of `data` (the checksum a zip entry carries). */
export function crc32(data: Uint8Array): number {
  return (crcOf(0xffffffff, data) ^ 0xffffffff) >>> 0;
}

/** One entry of a zip to write. */
export interface ZipPart {
  /** The name as it is to be written, whatever it is (`../x`, `/x`, `C:/x`, `a\\b`). */
  name: string;
  /**
   * The content (inflated); `zeros` makes that many zero bytes, `noise` that many bytes that do not compress (the same every time),
   * `pieces` the text of a part too large to hold (hundreds of MB of XML), as the strings an iterator gives: they are deflated a block at a
   * time, so the writer holds one block and the compressed result, never the whole part.
   */
  data?: Uint8Array | string | { zeros: number } | { noise: number } | { pieces: () => Iterable<string> };
  /** The bytes of the name, as they are in both headers (an overlong UTF-8 form, which `name` cannot spell); `name` is then only a label. */
  nameBytes?: number[];
  /** The name in the local header, when it is to differ from `name` (the one in the central directory). */
  localName?: string;
  /** The size the headers declare, when it is to differ from the real one (a forged header). */
  declaredSize?: number;
  /** The compressed size the headers declare, when it is to differ from the real one. */
  declaredCompressed?: number;
  /** Set the "encrypted" bit of the entry's flags. */
  encrypted?: boolean;
  /** The unix mode in the entry's external attributes (`0o120777` is a symbolic link). */
  unixMode?: number;
}

/** `length` bytes of a fixed xorshift sequence: deflate cannot shrink them, so the compressed size is the real size. */
export function noise(length: number): Uint8Array {
  const out = new Uint8Array(length);
  let x = 0x2545f491;
  for (let i = 0; i < length; i++) {
    x ^= x << 13;
    x ^= x >>> 17;
    x ^= x << 5;
    out[i] = x & 0xff;
  }
  return out;
}

const isPieces = (data: ZipPart['data']): data is { pieces: () => Iterable<string> } => typeof data === 'object' && 'pieces' in data;

const bytesOf = (data: Exclude<ZipPart['data'], { pieces: () => Iterable<string> }>): Uint8Array => {
  if (data === undefined) return new Uint8Array(0);
  if (typeof data === 'string') return Buffer.from(data, 'utf8');
  if ('zeros' in data) return new Uint8Array(data.zeros);
  return 'noise' in data ? noise(data.noise) : data;
};

/** A part held whole: its crc, size and compressed bytes. */
function deflateWhole(raw: Uint8Array): { crc: number; size: number; packed: Buffer } {
  return { crc: crc32(raw), size: raw.length, packed: raw.length === 0 ? Buffer.alloc(0) : deflateRawSync(raw) };
}

/** The block, in characters, that a streamed part is deflated in: large enough to compress as real text does, small enough to hold. */
const BLOCK_CHARS = 1024 * 1024;
/** An empty final block of a raw deflate stream (static Huffman, no symbols): what ends a stream whose earlier blocks were each ended with a sync flush. */
const DEFLATE_END = Buffer.from([0x03, 0x00]);

/** A part given as pieces, deflated one block at a time (each ended on a byte boundary, so the blocks join into one valid stream): its crc, size and compressed bytes. */
function deflatePieces(pieces: Iterable<string>): { crc: number; size: number; packed: Buffer } {
  const packed: Buffer[] = [];
  let crc = 0xffffffff;
  let size = 0;
  let pending: string[] = [];
  let pendingChars = 0;
  const flush = (): void => {
    const block = Buffer.from(pending.join(''), 'utf8');
    pending = [];
    pendingChars = 0;
    crc = crcOf(crc, block);
    size += block.length;
    packed.push(deflateRawSync(block, { level: 1, finishFlush: constants.Z_SYNC_FLUSH }));
  };
  for (const piece of pieces) {
    pending.push(piece);
    pendingChars += piece.length;
    if (pendingChars >= BLOCK_CHARS) flush();
  }
  if (pendingChars > 0) flush();
  return { crc: (crc ^ 0xffffffff) >>> 0, size, packed: size === 0 ? Buffer.alloc(0) : Buffer.concat([...packed, DEFLATE_END]) };
}

const u16 = (n: number): number[] => [n & 0xff, (n >>> 8) & 0xff];
const u32 = (n: number): number[] => [n & 0xff, (n >>> 8) & 0xff, (n >>> 16) & 0xff, (n >>> 24) & 0xff];

/** A zip archive (deflate for every entry with content, one local header and one central record each; no zip64). */
export function buildZip(parts: ZipPart[]): Uint8Array {
  const out: Buffer[] = [];
  const central: Buffer[] = [];
  let offset = 0;
  for (const part of parts) {
    const name = part.nameBytes === undefined ? Buffer.from(part.name, 'utf8') : Buffer.from(part.nameBytes);
    const localName = part.localName === undefined ? name : Buffer.from(part.localName, 'utf8');
    const body = isPieces(part.data) ? deflatePieces(part.data.pieces()) : deflateWhole(bytesOf(part.data));
    const { packed } = body;
    const method = body.size === 0 ? 0 : 8;
    const flags = part.encrypted ? 1 : 0;
    const size = part.declaredSize ?? body.size;
    const packedSize = part.declaredCompressed ?? packed.length;
    const crc = body.crc;
    // a fixed DOS time and date (1980-01-01) so the same call gives the same bytes
    const local = Buffer.from([0x50, 0x4b, 3, 4, ...u16(20), ...u16(flags), ...u16(method), ...u16(0), ...u16(0x21), ...u32(crc), ...u32(packedSize), ...u32(size), ...u16(localName.length), ...u16(0)]);
    central.push(
      Buffer.concat([
        Buffer.from([0x50, 0x4b, 1, 2, ...u16(part.unixMode === undefined ? 20 : 0x314), ...u16(20), ...u16(flags), ...u16(method), ...u16(0), ...u16(0x21), ...u32(crc), ...u32(packedSize), ...u32(size), ...u16(name.length), ...u16(0), ...u16(0), ...u16(0), ...u16(0), ...u32(part.unixMode === undefined ? 0 : (part.unixMode << 16) >>> 0), ...u32(offset)]),
        name,
      ])
    );
    out.push(local, localName, packed);
    offset += local.length + localName.length + packed.length;
  }
  const directory = Buffer.concat(central);
  const end = Buffer.from([0x50, 0x4b, 5, 6, ...u16(0), ...u16(0), ...u16(parts.length), ...u16(parts.length), ...u32(directory.length), ...u32(offset), ...u16(0)]);
  return new Uint8Array(Buffer.concat([...out, directory, end]));
}

/** `count` empty entries named `p0.xml`, `p1.xml`... after the parts given: a package with many entries (a few bytes each). */
export function manyEntries(base: ZipPart[], count: number): ZipPart[] {
  return [...base, ...Array.from({ length: count }, (_, i) => ({ name: `pad/p${i}.xml` }))];
}

const OLE_MAGIC = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];

/**
 * A compound file (the container of the legacy binary Office formats and of an encrypted package): the 8-byte signature, a header
 * sector, and one directory sector naming `streams` as UTF-16LE. Only the names are meaningful: the file is not one an application
 * would open, which is the point (it is what the importers see before any parsing).
 */
export function buildOle(streams: string[]): Uint8Array {
  const header = Buffer.alloc(512);
  Buffer.from(OLE_MAGIC).copy(header);
  header.writeUInt16LE(0x3e, 24);
  header.writeUInt16LE(3, 26);
  header.writeUInt16LE(0xfffe, 28);
  header.writeUInt16LE(9, 30);
  header.writeUInt16LE(6, 32);
  const directory = Buffer.alloc(512);
  ['Root Entry', ...streams].slice(0, 4).forEach((name, i) => {
    const at = i * 128;
    directory.write(name, at, 'utf16le');
    directory.writeUInt16LE((name.length + 1) * 2, at + 64);
    directory.writeUInt8(i === 0 ? 5 : 2, at + 66);
  });
  return new Uint8Array(Buffer.concat([header, directory]));
}

/**
 * The text of every entry of a zip this module or an exporter wrote (stored or deflated, no zip64), by name: read from the central
 * directory, with `node:zlib` only. For reading what an exporter wrote without the importer.
 */
export function readZipText(bytes: Uint8Array): Map<string, string> {
  const buf = Buffer.from(bytes);
  const out = new Map<string, string>();
  let end = buf.length - 22;
  while (end >= 0 && buf.readUInt32LE(end) !== 0x06054b50) end--;
  if (end < 0) return out;
  const count = buf.readUInt16LE(end + 10);
  let at = buf.readUInt32LE(end + 16);
  for (let i = 0; i < count; i++) {
    const method = buf.readUInt16LE(at + 10);
    const packed = buf.readUInt32LE(at + 20);
    const nameLength = buf.readUInt16LE(at + 28);
    const extra = buf.readUInt16LE(at + 30);
    const comment = buf.readUInt16LE(at + 32);
    const local = buf.readUInt32LE(at + 42);
    const name = buf.toString('utf8', at + 46, at + 46 + nameLength);
    const start = local + 30 + buf.readUInt16LE(local + 26) + buf.readUInt16LE(local + 28);
    const body = buf.subarray(start, start + packed);
    out.set(name, (method === 8 ? inflateRawSync(body) : body).toString('utf8'));
    at += 46 + nameLength + extra + comment;
  }
  return out;
}
