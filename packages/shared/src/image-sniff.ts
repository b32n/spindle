// What an image is, from its first bytes (S16): never from a name or a content type, which a file chooses. Bounded and linear: a few header fields are read, and
// the JPEG segments are walked once (each step moves forward by the segment's own length), so a hostile image costs no more than its size.

/** The formats told apart. The first six are drawn (a browser decodes them); the others are kept and shown as a placeholder. */
export type ImageFormat = 'png' | 'jpeg' | 'gif' | 'webp' | 'bmp' | 'svg' | 'emf' | 'wmf' | 'tiff' | 'unknown';

export interface ImageInfo {
  format: ImageFormat;
  /** Pixels, when the header gives them (not for an SVG, a metafile or an unreadable header). */
  width?: number;
  height?: number;
}

const DRAWN: ReadonlySet<ImageFormat> = new Set(['png', 'jpeg', 'gif', 'webp', 'bmp', 'svg']);

/** Whether a browser draws the format (as an `<img>`, never as markup in the page). */
export const isDrawnFormat = (format: ImageFormat): boolean => DRAWN.has(format);

const MIME: Readonly<Record<string, string>> = { png: 'image/png', jpeg: 'image/jpeg', gif: 'image/gif', webp: 'image/webp', bmp: 'image/bmp', svg: 'image/svg+xml' };

/** The media type a drawn format is given in a data URL, or `undefined` for a format that is not drawn. */
export const imageMime = (format: ImageFormat): string | undefined => (isDrawnFormat(format) ? MIME[format] : undefined);

const ascii = (b: Uint8Array, at: number, text: string): boolean => {
  if (b.length < at + text.length) return false;
  for (let i = 0; i < text.length; i++) if (b[at + i] !== text.charCodeAt(i)) return false;
  return true;
};

const u32be = (b: Uint8Array, at: number): number => ((b[at] << 24) | (b[at + 1] << 16) | (b[at + 2] << 8) | b[at + 3]) >>> 0;
const u16be = (b: Uint8Array, at: number): number => (b[at] << 8) | b[at + 1];
const u16le = (b: Uint8Array, at: number): number => b[at] | (b[at + 1] << 8);
const u32le = (b: Uint8Array, at: number): number => (b[at] | (b[at + 1] << 8) | (b[at + 2] << 16) | (b[at + 3] << 24)) >>> 0;
const i32le = (b: Uint8Array, at: number): number => b[at] | (b[at + 1] << 8) | (b[at + 2] << 16) | (b[at + 3] << 24);

function png(b: Uint8Array): ImageInfo {
  // the signature, then the IHDR chunk: length 13, its name, width and height as 32-bit big-endian numbers
  return b.length >= 24 && u32be(b, 8) === 13 && ascii(b, 12, 'IHDR') ? { format: 'png', width: u32be(b, 16), height: u32be(b, 20) } : { format: 'png' };
}

const SOF = new Set([0xc0, 0xc1, 0xc2, 0xc3, 0xc5, 0xc6, 0xc7, 0xc9, 0xca, 0xcb, 0xcd, 0xce, 0xcf]);

function jpeg(b: Uint8Array): ImageInfo {
  let at = 2;
  while (at + 4 <= b.length) {
    if (b[at] !== 0xff) break;
    const marker = b[at + 1];
    // (fill bytes, and the markers that stand alone)
    if (marker === 0xff) {
      at++;
      continue;
    }
    if (marker === 0xd8 || marker === 0x01 || (marker >= 0xd0 && marker <= 0xd7)) {
      at += 2;
      continue;
    }
    const length = u16be(b, at + 2);
    if (length < 2) break;
    if (SOF.has(marker)) return at + 9 <= b.length ? { format: 'jpeg', height: u16be(b, at + 5), width: u16be(b, at + 7) } : { format: 'jpeg' };
    // the entropy-coded data starts at the scan: no frame header after it
    if (marker === 0xda || marker === 0xd9) break;
    at += 2 + length;
  }
  return { format: 'jpeg' };
}

function webp(b: Uint8Array): ImageInfo {
  if (ascii(b, 12, 'VP8X') && b.length >= 30) return { format: 'webp', width: 1 + (b[24] | (b[25] << 8) | (b[26] << 16)), height: 1 + (b[27] | (b[28] << 8) | (b[29] << 16)) };
  if (ascii(b, 12, 'VP8L') && b.length >= 25 && b[20] === 0x2f) {
    const bits = u32le(b, 21);
    return { format: 'webp', width: 1 + (bits & 0x3fff), height: 1 + ((bits >>> 14) & 0x3fff) };
  }
  if (ascii(b, 12, 'VP8 ') && b.length >= 30 && b[23] === 0x9d && b[24] === 0x01 && b[25] === 0x2a) return { format: 'webp', width: u16le(b, 26) & 0x3fff, height: u16le(b, 28) & 0x3fff };
  return { format: 'webp' };
}

function bmp(b: Uint8Array): ImageInfo {
  const header = u32le(b, 14);
  if (header === 12 && b.length >= 22) return { format: 'bmp', width: u16le(b, 18), height: u16le(b, 20) };
  if (header >= 40 && b.length >= 26) return { format: 'bmp', width: Math.abs(i32le(b, 18)), height: Math.abs(i32le(b, 22)) };
  return { format: 'bmp' };
}

/** Whether `bytes` begin (after a byte order mark, white space, an XML declaration, comments and a document type) with an `<svg` root; at most 4 KiB are read, by a forward scan. */
function isSvg(b: Uint8Array): boolean {
  // (the decoder drops a UTF-8 byte order mark)
  const text = new TextDecoder('utf-8').decode(b.subarray(0, 4096));
  let i = 0;
  const n = text.length;
  for (;;) {
    while (i < n && (text[i] === ' ' || text[i] === '\t' || text[i] === '\n' || text[i] === '\r')) i++;
    if (text.startsWith('<?', i)) {
      const end = text.indexOf('?>', i + 2);
      if (end < 0) return false;
      i = end + 2;
    } else if (text.startsWith('<!--', i)) {
      const end = text.indexOf('-->', i + 4);
      if (end < 0) return false;
      i = end + 3;
    } else if (text.startsWith('<!', i)) {
      const end = text.indexOf('>', i + 2);
      if (end < 0) return false;
      i = end + 1;
    } else break;
  }
  if (!text.startsWith('<', i)) return false;
  const name = /^[A-Za-z][A-Za-z0-9:._-]*/.exec(text.slice(i + 1, i + 40));
  return name !== null && (name[0] === 'svg' || name[0].endsWith(':svg')) && (i + 1 + name[0].length >= n || /[\s/>]/.test(text[i + 1 + name[0].length]));
}

/** What `bytes` are, by their signature (the Windows metafiles by theirs, an SVG by its root element), with the pixels the header gives. */
export function sniffImage(bytes: Uint8Array): ImageInfo {
  const b = bytes;
  if (b.length >= 8 && b[0] === 0x89 && ascii(b, 1, 'PNG\r\n\x1a\n')) return png(b);
  if (b.length >= 3 && b[0] === 0xff && b[1] === 0xd8 && b[2] === 0xff) return jpeg(b);
  if (ascii(b, 0, 'GIF87a') || ascii(b, 0, 'GIF89a')) return b.length >= 10 ? { format: 'gif', width: u16le(b, 6), height: u16le(b, 8) } : { format: 'gif' };
  if (ascii(b, 0, 'RIFF') && ascii(b, 8, 'WEBP')) return webp(b);
  // a BMP file header is 14 bytes then a DIB header of at least 12; the reserved fields (offsets 6 to 9) are zero
  if (ascii(b, 0, 'BM') && b.length >= 26 && b[6] === 0 && b[7] === 0 && b[8] === 0 && b[9] === 0 && b[14] >= 12) return bmp(b);
  // an EMF is record type 1 and its signature, ' EMF', at byte 40 of the header
  if (b.length >= 44 && u32le(b, 0) === 1 && ascii(b, 40, ' EMF')) return { format: 'emf' };
  if ((b.length >= 4 && u32be(b, 0) === 0xd7cdc69a) || (b.length >= 4 && u32be(b, 0) === 0x01000900) || (b.length >= 4 && u32be(b, 0) === 0x02000900)) return { format: 'wmf' };
  if (b.length >= 4 && (u32be(b, 0) === 0x49492a00 || u32be(b, 0) === 0x4d4d002a)) return { format: 'tiff' };
  return isSvg(b) ? { format: 'svg' } : { format: 'unknown' };
}
