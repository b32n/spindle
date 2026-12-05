// ---------------------------------------------------------------------------
// The XML text the package writer builds parts from: escaping, the `_xHHHH_` escapes of a string item, and a sink that keeps a part
// that can be hundreds of megabytes as bytes (a part of a million cells would be a string of that many characters; a string has a
// hard length limit and costs two bytes a character as soon as it holds one that is not Latin-1).
// ---------------------------------------------------------------------------

export const XML_DECLARATION = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

export const NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
export const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
export const NS_PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
export const NS_CT = 'http://schemas.openxmlformats.org/package/2006/content-types';

/** Text for an element: the characters that start markup are escaped. Anything XML cannot hold is the caller's to remove first (`stringItem` escapes it). */
export const xmlText = (text: string): string => (/[&<>]/.test(text) ? text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;') : text);

/** Text for an attribute value in double quotes: the quote and the white space a parser would normalise away are written as references. */
export const xmlAttr = (text: string): string =>
  /[&<>"\t\n\r]/.test(text) ? xmlText(text).replace(/"/g, '&quot;').replace(/\t/g, '&#9;').replace(/\n/g, '&#10;').replace(/\r/g, '&#13;') : text;

/** What a string item cannot hold as itself: controls other than tab and line feed (a carriage return is normalised away by a parser), the two non-characters, a lone surrogate. */
// eslint-disable-next-line no-control-regex -- the point of the expression: the characters XML 1.0 forbids, and CR
const NEEDS_ESCAPE = /[\u0000-\u0008\u000B-\u001F\uFFFE\uFFFF]|[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/;
/** An underscore that would read as the start of an escape (`_x0041_` is the text of a cell, not the letter): `_x005F_` stands for it. The escape's closing underscore may be a character that is itself about to be escaped (`_x0001` then a control character), so the lookahead takes those too. */
// eslint-disable-next-line no-control-regex -- as above
const LOOKS_LIKE_ESCAPE = /_(?=x[0-9a-fA-F]{4}(?:_|[\u0000-\u0008\u000B-\u001F\uFFFE\uFFFF]))/g;
/** A lone surrogate half: it has no character to escape and is left out. */
const LONE_SURROGATE = /[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g;
// eslint-disable-next-line no-control-regex -- as above
const CONTROLS = /[\u0000-\u0008\u000B-\u001F\uFFFE\uFFFF]/g;
/** Whether the text has a lone surrogate half (`stringItem` leaves it out). */
export const hasLoneSurrogate = (text: string): boolean => /[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/.test(text);
/** Text with white space at an end (or a tab or line feed): a reader would trim it unless `xml:space="preserve"` is said. */
const NEEDS_PRESERVE = /^[ \t\n\r]|[ \t\n\r]$|[\t\n]/;

const hex4 = (code: number): string => `_x${code.toString(16).toUpperCase().padStart(4, '0')}_`;

/**
 * The text of a string item (`<t>`, or a `<v>` of a formula's text result) as the file stores it: markup escaped, and a character XML
 * cannot hold written as the `_xHHHH_` escape Excel uses (`_x000D_` for a carriage return). A lone surrogate half has no character to
 * escape, so it is left out. The reader decodes the escapes, so the text reads back as it was.
 */
export function stringItem(text: string): string {
  // (in this order: leaving out a lone half can join an `_x0041` to a `_`, and an escape written for a control character must not be guarded as if the text had it)
  let out = NEEDS_ESCAPE.test(text) ? text.replace(LONE_SURROGATE, '') : text;
  if (out.includes('_x')) out = out.replace(LOOKS_LIKE_ESCAPE, '_x005F_');
  if (NEEDS_ESCAPE.test(out)) out = out.replace(CONTROLS, (c) => hex4(c.charCodeAt(0)));
  return xmlText(out);
}

/** The attribute that keeps the white space of a `<t>` (empty when the text has none that matters). */
export const preserveAttr = (text: string): string => (NEEDS_PRESERVE.test(text) ? ' xml:space="preserve"' : '');

/** `text` as at most `max` UTF-16 code units, never ending half way through a surrogate pair. */
export function cutText(text: string, max: number): string {
  if (text.length <= max) return text;
  const last = text.charCodeAt(max - 1);
  return text.slice(0, last >= 0xd800 && last <= 0xdbff ? max - 1 : max);
}

/**
 * Collects the text of one part and keeps it as UTF-8 bytes. Text is gathered in a string of up to `FLUSH` characters, which is then
 * encoded into one chunk; `bytes` joins the chunks (the one copy of the part that is made).
 */
export class XmlSink {
  private static readonly FLUSH = 1 << 16;
  private static readonly encoder = new TextEncoder();
  private chunks: Uint8Array[] = [];
  private pending = '';
  private length = 0;

  write(text: string): void {
    this.pending += text;
    if (this.pending.length >= XmlSink.FLUSH) this.flush();
  }

  private flush(): void {
    if (this.pending.length === 0) return;
    const chunk = XmlSink.encoder.encode(this.pending);
    this.chunks.push(chunk);
    this.length += chunk.length;
    this.pending = '';
  }

  /** The part's bytes. The sink is empty afterwards. */
  bytes(): Uint8Array {
    this.flush();
    const out = new Uint8Array(this.length);
    let at = 0;
    for (const chunk of this.chunks) {
      out.set(chunk, at);
      at += chunk.length;
    }
    this.chunks = [];
    this.length = 0;
    return out;
  }
}
