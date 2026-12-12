import { decodeCsvBytes } from './encoding';

const utf16 = (text: string, le: boolean, bom: boolean): Uint8Array => {
  const out: number[] = bom ? (le ? [0xff, 0xfe] : [0xfe, 0xff]) : [];
  for (let i = 0; i < text.length; i++) {
    const c = text.charCodeAt(i);
    out.push(...(le ? [c & 0xff, c >> 8] : [c >> 8, c & 0xff]));
  }
  return Uint8Array.from(out);
};
const utf8 = (text: string): Uint8Array => new Uint8Array(Buffer.from(text, 'utf8'));
const TEXT = 'name,é,日本\n1,2,3\n';

describe('decodeCsvBytes', () => {
  it('reads UTF-8 and drops its byte order mark', () => {
    expect(decodeCsvBytes(utf8(TEXT))).toEqual({ text: TEXT, encoding: 'utf-8', bom: false });
    expect(decodeCsvBytes(Uint8Array.from([0xef, 0xbb, 0xbf, ...utf8(TEXT)]))).toEqual({ text: TEXT, encoding: 'utf-8', bom: true });
  });

  it('reads UTF-16 by its byte order mark, either order', () => {
    expect(decodeCsvBytes(utf16(TEXT, true, true))).toEqual({ text: TEXT, encoding: 'utf-16le', bom: true });
    expect(decodeCsvBytes(utf16(TEXT, false, true))).toEqual({ text: TEXT, encoding: 'utf-16be', bom: true });
  });

  it('reads UTF-16 without a mark when the NUL bytes of its ASCII sit at one parity', () => {
    expect(decodeCsvBytes(utf16(TEXT, true, false))).toEqual({ text: TEXT, encoding: 'utf-16le', bom: false });
    expect(decodeCsvBytes(utf16(TEXT, false, false))).toEqual({ text: TEXT, encoding: 'utf-16be', bom: false });
  });

  it('reads a file that is only a byte order mark as empty text', () => {
    expect(decodeCsvBytes(Uint8Array.from([0xef, 0xbb, 0xbf])).text).toBe('');
    expect(decodeCsvBytes(Uint8Array.from([0xff, 0xfe])).text).toBe('');
    expect(decodeCsvBytes(Uint8Array.from([0xfe, 0xff]))).toEqual({ text: '', encoding: 'utf-16be', bom: true });
    expect(decodeCsvBytes(new Uint8Array(0))).toEqual({ text: '', encoding: 'utf-8', bom: false });
  });

  it('lets the first mark decide when marks are mixed (the rest are bytes of that encoding)', () => {
    const decoded = decodeCsvBytes(Uint8Array.from([0xef, 0xbb, 0xbf, 0xff, 0xfe, 0x61]));
    expect(decoded.encoding).toBe('utf-8');
    expect(decoded.text).toBe('��a');
    // a second UTF-8 mark is a character of the text, not a second mark
    expect(decodeCsvBytes(Uint8Array.from([0xef, 0xbb, 0xbf, 0xef, 0xbb, 0xbf, 0x61])).text).toBe('﻿a');
  });

  it('reads UTF-32 LE as UTF-16 LE (not supported), without throwing', () => {
    const decoded = decodeCsvBytes(Uint8Array.from([0xff, 0xfe, 0x00, 0x00, 0x61, 0x00, 0x00, 0x00]));
    expect(decoded.encoding).toBe('utf-16le');
  });

  it('does not take UTF-8 with a few NULs, or NULs at both parities, for UTF-16', () => {
    const lone = utf8(`${'a,b\n'.repeat(100)}\0`);
    expect(decodeCsvBytes(lone).encoding).toBe('utf-8');
    expect(decodeCsvBytes(Uint8Array.from([0x61, 0x00, 0x00, 0x62])).encoding).toBe('utf-8');
    // an odd number of bytes is never UTF-16 without a mark
    expect(decodeCsvBytes(Uint8Array.from([0x61, 0x00, 0x62, 0x00, 0x63])).encoding).toBe('utf-8');
  });

  it('reads bytes that are not valid UTF-8 with U+FFFD (the fallback; no legacy code page is guessed)', () => {
    expect(decodeCsvBytes(Uint8Array.from([0x63, 0x61, 0x66, 0xe9, 0x2c, 0x31]))).toEqual({ text: 'caf�,1', encoding: 'utf-8', bom: false });
  });

  it('turns a lone UTF-16 surrogate and a cut-off last unit into U+FFFD', () => {
    expect(decodeCsvBytes(Uint8Array.from([0xff, 0xfe, 0x00, 0xd8, 0x61, 0x00])).text).toBe('�a');
    expect(decodeCsvBytes(Uint8Array.from([0xff, 0xfe, 0x61, 0x00, 0x62])).text).toBe('a�');
  });

  it('only looks at the start of a long file to tell UTF-16', () => {
    const big = utf16('a,b\n'.repeat(2000), true, false);
    expect(decodeCsvBytes(big).encoding).toBe('utf-16le');
    expect(decodeCsvBytes(big).text.length).toBe(8000);
  });
});
