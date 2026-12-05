import { decodeStringEscapes } from '../read/shared-strings';
import { parseXml } from '../xml';
import { cutText, NS_CT, NS_MAIN, NS_PKG_REL, NS_R, preserveAttr, stringItem, XML_DECLARATION, XmlSink, xmlAttr, xmlText } from './xml';

// The XML text the package writer builds parts from (S14): escaping, the `_xHHHH_` escapes of a string item, and the byte sink.

describe('constants', () => {
  it('are the namespaces and the declaration of an OOXML part', () => {
    expect(XML_DECLARATION).toBe('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n');
    expect(NS_MAIN).toBe('http://schemas.openxmlformats.org/spreadsheetml/2006/main');
    expect(NS_R).toBe('http://schemas.openxmlformats.org/officeDocument/2006/relationships');
    expect(NS_PKG_REL).toBe('http://schemas.openxmlformats.org/package/2006/relationships');
    expect(NS_CT).toBe('http://schemas.openxmlformats.org/package/2006/content-types');
  });
});

describe('xmlText', () => {
  it('escapes the three characters that start markup, & first so nothing is escaped twice', () => {
    expect(xmlText('a&b<c>d')).toBe('a&amp;b&lt;c&gt;d');
    expect(xmlText('&lt;')).toBe('&amp;lt;');
    expect(xmlText('&&<<>>')).toBe('&amp;&amp;&lt;&lt;&gt;&gt;');
  });
  it('returns the very text when there is nothing to escape, and leaves quotes, tabs and line breaks alone', () => {
    const plain = `it's "fine"\t\r\n é 😀`;
    expect(xmlText(plain)).toBe(plain);
    expect(xmlText('')).toBe('');
  });
  it('keeps a text of 32,767 characters whole, escaped', () => {
    expect(xmlText('<'.repeat(32_767))).toBe('&lt;'.repeat(32_767));
  });
});

describe('xmlAttr', () => {
  it('writes the quote and the white space a parser would normalise away as references', () => {
    expect(xmlAttr('say "hi"\t\r\n&<>')).toBe('say &quot;hi&quot;&#9;&#13;&#10;&amp;&lt;&gt;');
  });
  it('leaves an apostrophe and plain text alone', () => {
    expect(xmlAttr(`it's`)).toBe(`it's`);
    expect(xmlAttr('plain é 😀')).toBe('plain é 😀');
  });
  it('reads back through the repo parser as the text it was given (tab, CR and LF are not normalised to spaces)', () => {
    const value = 'a "q" \t b\r\nc\nd\re & <x> \'y\'';
    const root = parseXml(`<a v="${xmlAttr(value)}"/>`);
    expect(root?.attrs.v).toBe(value);
  });
});

describe('stringItem', () => {
  it('escapes markup and passes ordinary text through', () => {
    expect(stringItem('a & b < c > d')).toBe('a &amp; b &lt; c &gt; d');
    expect(stringItem('é 😀 \t\n')).toBe('é 😀 \t\n');
  });
  it('writes a carriage return as _x000D_ and the other controls as their escape (tab and line feed stay)', () => {
    expect(stringItem('a\rb')).toBe('a_x000D_b');
    expect(stringItem('\u0000\u0001\u0008\u000B\u000C\u000E\u001F')).toBe('_x0000__x0001__x0008__x000B__x000C__x000E__x001F_');
    expect(stringItem('\uFFFE\uFFFF')).toBe('_xFFFE__xFFFF_');
    expect(stringItem('\t\n')).toBe('\t\n');
  });
  it('leaves out a lone surrogate half, keeps a pair', () => {
    expect(stringItem('a\uD800b')).toBe('ab');
    expect(stringItem('a\uDC00b')).toBe('ab');
    expect(stringItem('\uD800')).toBe('');
    expect(stringItem('\uDBFF􏿿')).toBe('\uDBFF􏿿'.slice(1));
    expect(stringItem('x😀y')).toBe('x😀y');
    expect(stringItem('\uDE00\uD83D')).toBe('');
  });
  it('writes the underscore that would read as an escape as _x005F_', () => {
    expect(stringItem('_x0041_')).toBe('_x005F_x0041_');
    expect(stringItem('_x005F_')).toBe('_x005F_x005F_');
    expect(stringItem('_x00ZZ_ _x41_ _x0041 x0041_ _')).toBe('_x00ZZ_ _x41_ _x0041 x0041_ _');
    expect(stringItem('a_x0041_b_x0042_')).toBe('a_x005F_x0041_b_x005F_x0042_');
  });
  it('does not guard the escape it writes itself (a control character after an underscore)', () => {
    expect(stringItem('\u0001')).toBe('_x0001_');
    expect(stringItem('_\u0001')).toBe('__x0001_');
    expect(stringItem('\r')).toBe('_x000D_');
  });
  it('guards an underscore that only looks like an escape because the next character will be escaped', () => {
    // `_x0001` then a control: the output would be `_x0001_x0001_`, which reads as an escape of U+0001 and the text `x0001_`
    expect(stringItem('_x0001\u0001')).toBe('_x005F_x0001_x0001_');
    expect(stringItem('_x0041\r')).toBe('_x005F_x0041_x000D_');
  });
  it('guards an underscore that only looks like an escape because a lone surrogate between was left out', () => {
    expect(stringItem('_x0041\uD800_')).toBe('_x005F_x0041_');
  });
  it('round-trips through the repo reader (decodeStringEscapes) for hostile mixes', () => {
    const texts = [
      '_x0041_', '_x005F_', '_x005F_x0041_', '_x000D_', 'a\rb\r\nc', '\u0000', '_\u0001', '_x0001\u0001', '_x0001\r', '__x0001_', '_x_x0041__',
      '_x0041_\u0001_x0041_', 'plain', '', '_', '__', '_x', '_x0', '_x00000_', '_X0041_', '_x004G_', '\uFFFE_x0041_', '_x0000\u0000_', '😀_x0041_😀',
    ];
    for (const text of texts) expect(decodeStringEscapes(xmlUnescape(stringItem(text)))).toBe(text);
    // lone surrogates cannot be kept: they are the one thing the text does not come back with
    expect(decodeStringEscapes(xmlUnescape(stringItem('a\uD800b')))).toBe('ab');
  });
  it('round-trips every code unit below 0x100 and a spread of others', () => {
    for (let code = 0; code < 0x100; code++) {
      const text = `_x${String.fromCharCode(code)}x0041_${String.fromCharCode(code)}_`;
      expect(decodeStringEscapes(xmlUnescape(stringItem(text)))).toBe(text);
    }
  });
  it('holds a 32,767-character text with escapes and gives it back', () => {
    const text = '_x0041_\r'.repeat(32_767 / 8 | 0) + 'z'.repeat(32_767 % 8);
    expect(text.length).toBe(32_767);
    expect(decodeStringEscapes(xmlUnescape(stringItem(text)))).toBe(text);
  });
});

/** The five predefined entities undone, as a parser does for the text of an element. */
const xmlUnescape = (text: string): string => text.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&');

describe('preserveAttr', () => {
  it('asks for preserved space when the text has white space at an end or a tab or line feed', () => {
    for (const text of [' a', 'a ', '\ta', 'a\t', '\na', 'a\n', '\ra', 'a\r', 'a\tb', 'a\nb', ' ', '\r']) expect(preserveAttr(text)).toBe(' xml:space="preserve"');
  });
  it('says nothing for text with only inner spaces or none', () => {
    for (const text of ['', 'a', 'a b', 'a  b', 'a ']) expect(preserveAttr(text)).toBe('');
  });
});

describe('cutText', () => {
  it('returns text within the limit as it is', () => {
    expect(cutText('abc', 3)).toBe('abc');
    expect(cutText('abc', 10)).toBe('abc');
    expect(cutText('', 0)).toBe('');
  });
  it('cuts to the limit in code units', () => {
    expect(cutText('abcdef', 4)).toBe('abcd');
    expect(cutText('a'.repeat(40_000), 32_767)).toHaveLength(32_767);
  });
  it('never ends half way through a surrogate pair', () => {
    expect(cutText('ab😀cd', 3)).toBe('ab');
    expect(cutText('ab😀cd', 4)).toBe('ab😀');
    expect(cutText('😀😀', 1)).toBe('');
    expect(cutText('a'.repeat(32_766) + '😀', 32_767)).toBe('a'.repeat(32_766));
  });
});

describe('XmlSink', () => {
  const decode = (bytes: Uint8Array): string => new TextDecoder().decode(bytes);

  it('gives the bytes of what was written, as UTF-8', () => {
    const sink = new XmlSink();
    sink.write('a');
    sink.write('é');
    sink.write('😀');
    const bytes = sink.bytes();
    expect(bytes).toBeInstanceOf(Uint8Array);
    expect([...bytes]).toEqual([0x61, 0xc3, 0xa9, 0xf0, 0x9f, 0x98, 0x80]);
  });
  it('gives no bytes for nothing, and writing an empty text changes nothing', () => {
    const sink = new XmlSink();
    expect(sink.bytes()).toHaveLength(0);
    sink.write('');
    expect(sink.bytes()).toHaveLength(0);
  });
  it('is empty again after bytes()', () => {
    const sink = new XmlSink();
    sink.write('first');
    expect(decode(sink.bytes())).toBe('first');
    expect(sink.bytes()).toHaveLength(0);
    sink.write('second');
    expect(decode(sink.bytes())).toBe('second');
  });
  it('joins chunks flushed along the way (text past 65,536 characters) in order, with no character split between chunks', () => {
    const sink = new XmlSink();
    const parts: string[] = [];
    for (let i = 0; i < 40; i++) {
      const part = `${i}:` + (i % 2 === 0 ? 'é'.repeat(5000) : '😀'.repeat(2500)) + ';';
      parts.push(part);
      sink.write(part);
    }
    expect(decode(sink.bytes())).toBe(parts.join(''));
  });
  it('flushes exactly at the limit and keeps a text longer than it in one piece', () => {
    const sink = new XmlSink();
    sink.write('x'.repeat(65_535));
    sink.write('y');
    sink.write('z'.repeat(200_000));
    expect(decode(sink.bytes())).toBe('x'.repeat(65_535) + 'y' + 'z'.repeat(200_000));
  });
  it('keeps a lone surrogate as the replacement character, as an encoder does (the writer never gives one)', () => {
    const sink = new XmlSink();
    sink.write('\uD800');
    expect([...sink.bytes()]).toEqual([0xef, 0xbf, 0xbd]);
  });
});
