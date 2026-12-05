import { parseXml } from '../xml';
import { DEFAULT_THEME_COLORS } from '../read/colors';
import { parseSharedStrings } from '../read/shared-strings';
import { SharedStrings } from './strings';

// `sharedStrings.xml` (S14): each distinct text once, in the order first met, read back by the repo's own reader.

const text = (s: SharedStrings): string => new TextDecoder().decode(s.bytes());
const read = (s: SharedStrings): string[] => parseSharedStrings(text(s), { themeColors: DEFAULT_THEME_COLORS }).map((item) => item.text);

describe('SharedStrings', () => {
  it('gives the same index to the same text and the next one to a new text, from 0', () => {
    const s = new SharedStrings();
    expect([s.add('a'), s.add('b'), s.add('a'), s.add('c'), s.add('b')]).toEqual([0, 1, 0, 2, 1]);
    expect(s.size).toBe(3);
  });
  it('is an empty table with counts of 0', () => {
    const s = new SharedStrings();
    expect(s.size).toBe(0);
    expect(text(s)).toBe('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="0" uniqueCount="0"></sst>');
    expect(read(s)).toEqual([]);
  });
  it('says in count how many cells name a string and in uniqueCount how many there are', () => {
    const s = new SharedStrings();
    for (const t of ['x', 'y', 'x', 'x', 'z', 'y']) s.add(t);
    const root = parseXml(text(s));
    expect(root?.name).toBe('sst');
    expect(root?.attrs).toMatchObject({ count: '6', uniqueCount: '3' });
    expect(root?.children).toHaveLength(3);
  });
  it('writes the texts in the order first met, and the reader reads them back with the indexes given', () => {
    const s = new SharedStrings();
    const texts = ['zebra', 'apple', 'Apple', 'zebra', '', ' ', 'é', '😀'];
    const ids = texts.map((t) => s.add(t));
    const back = read(s);
    texts.forEach((t, i) => expect(back[ids[i]]).toBe(t));
    expect(back).toEqual(['zebra', 'apple', 'Apple', '', ' ', 'é', '😀']);
  });
  it('tells texts that differ by case, by white space or by an invisible character apart', () => {
    const s = new SharedStrings();
    const variants = ['a', 'A', 'a ', ' a', 'a ', 'a​', 'a\t', 'a\n', 'a\r', 'é', 'é'];
    const ids = variants.map((v) => s.add(v));
    expect(new Set(ids).size).toBe(variants.length);
    expect(read(s)).toEqual(variants);
  });
  it('handles keys that are names on an object (__proto__, constructor, toString, hasOwnProperty) as ordinary texts', () => {
    const s = new SharedStrings();
    const keys = ['__proto__', 'constructor', 'toString', 'hasOwnProperty', 'valueOf', '__defineGetter__', 'prototype'];
    expect(keys.map((k) => s.add(k))).toEqual([0, 1, 2, 3, 4, 5, 6]);
    expect(keys.map((k) => s.add(k))).toEqual([0, 1, 2, 3, 4, 5, 6]);
    expect(read(s)).toEqual(keys);
  });
  it('keeps the white space of a text that has any that matters with xml:space="preserve"', () => {
    const s = new SharedStrings();
    s.add('  padded  ');
    s.add('tab\there');
    s.add('line\nbreak');
    s.add('plain');
    const xml = text(s);
    expect(xml).toContain('<si><t xml:space="preserve">  padded  </t></si>');
    expect(xml).toContain('<si><t xml:space="preserve">tab\there</t></si>');
    expect(xml).toContain('<si><t xml:space="preserve">line\nbreak</t></si>');
    expect(xml).toContain('<si><t>plain</t></si>');
    expect(read(s)).toEqual(['  padded  ', 'tab\there', 'line\nbreak', 'plain']);
  });
  it('escapes markup, writes controls and a carriage return as _xHHHH_ escapes and guards a text that looks like one, and the reader gets every text back', () => {
    const s = new SharedStrings();
    const texts = ['a & b < c > d', '"quoted" \'x\'', 'cr\rlf\r\n', '\u0000\u0001\u001F', '_x0041_', '_x005F_x0041_', '_x000D_', 'a\uFFFEb\uFFFFc', '</t></si><si><t>', '<![CDATA[x]]>', '&amp;'];
    for (const t of texts) s.add(t);
    const xml = text(s);
    expect(xml).toContain('<t>a &amp; b &lt; c &gt; d</t>');
    expect(xml).toContain('cr_x000D_lf_x000D_\n');
    expect(xml).toContain('<t>_x005F_x0041_</t>');
    // eslint-disable-next-line no-control-regex -- the point of the check: no character XML forbids is left in the part
    expect(xml).not.toMatch(/[\u0000-\u0008\u000B\u000C\u000D\u000E-\u001F]/);
    expect(read(s)).toEqual(texts);
  });
  it('leaves out a lone surrogate half and keeps a pair (what the reader cannot be given is not written)', () => {
    const s = new SharedStrings();
    s.add('a\uD800b');
    s.add('c\uDC00d');
    s.add('pair 😀');
    expect(read(s)).toEqual(['ab', 'cd', 'pair 😀']);
    expect(text(s)).not.toMatch(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/);
  });
  it('holds a text of 32,767 characters whole, and one of escapes at that length', () => {
    const s = new SharedStrings();
    const long = 'x&'.repeat(16_383) + 'y';
    expect(long).toHaveLength(32_767);
    const cr = '\r'.repeat(32_767);
    s.add(long);
    s.add(cr);
    expect(read(s)).toEqual([long, cr]);
  });
  it('keeps a table of 200,000 texts in order, and its bytes are the same twice (the part can be asked for twice)', () => {
    const s = new SharedStrings();
    const wrong: number[] = [];
    for (let i = 0; i < 200_000; i++) if (s.add(`text ${i % 100_000}`) !== i % 100_000) wrong.push(i);
    expect(wrong).toEqual([]);
    expect(s.size).toBe(100_000);
    const first = s.bytes();
    expect(Buffer.from(s.bytes()).equals(Buffer.from(first))).toBe(true);
    const xml = new TextDecoder().decode(first);
    expect(xml).toContain('count="200000" uniqueCount="100000"');
    expect(xml.endsWith('<si><t>text 99999</t></si></sst>')).toBe(true);
  });
  it('gives bytes (UTF-8), the same ones for the same adds in the same order, and different ones in another order', () => {
    const make = (texts: string[]): Uint8Array => {
      const s = new SharedStrings();
      texts.forEach((t) => s.add(t));
      return s.bytes();
    };
    expect(make(['a', 'é', '😀'])).toBeInstanceOf(Uint8Array);
    expect(make(['a', 'é', '😀'])).toEqual(make(['a', 'é', '😀']));
    expect(make(['a', 'b'])).not.toEqual(make(['b', 'a']));
  });
});
