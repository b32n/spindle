import type { SpreadsheetExportMetadata } from '@b32nio/spindle-shared/export/xlsx';
import { parseXml, type XmlElement } from '../xml';
import { appPropertiesXml, corePropertiesXml, DEFAULT_APPLICATION } from './doc-props';

// `docProps/core.xml` and `docProps/app.xml` (S14): what the package says about itself, and no clock.

const child = (el: XmlElement | null, name: string): XmlElement | undefined => el?.children.find((c) => c.name === name);
const core = (m?: SpreadsheetExportMetadata): XmlElement | null => parseXml(corePropertiesXml(m));
const app = (m: SpreadsheetExportMetadata | undefined, names: string[] = ['Sheet1']): XmlElement | null => parseXml(appPropertiesXml(m, names));
const meta = (m: Record<string, unknown>): SpreadsheetExportMetadata => m as SpreadsheetExportMetadata;

describe('corePropertiesXml', () => {
  it('is an empty cp:coreProperties for no metadata, and the same for an empty object', () => {
    const empty =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"></cp:coreProperties>';
    expect(corePropertiesXml(undefined)).toBe(empty);
    expect(corePropertiesXml({})).toBe(empty);
    expect(core()?.children).toEqual([]);
  });
  it('writes the title, creator, description and the two dates in the order of the schema, the dates as W3CDTF in UTC without milliseconds', () => {
    const xml = corePropertiesXml({
      title: 'T',
      creator: 'C',
      description: 'D',
      created: new Date(Date.UTC(2024, 0, 2, 3, 4, 5, 678)),
      modified: new Date(Date.UTC(2025, 11, 31, 23, 59, 59)),
    });
    expect(xml).toContain('<dc:title>T</dc:title><dc:creator>C</dc:creator><dc:description>D</dc:description>');
    expect(xml).toContain('<dcterms:created xsi:type="dcterms:W3CDTF">2024-01-02T03:04:05Z</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">2025-12-31T23:59:59Z</dcterms:modified>');
    expect(xml.indexOf('dc:description')).toBeLessThan(xml.indexOf('dcterms:created'));
    expect(core({ title: 'T' })?.children.map((c) => c.text)).toEqual(['T']);
  });
  it('writes only the fields given, in the same order', () => {
    expect(corePropertiesXml({ creator: 'C' })).toContain('><dc:creator>C</dc:creator></cp:coreProperties>');
    expect(corePropertiesXml({ modified: new Date(0) })).toContain('><dcterms:modified xsi:type="dcterms:W3CDTF">1970-01-01T00:00:00Z</dcterms:modified></cp:coreProperties>');
    expect(corePropertiesXml({ created: new Date(0) })).not.toContain('modified');
  });
  it('reads no clock: no date is written for none given, and two calls a second apart are the same text', () => {
    jest.useFakeTimers();
    try {
      jest.setSystemTime(new Date('2021-05-05T05:05:05Z'));
      const first = corePropertiesXml({ title: 'x' });
      jest.setSystemTime(new Date('2021-05-05T05:05:06Z'));
      expect(corePropertiesXml({ title: 'x' })).toBe(first);
      expect(first).not.toMatch(/2021|dcterms:created|dcterms:modified/);
    } finally {
      jest.useRealTimers();
    }
  });
  it('escapes markup in the text', () => {
    const el = core({ title: 'a & b <c> "d"', creator: '</dc:creator><x/>' });
    expect(child(el, 'title')?.text).toBe('a & b <c> "d"');
    expect(child(el, 'creator')?.text).toBe('</dc:creator><x/>');
    expect(corePropertiesXml({ title: '<&>' })).toContain('<dc:title>&lt;&amp;&gt;</dc:title>');
  });
  it('takes out what XML cannot hold (controls, non-characters, lone surrogates) and keeps tab, line feed, emoji', () => {
    const xml = corePropertiesXml({ title: 'a\u0000b\u0001c\uFFFEd\uFFFFe\uD800f\uDC00g\t\n😀' });
    expect(xml).toContain('<dc:title>abcdefg\t\n😀</dc:title>');
    expect(core({ title: 'a\u0000b' })).not.toBeNull();
  });
  it('writes no element for an empty text or one that is nothing once cleaned', () => {
    expect(corePropertiesXml({ title: '', creator: '\u0000\u0001', description: '\uD800' })).not.toMatch(/dc:title|dc:creator|dc:description/);
  });
  it('cuts the title and the creator to 255 characters and the description to 2,000, never in the middle of a pair', () => {
    expect(child(core({ title: 'a'.repeat(300), creator: 'b'.repeat(256), description: 'c'.repeat(2500) }), 'title')?.text).toHaveLength(255);
    const el = core({ title: 'a'.repeat(300), creator: 'b'.repeat(256), description: 'c'.repeat(2500) });
    expect(child(el, 'creator')?.text).toHaveLength(255);
    expect(child(el, 'description')?.text).toHaveLength(2000);
    expect(child(core({ title: 'a'.repeat(255) }), 'title')?.text).toHaveLength(255);
    expect(child(core({ description: 'c'.repeat(2000) }), 'description')?.text).toHaveLength(2000);
    expect(child(core({ title: `${'a'.repeat(254)}😀` }), 'title')?.text).toBe('a'.repeat(254));
    expect(child(core({ description: `${'a'.repeat(1999)}😀` }), 'description')?.text).toBe('a'.repeat(1999));
  });
  it('writes nothing for what is not text: numbers, objects, null, arrays', () => {
    const el = core(meta({ title: 5, creator: { x: 1 }, description: ['a'] }));
    expect(el?.children).toEqual([]);
    expect(core(meta({ title: null, creator: true }))?.children).toEqual([]);
  });
  it('writes no date for what is not a valid date: an invalid date, a string, a number, null, an object that looks like one', () => {
    const bad: unknown[] = [new Date(NaN), '2024-01-01', 1700000000000, null, {}, { toISOString: () => '2024-01-01T00:00:00Z', getTime: () => 1 }, Symbol('d')];
    for (const value of bad) expect(corePropertiesXml(meta({ created: value, modified: value }))).not.toContain('dcterms:created');
  });
  it('writes no date a W3CDTF cannot hold (a year of five digits or before year 1), and the edges that it can', () => {
    expect(corePropertiesXml({ created: new Date(8.64e15) })).not.toContain('dcterms:created');
    expect(corePropertiesXml({ created: new Date(-8.64e15) })).not.toContain('dcterms:created');
    expect(corePropertiesXml({ created: new Date(Date.UTC(10000, 0, 1)) })).not.toContain('dcterms:created');
    expect(corePropertiesXml({ created: new Date(Date.UTC(9999, 11, 31, 23, 59, 59)) })).toContain('>9999-12-31T23:59:59Z<');
    const early = new Date(Date.UTC(2000, 0, 1));
    early.setUTCFullYear(1, 0, 1);
    expect(corePropertiesXml({ created: early })).toContain('>0001-01-01T00:00:00Z<');
    early.setUTCFullYear(0, 11, 31);
    expect(corePropertiesXml({ created: early })).not.toContain('dcterms:created');
  });
  it('is well-formed whatever the metadata is', () => {
    for (const m of [{}, { title: '<&>\u0000"' }, { created: new Date(NaN) }, meta({ title: Symbol('x') }), meta({ title: '\u0001'.repeat(400) })]) expect(core(m as SpreadsheetExportMetadata)).not.toBeNull();
  });
});

describe('appPropertiesXml', () => {
  it('says Spindle by default, and the name of the application when the caller gives one', () => {
    expect(DEFAULT_APPLICATION).toBe('Spindle');
    expect(child(app(undefined), 'Application')?.text).toBe('Spindle');
    expect(child(app({}), 'Application')?.text).toBe('Spindle');
    expect(child(app({ application: 'My App' }), 'Application')?.text).toBe('My App');
  });
  it('never claims to be Excel unless the caller says so', () => {
    expect(appPropertiesXml(undefined, ['A'])).not.toContain('Microsoft Excel');
  });
  it('falls back to Spindle for an application that is empty, not text, or nothing once cleaned', () => {
    for (const application of ['', '\u0000', '\uD800', 5, null, {}, []]) expect(child(app(meta({ application })), 'Application')?.text).toBe('Spindle');
  });
  it('escapes and cleans the application, and cuts it to 255', () => {
    expect(child(app({ application: 'A & <B>' }), 'Application')?.text).toBe('A & <B>');
    expect(child(app({ application: 'A\u0001B' }), 'Application')?.text).toBe('AB');
    expect(child(app({ application: 'x'.repeat(400) }), 'Application')?.text).toHaveLength(255);
  });
  it('writes AppVersion after the titles when given, cut to 32 characters, and none when empty or not text', () => {
    const el = app({ appVersion: '1.2.3' });
    expect(el?.children.map((c) => c.name)).toEqual(['Application', 'HeadingPairs', 'TitlesOfParts', 'AppVersion']);
    expect(child(el, 'AppVersion')?.text).toBe('1.2.3');
    expect(child(app({ appVersion: 'v'.repeat(50) }), 'AppVersion')?.text).toHaveLength(32);
    for (const appVersion of ['', '\u0000', 16, null]) expect(child(app(meta({ appVersion })), 'AppVersion')).toBeUndefined();
    expect(child(app(undefined), 'AppVersion')).toBeUndefined();
  });
  it('lists the sheets: the count in the heading pair, the same count and the names in the titles', () => {
    const xml = appPropertiesXml(undefined, ['A', 'B & C', "it's", '<x>', '😀']);
    expect(xml).toContain('<vt:lpstr>Worksheets</vt:lpstr></vt:variant><vt:variant><vt:i4>5</vt:i4>');
    expect(xml).toContain('<vt:vector size="5" baseType="lpstr"><vt:lpstr>A</vt:lpstr><vt:lpstr>B &amp; C</vt:lpstr><vt:lpstr>it\'s</vt:lpstr><vt:lpstr>&lt;x&gt;</vt:lpstr><vt:lpstr>😀</vt:lpstr></vt:vector>');
    const titles = child(app(undefined, ['A', 'B & C', '<x>']), 'TitlesOfParts');
    expect(child(titles ?? null, 'vector')?.children.map((c) => c.text)).toEqual(['A', 'B & C', '<x>']);
  });
  it('has an empty titles vector for no sheets', () => {
    expect(appPropertiesXml(undefined, [])).toContain('<vt:i4>0</vt:i4>');
    expect(appPropertiesXml(undefined, [])).toContain('<vt:vector size="0" baseType="lpstr"></vt:vector>');
    expect(app(undefined, [])).not.toBeNull();
  });
  it('is well-formed whatever the metadata is, and the same text for the same input', () => {
    for (const m of [undefined, {}, { application: '<&>', appVersion: '"' }, meta({ application: Symbol('x') })]) {
      expect(parseXml(appPropertiesXml(m as SpreadsheetExportMetadata | undefined, ['a']))).not.toBeNull();
      expect(appPropertiesXml(m as SpreadsheetExportMetadata | undefined, ['a'])).toBe(appPropertiesXml(m as SpreadsheetExportMetadata | undefined, ['a']));
    }
  });
});
