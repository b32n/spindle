import { rawZip, type RawEntry } from './raw-zip-test-support';
import { scanZipNames } from './zip-names';

const names = (entries: RawEntry[], options = {}, max = 100) => scanZipNames(rawZip(entries, options), max);
const unsafe = (entries: RawEntry[], options = {}) => {
  const result = names(entries, options);
  if (result.kind !== 'names') throw new Error(`not read: ${result.kind}`);
  return result.unsafe;
};

describe('scanZipNames: the names as the file writes them', () => {
  const dotted = ['../evil.xml', 'xl/../../evil.xml', 'xl/../xl/workbook.xml', 'a/b/..', 'a/..', '..', '.', './x', 'xl/./workbook.xml', 'a/.', 'a/./', '../_rels/.rels', './_rels/.rels', 'a//b', 'a///b.xml', 'x/..//y'];
  it.each(dotted)('%s is unsafe', (name) => {
    expect(unsafe([{ name: 'ok.xml' }, { name }])).toBe(true);
  });

  const fine = ['a..b', '..hidden', 'hidden..', '.hidden', 'a./b', 'a/.b', '...', 'a/.../b', 'dir/', 'a/b/', 'xl/worksheets/sheet1.xml', '[Content_Types].xml', '_rels/.rels', '/abs.xml', '', 'a b/c d.xml', 'é/ü.xml'];
  it.each(fine)('%j is not flagged by the dot-segment rule', (name) => {
    expect(unsafe([{ name }])).toBe(false);
  });

  it('flags a bad name first, middle or last among valid entries', () => {
    const valid = [{ name: 'a.xml' }, { name: 'b/c.xml' }];
    expect(unsafe([{ name: '../x' }, ...valid])).toBe(true);
    expect(unsafe([valid[0], { name: 'q/../x' }, valid[1]])).toBe(true);
    expect(unsafe([...valid, { name: 'q/..' }])).toBe(true);
    expect(unsafe(valid)).toBe(false);
  });

  it('flags two entries with the same name, and not one entry whose two names agree', () => {
    expect(unsafe([{ name: 'a.xml' }, { name: 'a.xml' }])).toBe(true);
    expect(unsafe([{ name: 'a.xml' }, { name: 'b.xml' }, { name: 'a.xml' }])).toBe(true);
    expect(unsafe([{ name: 'a.xml', localName: 'a.xml', unicodePath: 'a.xml' }])).toBe(false);
  });

  it('reads the local header name (JSZip loads an entry under it, not under the central one)', () => {
    expect(unsafe([{ name: 'ok.xml', localName: '../evil.xml' }])).toBe(true);
    expect(unsafe([{ name: 'ok.xml', localName: 'xl/./sheet.xml' }])).toBe(true);
    expect(unsafe([{ name: 'a.xml' }, { name: 'b.xml', localName: 'a.xml' }])).toBe(true);
    expect(unsafe([{ name: 'a\\b.xml', localName: 'a/b.xml' }])).toBe(false);
  });

  it('reads the Unicode-path field (a name JSZip may load an entry under)', () => {
    expect(unsafe([{ name: 'ok.xml', unicodePath: '../evil.xml' }])).toBe(true);
    expect(unsafe([{ name: 'ok.xml', unicodePath: 'ünï.xml' }])).toBe(false);
    // a field of the wrong version, or with no name in it, is no name
    expect(unsafe([{ name: 'ok.xml', extra: [0x75, 0x70, 9, 0, 2, 0, 0, 0, 0, 46, 46] }])).toBe(false);
    expect(unsafe([{ name: 'ok.xml', extra: [0x75, 0x70, 4, 0, 1, 0, 0, 0, 0] }])).toBe(false);
  });

  it('lists every name an entry can be loaded under (no parent folder is a name of its own) and counts the entries', () => {
    const result = names([{ name: 'a/b/c.xml', localName: 'a/b/d.xml', unicodePath: 'e/f.xml' }, { name: 'dir/' }, { name: 'ünï/é.xml', utf8Flag: true }]);
    expect(result.kind === 'names' && [...result.known].sort()).toEqual(['a/b/c.xml', 'a/b/d.xml', 'dir/', 'e/f.xml', 'ünï/é.xml']);
    expect(result.kind === 'names' && result.entries).toBe(3);
  });

  describe('names that are not strictly valid UTF-8 (JSZip without a Buffer decodes overlong forms into other names)', () => {
    const bytes = (text: string) => [...Buffer.from(text, 'latin1')];
    const invalid: Array<[string, number[]]> = [
      ['an overlong `..`', [0xc0, 0xae, 0xc0, 0xae, 0x2f, 0x78]],
      ['an overlong slash', [0x78, 0x6c, 0xc0, 0xaf, 0x78]],
      ['an overlong letter (C1)', [0xc1, 0xb8, 0x6c]],
      ['an overlong three-byte dot', [0xe0, 0x80, 0xae]],
      ['an overlong four-byte dot', [0xf0, 0x80, 0x80, 0xae]],
      ['an encoded surrogate', [0xed, 0xa0, 0x80]],
      ['a code point past U+10FFFF', [0xf4, 0x90, 0x80, 0x80]],
      ['a stray continuation byte', [0x61, 0x80, 0x62]],
      ['a cut sequence', [0x61, 0xc3]],
      ['a latin1 letter with no flag', bytes('caf\xe9')],
    ];
    it.each(invalid)('%s is unsafe, as the central name, the local name or the Unicode-path name', (_what, nameBytes) => {
      expect(unsafe([{ name: 'ok.xml' }, { name: 'x', nameBytes }])).toBe(true);
      expect(unsafe([{ name: 'ok.xml' }, { name: 'x', localNameBytes: nameBytes }])).toBe(true);
      expect(unsafe([{ name: 'ok.xml' }, { name: 'x', utf8Flag: true, nameBytes }])).toBe(true);
      const field = [0x75, 0x70, 5 + nameBytes.length, 0, 1, 0, 0, 0, 0, ...nameBytes];
      expect(unsafe([{ name: 'ok.xml', extra: field }])).toBe(true);
    });

    it('does not list an invalid name', () => {
      const result = names([{ name: 'ok.xml' }, { name: 'x', nameBytes: [0xc0, 0xae] }]);
      expect(result.kind === 'names' && [...result.known]).toEqual(['ok.xml', 'x']);
    });

    it('reads valid non-ASCII names, with and without the flag, as the text (also a byte order mark and four-byte characters)', () => {
      const result = names([{ name: 'é/ü.xml' }, { name: '\u{1F600}.xml', utf8Flag: true }, { name: '\uFEFFbom.xml' }, { name: '日本語.xml', utf8Flag: true }]);
      expect(result.kind === 'names' && result.unsafe).toBe(false);
      expect(result.kind === 'names' && [...result.known]).toEqual(['é/ü.xml', '\u{1F600}.xml', '\uFEFFbom.xml', '日本語.xml']);
    });
  });

  describe('cost on a hostile name', () => {
    const timed = (entries: RawEntry[]): number => {
      const bytes = rawZip(entries);
      const start = performance.now();
      const result = scanZipNames(bytes, 20000);
      const took = performance.now() - start;
      expect(result.kind === 'names' && result.unsafe).toBe(false);
      return took;
    };

    it('scans one 64 KB name of 32,000 slashes in well under a second', () => {
      expect(timed([{ name: 'a/'.repeat(32000) + 'x.xml' }])).toBeLessThan(1000);
    });

    it('scans 100 such names (12.8 MB of names) in a few seconds at most (each well under a second)', () => {
      const entries = Array.from({ length: 100 }, (_, n) => ({ name: `${'a/'.repeat(32000)}${n}.xml` }));
      // measured about 0.2 s for all 100 on a loaded box; the quadratic prefix expansion took 51 s
      expect(timed(entries)).toBeLessThan(5000);
    });
  });

  it('follows zip64 records, wide offsets and wide sizes', () => {
    const entries = [{ name: 'a.xml', data: 'x', wideOffset: true }, { name: '../b.xml', data: 'y', wideOffset: true, wideSizes: true }];
    expect(unsafe(entries.slice(0, 1), { zip64: true })).toBe(false);
    expect(unsafe(entries, { zip64: true })).toBe(true);
    expect(unsafe([{ name: 'a.xml', data: 'x', wideSizes: true, wideOffset: true }, { name: 'b.xml', wideSizes: true }], { zip64: true })).toBe(false);
  });

  it('follows data in front of the archive', () => {
    expect(unsafe([{ name: 'a/../b.xml' }], { prefix: new Uint8Array(37).fill(7) })).toBe(true);
    expect(unsafe([{ name: 'a.xml' }], { prefix: new Uint8Array(37).fill(7) })).toBe(false);
  });

  it('finds the last end record, even one inside the archive comment', () => {
    const comment = Uint8Array.from([0x50, 0x4b, 5, 6, ...new Array(18).fill(0)]);
    const faked = scanZipNames(rawZip([{ name: 'a.xml' }], { comment }), 10);
    expect(faked.kind === 'names' && faked.known.size).toBe(0);
    expect(scanZipNames(rawZip([{ name: 'a.xml' }], { comment: new Uint8Array(70_000) }), 10).kind).toBe('names');
  });

  it('stops at the entry limit', () => {
    const three = [{ name: 'a' }, { name: 'b' }, { name: 'c' }];
    expect(scanZipNames(rawZip(three), 2).kind).toBe('too-many');
    expect(scanZipNames(rawZip(three), 3).kind).toBe('names');
  });

  it('says unreadable for what it cannot follow', () => {
    const good = rawZip([{ name: 'a.xml', data: 'abc' }, { name: 'b.xml' }]);
    const eocd = good.length - 22;
    const at = (patch: (v: DataView, bytes: Uint8Array) => void, source = good) => {
      const bytes = source.slice();
      patch(new DataView(bytes.buffer), bytes);
      return scanZipNames(bytes, 10).kind;
    };
    expect(scanZipNames(new Uint8Array(0), 10).kind).toBe('unreadable');
    expect(scanZipNames(Uint8Array.from([0x50, 0x4b, 3, 4, 1, 2, 3]), 10).kind).toBe('unreadable');
    expect(scanZipNames(Uint8Array.from([0x50, 0, 0, 0, 0]), 10).kind).toBe('unreadable');
    expect(scanZipNames(Uint8Array.from([1, 2, 3, 4, 5]), 10).kind).toBe('unreadable');
    expect(scanZipNames(good.slice(0, 60), 10).kind).toBe('unreadable');
    // fewer bytes than the directory says
    expect(at((v) => v.setUint32(eocd + 16, 5000, true))).toBe('unreadable');
    // a record whose name, extra field or comment runs past the end
    const directory = good.length - 22 - (46 + 5 + 46 + 5);
    expect(at((v) => v.setUint16(directory + 28, 60000, true))).toBe('unreadable');
    expect(at((v) => v.setUint16(directory + 30, 4, true))).toBe('names');
    expect(at((v) => v.setUint16(directory + 32, 60000, true))).toBe('unreadable');
    // an extra field longer than the file
    const withExtra = rawZip([{ name: 'a.xml', extra: [1, 2, 3, 4, 5] }]);
    expect(at((v) => v.setUint16(withExtra.length - 22 - 5 - 5 + 2, 60000, true), withExtra)).toBe('unreadable');
    // a record cut off before its fixed part ends
    const cut = new Uint8Array(36);
    cut.set([0x50, 0x4b, 1, 2], 0);
    cut.set([0x50, 0x4b, 5, 6, 0, 0, 0, 0, 1, 0, 1, 0, 14, 0, 0, 0, 0, 0, 0, 0, 0, 0], 14);
    expect(scanZipNames(cut, 10).kind).toBe('unreadable');
    // a local header that is not one, or whose name runs past the end
    expect(at((v) => v.setUint32(0, 0, true))).toBe('unreadable');
    expect(at((v) => v.setUint16(26, 60000, true))).toBe('unreadable');
    // a local header offset past the end
    expect(at((v) => v.setUint32(directory + 42, good.length, true))).toBe('unreadable');
  });

  it('says unreadable for a zip64 file whose records are missing or cut', () => {
    const good = rawZip([{ name: 'a.xml', wideOffset: true }], { zip64: true });
    const patched = (patch: (v: DataView) => void, source = good) => {
      const bytes = source.slice();
      patch(new DataView(bytes.buffer));
      return scanZipNames(bytes, 10).kind;
    };
    const locator = good.length - 22 - 20;
    const record = locator - 56;
    expect(patched(() => undefined)).toBe('names');
    // a locator that points elsewhere: the record is found by its signature
    expect(patched((v) => v.setBigUint64(locator + 8, 3n, true))).toBe('names');
    // no locator, no record, or a record too short
    expect(patched((v) => v.setUint32(locator, 0, true))).toBe('unreadable');
    expect(patched((v) => { v.setBigUint64(locator + 8, 3n, true); v.setUint32(record, 0, true); })).toBe('unreadable');
    // a locator and an end record with nothing else
    expect(scanZipNames(good.slice(good.length - 22 - 20), 10).kind).toBe('unreadable');
    // a record that asks for a wide offset with no field to hold it, or a field too short
    const plain = rawZip([{ name: 'a.xml' }]);
    const directory = plain.length - 22 - (46 + 5);
    expect(patched((v) => v.setUint32(directory + 42, 0xffffffff, true), plain)).toBe('unreadable');
    const shortField = rawZip([{ name: 'a.xml', wideOffset: true, wideSizes: true }]);
    const shortDirectory = shortField.length - 22 - (46 + 5 + 4 + 24);
    expect(patched((v) => v.setUint16(shortDirectory + 46 + 5 + 2, 4, true), shortField)).toBe('unreadable');
  });
});
