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

  it('lists every name an entry can be loaded under, and the folders above them', () => {
    const result = names([{ name: 'a/b/c.xml', localName: 'a/b/d.xml', unicodePath: 'e/f.xml' }, { name: 'dir/' }]);
    expect(result.kind === 'names' && [...result.known].sort()).toEqual(['a/', 'a/b/', 'a/b/c.xml', 'a/b/d.xml', 'dir/', 'e/', 'e/f.xml']);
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
