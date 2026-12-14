import JSZip from 'jszip';
import { buildOle, buildZip, crc32, manyEntries, noise, readZipText } from '../../../../scripts/launch/probe-zip';

describe('crc32', () => {
  it('gives the standard check values', () => {
    expect(crc32(new TextEncoder().encode('123456789'))).toBe(0xcbf43926);
    expect(crc32(new Uint8Array(0))).toBe(0);
  });
});

describe('noise', () => {
  it('is the same every time, of the length asked, and does not compress', () => {
    expect(noise(0).length).toBe(0);
    expect(noise(64)).toEqual(noise(64));
    expect(noise(64).some((b) => b !== noise(64)[0])).toBe(true);
    const packed = buildZip([{ name: 'n.bin', data: { noise: 100_000 } }]);
    expect(packed.length).toBeGreaterThan(100_000);
  });
});

describe('buildZip', () => {
  it('writes a zip that an independent reader opens, entry by entry, with the real sizes and checksums', async () => {
    const bytes = buildZip([
      { name: 'a.txt', data: 'hello' },
      { name: 'dir/b.bin', data: new Uint8Array([1, 2, 3]) },
      { name: 'zeros.bin', data: { zeros: 1000 } },
      { name: 'empty.xml' },
    ]);
    const zip = await JSZip.loadAsync(bytes, { checkCRC32: true });
    expect(Object.keys(zip.files)).toEqual(['a.txt', 'dir/b.bin', 'zeros.bin', 'empty.xml']);
    expect(await zip.file('a.txt')?.async('string')).toBe('hello');
    expect(Array.from(await (zip.file('dir/b.bin') as JSZip.JSZipObject).async('uint8array'))).toEqual([1, 2, 3]);
    expect((await (zip.file('zeros.bin') as JSZip.JSZipObject).async('uint8array')).length).toBe(1000);
    expect(await zip.file('empty.xml')?.async('string')).toBe('');
  });

  it('writes a part given as pieces: more than one block, an independent reader opens it with the real size and checksum, and it is the same bytes every time', async () => {
    const piece = (i: number): string => `<row r="${i}"><c r="A${i}"><v>${i}</v></c></row>`;
    // about 1.8 MB of text: a block of a megabyte and a rest, each ended on a byte boundary
    const count = 40_000;
    const pieces = (): Iterable<string> => ({
      *[Symbol.iterator]() {
        for (let i = 0; i < count; i++) yield piece(i);
      },
    });
    const bytes = buildZip([{ name: 'big.xml', data: { pieces } }, { name: 'after.txt', data: 'tail' }]);
    expect(buildZip([{ name: 'big.xml', data: { pieces } }, { name: 'after.txt', data: 'tail' }])).toEqual(bytes);
    const zip = await JSZip.loadAsync(bytes, { checkCRC32: true });
    const text = (await zip.file('big.xml')?.async('string')) as string;
    expect(text.length).toBeGreaterThan(1024 * 1024 + 1);
    expect(text.startsWith(piece(0))).toBe(true);
    expect(text.endsWith(piece(count - 1))).toBe(true);
    expect(text.length).toBe(Array.from({ length: count }, (_, i) => piece(i).length).reduce((a, b) => a + b, 0));
    expect(await zip.file('after.txt')?.async('string')).toBe('tail');
    expect(readZipText(bytes).get('big.xml') === text).toBe(true);
  }, 30_000);

  it('writes pieces that hold no text as an empty entry, and one block when the text is small', async () => {
    const zip = await JSZip.loadAsync(buildZip([{ name: 'none.xml', data: { pieces: () => [] } }, { name: 'blank.xml', data: { pieces: () => ['', ''] } }, { name: 'small.xml', data: { pieces: () => ['a', 'é'] } }]), { checkCRC32: true });
    expect(await zip.file('none.xml')?.async('string')).toBe('');
    expect(await zip.file('blank.xml')?.async('string')).toBe('');
    expect(await zip.file('small.xml')?.async('string')).toBe('aé');
  });

  it('declares what it is told to for a part given as pieces, like any other part', () => {
    const bytes = Buffer.from(buildZip([{ name: 'f.xml', data: { pieces: () => ['abc'] }, declaredSize: 99, declaredCompressed: 7 }]));
    const central = bytes.indexOf(Buffer.from([0x50, 0x4b, 1, 2]));
    expect([bytes.readUInt32LE(central + 20), bytes.readUInt32LE(central + 24)]).toEqual([7, 99]);
  });

  it('gives the same bytes for the same call', () => {
    const parts = [{ name: 'a.txt', data: 'x' }];
    expect(buildZip(parts)).toEqual(buildZip(parts));
  });

  it('writes the names as given, with no clean-up (`..`, a leading slash, a drive letter and a backslash stay)', () => {
    const names = ['../a', '/b', 'C:/c', 'd\\e'];
    const text = Buffer.from(buildZip(names.map((name) => ({ name, data: 'x' })))).toString('latin1');
    for (const name of names) expect(text).toContain(name);
    expect([...readZipText(buildZip(names.map((name) => ({ name, data: 'x' })))).keys()]).toEqual(names);
  });

  it('writes a forged size and the encrypted flag into both headers when asked', () => {
    const bytes = Buffer.from(buildZip([{ name: 'f.bin', data: 'abc', declaredSize: 123456, declaredCompressed: 654321, encrypted: true }]));
    // local header at 0: flags at 6, compressed size at 18, size at 22; central record after the data
    expect(bytes.readUInt16LE(6)).toBe(1);
    expect(bytes.readUInt32LE(18)).toBe(654321);
    expect(bytes.readUInt32LE(22)).toBe(123456);
    const central = bytes.indexOf(Buffer.from([0x50, 0x4b, 1, 2]));
    expect(bytes.readUInt16LE(central + 8)).toBe(1);
    expect(bytes.readUInt32LE(central + 20)).toBe(654321);
    expect(bytes.readUInt32LE(central + 24)).toBe(123456);
  });

  it('leaves the flag clear and the sizes real when nothing is forged', () => {
    const bytes = Buffer.from(buildZip([{ name: 'f.txt', data: 'abc' }]));
    expect(bytes.readUInt16LE(6)).toBe(0);
    expect(bytes.readUInt32LE(22)).toBe(3);
  });

  it('writes the end record with the count of entries', () => {
    const bytes = Buffer.from(buildZip(manyEntries([{ name: 'a.xml', data: 'x' }], 4)));
    expect(bytes.readUInt16LE(bytes.length - 22 + 10)).toBe(5);
    expect(manyEntries([], 2).map((p) => p.name)).toEqual(['pad/p0.xml', 'pad/p1.xml']);
  });
});

describe('readZipText', () => {
  it('reads what JSZip wrote (deflated and stored entries) and what buildZip wrote', async () => {
    const zip = new JSZip();
    zip.file('a.txt', 'deflated '.repeat(50));
    zip.file('b.txt', 'stored', { compression: 'STORE' });
    const read = readZipText(await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
    expect(read.get('a.txt')).toBe('deflated '.repeat(50));
    expect(read.get('b.txt')).toBe('stored');
    expect(readZipText(buildZip([{ name: 'x', data: 'y' }])).get('x')).toBe('y');
  });

  it('gives an empty map for bytes that have no end record', () => {
    expect(readZipText(new Uint8Array(10)).size).toBe(0);
    expect(readZipText(new Uint8Array(0)).size).toBe(0);
  });
});

describe('buildOle', () => {
  const utf16 = (name: string): Buffer => Buffer.from(name, 'utf16le');

  it('starts with the compound-file signature and names the root and the streams in UTF-16', () => {
    const bytes = Buffer.from(buildOle(['Workbook']));
    expect([...bytes.subarray(0, 8)]).toEqual([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
    expect(bytes.length).toBe(1024);
    expect(bytes.includes(utf16('Root Entry'))).toBe(true);
    expect(bytes.includes(utf16('Workbook'))).toBe(true);
    expect(bytes.includes(utf16('EncryptedPackage'))).toBe(false);
  });

  it('names the encryption streams when asked, and keeps at most the root and three streams', () => {
    const bytes = Buffer.from(buildOle(['EncryptionInfo', 'EncryptedPackage', 'c', 'dropped']));
    expect(bytes.includes(utf16('EncryptionInfo'))).toBe(true);
    expect(bytes.includes(utf16('EncryptedPackage'))).toBe(true);
    expect(bytes.includes(utf16('dropped'))).toBe(false);
  });
});
