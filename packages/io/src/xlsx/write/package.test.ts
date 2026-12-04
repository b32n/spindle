import JSZip from 'jszip';
import { parseXml, type XmlElement } from '../xml';
import { importXlsx } from '../reader';
import { validateXlsxPackage } from '../validate-package';
import { exportXlsx } from '../writer';
import { CT_ROOT, PackageBuilder, REL_TYPE, Relationships, relsPartOf, TYPE } from './package';

// The package the writer fills (S14): parts in a fixed order, relationships with counted ids, content types, and a zip with no clock in it.

const text = async (bytes: Uint8Array, name: string): Promise<string> => (await JSZip.loadAsync(bytes)).file(name)!.async('string');

/** The entries of a zip as the central directory has them (name, DOS time and date), read from the bytes: independent of the zip library and of the time zone. */
function centralDirectory(bytes: Uint8Array): Array<{ name: string; time: number; date: number }> {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let end = bytes.length - 22;
  while (view.getUint32(end, true) !== 0x06054b50) end--;
  const count = view.getUint16(end + 10, true);
  let at = view.getUint32(end + 16, true);
  const out: Array<{ name: string; time: number; date: number }> = [];
  for (let i = 0; i < count; i++) {
    expect(view.getUint32(at, true)).toBe(0x02014b50);
    const nameLength = view.getUint16(at + 28, true);
    const extra = view.getUint16(at + 30, true);
    const comment = view.getUint16(at + 32, true);
    out.push({ name: new TextDecoder().decode(bytes.subarray(at + 46, at + 46 + nameLength)), time: view.getUint16(at + 12, true), date: view.getUint16(at + 14, true) });
    at += 46 + nameLength + extra + comment;
  }
  return out;
}
const names = (bytes: Uint8Array): string[] => centralDirectory(bytes).map((e) => e.name);
const DOS_1980_01_01 = (1 << 5) | 1;
const child = (el: XmlElement | null | undefined, name: string): XmlElement[] => el?.children.filter((c) => c.name === name) ?? [];

/** Only the clock is faked: the zip library schedules its work with timers and promises, which must keep running. */
const fakeClock = (iso: string): void => {
  jest.useFakeTimers({
    now: new Date(iso),
    doNotFake: ['nextTick', 'setImmediate', 'clearImmediate', 'setTimeout', 'clearTimeout', 'setInterval', 'clearInterval', 'queueMicrotask', 'performance', 'hrtime'],
  });
};

describe('constants', () => {
  it('are the content types and relationship type root of the format', () => {
    expect(REL_TYPE).toBe('http://schemas.openxmlformats.org/officeDocument/2006/relationships');
    expect(CT_ROOT).toBe('application/vnd.openxmlformats-officedocument.spreadsheetml');
    expect(TYPE).toEqual({
      workbook: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
      worksheet: 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml',
      styles: 'application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml',
      sharedStrings: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml',
      comments: 'application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml',
      metadata: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml',
      threadedComments: 'application/vnd.ms-excel.threadedcomments+xml',
      person: 'application/vnd.ms-excel.person+xml',
      core: 'application/vnd.openxmlformats-package.core-properties+xml',
      app: 'application/vnd.openxmlformats-officedocument.extended-properties+xml',
      vml: 'application/vnd.openxmlformats-officedocument.vmlDrawing',
    });
  });
});

describe('relsPartOf', () => {
  it('is the .rels part beside a part, the package one for the package', () => {
    expect(relsPartOf('xl/workbook.xml')).toBe('xl/_rels/workbook.xml.rels');
    expect(relsPartOf('xl/worksheets/sheet1.xml')).toBe('xl/worksheets/_rels/sheet1.xml.rels');
    expect(relsPartOf('')).toBe('_rels/.rels');
    expect(relsPartOf('top.xml')).toBe('_rels/top.xml.rels');
  });
});

describe('Relationships', () => {
  it('gives ids rId1, rId2, ... in the order added: unique, and the same for the same adds', () => {
    const make = (): string[] => {
      const rels = new Relationships();
      return Array.from({ length: 50 }, (_, i) => rels.add(`${REL_TYPE}/t${i}`, `t${i}.xml`));
    };
    const ids = make();
    expect(ids).toEqual(Array.from({ length: 50 }, (_, i) => `rId${i + 1}`));
    expect(new Set(ids).size).toBe(50);
    expect(make()).toEqual(ids);
  });
  it('keeps what was added, an external one marked', () => {
    const rels = new Relationships();
    rels.add('T1', 'a.xml');
    rels.add('T2', 'https://example.com/', true);
    expect(rels.list).toEqual([
      { id: 'rId1', type: 'T1', target: 'a.xml', external: false },
      { id: 'rId2', type: 'T2', target: 'https://example.com/', external: true },
    ]);
  });
  it('writes the part: an empty one for none, TargetMode only for an external target', () => {
    const empty = new Relationships().xml();
    expect(empty).toBe('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>');
    const rels = new Relationships();
    rels.add('T', 'in.xml');
    rels.add('T', 'http://x/', true);
    const xml = rels.xml();
    expect(xml).toContain('<Relationship Id="rId1" Type="T" Target="in.xml"/>');
    expect(xml).toContain('<Relationship Id="rId2" Type="T" Target="http://x/" TargetMode="External"/>');
  });
  it('escapes the type and the target (&, <, >, quotes, white space) and the parser gives them back', () => {
    const rels = new Relationships();
    const target = 'https://example.com/?a=1&b=<2>&c="x"\t\r\n\'y\'';
    rels.add('T&"<>', target, true);
    const [rel] = child(parseXml(rels.xml()), 'Relationship');
    expect(rel.attrs).toMatchObject({ Id: 'rId1', Type: 'T&"<>', Target: target, TargetMode: 'External' });
  });
  it('treats a hostile target as a text', () => {
    const rels = new Relationships();
    for (const t of ['__proto__', 'constructor', 'toString', '', '"/><Relationship Id="rId9" Target="evil']) rels.add('T', t);
    expect(child(parseXml(rels.xml()), 'Relationship')).toHaveLength(5);
  });
});

describe('PackageBuilder', () => {
  it('has the parts it was given, and by name', () => {
    const pkg = new PackageBuilder();
    expect(pkg.has('a.xml')).toBe(false);
    pkg.add('a.xml', '<a/>');
    expect(pkg.has('a.xml')).toBe(true);
    expect(pkg.has('A.xml')).toBe(false);
  });
  it('refuses a part twice (a bug of the writer, never written over)', () => {
    const pkg = new PackageBuilder();
    pkg.add('xl/a.xml', '<a/>');
    expect(() => pkg.add('xl/a.xml', '<b/>')).toThrow('the package already has the part xl/a.xml');
  });
  it('hands out the relationships of a source once: the same object each time, a separate one for each source', () => {
    const pkg = new PackageBuilder();
    expect(pkg.rels('x')).toBe(pkg.rels('x'));
    expect(pkg.rels('x')).not.toBe(pkg.rels('y'));
    expect(pkg.rels('')).not.toBe(pkg.rels('x'));
    expect(pkg.rels('__proto__').add('T', 'a')).toBe('rId1');
    expect(pkg.rels('constructor').add('T', 'a')).toBe('rId1');
  });
  it('writes [Content_Types].xml with the two defaults, one Override for each part that has a type and none for one that has not', () => {
    const pkg = new PackageBuilder();
    pkg.add('xl/workbook.xml', '<w/>', TYPE.workbook);
    pkg.add('xl/other.bin', 'x');
    const xml = pkg.contentTypes();
    expect(xml).toContain('<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>');
    expect(xml).toContain(`<Override PartName="/xl/workbook.xml" ContentType="${TYPE.workbook}"/>`);
    expect(xml).not.toContain('other.bin');
    expect(parseXml(xml)?.children).toHaveLength(3);
  });
  it('adds a default for an extension, and one given again takes the new type', () => {
    const pkg = new PackageBuilder();
    pkg.addDefault('vml', TYPE.vml);
    expect(pkg.contentTypes()).toContain(`<Default Extension="vml" ContentType="${TYPE.vml}"/>`);
    pkg.addDefault('vml', 'x/y');
    const defaults = child(parseXml(pkg.contentTypes()), 'Default');
    expect(defaults.map((d) => d.attrs.Extension)).toEqual(['rels', 'xml', 'vml']);
    expect(defaults[2].attrs.ContentType).toBe('x/y');
  });
  it('escapes the names and types in the content types', () => {
    const pkg = new PackageBuilder();
    pkg.addDefault('a"b', 'x&y');
    pkg.add('xl/a&b<c>.xml', '<a/>', 'c"t');
    const root = parseXml(pkg.contentTypes());
    expect(child(root, 'Default')[2].attrs).toMatchObject({ Extension: 'a"b', ContentType: 'x&y' });
    expect(child(root, 'Override')[0].attrs).toMatchObject({ PartName: '/xl/a&b<c>.xml', ContentType: 'c"t' });
  });
  it('writes [Content_Types].xml first, then the package relationships, then the parts in the fixed order, each followed by its relationships', async () => {
    const pkg = new PackageBuilder();
    // added in a scrambled order on purpose
    pkg.add('xl/zzz.xml', 'z');
    pkg.add('xl/sharedStrings.xml', 's');
    pkg.add('xl/worksheets/sheet10.xml', '10');
    pkg.add('xl/styles.xml', 'st');
    pkg.add('xl/worksheets/sheet2.xml', '2');
    pkg.add('xl/aaa.xml', 'a');
    pkg.add('xl/workbook.xml', 'w');
    pkg.add('docProps/core.xml', 'c');
    pkg.add('docProps/app.xml', 'a');
    pkg.add('xl/worksheets/sheet1.xml', '1');
    pkg.rels('').add('T', 'xl/workbook.xml');
    pkg.rels('xl/workbook.xml').add('T', 'styles.xml');
    pkg.rels('xl/worksheets/sheet2.xml').add('T', '../aaa.xml');
    const bytes = await pkg.toBytes();
    expect(names(bytes)).toEqual([
      '[Content_Types].xml',
      '_rels/.rels',
      'docProps/app.xml',
      'docProps/core.xml',
      'xl/workbook.xml',
      'xl/_rels/workbook.xml.rels',
      'xl/worksheets/sheet1.xml',
      'xl/worksheets/sheet2.xml',
      'xl/worksheets/_rels/sheet2.xml.rels',
      'xl/worksheets/sheet10.xml',
      'xl/styles.xml',
      'xl/sharedStrings.xml',
      'xl/aaa.xml',
      'xl/zzz.xml',
    ]);
  });
  it('orders sheet numbers as numbers (sheet2 before sheet10, sheet9 before sheet100), equal digits by the text, and the rest by code unit', async () => {
    const pkg = new PackageBuilder();
    const parts = ['xl/p10.xml', 'xl/p9.xml', 'xl/p100.xml', 'xl/p09.xml', 'xl/p9a.xml', 'xl/p.xml', 'xl/P.xml', 'xl/pa.xml', 'xl/p1x.xml', 'xl/p1.xml', 'xl/q.xml'];
    parts.forEach((p) => pkg.add(p, 'x'));
    const order = names(await pkg.toBytes()).slice(1);
    // (a name's text before a digit run is compared with the other's whole segment: `p.xml` sorts after `p100.xml`, which has `p` there)
    expect(order).toEqual(['xl/P.xml', 'xl/p1.xml', 'xl/p1x.xml', 'xl/p09.xml', 'xl/p9.xml', 'xl/p9a.xml', 'xl/p10.xml', 'xl/p100.xml', 'xl/p.xml', 'xl/pa.xml', 'xl/q.xml']);
  });
  it('breaks a tie of equal numbers by the digits as text, for any order added', async () => {
    const expected = ['xl/p0009.xml', 'xl/p009.xml', 'xl/p09.xml', 'xl/p9.xml'];
    for (const given of [expected, [...expected].reverse(), [expected[2], expected[0], expected[3], expected[1]]]) {
      const pkg = new PackageBuilder();
      given.forEach((p) => pkg.add(p, 'x'));
      expect(names(await pkg.toBytes()).slice(1)).toEqual(expected);
    }
  });
  it('puts a name that is the start of another (all its segments equal) first, whichever was added first', async () => {
    for (const given of [['xl/r', 'xl/r1'], ['xl/r1', 'xl/r']]) {
      const pkg = new PackageBuilder();
      given.forEach((p) => pkg.add(p, 'x'));
      expect(names(await pkg.toBytes()).slice(1)).toEqual(['xl/r', 'xl/r1']);
    }
  });
  it('orders very long digit runs without losing the order (past what a double holds, ties go by the text)', async () => {
    const pkg = new PackageBuilder();
    const a = `xl/n${'1'.repeat(30)}1.xml`;
    const b = `xl/n${'1'.repeat(30)}2.xml`;
    pkg.add(b, 'x');
    pkg.add(a, 'x');
    expect(names(await pkg.toBytes()).slice(1)).toEqual([a, b]);
  });
  it('writes no relationships part for a part whose list is empty, and one for the package even when it is empty', async () => {
    const pkg = new PackageBuilder();
    pkg.add('xl/workbook.xml', 'w');
    pkg.rels('xl/workbook.xml');
    pkg.rels('');
    expect(names(await pkg.toBytes())).toEqual(['[Content_Types].xml', '_rels/.rels', 'xl/workbook.xml']);
  });
  it('writes no _rels/.rels when nothing was asked for the package', async () => {
    const pkg = new PackageBuilder();
    pkg.add('xl/a.xml', 'a');
    expect(names(await pkg.toBytes())).toEqual(['[Content_Types].xml', 'xl/a.xml']);
  });
  it('keeps string and byte parts as given', async () => {
    const pkg = new PackageBuilder();
    pkg.add('xl/a.xml', 'é😀');
    pkg.add('xl/b.bin', new Uint8Array([0, 255, 1, 2, 128]));
    const bytes = await pkg.toBytes();
    expect(await text(bytes, 'xl/a.xml')).toBe('é😀');
    expect([...(await (await JSZip.loadAsync(bytes)).file('xl/b.bin')!.async('uint8array'))]).toEqual([0, 255, 1, 2, 128]);
  });
  it('gives every entry the date 1980-01-01 00:00 (DOS time, whatever the time zone and the clock) and has no folder entries', async () => {
    fakeClock('2031-07-08T09:10:11Z');
    try {
      const pkg = new PackageBuilder();
      pkg.add('xl/deep/er/part.xml', 'x');
      pkg.add('docProps/core.xml', 'y');
      pkg.rels('').add('T', 'a');
      pkg.rels('xl/deep/er/part.xml').add('T', 'a');
      const entries = centralDirectory(await pkg.toBytes());
      expect(entries.length).toBeGreaterThan(4);
      for (const e of entries) {
        expect(e.date).toBe(DOS_1980_01_01);
        expect(e.time).toBe(0);
        expect(e.name.endsWith('/')).toBe(false);
      }
      expect(entries.map((e) => e.name)).not.toContain('xl/');
    } finally {
      jest.useRealTimers();
    }
  });
  it('gives the same bytes for the same parts, a second apart', async () => {
    const make = async (): Promise<Uint8Array> => {
      const pkg = new PackageBuilder();
      pkg.add('xl/workbook.xml', '<w/>', TYPE.workbook);
      pkg.add('xl/worksheets/sheet1.xml', '<s/>', TYPE.worksheet);
      pkg.rels('xl/workbook.xml').add(`${REL_TYPE}/worksheet`, 'worksheets/sheet1.xml');
      pkg.rels('').add(`${REL_TYPE}/officeDocument`, 'xl/workbook.xml');
      return pkg.toBytes();
    };
    fakeClock('2020-01-01T00:00:00Z');
    try {
      const first = await make();
      jest.setSystemTime(new Date('2020-01-01T00:00:01Z'));
      const second = await make();
      expect(Buffer.from(first).equals(Buffer.from(second))).toBe(true);
    } finally {
      jest.useRealTimers();
    }
  });
  it('compresses (DEFLATE) a part that repeats', async () => {
    const pkg = new PackageBuilder();
    pkg.add('xl/big.xml', '<a/>'.repeat(50_000));
    const bytes = await pkg.toBytes();
    expect(bytes.length).toBeLessThan(10_000);
  });
});

describe('the package exportXlsx builds', () => {
  const input = (): Parameters<typeof exportXlsx>[0] => ({
    sheets: [
      { name: 'A', cells: new Map([['0:0', { value: 'x' }], ['1:1', { value: 2 }]]), threads: [{ id: 't', cell: { row: 0, col: 0 }, kind: 'note', comments: [{ id: 'c', author: 'Ada', text: 'hi' }] } as never] },
      { name: 'B', cells: new Map([['0:0', { value: 'y', hyperlink: 'https://example.com/' }]]) },
    ],
    metadata: { created: new Date(Date.UTC(2024, 0, 1)), title: 'T' },
  });

  it('is valid, reads back, and has the same bytes twice a second apart, every entry dated 1980-01-01 and no folder entries', async () => {
    fakeClock('2022-02-02T02:02:02Z');
    try {
      const first = await exportXlsx(input());
      jest.setSystemTime(new Date('2022-02-02T02:02:03Z'));
      const second = await exportXlsx(input());
      expect(Buffer.from(first).equals(Buffer.from(second))).toBe(true);
      expect(await validateXlsxPackage(first)).toEqual([]);
      const entries = centralDirectory(first);
      expect(entries.length).toBeGreaterThan(8);
      for (const e of entries) {
        expect(e.date).toBe(DOS_1980_01_01);
        expect(e.time).toBe(0);
        expect(e.name.endsWith('/')).toBe(false);
      }
      expect(new Set(entries.map((e) => e.name)).size).toBe(entries.length);
      expect(entries[0].name).toBe('[Content_Types].xml');
      expect(entries[1].name).toBe('_rels/.rels');
      const back = await importXlsx(first);
      expect(back.sheets.map((s) => s.name)).toEqual(['A', 'B']);
    } finally {
      jest.useRealTimers();
    }
  });
  it('has relationship ids unique in each part and stable from one run to the next', async () => {
    const zip = await JSZip.loadAsync(await exportXlsx(input()));
    const again = await JSZip.loadAsync(await exportXlsx(input()));
    const rels = Object.keys(zip.files).filter((n) => n.endsWith('.rels'));
    expect(rels.length).toBeGreaterThanOrEqual(3);
    for (const name of rels) {
      const xml = await zip.file(name)!.async('string');
      expect(xml).toBe(await again.file(name)!.async('string'));
      const ids = child(parseXml(xml), 'Relationship').map((r) => r.attrs.Id);
      expect(new Set(ids).size).toBe(ids.length);
      expect(ids).toEqual(ids.map((_, i) => `rId${i + 1}`));
    }
  });
});
