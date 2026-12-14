import JSZip from 'jszip';
import { ImportError } from './import-error';
import { importDocx } from '../docx/reader';
import { importPptx } from '../pptx/reader';
import { importXlsx } from '../xlsx/reader';
import { mainPart, minimalPackage, overlong, rawZip, EMPTY_RELS, type PackageFormat, type RawEntry } from './raw-zip-test-support';

// Hostile names as the file writes them, through each real importer: a name JSZip resolves (`..`, `.`, an empty segment) must never be
// read through, never replace a real part, and never end in anything but the same named error.

const FORMATS: PackageFormat[] = ['xlsx', 'pptx', 'docx'];
const IMPORT: Record<PackageFormat, (bytes: Uint8Array) => Promise<unknown>> = { xlsx: importXlsx, pptx: importPptx, docx: importDocx };
const MARK = 'SHADOWPARTMARKER';

const last = <T>(items: T[]): T => items[items.length - 1];
const mainOf = (format: PackageFormat): string => last(minimalPackage(format)).name;
const dirOf = (name: string): string => name.slice(0, name.indexOf('/'));
const relsOf = (format: PackageFormat): string | undefined => minimalPackage(format).find((e) => e.name.endsWith('.rels') && e.name !== '_rels/.rels')?.name;

async function refusal(format: PackageFormat, entries: RawEntry[]): Promise<ImportError> {
  try {
    await IMPORT[format](rawZip(entries));
  } catch (e) {
    return e as ImportError;
  }
  throw new Error('the archive was read');
}

describe.each(FORMATS)('%s: hostile entry names are refused with the named error', (format) => {
  const base = minimalPackage(format);
  const main = mainOf(format);
  const cases: Array<[string, RawEntry[]]> = [
    ['`../evil.xml`', [...base, { name: '../evil.xml', data: '<a/>' }]],
    ['`<dir>/../../evil.xml`', [...base, { name: `${dirOf(main)}/../../evil.xml`, data: '<a/>' }]],
    ['`<dir>/../<main>` after the main part', [...base, { name: `${dirOf(main)}/../${main}`, data: mainPart(format, MARK) }]],
    ['`<dir>/../<main>` before the main part', [...base.slice(0, -1), { name: `${dirOf(main)}/../${main}`, data: mainPart(format, MARK) }, last(base)]],
    ['`../_rels/.rels` after the real one', [...base, { name: '../_rels/.rels', data: EMPTY_RELS }]],
    ['`./_rels/.rels` after the real one', [...base, { name: './_rels/.rels', data: EMPTY_RELS }]],
    ['`./evil.xml`', [...base, { name: './evil.xml', data: '<a/>' }]],
    ['`<dir>/./<rest>` that shadows the main part', [...base, { name: `${dirOf(main)}/./${main.slice(dirOf(main).length + 1)}`, data: mainPart(format, MARK) }]],
    ['`<dir>//<rest>` that shadows the main part', [...base, { name: `${dirOf(main)}//${main.slice(dirOf(main).length + 1)}`, data: mainPart(format, MARK) }]],
    ['the main part twice', [...base, { name: main, data: mainPart(format, MARK) }]],
    ['the root relationships twice', [...base, { name: '_rels/.rels', data: EMPTY_RELS }]],
    ['a name only the local header gives (`../evil.xml`)', [...base, { name: 'ok.xml', localName: '../evil.xml' }]],
    ['a name only the local header gives (the main part)', [...base, { name: 'ok.xml', localName: main, data: mainPart(format, MARK) }]],
    ['a Unicode-path name that climbs out', [...base, { name: 'ok.xml', unicodePath: '../evil.xml' }]],
  ];
  it.each(cases)('%s', async (_what, entries) => {
    const error = await refusal(format, entries);
    expect(error).toBeInstanceOf(ImportError);
    expect(error.code).toBe('corrupt');
    expect(error.message).toBe('The file is damaged or unsafe (it contains a part with an invalid path).');
  });

  it('refuses the same names behind a zip64 record', async () => {
    const error = await IMPORT[format](rawZip([...base.map((e) => ({ ...e, wideOffset: true })), { name: '../evil.xml', wideOffset: true }], { zip64: true })).then(
      () => undefined,
      (e: unknown) => e
    );
    expect(error).toBeInstanceOf(ImportError);
    expect((error as ImportError).code).toBe('corrupt');
  });

  it('shadows the relationships of the main part only if the format has them besides the root', async () => {
    const rels = relsOf(format);
    if (rels === undefined) return;
    const error = await refusal(format, [...base, { name: `${dirOf(rels)}/../${rels}`, data: EMPTY_RELS }]);
    expect(error.code).toBe('corrupt');
  });

  it('opens the valid package, with names that only contain two dots inside a segment', async () => {
    const valid = [...base.slice(0, -1), { name: 'a..b.xml', data: '<a/>' }, { name: '..hidden', data: 'x' }, { name: `${dirOf(main)}/x..y.bin`, data: 'x' }, last(base)];
    await expect(IMPORT[format](rawZip(valid))).resolves.toBeDefined();
  });
});

// ---- the names JSZip decodes with its own decoder (no Buffer: a browser) ------------------------------------------------------------
// That decoder turns an overlong form into the character it spells (`C0 AE` is `.`), where `Buffer` makes U+FFFD of it, so the same
// file listed different names in the two runtimes; every such name is refused in both.

async function withoutBuffer<T>(run: () => Promise<T>): Promise<T> {
  const before = JSZip.support.nodebuffer;
  JSZip.support.nodebuffer = false;
  try {
    return await run();
  } finally {
    JSZip.support.nodebuffer = before;
  }
}

describe.each([true, false])('with a Buffer: %s', (buffer) => {
  const decode = buffer ? <T>(run: () => Promise<T>) => run() : withoutBuffer;
  describe.each(FORMATS)('%s: overlong UTF-8 names are refused with the named error', (format) => {
    const base = minimalPackage(format);
    const main = mainOf(format);
    const dir = dirOf(main);
    const rest = main.slice(dir.length + 1);
    const bytes = (text: string) => [...Buffer.from(text)];
    const cases: Array<[string, RawEntry[]]> = [
      ['an overlong `..` that shadows the main part', [...base, { name: 'x', nameBytes: [...bytes(`${dir}/`), ...overlong('..'), ...bytes(`/${main}`)], data: mainPart(format, MARK) }]],
      ['an overlong `../` that climbs out', [...base, { name: 'x', nameBytes: [...overlong('../'), ...bytes('evil.xml')], data: '<a/>' }]],
      ['an overlong duplicate of the main part (the slash)', [...base, { name: 'x', nameBytes: [...bytes(dir), ...overlong('/'), ...bytes(rest)], data: mainPart(format, MARK) }]],
      ['an overlong duplicate of the main part (a letter)', [...base, { name: 'x', nameBytes: [...overlong(main[0]), ...bytes(main.slice(1))], data: mainPart(format, MARK) }]],
      ['an overlong duplicate of the main part (every character)', [...base, { name: 'x', nameBytes: overlong(main), data: mainPart(format, MARK) }]],
      ['a valid non-ASCII name and an overlong duplicate of the main part', [{ name: 'é/ü.xml', utf8Flag: true }, ...base, { name: 'x', nameBytes: overlong(main), data: mainPart(format, MARK) }]],
      ['an overlong shadow named only in the local header', [...base, { name: 'ok.xml', localNameBytes: overlong(main), data: mainPart(format, MARK) }]],
      ['an overlong shadow with the UTF-8 flag set', [...base, { name: 'x', utf8Flag: true, nameBytes: overlong(main), data: mainPart(format, MARK) }]],
      ['an overlong shadow in the Unicode-path field', [...base, { name: 'ok.xml', extra: [0x75, 0x70, 5 + main.length * 2, 0, 1, 0, 0, 0, 0, ...overlong(main)] }]],
    ];
    it.each(cases)('%s', async (_what, entries) => {
      const error = await decode(() => refusal(format, entries));
      expect(error).toBeInstanceOf(ImportError);
      expect(error.code).toBe('corrupt');
      expect(error.message).toBe('The file is damaged or unsafe (it contains a part with an invalid path).');
    });

    it('opens the valid package with non-ASCII names, with and without the UTF-8 flag, and reads the real main part', async () => {
      const valid = [{ name: 'é/ü.bin', data: 'x' }, { name: '日本語.bin', utf8Flag: true, data: 'x' }, { name: '\u{1F600}/a.bin', utf8Flag: true, data: 'x' }, ...base];
      await expect(decode(() => IMPORT[format](rawZip(valid)))).resolves.toBeDefined();
    });
  });
});
