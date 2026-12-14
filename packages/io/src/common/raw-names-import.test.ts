import { ImportError } from './import-error';
import { importDocx } from '../docx/reader';
import { importPptx } from '../pptx/reader';
import { importXlsx } from '../xlsx/reader';
import { mainPart, minimalPackage, rawZip, EMPTY_RELS, type PackageFormat, type RawEntry } from './raw-zip-test-support';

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
