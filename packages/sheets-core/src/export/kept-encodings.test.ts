import fs from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { importXlsx } from '../../../io/src/xlsx/reader';
import { validateXlsxPackage } from '../../../io/src/xlsx/validate-package';
import { ENCODINGS, PAYLOADS } from '../../../io/src/xlsx/opaque/test-support';
import { WorkbookImpl } from '../workbook';
import { exportToXlsx, importFromXlsx } from './xlsx';

// The refusal of a DTD, an entity declaration or a processing instruction in a part kept as written does not depend on the encoding of the part: the whole path,
// import then export then validation, on opaque-extras.xlsx with the payload in its legacy drawing in each encoding a reader detects.

const FILE = path.resolve(__dirname, '../../../../fixtures/xlsx/opaque-extras.xlsx');
const PART = 'xl/drawings/vmlDrawing1.vml';

async function withPayload(bytes: Uint8Array): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(new Uint8Array(fs.readFileSync(FILE)));
  zip.file(PART, bytes);
  return zip.generateAsync({ type: 'uint8array' });
}

describe('a payload in a kept part is refused in every encoding, by the whole import and export path', () => {
  it('has the clean file keep the part, so the cases below leave something out', async () => {
    const wb = new WorkbookImpl('wb', 'WB');
    const { loss } = await importFromXlsx(new Uint8Array(fs.readFileSync(FILE)), wb);
    expect(loss.items.filter((i) => i.id === 'xlsx.package.invalidParts')).toEqual([]);
    const zip = await JSZip.loadAsync(await exportToXlsx(wb));
    expect(zip.file(PART)).not.toBeNull();
  });

  const cases = ENCODINGS.flatMap(([name, encode]) => PAYLOADS.map(([what, text]) => [name, what, encode(text)] as const));

  // (the part is not in the model, so the export writes a package without it and validates)
  it.each(cases)('import: %s, %s', async (_name, _what, payload) => {
    const wb = new WorkbookImpl('wb', 'WB');
    const imported = await importFromXlsx(await withPayload(payload), wb);
    expect(imported.loss.items.some((i) => i.id === 'xlsx.package.invalidParts')).toBe(true);
    expect(wb.opaque?.parts.some((p) => p.name === PART)).toBe(false);
    const out = await exportToXlsx(wb);
    expect(await validateXlsxPackage(out)).toEqual([]);
    const zip = await JSZip.loadAsync(out);
    expect(zip.file(PART)).toBeNull();
  });

  // (a model can hold what no file was read as, a part that was kept and whose bytes are now the payload: the export leaves it out and tells)
  it.each(cases)('export: %s, %s', async (_name, _what, payload) => {
    const wb = new WorkbookImpl('wb', 'WB');
    await importFromXlsx(new Uint8Array(fs.readFileSync(FILE)), wb);
    const kept = wb.opaque?.parts.find((p) => p.name === PART);
    expect(kept).toBeDefined();
    const held = wb.opaqueParts.get((kept as { hash: string }).hash) as { bytes: Uint8Array };
    wb.opaqueParts.set((kept as { hash: string }).hash, { ...held, bytes: payload } as never);
    const warnings: string[] = [];
    const out = await exportToXlsx(wb, { onWarning: (m) => warnings.push(m) });
    expect(await validateXlsxPackage(out)).toEqual([]);
    expect((await JSZip.loadAsync(out)).file(PART)).toBeNull();
    expect(warnings.some((m) => m.includes('xlsx.package.invalidParts') && m.includes(PART))).toBe(true);
  });

  // (the reader hands the content type of the part to the check: with none, bytes that are markup in no encoding would be kept)
  it('import: a legacy drawing with bytes that are markup in no encoding cannot be checked and is refused as such', async () => {
    const wb = new WorkbookImpl('wb', 'WB');
    const imported = await importFromXlsx(await withPayload(new Uint8Array([0x41, 0, 0, 0, 0x99, 0xfe])), wb);
    const refused = imported.loss.items.filter((i) => i.id === 'xlsx.package.invalidParts');
    expect(refused.length).toBeGreaterThan(0);
    // (the reason is the reader's: the model's report counts, it does not carry the sentence)
    const read = await importXlsx(await withPayload(new Uint8Array([0x41, 0, 0, 0, 0x99, 0xfe])));
    expect(read.opaqueDropped).toEqual([expect.objectContaining({ reason: 'invalid', detail: expect.stringContaining('bytes that cannot be checked') })]);
    expect(wb.opaque?.parts.some((p) => p.name === PART)).toBe(false);
  });

  // (a binary signature exempts a part only when its type is not markup)
  it.each([['PK', [0x50, 0x4b]], ['BM', [0x42, 0x4d]], ['PNG', [0x89, 0x50, 0x4e, 0x47]], ['TIFF', [0x49, 0x49, 0x2a, 0]], ['gzip', [0x1f, 0x8b, 8]]] as const)('import: %s before a DOCTYPE in a legacy drawing is refused', async (_name, head) => {
    const wb = new WorkbookImpl('wb', 'WB');
    const imported = await importFromXlsx(await withPayload(new Uint8Array([...head, ...new TextEncoder().encode('<!DOCTYPE a [<!ENTITY x "y">]><xml/>')])), wb);
    expect(imported.loss.items.some((i) => i.id === 'xlsx.package.invalidParts')).toBe(true);
    expect(wb.opaque?.parts.some((p) => p.name === PART)).toBe(false);
    expect((await JSZip.loadAsync(await exportToXlsx(wb))).file(PART)).toBeNull();
  });
});

// The XML declaration of a kept markup part must be the one the XML grammar has: one that is not (an unquoted value, a quote never closed) cannot be checked,
// whatever encoding a lenient reader might take from it, and the part is refused by the import, the export and the validator.
describe('a kept part whose XML declaration is not the one the XML grammar has', () => {
  const ebcdic = ENCODINGS.find(([name]) => name === 'EBCDIC cp037')![1];
  const ascii = (s: string): Uint8Array => new TextEncoder().encode(s);
  const join = (a: Uint8Array, b: Uint8Array): Uint8Array => new Uint8Array([...a, ...b]);
  const bad: Array<[string, Uint8Array]> = [
    ['unquoted UTF-7', ascii('<?xml version="1.0" encoding=UTF-7?><xml/>')],
    ['unterminated quote', ascii('<?xml version="1.0 encoding="UTF-7"?><xml/>')],
    ['unquoted cp037 and an EBCDIC DOCTYPE', join(ascii('<?xml version="1.0" encoding=cp037?>'), ebcdic('<!DOCTYPE x><x/>'))],
    ['unquoted UTF-8 (a searched name)', ascii('<?xml version="1.0" encoding=UTF-8?><xml/>')],
  ];

  it.each(bad)('import: %s', async (_what, payload) => {
    const wb = new WorkbookImpl('wb', 'WB');
    const imported = await importFromXlsx(await withPayload(payload), wb);
    expect(imported.loss.items.some((i) => i.id === 'xlsx.package.invalidParts')).toBe(true);
    const read = await importXlsx(await withPayload(payload));
    expect(read.opaqueDropped).toEqual([expect.objectContaining({ reason: 'invalid', detail: expect.stringContaining('not the one the XML grammar has') })]);
    expect(wb.opaque?.parts.some((p) => p.name === PART)).toBe(false);
    expect((await JSZip.loadAsync(await exportToXlsx(wb))).file(PART)).toBeNull();
  });

  it.each(bad)('export: %s', async (_what, payload) => {
    const wb = new WorkbookImpl('wb', 'WB');
    await importFromXlsx(new Uint8Array(fs.readFileSync(FILE)), wb);
    const kept = wb.opaque?.parts.find((p) => p.name === PART) as { hash: string };
    const held = wb.opaqueParts.get(kept.hash) as { bytes: Uint8Array };
    wb.opaqueParts.set(kept.hash, { ...held, bytes: payload } as never);
    const warnings: string[] = [];
    const out = await exportToXlsx(wb, { onWarning: (m) => warnings.push(m) });
    expect((await JSZip.loadAsync(out)).file(PART)).toBeNull();
    expect(warnings.some((m) => m.includes('xlsx.package.invalidParts') && m.includes(PART))).toBe(true);
  });

  it('keeps a part with a strict declaration (single quotes, standalone, windows-1252)', async () => {
    for (const d of [`<?xml version='1.0' encoding='windows-1252' standalone='yes'?><xml/>`, `<?xml version="1.0" encoding="UTF-8" standalone="no" ?><xml/>`]) {
      const wb = new WorkbookImpl('wb', 'WB');
      const imported = await importFromXlsx(await withPayload(ascii(d)), wb);
      expect(imported.loss.items.filter((i) => i.id === 'xlsx.package.invalidParts')).toEqual([]);
      expect(wb.opaque?.parts.some((p) => p.name === PART)).toBe(true);
      const zip = await JSZip.loadAsync(await exportToXlsx(wb));
      expect(zip.file(PART)).not.toBeNull();
      zip.file(PART, ascii(d), { createFolders: false });
      expect(await validateXlsxPackage(await zip.generateAsync({ type: 'uint8array' }))).toEqual([]);
    }
  });
});
