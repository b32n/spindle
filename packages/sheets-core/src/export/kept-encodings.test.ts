import fs from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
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
});
