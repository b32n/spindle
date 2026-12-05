import { createHash } from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { exportToXlsx, importFromXlsx } from './xlsx';
import { WorkbookImpl } from '../workbook';

const FIXTURES = path.resolve(__dirname, '../../../../fixtures/xlsx');
const load = (name: string): Uint8Array => new Uint8Array(fs.readFileSync(path.join(FIXTURES, name)));
const sha = (bytes: Uint8Array): string => createHash('sha256').update(bytes).digest('hex');

async function roundTrip(name: string): Promise<{ before: JSZip; after: JSZip; wb: WorkbookImpl; warnings: string[] }> {
  const bytes = load(name);
  const wb = new WorkbookImpl('wb', 'WB');
  await importFromXlsx(bytes, wb);
  const warnings: string[] = [];
  const out = await exportToXlsx(wb, { onWarning: (m) => warnings.push(m) });
  return { before: await JSZip.loadAsync(bytes), after: await JSZip.loadAsync(out), wb, warnings };
}

describe('kept parts survive open, save and open again byte for byte', () => {
  it.each(['charts.xlsx', 'pivots-slicers.xlsx', 'images.xlsx', 'tables.xlsx'])('%s', async (name) => {
    const { before, after, wb, warnings } = await roundTrip(name);
    expect(warnings).toEqual([]);
    const kept = wb.opaque?.parts ?? [];
    expect(kept.length).toBeGreaterThan(0);
    for (const part of kept) {
      const a = await before.file(part.name)!.async('uint8array');
      const b = after.file(part.name);
      expect(b).not.toBeNull();
      expect(sha(await (b as JSZip.JSZipObject).async('uint8array'))).toBe(sha(a));
      expect(part.hash).toBe(sha(a));
    }
  });
});
