import { exportXlsx } from '../../writer';
import { validateXlsxPackage } from '../../validate-package';
import { fuzzModel, generator } from './fuzz';

// Hostile models made from seeds (`fuzz.ts`): the writer never throws for one, writes the same bytes for the same seed, and every package it writes
// passes the structural validator, which includes the check of every element and attribute against the schema allow-list. A seed is one test case:
// when one fails, `fuzzModel(seed)` is the model.

const SEEDS = Array.from({ length: 120 }, (_, i) => i + 1);
const write = (seed: number): Promise<Uint8Array> => exportXlsx({ ...fuzzModel(seed), onWarning: () => undefined });

describe('generator', () => {
  it('gives the same numbers for the same seed, and others for another', () => {
    const a = generator(7);
    const b = generator(7);
    const c = generator(8);
    const first = [a(), a(), a()];
    expect(first).toEqual([b(), b(), b()]);
    expect(first).not.toEqual([c(), c(), c()]);
    for (const x of first) expect(x >= 0 && x < 1).toBe(true);
  });
});

describe('fuzzModel', () => {
  it('is the same model for the same seed, and a different one for another', () => {
    expect(fuzzModel(5)).toEqual(fuzzModel(5));
    expect(fuzzModel(5)).not.toEqual(fuzzModel(6));
  });

  it('over the seeds, makes every kind of thing the writer writes', () => {
    const models = SEEDS.map(fuzzModel);
    const any = (test: (m: ReturnType<typeof fuzzModel>) => boolean): boolean => models.some(test);
    const sheets = models.flatMap((m) => m.sheets);
    expect(sheets.some((s) => (s.columnStyles?.size ?? 0) > 0)).toBe(true);
    expect(sheets.some((s) => (s.rowStyles?.size ?? 0) > 0)).toBe(true);
    expect(sheets.some((s) => (s.threads?.length ?? 0) > 0)).toBe(true);
    expect(sheets.some((s) => s.autoFilter !== undefined)).toBe(true);
    expect(sheets.some((s) => s.sortState !== undefined)).toBe(true);
    expect(sheets.some((s) => (s.mergedRanges?.length ?? 0) > 0)).toBe(true);
    expect(sheets.some((s) => [...s.cells.values()].some((c) => c.hyperlink !== undefined))).toBe(true);
    expect(sheets.some((s) => [...s.cells.values()].some((c) => c.formula !== undefined))).toBe(true);
    expect(any((m) => (m.definedNames?.length ?? 0) > 0)).toBe(true);
    expect(any((m) => m.metadata !== undefined)).toBe(true);
    expect(any((m) => m.date1904 === true)).toBe(true);
    expect(any((m) => m.calc !== undefined)).toBe(true);
    expect(any((m) => m.activeSheetIndex !== undefined)).toBe(true);
    expect(sheets.some((s) => (s.dataValidations?.length ?? 0) > 0)).toBe(true);
    expect(sheets.some((s) => s.dataValidationSettings !== undefined)).toBe(true);
  });
});

describe('the writer on hostile models: data validations', () => {
  it('writes the validations of some of the seeds, and every one it writes is a package the validator accepts', async () => {
    let written = 0;
    for (const seed of SEEDS) {
      const bytes = await write(seed);
      const xml = await (await import('jszip')).default.loadAsync(bytes).then((z) => Promise.all(Object.keys(z.files).filter((n) => /^xl\/worksheets\/sheet\d+\.xml$/.test(n)).map((n) => z.file(n)!.async('string'))));
      if (xml.some((x) => x.includes('<dataValidations '))) written++;
    }
    expect(written).toBeGreaterThan(0);
  });
});

describe('the writer on hostile models', () => {
  it.each(SEEDS)('writes seed %i as a package that passes the structural validator, the same bytes twice', async (seed) => {
    const bytes = await write(seed);
    expect(await validateXlsxPackage(bytes)).toEqual([]);
    expect(Buffer.compare(Buffer.from(bytes), Buffer.from(await write(seed)))).toBe(0);
  });
});
