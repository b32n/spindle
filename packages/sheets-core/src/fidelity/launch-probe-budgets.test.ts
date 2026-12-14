import { BUDGETS, budgetFor, filler, png, type BudgetSpec } from '../../../../scripts/launch/probe-budgets';
import { buildZip, readZipText, type ZipPart } from '../../../../scripts/launch/probe-zip';
import type { ShippedLimits } from '../../../../scripts/launch/safety';

import { MB, SHIPPED, TINY } from '../test-support/launch-limits';

const spec = (limit: string): BudgetSpec => budgetFor(limit) as BudgetSpec;
/** The text of every part of the package a spec builds, by name (the package is written and read back by the harness's own code). */
const textOf = (limit: string, limits: ShippedLimits = TINY): Map<string, string> => readZipText(buildZip(spec(limit).build(limits)));
const sheetNames = (parts: ZipPart[]): string[] => parts.map((p) => p.name).filter((n) => /^xl\/worksheets\/sheet\d+\.xml$/.test(n));
const count = (text: string | undefined, pattern: RegExp): number => ((text ?? '').match(pattern) ?? []).length;
const sheets = (text: Map<string, string>): string[] => [...text.keys()].filter((n) => /^xl\/worksheets\/sheet\d+\.xml$/.test(n)).map((n) => text.get(n) as string);

describe('the reader-budget specs', () => {
  it('are one for each limit of the XLSX reader, each naming a distinct limit and a loss label, a cost and a description', () => {
    expect(BUDGETS.map((b) => b.limit)).toEqual([
      'maxTotalCells', 'maxScannedElements', 'maxSheets', 'maxRows', 'maxColumns', 'maxRanges', 'maxExtensionChars', 'maxSheetFormulaChars', 'maxFormulaChars', 'maxPartElements', 'maxRelationships',
      'maxComments', 'maxCommentChars', 'maxFilterItems', 'maxCfRules', 'maxCfRanges', 'maxCfRawChars', 'maxDvRules', 'maxDvRanges', 'maxOpaquePartBytes', 'maxOpaqueTotalBytes', 'maxOpaqueParts',
      'maxObjects', 'maxImages', 'maxImageBytes', 'maxImageTotalBytes', 'maxImagePixels', 'maxImageTotalPixels',
    ]);
    expect(new Set(BUDGETS.map((b) => b.what)).size).toBe(BUDGETS.length);
    for (const b of BUDGETS) {
      expect(b.cut).not.toBe('');
      expect(b.cost.bytes).toBeGreaterThanOrEqual(0);
      expect(b.cost.unit).not.toBe('');
      expect(b.cost.basis).not.toBe('');
      expect(b.limit in SHIPPED).toBe(true);
      for (const k of b.kept ?? []) expect(k.limit in SHIPPED).toBe(true);
    }
    expect(budgetFor('maxNothing')).toBeUndefined();
  });

  it('build lazily: a package of the real limits is a list of parts, whose text is only made when it is written', () => {
    for (const b of BUDGETS) {
      const parts = b.build(SHIPPED);
      expect(parts.length).toBeGreaterThanOrEqual(5);
      expect(parts.slice(0, 4).map((p) => p.name)).toEqual(['[Content_Types].xml', '_rels/.rels', 'xl/workbook.xml', 'xl/_rels/workbook.xml.rels']);
    }
  });
});

describe('filler and png', () => {
  it('filler is the same every time, of the length asked, and compresses far less than a run of one character', () => {
    expect(filler(0)).toBe('');
    expect(filler(40)).toBe(filler(40));
    expect(filler(40)).toHaveLength(40);
    expect(filler(1_000).slice(0, 15)).toBe('xxxxxxxxxxxxxxx');
    expect(new Set(filler(1_000)).size).toBeGreaterThan(5);
  });

  it('png is a signature and a header with the size the reader takes, padded with bytes that do not compress when a size is asked', () => {
    const header = png(5_000, 5_001);
    expect(header).toHaveLength(33);
    expect([...header.slice(0, 8)]).toEqual([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
    expect(Buffer.from(header).readUInt32BE(16)).toBe(5_000);
    expect(Buffer.from(header).readUInt32BE(20)).toBe(5_001);
    expect(png(1, 1, 10)).toEqual(png(1, 1));
    const padded = png(7, 9, 1_000);
    expect(padded).toHaveLength(1_000);
    expect([...padded.slice(0, 33)]).toEqual([...png(7, 9)]);
    expect(padded.slice(33).some((b) => b !== padded[40])).toBe(true);
  });
});

describe('what each spec builds, from limits small enough to read the whole package', () => {
  it('maxTotalCells: one sheet of limit + 1 numeric cells, fifteen to a row', () => {
    const [sheet] = sheets(textOf('maxTotalCells'));
    expect(count(sheet, /<c r=/g)).toBe(21);
    expect(count(sheet, /<row /g)).toBe(2);
    expect(sheet).toContain('<row r="2"><c r="A2"><v>15</v></c>');
    expect(sheet).toContain('<c r="F2"><v>20</v></c></row>');
    // (the shipped limit: 333,334 rows of the last, partial one)
    expect(sheetNames(spec('maxTotalCells').build(SHIPPED))).toHaveLength(1);
  });

  it('maxScannedElements: cell and row elements, every cell empty, limit + 1 of them, a thousand cells to a row', () => {
    const [sheet] = sheets(textOf('maxScannedElements'));
    expect(count(sheet, /<c ?\/>/g) + count(sheet, /<row>/g)).toBe(2_501);
    expect(count(sheet, /<row>/g)).toBe(3);
    expect(sheet).not.toContain('<v>');
    // both spellings of the empty cell, so that the part does not compress to nothing
    expect(count(sheet, /<c\/>/g)).toBeGreaterThan(100);
    expect(count(sheet, /<c \/>/g)).toBeGreaterThan(100);
  });

  it('maxSheets: limit + 1 worksheets of one cell, each with its own part and its place in the workbook', () => {
    const text = textOf('maxSheets');
    expect(sheets(text)).toHaveLength(4);
    expect(count(text.get('xl/workbook.xml'), /<sheet /g)).toBe(4);
    expect(count(text.get('xl/_rels/workbook.xml.rels'), /<Relationship /g)).toBe(4);
    expect(text.get('xl/worksheets/sheet4.xml')).toContain('<c r="A1"><v>1</v></c>');
  });

  it('maxRows: rows with a height and no cell, limit + 1 of them, a sheet taking at most the 1,048,576 a sheet has', () => {
    const [sheet] = sheets(textOf('maxRows'));
    expect(count(sheet, /<row r="\d+" ht="1[5-7]" customHeight="1"\/>/g)).toBe(6);
    expect(sheet).not.toContain('<c ');
    // the shipped limit: 2,097,153 rows are three sheets, the last with one row
    expect(sheetNames(spec('maxRows').build(SHIPPED))).toHaveLength(3);
    expect(sheetNames(spec('maxRows').build({ ...SHIPPED, maxRows: 1_048_576 }))).toHaveLength(2);
    expect(sheetNames(spec('maxRows').build({ ...SHIPPED, maxRows: 1_048_575 }))).toHaveLength(1);
  });

  it('maxColumns: sheets that each cost 16,385 column settings (one range over all columns and a cell in the last), enough of them to pass the limit', () => {
    const [sheet] = sheets(textOf('maxColumns'));
    expect(sheet).toContain('<cols><col min="1" max="16384" width="10"/></cols>');
    expect(sheet).toContain('<c r="XFD1">');
    expect(sheets(textOf('maxColumns'))).toHaveLength(1);
    const real = sheetNames(spec('maxColumns').build(SHIPPED)).length;
    expect(real).toBe(64);
    expect(real * 16_385).toBeGreaterThan(SHIPPED.maxColumns);
    expect((real - 1) * 16_385).toBeLessThanOrEqual(SHIPPED.maxColumns);
  });

  it('maxRanges: limit + 1 merged ranges, the first sheet taking the most a sheet has', () => {
    const text = sheets(textOf('maxRanges'));
    expect(text.map((t) => count(t, /<mergeCell /g))).toEqual([4, 1]);
    expect(text[0]).toContain('<mergeCells count="4">');
    expect(text[0]).toContain('<mergeCell ref="A1:B1"/>');
    expect(sheetNames(spec('maxRanges').build(SHIPPED))).toHaveLength(2);
    // (a limit past one sheet's merges goes on in the second)
    expect(sheetNames(spec('maxRanges').build({ ...SHIPPED, maxRanges: 1_048_577 }))).toHaveLength(2);
  });

  it('maxExtensionChars: extension lists that hold the limit and a thousand characters, none over 8 Mi', () => {
    const lengths = (limits: ShippedLimits): number[] => sheets(textOf('maxExtensionChars', limits)).map((t) => ((t.match(/<extLst>.*<\/extLst>/s) as RegExpMatchArray)[0] as string).length);
    expect(lengths(TINY)).toEqual([1_100]);
    const big = lengths({ ...TINY, maxExtensionChars: 20 * MB });
    expect(big).toHaveLength(3);
    expect(big.reduce((a, b) => a + b, 0)).toBe(20 * MB + 1_000);
    for (const n of big) expect(n).toBeLessThanOrEqual(8 * MB);
    expect(sheetNames(spec('maxExtensionChars').build(SHIPPED))).toHaveLength(9);
  });

  it('maxSheetFormulaChars: one shared formula of 8,001 characters over enough cells to cost more than the sheet may spend', () => {
    const [sheet] = sheets(textOf('maxSheetFormulaChars'));
    const master = (sheet.match(/<f t="shared" ref="A1:A(\d+)" si="0">([^<]*)<\/f>/) as RegExpMatchArray);
    expect(master[1]).toBe('8');
    expect(master[2]).toHaveLength(8_001);
    expect(master[2]).toMatch(/^(1\+)+1$/);
    const copies = count(sheet, /<f t="shared" si="0"\/>/g);
    expect(copies).toBe(7);
    expect(copies * (8_001 + 16)).toBeGreaterThan(TINY.maxSheetFormulaChars);
    expect((copies - 1) * (8_001 + 16)).toBeLessThanOrEqual(TINY.maxSheetFormulaChars);
  });

  it('maxFormulaChars: sheets that each stay under the limit of a sheet and cost more than the package may spend together', () => {
    const text = sheets(textOf('maxFormulaChars'));
    const copies = text.map((t) => count(t, /<f t="shared" si="0"\/>/g));
    expect(copies).toEqual([5, 5, 5, 1]);
    for (const n of copies) expect(n * (8_001 + 16)).toBeLessThanOrEqual(TINY.maxSheetFormulaChars);
    expect(copies.reduce((a, b) => a + b, 0) * (8_001 + 16)).toBeGreaterThan(TINY.maxFormulaChars);
    // (the master of a group is not expanded: one more cell than copies in each sheet)
    expect(text.map((t) => count(t, /<c r=/g))).toEqual([6, 6, 6, 2]);
  });

  it('maxPartElements: a styles part of more elements than the limit', () => {
    const text = textOf('maxPartElements');
    const styles = text.get('xl/styles.xml') as string;
    expect(count(styles, /<font\/>/g)).toBe(30);
    expect(count(styles, /<[a-zA-Z]/g)).toBe(32);
    expect(text.get('[Content_Types].xml')).toContain('/xl/styles.xml');
  });

  it('maxRelationships: two relationships parts of more entries than the limit together, each under the limit of a part', () => {
    const text = textOf('maxRelationships');
    const counts = [1, 2].map((n) => count(text.get(`xl/worksheets/_rels/sheet${n}.xml.rels`), /<Relationship /g));
    expect(counts).toEqual([28, 23]);
    expect(counts[0] + counts[1]).toBe(TINY.maxRelationships + 1);
    for (const n of counts) expect(n + 1).toBeLessThanOrEqual(TINY.maxPartElements);
    expect(text.get('xl/worksheets/_rels/sheet1.xml.rels')).toContain('Target="t27.xml"');
  });

  it('maxComments: one comments part of limit + 1 notes, and the relationship that names it', () => {
    const text = textOf('maxComments');
    expect(count(text.get('xl/comments1.xml'), /<comment /g)).toBe(5);
    expect(text.get('xl/worksheets/_rels/sheet1.xml.rels')).toContain('/comments" Target="../comments1.xml"');
  });

  it('maxCommentChars: notes of 32,767 characters, enough of them that the last is past the limit and has no budget', () => {
    const notes = [...(textOf('maxCommentChars').get('xl/comments1.xml') as string).matchAll(/<t>([^<]*)<\/t>/g)].map((m) => m[1].length);
    expect(notes).toEqual([32_767, 32_767, 32_767, 32_767]);
    // two fit whole, the third is cut to what is left, the fourth has nothing
    expect(notes[0] + notes[1]).toBeLessThanOrEqual(TINY.maxCommentChars);
    expect(notes[0] + notes[1] + notes[2]).toBeGreaterThan(TINY.maxCommentChars);
  });

  it('maxFilterItems: one filter column of limit + 1 values', () => {
    const [sheet] = sheets(textOf('maxFilterItems'));
    expect(count(sheet, /<filter val="v\d+"\/>/g)).toBe(7);
    expect(sheet).toContain('<autoFilter ref="A1:A2"><filterColumn colId="0"><filters>');
  });

  it('maxCfRules: one conditional format of limit + 1 rules', () => {
    const [sheet] = sheets(textOf('maxCfRules'));
    expect(count(sheet, /<cfRule type="duplicateValues" priority="\d+"\/>/g)).toBe(6);
    expect(count(sheet, /<conditionalFormatting /g)).toBe(1);
  });

  it('maxCfRanges: conditional formats of up to 1,024 ranges each, limit + 1 ranges in all, one rule each', () => {
    const [sheet] = sheets(textOf('maxCfRanges'));
    const blocks = [...sheet.matchAll(/<conditionalFormatting sqref="([^"]*)">(<cfRule[^>]*\/>)<\/conditionalFormatting>/g)];
    expect(blocks.map((b) => b[1].split(' ').length)).toEqual([1_024, 1_024, 3]);
    expect(blocks.map((b) => b[2])).toEqual(['<cfRule type="duplicateValues" priority="1"/>', '<cfRule type="duplicateValues" priority="2"/>', '<cfRule type="duplicateValues" priority="3"/>']);
    expect(new Set(blocks.flatMap((b) => b[1].split(' '))).size).toBe(2_051);
  });

  it('maxCfRawChars: rules of a colour scale of four stops, each under the 16 KiB one rule keeps, more than the limit together', () => {
    const rules = [...(sheets(textOf('maxCfRawChars'))[0].matchAll(/<cfRule .*?<\/cfRule>/gs))].map((m) => m[0].length);
    expect(rules).toHaveLength(4);
    for (const n of rules) {
      expect(n).toBeLessThanOrEqual(16 * 1024);
      expect(n).toBeGreaterThan(15_000);
    }
    expect(rules.reduce((a, b) => a + b, 0)).toBeGreaterThan(TINY.maxCfRawChars);
    expect(sheets(textOf('maxCfRawChars'))[0]).toContain('<colorScale><cfvo type="num" val="1"/>');
  });

  it('maxDvRules: one data validations element of limit + 1 rules', () => {
    const [sheet] = sheets(textOf('maxDvRules'));
    expect(count(sheet, /<dataValidation type="none" sqref="A\d+"\/>/g)).toBe(6);
    expect(sheet).toContain('<dataValidations count="6">');
  });

  it('maxDvRanges: data validations of up to 1,024 ranges each, limit + 1 ranges in all', () => {
    const [sheet] = sheets(textOf('maxDvRanges'));
    const blocks = [...sheet.matchAll(/<dataValidation type="none" sqref="([^"]*)"><\/dataValidation>/g)];
    expect(blocks.map((b) => b[1].split(' ').length)).toEqual([1_024, 1_024, 3]);
    expect(sheet).toContain('<dataValidations count="3">');
  });

  it('maxOpaquePartBytes: a part a drawing names, one byte over the limit, well-formed', () => {
    const text = textOf('maxOpaquePartBytes');
    const part = text.get('xl/media/k0_0.xml') as string;
    expect(part).toHaveLength(TINY.maxOpaquePartBytes + 1);
    expect(part.startsWith('<p n="0">')).toBe(true);
    expect(part.endsWith('</p>')).toBe(true);
    expect(text.get('xl/drawings/_rels/drawing1.xml.rels')).toContain('Target="../media/k0_0.xml"');
    expect(text.get('xl/worksheets/_rels/sheet1.xml.rels')).toContain('/drawing" Target="../drawings/drawing1.xml"');
    expect(text.get('xl/worksheets/sheet1.xml')).toContain('<drawing r:id="rId1"/>');
    expect(text.get('[Content_Types].xml')).toContain('/xl/drawings/drawing1.xml');
  });

  it('maxOpaqueTotalBytes: two drawings that each keep two parts of the size a part may be, so that the parts alone are the limit and the drawings go over it', () => {
    const text = textOf('maxOpaqueTotalBytes');
    const sizes = ['0_0', '0_1', '1_0', '1_1'].map((n) => (text.get(`xl/media/k${n}.xml`) as string).length);
    expect(sizes).toEqual([200, 200, 200, 200]);
    expect(sizes.reduce((a, b) => a + b, 0)).toBe(TINY.maxOpaqueTotalBytes);
    expect(sheets(text)).toHaveLength(2);
    expect(text.get('xl/drawings/drawing2.xml')).toContain('<xdr:wsDr');
  });

  it('maxOpaqueParts: drawings that each keep 250 parts, more parts than the limit, the small ones a few bytes each', () => {
    const text = textOf('maxOpaqueParts');
    expect(sheets(text)).toHaveLength(3);
    expect(count(text.get('xl/drawings/_rels/drawing3.xml.rels'), /<Relationship /g)).toBe(250);
    expect(text.get('xl/media/k2_249.xml')).toBe('<p n="2_249"/>');
    expect(3 * 250).toBeGreaterThan(TINY.maxOpaqueParts);
    expect(2 * 250).toBeLessThanOrEqual(TINY.maxOpaqueParts);
  });

  it('maxObjects: one drawing of limit + 1 shapes', () => {
    const text = textOf('maxObjects');
    expect(count(text.get('xl/drawings/drawing1.xml'), /<xdr:sp /g)).toBe(8);
    expect(count(text.get('xl/drawings/drawing1.xml'), /<xdr:pic>/g)).toBe(0);
  });

  it('maxImages: one drawing of limit + 1 pictures of one small image', () => {
    const text = textOf('maxImages');
    expect(count(text.get('xl/drawings/drawing1.xml'), /<xdr:pic>/g)).toBe(4);
    expect(count(text.get('xl/drawings/drawing1.xml'), /r:embed="rId1"/g)).toBe(4);
    expect(text.get('xl/drawings/_rels/drawing1.xml.rels')).toContain('Target="../media/p1.png"');
    expect((text.get('xl/media/p1.png') as string).startsWith('\x89PNG')).toBe(false);
  });

  it('maxImageBytes: one picture one byte over the limit', () => {
    const part = spec('maxImageBytes').build(TINY).find((p) => p.name === 'xl/media/p1.png') as ZipPart;
    expect((part.data as Uint8Array).length).toBe(TINY.maxImageBytes + 1);
  });

  it('maxImageTotalBytes: five pictures that each fit and are a sixty-fourth over the limit together', () => {
    const parts = spec('maxImageTotalBytes').build(TINY).filter((p) => p.name.startsWith('xl/media/'));
    const sizes = parts.map((p) => (p.data as Uint8Array).length);
    expect(sizes).toEqual([61, 61, 61, 61, 61]);
    for (const n of sizes) expect(n).toBeLessThanOrEqual(TINY.maxImageBytes);
    expect(sizes.reduce((a, b) => a + b, 0)).toBeGreaterThan(TINY.maxImageTotalBytes);
    // (the shipped limits: 6.5 MiB each)
    const real = spec('maxImageTotalBytes').build(SHIPPED).filter((p) => p.name.startsWith('xl/media/'));
    expect(real.map((p) => (p.data as Uint8Array).length)).toEqual(Array(5).fill(6.5 * MB));
    // (each is a picture of its own: the same bytes would count once)
    expect(new Set(real.map((p) => Buffer.from((p.data as Uint8Array).slice(0, 33)).toString('hex'))).size).toBe(5);
  });

  it('maxImagePixels: one picture whose header says more pixels than the limit, by less than one row', () => {
    const header = (spec('maxImagePixels').build(TINY).find((p) => p.name === 'xl/media/p1.png') as ZipPart).data as Uint8Array;
    const [w, h] = [Buffer.from(header).readUInt32BE(16), Buffer.from(header).readUInt32BE(20)];
    expect(w * h).toBeGreaterThan(TINY.maxImagePixels);
    expect(w * (h - 1)).toBeLessThanOrEqual(TINY.maxImagePixels);
    const real = (spec('maxImagePixels').build(SHIPPED).find((p) => p.name === 'xl/media/p1.png') as ZipPart).data as Uint8Array;
    expect([Buffer.from(real).readUInt32BE(16), Buffer.from(real).readUInt32BE(20)]).toEqual([5_000, 5_001]);
    expect(real).toHaveLength(33);
  });

  it('maxImageTotalPixels: four pictures that each fit and are a little over the limit together', () => {
    const sizes = spec('maxImageTotalPixels')
      .build(TINY)
      .filter((p) => p.name.startsWith('xl/media/'))
      .map((p) => Buffer.from(p.data as Uint8Array))
      .map((b) => b.readUInt32BE(16) * b.readUInt32BE(20));
    expect(sizes).toHaveLength(4);
    for (const n of sizes) expect(n).toBeLessThanOrEqual(TINY.maxImagePixels);
    expect(sizes.reduce((a, b) => a + b, 0)).toBeGreaterThan(TINY.maxImageTotalPixels);
    expect(new Set(sizes).size).toBe(4);
    const real = spec('maxImageTotalPixels').build(SHIPPED).filter((p) => p.name.startsWith('xl/media/')).map((p) => Buffer.from(p.data as Uint8Array));
    expect(real.map((b) => [b.readUInt32BE(16), b.readUInt32BE(20)])).toEqual([[4_000, 4_001], [4_000, 4_002], [4_000, 4_003], [4_000, 4_004]]);
  });
});
