import JSZip from 'jszip';
import type { SpreadsheetSheet } from '@b32nio/spindle-shared/export/xlsx';
import { MAIN_NS } from './read/test-support';
import { checkConditionalFormatting } from './validate-conditional-format';
import { validateXlsxPackage } from './validate-package';
import { exportXlsx } from './writer';
import { parseXml } from './xml';

// The structural check of the conditional formats (validate-conditional-format.ts): each rule, passing and failing, on hand-made sheet XML (`check`) and, for a few, on a package the writer wrote and the test then damaged.

function check(body: string, dxfs = 2): string[] {
  const root = parseXml(`<worksheet ${MAIN_NS}><sheetData/>${body}</worksheet>`);
  const problems: string[] = [];
  checkConditionalFormatting('P', root as NonNullable<typeof root>, dxfs, problems);
  return problems;
}
const block = (rules: string, sqref = 'A1:A10', attrs = '') => `<conditionalFormatting sqref="${sqref}"${attrs}>${rules}</conditionalFormatting>`;
const dup = (n = 1, attrs = '') => `<cfRule type="duplicateValues" priority="${n}"${attrs}/>`;

describe('checkConditionalFormatting: a valid sheet', () => {
  it('accepts a sheet with none, blocks with ranges, single cells, absolute references, and a last extLst', () => {
    expect(check('')).toEqual([]);
    expect(check(block(dup(1, ' dxfId="1"')) + block(dup(2), 'A1 B2:C3 $D$4 XFD1048576:XFD1048576') + block(dup(3) + '<extLst/>'))).toEqual([]);
  });

  it('accepts the same priority in two blocks and a pivot block', () => {
    expect(check(block(dup(1)) + block(dup(1), 'B1', ' pivot="1"'))).toEqual([]);
  });

  it('accepts 1,024 ranges', () => {
    expect(check(block(dup(), Array.from({ length: 1024 }, (_, i) => `A${i + 1}`).join(' ')))).toEqual([]);
  });
});

describe('checkConditionalFormatting: the block', () => {
  it.each([
    ['no sqref', '<conditionalFormatting><cfRule type="duplicateValues" priority="1"/></conditionalFormatting>'],
    ['an empty sqref', block(dup(), '')],
    ['a range that is not one', block(dup(), 'A1:B')],
    ['a range with its corners the wrong way', block(dup(), 'B2:A1')],
    ['a range past the sheet', block(dup(), 'A1:A1048577')],
    ['a column past the sheet', block(dup(), 'XFE1')],
    ['three parts in a range', block(dup(), 'A1:B2:C3')],
    ['two blanks between ranges', block(dup(), 'A1  B1')],
    ['a blank after the list', block(dup(), 'A1 ')],
    ['a tab between ranges', block(dup(), 'A1\tB1')],
    ['1,025 ranges', block(dup(), Array.from({ length: 1025 }, (_, i) => `A${i + 1}`).join(' '))],
  ])('refuses a block with %s', (_name, body) => {
    expect(check(body)).toEqual([expect.stringMatching(/^P: <conditionalFormatting sqref="[^"]{0,60}"> is not a list of 1 to 1024 ranges of the sheet separated by single blanks$/)]);
  });

  it('refuses a block with no rule, one with a child that is not a rule, and an extLst that is not last', () => {
    expect(check(block(''))).toEqual(['P: <conditionalFormatting> has no cfRule']);
    expect(check(block(dup() + '<what/>'))).toEqual(['P: <conditionalFormatting> has <what> where only cfRules and a last extLst are allowed']);
    expect(check(block('<extLst/>' + dup()))).toEqual(['P: <conditionalFormatting> has <extLst> where only cfRules and a last extLst are allowed']);
  });
});

describe('checkConditionalFormatting: the rules', () => {
  it('names the problem of a rule the schema does not allow, and a dxfId the styles part does not have', () => {
    expect(check(block('<cfRule type="top10" priority="1"/>'))).toEqual(['P: cfRule: a top10 rule has no rank']);
    expect(check(block(dup(1, ' foo="1"')))).toEqual(['P: cfRule: attribute foo is not one of <cfRule>']);
    expect(check(block(dup(1, ' dxfId="2"')))).toEqual(['P: cfRule dxfId="2" but the styles part has 2 differential formats']);
    expect(check(block(dup(1, ' dxfId="0"')), 0)).toEqual(['P: cfRule dxfId="0" but the styles part has 0 differential formats']);
    expect(check(block(dup(1, ' dxfId="1"')))).toEqual([]);
  });

  it('checks each rule of a block and each block', () => {
    expect(check(block('<cfRule type="top10" priority="1"/><cfRule type="aboveAverage"/>') + block('<cfRule type="cellIs" priority="1"/>')).length).toBe(3);
  });
});

describe('through the whole package', () => {
  const sheet = (conditionalFormats: SpreadsheetSheet['conditionalFormats']): SpreadsheetSheet => ({ name: 'S', cells: new Map([['0:0', { value: 1 }]]), conditionalFormats });
  const A1 = { startRow: 0, startCol: 0, endRow: 9, endCol: 0 };

  it('accepts several blocks in a worksheet (CT_Worksheet allows any number) and rejects a second of another child', async () => {
    const bytes = await exportXlsx({ sheets: [sheet([{ ranges: [A1], rules: [{ kind: 'duplicateValues', priority: 1 }] }, { ranges: [A1], rules: [{ kind: 'duplicateValues', priority: 2 }] }])] });
    expect(await validateXlsxPackage(bytes)).toEqual([]);
    const zip = await JSZip.loadAsync(bytes);
    const xml = (await zip.file('xl/worksheets/sheet1.xml')?.async('string')) as string;
    zip.file('xl/worksheets/sheet1.xml', xml.replace('<pageMargins', '<mergeCells count="1"><mergeCell ref="A1:B2"/></mergeCells><pageMargins'));
    expect((await validateXlsxPackage(await zip.generateAsync({ type: 'uint8array' }))).join('\n')).toContain('<mergeCells> is out of order (after <conditionalFormatting>)');
    zip.file('xl/worksheets/sheet1.xml', xml.replace('<pageMargins', '<hyperlinks><hyperlink ref="A1" location="S!A2"/></hyperlinks><hyperlinks><hyperlink ref="A1" location="S!A2"/></hyperlinks><pageMargins'));
    expect((await validateXlsxPackage(await zip.generateAsync({ type: 'uint8array' }))).join('\n')).toContain('more than one <hyperlinks>');
  });

  it('finds a damaged rule and a dxfId the styles part does not have in a package the writer wrote', async () => {
    const bytes = await exportXlsx({ sheets: [sheet([{ ranges: [A1], rules: [{ kind: 'duplicateValues', priority: 1, format: { style: { bold: true } } }] }])] });
    const zip = await JSZip.loadAsync(bytes);
    const xml = (await zip.file('xl/worksheets/sheet1.xml')?.async('string')) as string;
    expect(xml).toContain('dxfId="0"');
    zip.file('xl/worksheets/sheet1.xml', xml.replace('dxfId="0"', 'dxfId="5"'));
    expect((await validateXlsxPackage(await zip.generateAsync({ type: 'uint8array' }))).join('\n')).toContain('cfRule dxfId="5" but the styles part has 1 differential formats');
    zip.file('xl/worksheets/sheet1.xml', xml.replace('priority="1"', 'priority="x"'));
    expect((await validateXlsxPackage(await zip.generateAsync({ type: 'uint8array' }))).join('\n')).toContain('priority="x"');
    // (a styles part with no differential formats at all)
    zip.file('xl/worksheets/sheet1.xml', xml);
    zip.file('xl/styles.xml', ((await zip.file('xl/styles.xml')?.async('string')) as string).replace(/<dxfs[\s\S]*<\/dxfs>/, ''));
    expect((await validateXlsxPackage(await zip.generateAsync({ type: 'uint8array' }))).join('\n')).toContain('cfRule dxfId="0" but the styles part has 0 differential formats');
    zip.file('xl/worksheets/sheet1.xml', xml.replace('<cfRule', '<cfRule bogus="1"'));
    expect((await validateXlsxPackage(await zip.generateAsync({ type: 'uint8array' }))).join('\n')).toContain('bogus');
  });
});
