import { MAIN_NS } from './read/test-support';
import { checkDataValidations } from './validate-data-validation';
import { validateXlsxPackage } from './validate-package';
import { exportXlsx } from './writer';
import { parseXml } from './xml';

// The structural check of the data validations (validate-data-validation.ts): each rule, passing and failing, on hand-made sheet XML (`check`) and, for a few, on a package the writer wrote and the whole package validator.

function check(body: string): string[] {
  const root = parseXml(`<worksheet ${MAIN_NS}><sheetData/>${body}</worksheet>`);
  const problems: string[] = [];
  checkDataValidations('P', root as NonNullable<typeof root>, problems);
  return problems;
}
const list = (inner: string, count = 1): string => `<dataValidations count="${count}">${inner}</dataValidations>`;
const rule = (attrs: string, kids = ''): string => `<dataValidation ${attrs}>${kids}</dataValidation>`;
const f1 = (t = '1'): string => `<formula1>${t}</formula1>`;
const f2 = (t = '2'): string => `<formula2>${t}</formula2>`;

describe('a valid list', () => {
  it('is accepted: none, each type with what it needs, single cells, absolute references, a count that is right', () => {
    expect(check('')).toEqual([]);
    expect(check(list(rule('sqref="A1"')))).toEqual([]);
    expect(check(list(rule('type="whole" sqref="A1:A10"', f1() + f2())))).toEqual([]);
    expect(check(list(rule('type="whole" operator="equal" sqref="A1"', f1())))).toEqual([]);
    expect(check(list(rule('type="list" sqref="A1 B2:C3 $D$4 XFD1048576"', f1('"a,b"'))))).toEqual([]);
    expect(check(list(rule('type="custom" sqref="A1"', f1('A1>0')) + rule('type="none" sqref="B1"', f1('x')), 2))).toEqual([]);
  });

  it('accepts 1,024 ranges and messages at the limits', () => {
    expect(check(list(rule(`sqref="${Array.from({ length: 1024 }, (_, i) => `A${i + 1}`).join(' ')}" errorTitle="${'t'.repeat(32)}" error="${'e'.repeat(255)}"`)))).toEqual([]);
  });
});

describe('what is not valid', () => {
  it.each([
    ['no sqref', list(rule('type="none"')), /sqref/],
    ['an empty sqref', list(rule('sqref=""')), /sqref/],
    ['a range that is not one', list(rule('sqref="A1:B"')), /sqref/],
    ['a range with its corners the wrong way', list(rule('sqref="B2:A1"')), /sqref/],
    ['a range past the last column', list(rule('sqref="XFE1"')), /sqref/],
    ['a range past the last row', list(rule('sqref="A1048577"')), /sqref/],
    ['a range of three corners', list(rule('sqref="A1:B2:C3"')), /sqref/],
    ['more than 1,024 ranges', list(rule(`sqref="${Array.from({ length: 1025 }, (_, i) => `A${i + 1}`).join(' ')}"`)), /sqref/],
    ['a count that is wrong', list(rule('sqref="A1"'), 2), /count="2"/],
    ['no count', `<dataValidations>${rule('sqref="A1"')}</dataValidations>`, /count=""/],
    ['an empty list', `<dataValidations count="0"/>`, /0 dataValidation element/],
    ['an element that is not a dataValidation', `<dataValidations count="1">${rule('sqref="A1"')}<other/></dataValidations>`, /<other>/],
    ['a comparing type without its bound', list(rule('type="whole" sqref="A1"')), /no formula1/],
    ['between without its second bound', list(rule('type="whole" operator="between" sqref="A1"', f1())), /no formula2/],
    ['a default between without its second bound', list(rule('type="date" sqref="A1"', f1())), /no formula2/],
    ['a list without a source', list(rule('type="list" sqref="A1"')), /no formula1/],
    ['a custom rule without a formula', list(rule('type="custom" sqref="A1"')), /no formula1/],
    ['an operator on a type that does not compare', list(rule('type="list" operator="equal" sqref="A1"', f1('A1'))), /has an operator/],
    ['the formulas in the wrong order', list(rule('type="whole" sqref="A1"', f2() + f1())), /formula1 and then/],
    ['a formula twice', list(rule('type="whole" operator="equal" sqref="A1"', f1() + f1())), /formula1 and then/],
    ['an element beside the formulas', list(rule('type="whole" operator="equal" sqref="A1"', f1() + '<extLst/>')), /formula1 and then/],
    ['an empty formula', list(rule('type="custom" sqref="A1"', f1(' '))), /empty or over/],
    ['a formula over 8,192 characters', list(rule('type="custom" sqref="A1"', f1('x'.repeat(8193)))), /empty or over/],
    ['a title over 32 characters', list(rule(`sqref="A1" errorTitle="${'t'.repeat(33)}"`)), /errorTitle/],
    ['a prompt over 255 characters', list(rule(`sqref="A1" prompt="${'p'.repeat(256)}"`)), /prompt/],
    ['a prompt title over 32 characters', list(rule(`sqref="A1" promptTitle="${'p'.repeat(33)}"`)), /promptTitle/],
    ['an error message over 255 characters', list(rule(`sqref="A1" error="${'p'.repeat(256)}"`)), /error>/],
  ])('says so for %s', (_, body, message) => {
    const problems = check(body);
    expect(problems.length).toBeGreaterThan(0);
    expect(problems.join('\n')).toMatch(message);
  });

  it('checks every list of the sheet, not only the first', () => {
    expect(check(list(rule('sqref="A1"')) + list(rule('type="whole" sqref="A1"'))).length).toBeGreaterThan(0);
  });
});

describe('through the whole package validator', () => {
  it('accepts what the writer writes', async () => {
    const bytes = await exportXlsx({ sheets: [{ name: 'S', cells: new Map(), dataValidations: [{ ranges: [{ startRow: 0, startCol: 0, endRow: 9, endCol: 0 }], type: 'list', formula1: '"a,b"', showErrorMessage: true, error: 'x' }] }] });
    expect(await validateXlsxPackage(bytes)).toEqual([]);
  });

  it('refuses a package with a data validation of a type the schema does not have, and one given twice', async () => {
    const bytes = await exportXlsx({ sheets: [{ name: 'S', cells: new Map(), dataValidations: [{ ranges: [{ startRow: 0, startCol: 0, endRow: 0, endCol: 0 }], type: 'none' }] }] });
    const JSZip = (await import('jszip')).default;
    const zip = await JSZip.loadAsync(bytes);
    const path = 'xl/worksheets/sheet1.xml';
    const xml = await zip.file(path)!.async('string');
    zip.file(path, xml.replace('<dataValidation sqref="A1">', '<dataValidation type="wholeNumber" sqref="A1">'));
    expect((await validateXlsxPackage(await zip.generateAsync({ type: 'uint8array' }))).join('\n')).toMatch(/type|wholeNumber/);
    zip.file(path, xml.replace('</dataValidations>', '</dataValidations>' + xml.match(/<dataValidations[\s\S]*<\/dataValidations>/)![0]));
    expect((await validateXlsxPackage(await zip.generateAsync({ type: 'uint8array' }))).join('\n')).toMatch(/more than one <dataValidations>/);
  });
});
