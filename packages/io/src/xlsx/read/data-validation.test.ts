import type { SpreadsheetDataValidation, SpreadsheetSheet } from '@b32nio/spindle-shared/export/xlsx';
import { DEFAULT_IMPORT_LIMITS, type ImportLimits } from '../../common/safe-zip';
import { DEFAULT_THEME_COLORS } from './colors';
import { readBudget, readSheet } from './sheet';
import { parseStyles } from './styles';
import { el, MAIN_NS, REL_NS } from './test-support';

// The data validations of a sheet, as readSheet gives them (DvReader and parseDataValidation): every type, every attribute enumeration, every invalid value, the Excel 2010 form that is left in the kept extensions, the budgets.

interface ReadOptions {
  limits?: Partial<ImportLimits>;
  rootAttrs?: string;
}

function read(tail: string, options: ReadOptions = {}): { sheet: SpreadsheetSheet; warnings: string[]; loss: ReturnType<typeof readBudget>['loss'] } {
  const warnings: string[] = [];
  const xml = `<worksheet ${MAIN_NS} ${REL_NS}${options.rootAttrs ?? ''}><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>${tail}</worksheet>`;
  const budget = readBudget({ ...DEFAULT_IMPORT_LIMITS, ...options.limits });
  const sheet = readSheet(
    xml,
    { name: 'S', sheetId: 1, state: 'visible', relId: 'rId1', kind: 'worksheet', part: 'xl/worksheets/sheet1.xml', rels: [], commentParts: { threadedComments: [] } },
    {
      styles: parseStyles(el(`<styleSheet ${MAIN_NS}></styleSheet>`), DEFAULT_THEME_COLORS),
      sharedStrings: [],
      colors: { themeColors: DEFAULT_THEME_COLORS },
      budget,
      warn: (m) => warnings.push(m),
    }
  );
  return { sheet, warnings, loss: budget.loss };
}

const list = (inner: string, attrs = ''): string => `<dataValidations count="1"${attrs}>${inner}</dataValidations>`;
const rulesOf = (inner: string, options?: ReadOptions): SpreadsheetDataValidation[] => read(list(inner), options).sheet.dataValidations ?? [];
const one = (attrs: string, formulas = '', options?: ReadOptions): SpreadsheetDataValidation => {
  const rules = rulesOf(`<dataValidation ${attrs}>${formulas}</dataValidation>`, options);
  expect(rules).toHaveLength(1);
  return rules[0];
};
const f1 = (t: string): string => `<formula1>${t}</formula1>`;
const f2 = (t: string): string => `<formula2>${t}</formula2>`;

describe('the list', () => {
  it('reads each rule with its ranges and its fields in file order, and the attributes of the element', () => {
    const { sheet, warnings } = read(
      list(
        `<dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="A1:A5 C1">${f1('"Yes,No"')}</dataValidation>` +
          `<dataValidation type="whole" operator="between" sqref="B2:B3">${f1('1')}${f2('10')}</dataValidation>`,
        ' disablePrompts="1" xWindow="10" yWindow="20"'
      )
    );
    expect(warnings).toEqual([]);
    expect(sheet.dataValidations).toEqual([
      { ranges: [{ startRow: 0, startCol: 0, endRow: 4, endCol: 0 }, { startRow: 0, startCol: 2, endRow: 0, endCol: 2 }], type: 'list', formula1: '"Yes,No"', allowBlank: true, showInputMessage: true, showErrorMessage: true },
      { ranges: [{ startRow: 1, startCol: 1, endRow: 2, endCol: 1 }], type: 'whole', operator: 'between', formula1: '1', formula2: '10' },
    ]);
    expect(sheet.dataValidationSettings).toEqual({ disablePrompts: true, xWindow: 10, yWindow: 20 });
  });

  it('has none for a sheet without the element, and no settings when it has no attributes', () => {
    expect(read('').sheet.dataValidations).toBeUndefined();
    expect(read('').sheet.dataValidationSettings).toBeUndefined();
    const { sheet } = read(list(`<dataValidation type="list" sqref="A1">${f1('A1')}</dataValidation>`));
    expect(sheet.dataValidationSettings).toBeUndefined();
    expect(sheet.dataValidations).toHaveLength(1);
  });

  it('reads the types the file format has, an absent type as none, with the formulas as text', () => {
    expect(one('sqref="A1"', f1('x'))).toMatchObject({ type: 'none', formula1: 'x' });
    expect(one('type="decimal" operator="greaterThan" sqref="A1"', f1('0.5'))).toMatchObject({ type: 'decimal', operator: 'greaterThan' });
    expect(one('type="date" sqref="A1"', f1('45292') + f2('45657'))).toMatchObject({ operator: 'between', formula1: '45292', formula2: '45657' });
    expect(one('type="custom" sqref="A1"', f1('ISNUMBER(A1)'))).toMatchObject({ type: 'custom', formula1: 'ISNUMBER(A1)' });
    expect(one('type="list" showDropDown="1" sqref="A1"', f1('Names'))).toMatchObject({ hideDropDown: true });
  });

  it('reads the text of a formula with entities, and a formula written over several chunks', () => {
    expect(one('type="custom" sqref="A1"', f1('AND(A1&lt;5,B1&gt;&quot;a&amp;b&quot;)')).formula1).toBe('AND(A1<5,B1>"a&b")');
    expect(one('type="list" sqref="A1"', f1('<![CDATA["a",<b>"c"]]>')).formula1).toBe('"a",<b>"c"');
  });

  it('keeps nothing of an element beside the two formulas, or of the formulas of another namespace, and reads the first of a rule with a child it does not know', () => {
    const r = one('type="whole" sqref="A1"', f1('1') + f2('2') + '<extra><formula1>9</formula1></extra>');
    expect(r.formula1).toBe('1');
    const other = rulesOf(`<dataValidation type="whole" operator="equal" sqref="A1">${f1('1')}<x:formula1 xmlns:x="urn:other">5</x:formula1></dataValidation>`);
    expect(other).toHaveLength(1);
    expect(other[0].formula1).toBe('1');
  });
});

describe('what is not a rule', () => {
  const cases: Array<[string, string, string]> = [
    ['a type outside the list', 'type="wholeNumber" sqref="A1"', f1('1')],
    ['an operator outside the list', 'type="whole" operator="near" sqref="A1"', f1('1')],
    ['an error style outside the list', 'type="list" errorStyle="loud" sqref="A1"', f1('A1')],
    ['an IME mode outside the list', 'type="list" imeMode="x" sqref="A1"', f1('A1')],
    ['a flag that is not a boolean', 'type="list" allowBlank="yes" sqref="A1"', f1('A1')],
    ['a comparing type without its bound', 'type="whole" sqref="A1"', ''],
    ['a list without its source', 'type="list" sqref="A1"', ''],
    ['between without its second bound', 'type="whole" operator="between" sqref="A1"', f1('1')],
    ['a repeated formula', 'type="list" sqref="A1"', f1('A1') + f1('A2')],
  ];
  it.each(cases)('is left out and counted: %s', (_, attrs, formulas) => {
    const { sheet, warnings } = read(list(`<dataValidation ${attrs}>${formulas}</dataValidation><dataValidation type="none" sqref="B1"/>`));
    expect(sheet.dataValidations).toEqual([{ ranges: [{ startRow: 0, startCol: 1, endRow: 0, endCol: 1 }], type: 'none' }]);
    expect(warnings.join('\n')).toMatch(/not valid for the file format.*xlsx\.dv\.unsupported/);
  });

  it('leaves out a rule with no range of the sheet, and the entries of sqref that are not ranges', () => {
    const { sheet, warnings } = read(list(`<dataValidation type="none"/><dataValidation type="none" sqref="ZZZZ1 A1 not-a-range"/><dataValidation type="none" sqref="nope"/>`));
    expect(sheet.dataValidations).toEqual([{ ranges: [{ startRow: 0, startCol: 0, endRow: 0, endCol: 0 }], type: 'none' }]);
    expect(warnings.join('\n')).toMatch(/2 data validation rule\(s\) have no usable range/);
    expect(warnings.join('\n')).toMatch(/range\(s\) are not a range of the sheet/);
  });

  it('leaves out a rule with a formula over 8,192 characters and says so', () => {
    const { sheet, warnings } = read(list(`<dataValidation type="custom" sqref="A1">${f1('x'.repeat(8193))}</dataValidation>`));
    expect(sheet.dataValidations).toBeUndefined();
    expect(warnings.join('\n')).toMatch(/formula over 8192 characters.*xlsx\.package\.sizeLimit/);
  });

  it('cuts a title or message to Excel’s limits and says so', () => {
    const r = one(`type="none" sqref="A1" errorTitle="${'t'.repeat(40)}" error="${'e'.repeat(300)}"`);
    expect(r.errorTitle).toHaveLength(32);
    expect(r.error).toHaveLength(255);
    expect(read(list(`<dataValidation type="none" sqref="A1" error="${'e'.repeat(300)}"/>`)).warnings.join('\n')).toMatch(/cut to Excel's limits.*xlsx\.dv\.messageCut/);
  });

  it('does not keep an extension list or a foreign element inside the list, and says so; the rules around them are read', () => {
    const { sheet, warnings } = read(list(`<dataValidation type="none" sqref="A1"/><extLst><ext uri="x"><foo/></ext></extLst><x:thing xmlns:x="urn:o"/><dataValidation type="none" sqref="B1"><extLst/></dataValidation>`));
    expect(sheet.dataValidations).toHaveLength(2);
    expect(warnings.join('\n')).toMatch(/2 extension list\(s\) or foreign element\(s\) of the data validations were not kept/);
  });

  it('does not read a dataValidation of another namespace as a rule, and counts it as an element of the list that is not kept', () => {
    const { sheet, warnings } = read(list(`<x:dataValidation xmlns:x="urn:o" type="none" sqref="A1"/><dataValidation type="none" sqref="B1"/>`));
    expect(sheet.dataValidations).toHaveLength(1);
    expect(warnings.join('\n')).toMatch(/1 extension list\(s\) or foreign element\(s\)/);
  });

  it('keeps no more of a formula than a formula may have: a text far over it is cut and the rule is too long', () => {
    const { sheet, warnings } = read(list(`<dataValidation type="custom" sqref="A1">${f1('y'.repeat(30_000))}</dataValidation>`));
    expect(sheet.dataValidations).toBeUndefined();
    expect(warnings.join('\n')).toMatch(/formula over 8192 characters/);
  });

  it('reads a list of another namespace as none, and a second list as it is (the first one stays: the sheet reader keeps one)', () => {
    expect(read(`<x:dataValidations xmlns:x="urn:o"><x:dataValidation type="none" sqref="A1"/></x:dataValidations>`).sheet.dataValidations).toBeUndefined();
    const twice = read(list(`<dataValidation type="none" sqref="A1"/>`) + list(`<dataValidation type="none" sqref="B1"/>`));
    expect(twice.sheet.dataValidations).toHaveLength(1);
  });
});

describe('the budgets', () => {
  it('reads at most maxDvRules rules over the workbook, counts the rest in the limit report and says so once', () => {
    const rules = Array.from({ length: 5 }, (_, i) => `<dataValidation type="none" sqref="A${i + 1}"/>`).join('');
    const { sheet, warnings, loss } = read(list(rules), { limits: { maxDvRules: 3 } });
    expect(sheet.dataValidations).toHaveLength(3);
    expect(warnings.filter((w) => w.includes('maxDvRules'))).toHaveLength(1);
    expect(loss.items().find((i) => i.id === 'xlsx.package.sizeLimit')?.count).toBe(2);
  });

  it('keeps at most maxDvRanges ranges over the workbook, at most 1,024 for a rule, and says so', () => {
    const sqref = Array.from({ length: 5 }, (_, i) => `A${i + 1}`).join(' ');
    const { sheet, warnings } = read(list(`<dataValidation type="none" sqref="${sqref}"/>`), { limits: { maxDvRanges: 2 } });
    expect(sheet.dataValidations?.[0].ranges).toHaveLength(2);
    expect(warnings.join('\n')).toMatch(/maxDvRanges/);
    const many = Array.from({ length: 1030 }, (_, i) => `A${i + 1}`).join(' ');
    expect(read(list(`<dataValidation type="none" sqref="${many}"/>`)).sheet.dataValidations?.[0].ranges).toHaveLength(1024);
  });

  it('keeps a rule whose ranges all went to the budget out, counted with the rules that were cut by it (not as one with no range)', () => {
    const { sheet, warnings } = read(list(`<dataValidation type="none" sqref="A1"/><dataValidation type="none" sqref="B1"/>`), { limits: { maxDvRanges: 1 } });
    expect(sheet.dataValidations).toHaveLength(1);
    expect(warnings.join('\n')).not.toMatch(/no usable range/);
    expect(warnings.join('\n')).toMatch(/maxDvRanges/);
  });

  it('counts a rule as an element scanned: a scan cut stops the sheet like cells do', () => {
    const rules = Array.from({ length: 50 }, (_, i) => `<dataValidation type="none" sqref="A${i + 1}"/>`).join('');
    const { warnings } = read(list(rules), { limits: { maxScannedElements: 20 } });
    expect(warnings.join('\n')).toMatch(/maxScannedElements/);
  });

  it('uses nothing of the names of the file as keys: __proto__, constructor and toString as attributes and elements', () => {
    const r = rulesOf(`<dataValidation type="list" __proto__="x" constructor="y" toString="z" sqref="A1"><constructor>1</constructor><__proto__>2</__proto__>${f1('A1')}</dataValidation>`);
    expect(r).toEqual([{ ranges: [{ startRow: 0, startCol: 0, endRow: 0, endCol: 0 }], type: 'list', formula1: 'A1' }]);
    expect(({} as Record<string, unknown>).x).toBeUndefined();
  });
});

describe('the Excel 2010 form', () => {
  it('stays in the kept extension list and is not read here', () => {
    const ext = `<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:dataValidations count="1"><x14:dataValidation type="list"><x14:formula1><xm:f>Other!A1:A3</xm:f></x14:formula1><xm:sqref>A1</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>`;
    const { sheet } = read(list(`<dataValidation type="none" sqref="B1"/>`) + ext);
    expect(sheet.dataValidations).toHaveLength(1);
    expect(JSON.stringify(sheet.opaque)).toContain('x14:dataValidation');
  });
});
