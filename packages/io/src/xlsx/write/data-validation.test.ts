import type { SpreadsheetDataValidation, SpreadsheetExportInput } from '@b32nio/spindle-shared/export/xlsx';
import { MAX_DV_MESSAGE, MAX_DV_READ_FORMULA, MAX_DV_TITLE } from '../dv-values';
import { importXlsx } from '../reader';
import { validateXlsxPackage } from '../validate-package';
import { exportXlsx } from '../writer';
import { DV_DROPPED_ID, DV_KEPT_ID, DvReport, MAX_DV_MESSAGES, MAX_DV_RANGES_WRITTEN, MAX_DV_RULES_WRITTEN, countX14Validations, dataValidationsXml } from './data-validation';

// The data validations as the writer writes them: every type as XML, what is checked again (a model can hold anything), the defaults that are not written, the inverted showDropDown, the limits, the report; then through
// the whole writer and back through the reader, with the structural validator and the schema allow-list on every package.

const A1 = { startRow: 0, startCol: 0, endRow: 9, endCol: 0 };

function write(rules: unknown, settings?: unknown, extLst?: string, report = new DvReport()): { xml: string | undefined; report: DvReport } {
  return { xml: dataValidationsXml(rules, settings, { sheetName: 'S', extLst, report }), report };
}
const ruleXml = (rule: unknown, ranges: unknown = [A1]): string => {
  const { xml, report } = write([{ ranges, ...(rule as object) }]);
  expect(report.messages()).toEqual([]);
  return (xml as string).replace(/^<dataValidations count="1">/, '').replace(/<\/dataValidations>$/, '');
};
const dropped = (rule: unknown, ranges: unknown = [A1]): string[] => {
  const { xml, report } = write([{ ranges, ...(rule as object) }]);
  expect(xml).toBeUndefined();
  return report.messages();
};

describe('the types', () => {
  it('writes each type with its operator (between is the default and not written), its bounds and its sqref', () => {
    expect(ruleXml({ type: 'whole', operator: 'between', formula1: '1', formula2: '10' })).toBe('<dataValidation type="whole" sqref="A1:A10"><formula1>1</formula1><formula2>10</formula2></dataValidation>');
    expect(ruleXml({ type: 'decimal', operator: 'greaterThanOrEqual', formula1: '0.5' })).toBe('<dataValidation type="decimal" operator="greaterThanOrEqual" sqref="A1:A10"><formula1>0.5</formula1></dataValidation>');
    for (const operator of ['notBetween']) expect(ruleXml({ type: 'date', operator, formula1: '1', formula2: '2' })).toContain(`operator="${operator}"`);
    for (const operator of ['equal', 'notEqual', 'lessThan', 'lessThanOrEqual', 'greaterThan', 'greaterThanOrEqual']) expect(ruleXml({ type: 'time', operator, formula1: '0.5' })).toContain(`operator="${operator}"`);
    expect(ruleXml({ type: 'textLength', formula1: '1', formula2: '8' })).toBe('<dataValidation type="textLength" sqref="A1:A10"><formula1>1</formula1><formula2>8</formula2></dataValidation>');
    expect(ruleXml({ type: 'list', formula1: '"Yes,No"' })).toBe('<dataValidation type="list" sqref="A1:A10"><formula1>"Yes,No"</formula1></dataValidation>');
    expect(ruleXml({ type: 'custom', formula1: '=ISNUMBER(A1)' })).toBe('<dataValidation type="custom" sqref="A1:A10"><formula1>ISNUMBER(A1)</formula1></dataValidation>');
    expect(ruleXml({ type: 'none' })).toBe('<dataValidation sqref="A1:A10"></dataValidation>');
    expect(ruleXml({ type: 'none', formula1: 'x' })).toBe('<dataValidation sqref="A1:A10"><formula1>x</formula1></dataValidation>');
  });

  it('writes the flags that are on, the file’s showDropDown for hideDropDown, the error style other than stop, the messages escaped, and the IME mode', () => {
    const xml = ruleXml({
      type: 'list',
      formula1: 'A1:A3',
      allowBlank: true,
      hideDropDown: true,
      showInputMessage: true,
      showErrorMessage: true,
      errorStyle: 'warning',
      errorTitle: 'T <&>',
      error: 'say "hi"',
      promptTitle: 'PT',
      prompt: 'P\nq',
      imeMode: 'hiragana',
    });
    expect(xml).toBe(
      '<dataValidation type="list" errorStyle="warning" imeMode="hiragana" allowBlank="1" showDropDown="1" showInputMessage="1" showErrorMessage="1" errorTitle="T &lt;&amp;&gt;" error="say &quot;hi&quot;" promptTitle="PT" prompt="P&#10;q" sqref="A1:A10"><formula1>A1:A3</formula1></dataValidation>'
    );
    expect(ruleXml({ type: 'list', formula1: 'A1', allowBlank: false, hideDropDown: false, errorStyle: 'stop', errorTitle: '' })).toBe('<dataValidation type="list" sqref="A1:A10"><formula1>A1</formula1></dataValidation>');
  });

  it('writes the second formula only for the two-bound operators, escapes a formula and prefixes functions newer than the file format', () => {
    expect(ruleXml({ type: 'whole', operator: 'equal', formula1: '1', formula2: '2' })).not.toContain('formula2');
    expect(ruleXml({ type: 'custom', formula1: 'AND(A1<5,B1>"a&b",IFS(A1=1,"x"))\r' })).toBe('<dataValidation type="custom" sqref="A1:A10"><formula1>AND(A1&lt;5,B1&gt;"a&amp;b",_xlfn.IFS(A1=1,"x"))&#13;</formula1></dataValidation>');
  });

  it('writes several ranges as one sqref, a cell as a cell, and the sheet’s settings on the list', () => {
    const { xml } = write([{ type: 'none', ranges: [A1, { startRow: 2, startCol: 3, endRow: 2, endCol: 3 }, { startRow: 0, startCol: 25, endRow: 1, endCol: 27 }] }], { disablePrompts: true, xWindow: 5, yWindow: 6 });
    expect(xml).toBe('<dataValidations count="1" disablePrompts="1" xWindow="5" yWindow="6"><dataValidation sqref="A1:A10 D3 Z1:AB2"></dataValidation></dataValidations>');
    expect(write([{ type: 'none', ranges: [A1] }], { disablePrompts: false, xWindow: -1, yWindow: 1.5 }).xml).toBe('<dataValidations count="1"><dataValidation sqref="A1:A10"></dataValidation></dataValidations>');
    expect(write([{ type: 'none', ranges: [A1] }], 'junk').xml).toContain('count="1"');
    expect(write([{ type: 'none', ranges: [A1] }], null).xml).toContain('count="1"');
  });
});

describe('what is checked again and left out', () => {
  it.each([
    ['a type outside the list', { type: 'wholeNumber', formula1: '1' }, /type is not one/],
    ['a type that is not text', { type: 5 }, /type is not one/],
    ['no type', {}, /type is not one/],
    ['an operator outside the list', { type: 'whole', operator: 'near', formula1: '1' }, /operator is not one/],
    ['a comparing type without its bound', { type: 'whole' }, /needs its formula/],
    ['a list without a source', { type: 'list' }, /needs its formula/],
    ['a custom rule without a formula', { type: 'custom' }, /needs its formula/],
    ['between without its second bound', { type: 'whole', formula1: '1' }, /needs its second formula/],
    ['a first formula that is not text', { type: 'whole', formula1: 5 }, /first formula is not valid/],
    ['a first formula that is empty', { type: 'list', formula1: ' ' }, /first formula is not valid/],
    ['a first formula with a character XML cannot hold', { type: 'list', formula1: 'A1\u0000' }, /first formula is not valid/],
    ['a first formula that is too long', { type: 'list', formula1: 'x'.repeat(MAX_DV_READ_FORMULA + 1) }, /first formula is not valid/],
    ['a second formula that is not valid', { type: 'whole', formula1: '1', formula2: '' }, /second formula is not valid/],
    ['an error style outside the list', { type: 'none', errorStyle: 'loud' }, /error style/],
    ['an IME mode outside the list', { type: 'none', imeMode: 'x' }, /IME mode/],
  ])('leaves out a rule with %s, and says so', (_, rule, why) => {
    const messages = dropped(rule);
    expect(messages).toHaveLength(1);
    expect(messages[0]).toMatch(new RegExp(`^${DV_DROPPED_ID}: sheet "S": rule 1: `));
    expect(messages[0]).toMatch(why);
    expect(messages[0]).toMatch(/it was left out\.$/);
  });

  it('leaves out a rule that is not a rule or has no list of ranges, and the ranges that are not ranges of the sheet', () => {
    expect(write([5]).report.messages()[0]).toMatch(/no list of ranges/);
    expect(write([null]).report.messages()[0]).toMatch(/no list of ranges/);
    expect(write([{ type: 'none', ranges: 'A1' }]).report.messages()[0]).toMatch(/no list of ranges/);
    expect(dropped({ type: 'none' }, [])).toEqual([`${DV_DROPPED_ID}: sheet "S": rule 1: it has no range of the sheet; it was left out.`]);
    const rangesLeft = write([{ type: 'none', ranges: [A1, { startRow: -1, startCol: 0, endRow: 0, endCol: 0 }, { startRow: 5, startCol: 0, endRow: 2, endCol: 0 }, null, { startRow: 0, startCol: 20000, endRow: 0, endCol: 20000 }] }]);
    expect(rangesLeft.xml).toContain('sqref="A1:A10"');
    expect(rangesLeft.report.messages()).toEqual([`${DV_DROPPED_ID}: sheet "S": rule 1: 4 range(s) are not ranges of the sheet and were left out.`]);
  });

  it('writes a rule without a message or title that is not valid text or is over Excel’s limits, and says so', () => {
    const { xml, report } = write([{ ranges: [A1], type: 'none', errorTitle: 'x'.repeat(MAX_DV_TITLE + 1), error: 5, promptTitle: 'p\u0001', prompt: 'q'.repeat(MAX_DV_MESSAGE + 1) }]);
    expect(xml).toBe('<dataValidations count="1"><dataValidation sqref="A1:A10"></dataValidation></dataValidations>');
    expect(report.messages().map((m) => m.replace(/^.*rule 1: /, ''))).toEqual([
      'its errorTitle was left out: it is over 32 characters',
      'its error was left out: it is not text',
      'its promptTitle was left out: it has a character XML cannot hold',
      'its prompt was left out: it is over 255 characters',
    ]);
    const exact = write([{ ranges: [A1], type: 'none', errorTitle: 'x'.repeat(MAX_DV_TITLE), error: 'y'.repeat(MAX_DV_MESSAGE) }]);
    expect(exact.report.messages()).toEqual([]);
    expect(exact.xml).toContain('errorTitle=');
  });

  it('writes at most 1,024 ranges for a rule, and the rest are told', () => {
    const many = Array.from({ length: 1030 }, (_, i) => ({ startRow: i, startCol: 0, endRow: i, endCol: 0 }));
    const { xml, report } = write([{ type: 'none', ranges: many }]);
    expect((xml as string).split(' ').length).toBeGreaterThan(1000);
    expect(report.messages()).toEqual([`${DV_DROPPED_ID}: sheet "S": rule 1: 6 range(s) past 1024 were left out.`]);
  });

  it('is nothing for no rules, nothing for rules that were all left out, and a message for what is not a list', () => {
    expect(write(undefined).xml).toBeUndefined();
    expect(write([]).xml).toBeUndefined();
    const notList = write({ type: 'none' });
    expect(notList.xml).toBeUndefined();
    expect(notList.report.messages()).toEqual([`${DV_DROPPED_ID}: sheet "S": the data validations are not a list; none was written.`]);
    expect(write([{ ranges: [A1], type: 'bad' }]).xml).toBeUndefined();
  });

  it('writes at most the rules and ranges a file written here holds over the workbook, and tells the rest, and counts the messages', () => {
    expect(MAX_DV_RULES_WRITTEN).toBeGreaterThan(1000);
    expect(MAX_DV_RANGES_WRITTEN).toBeGreaterThan(MAX_DV_RULES_WRITTEN);
    const report = new DvReport();
    report.rules = MAX_DV_RULES_WRITTEN;
    const past = write([{ ranges: [A1], type: 'none' }], undefined, undefined, report);
    expect(past.xml).toBeUndefined();
    expect(past.report.messages()[0]).toMatch(/past the \d+ rules a file written here holds/);
    const wide = new DvReport();
    wide.ranges = MAX_DV_RANGES_WRITTEN;
    const over = write([{ ranges: [A1], type: 'none' }], undefined, undefined, wide);
    expect(over.xml).toBeUndefined();
    expect(over.report.messages()[0]).toMatch(/its ranges are past the \d+ a file written here holds/);
    const noisy = new DvReport();
    for (let i = 0; i < MAX_DV_MESSAGES + 5; i++) noisy.drop('S', `thing ${i}`);
    const lines = noisy.messages();
    expect(lines).toHaveLength(MAX_DV_MESSAGES + 1);
    expect(lines[MAX_DV_MESSAGES]).toBe(`${DV_DROPPED_ID}: 5 more data validation item(s) were left out (the first ${MAX_DV_MESSAGES} are named above).`);
  });
});

describe('the Excel 2010 form that is kept', () => {
  const x14 = (n: number): string =>
    `<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:dataValidations count="${n}">${'<x14:dataValidation type="list"><x14:formula1><xm:f xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">Other!A1:A3</xm:f></x14:formula1></x14:dataValidation>'.repeat(n)}</x14:dataValidations></ext></extLst>`;

  it('counts the validations of the kept extension list and tells them under the id of the import, and nothing for none', () => {
    expect(countX14Validations(x14(3))).toBe(3);
    expect(countX14Validations(x14(0))).toBe(0);
    expect(countX14Validations(undefined)).toBe(0);
    expect(countX14Validations('<extLst><ext><dataValidation/></ext></extLst>')).toBe(0);
    const { report } = write(undefined, undefined, x14(2));
    expect(report.messages()).toEqual([`${DV_KEPT_ID}: sheet "S": 2 data validation(s) in the Excel 2010 form (x14, the sheet's extension list) are written back as they were; the editor does not enforce them.`]);
    expect(write(undefined, undefined, x14(0)).report.messages()).toEqual([]);
  });
});

describe('through the whole writer and back', () => {
  const sheet = (list: SpreadsheetDataValidation[], extra: object = {}): SpreadsheetExportInput => ({ sheets: [{ name: 'S', cells: new Map(), dataValidations: list, ...extra }] });

  it('writes a package the validator and the schema allow-list accept, which the reader reads back as it was', async () => {
    const list: SpreadsheetDataValidation[] = [
      { ranges: [A1], type: 'list', formula1: '"Yes,No,Maybe"', allowBlank: true, showInputMessage: true, showErrorMessage: true, errorTitle: 'Pick', error: 'Pick one.', promptTitle: 'Hint', prompt: 'Yes or no' },
      { ranges: [{ startRow: 0, startCol: 1, endRow: 9, endCol: 1 }], type: 'whole', operator: 'between', formula1: '1', formula2: '10', errorStyle: 'warning', showErrorMessage: true },
      { ranges: [{ startRow: 0, startCol: 2, endRow: 9, endCol: 2 }], type: 'custom', formula1: 'ISNUMBER(C1)' },
      { ranges: [{ startRow: 0, startCol: 3, endRow: 9, endCol: 3 }], type: 'list', formula1: '$A$20:$A$22', hideDropDown: true, imeMode: 'on' },
      { ranges: [{ startRow: 0, startCol: 4, endRow: 9, endCol: 4 }], type: 'date', operator: 'greaterThan', formula1: '45292' },
    ];
    const warnings: string[] = [];
    const bytes = await exportXlsx({ ...sheet(list, { dataValidationSettings: { disablePrompts: true, xWindow: 3, yWindow: 4 } }), onWarning: (m: string) => warnings.push(m) } as SpreadsheetExportInput);
    expect(warnings).toEqual([]);
    expect(await validateXlsxPackage(bytes)).toEqual([]);
    const back = (await importXlsx(bytes)).sheets[0];
    expect(back.dataValidations).toEqual(list);
    expect(back.dataValidationSettings).toEqual({ disablePrompts: true, xWindow: 3, yWindow: 4 });
  });

  it('reports what it left out through onWarning with the id, and still writes a valid package', async () => {
    const warnings: string[] = [];
    const bytes = await exportXlsx({ ...sheet([{ ranges: [A1], type: 'nope' } as never, { ranges: [A1], type: 'none', prompt: 'ok', showInputMessage: true }]), onWarning: (m: string) => warnings.push(m) } as SpreadsheetExportInput);
    expect(warnings.filter((w) => w.startsWith(DV_DROPPED_ID))).toHaveLength(1);
    expect(await validateXlsxPackage(bytes)).toEqual([]);
    expect((await importXlsx(bytes)).sheets[0].dataValidations).toHaveLength(1);
  });
});
