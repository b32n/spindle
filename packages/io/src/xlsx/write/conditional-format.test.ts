import type { SpreadsheetCfRule, SpreadsheetConditionalFormat, SpreadsheetExportInput, SpreadsheetSheet } from '@b32nio/spindle-shared/export/xlsx';
import { readdirSync, readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import JSZip from 'jszip';
import { CF_ICON_SETS, CF_TIME_PERIODS, MAX_CF_RAW_CHARS } from '../cf-values';
import { importXlsx } from '../reader';
import { corpus } from '../read/test-support';
import { parseXml, type XmlElement } from '../xml';
import { validateXlsxPackage } from '../validate-package';
import { exportXlsx } from '../writer';
import { CF_DROPPED_ID, CfReport, conditionalFormattingXml, MAX_CF_MESSAGES, MAX_CF_RANGES_WRITTEN, MAX_CF_RAW_WRITTEN, MAX_CF_RULES_WRITTEN } from './conditional-format';
import { MAX_DXFS, StyleTable } from './styles';

// The conditional formats as the writer writes them: every kind as XML, what is checked again (a model can hold anything), the priorities, the formats, the kept rules, the report; then through the whole writer
// and back through the reader, with the structural validator and the schema allow-list on every package.

const A1 = { startRow: 0, startCol: 0, endRow: 9, endCol: 0 };
const value = (type: string, val?: string) => (val === undefined ? { type } : { type, value: val });

interface Made {
  xml: string | undefined;
  report: CfReport;
  styles: StyleTable;
}

function write(blocks: unknown, extLst?: string, report = new CfReport(), styles = new StyleTable()): Made {
  return { xml: conditionalFormattingXml(blocks, { sheetName: 'S', styles, extLst, report }), report, styles };
}

const one = (rule: unknown, ranges: unknown = [A1]) => write([{ ranges, rules: [rule] }]);
const ruleXml = (rule: unknown): string => {
  const { xml, report } = one(rule);
  expect(report.messages()).toEqual([]);
  return (xml as string).replace(/^<conditionalFormatting sqref="A1:A10">/, '').replace(/<\/conditionalFormatting>$/, '');
};
const dropped = (rule: unknown, ranges?: unknown): string[] => {
  const { xml, report } = one(rule, ranges);
  expect(xml).toBeUndefined();
  return report.messages();
};
const dxfsOf = (styles: StyleTable): XmlElement[] => (parseXml(styles.xml())?.children.find((c) => c.name === 'dxfs')?.children ?? []) as XmlElement[];

describe('the kinds', () => {
  it('cellIs: the operator and one formula, two for between and notBetween (a leading = is not part of the file\'s text)', () => {
    expect(ruleXml({ kind: 'cellIs', operator: 'greaterThan', formulas: ['7'], priority: 1 })).toBe('<cfRule type="cellIs" priority="1" operator="greaterThan"><formula>7</formula></cfRule>');
    expect(ruleXml({ kind: 'cellIs', operator: 'between', formulas: ['=1', '$B$1+2'], priority: 2 })).toBe('<cfRule type="cellIs" priority="2" operator="between"><formula>1</formula><formula>$B$1+2</formula></cfRule>');
    for (const operator of ['lessThan', 'lessThanOrEqual', 'equal', 'notEqual', 'greaterThanOrEqual', 'notBetween']) expect(ruleXml({ kind: 'cellIs', operator, formulas: operator === 'notBetween' ? ['1', '2'] : ['1'], priority: 1 })).toContain(`operator="${operator}"`);
  });

  it('escapes what a formula holds (markup characters, a carriage return) and prefixes the functions newer than the file format', () => {
    expect(ruleXml({ kind: 'expression', formula: 'AND(A1<5,B1>"a&b",IFS(A1=1,"x"))\r', priority: 1 })).toBe('<cfRule type="expression" priority="1"><formula>AND(A1&lt;5,B1&gt;"a&amp;b",_xlfn.IFS(A1=1,"x"))&#13;</formula></cfRule>');
  });

  it('expression, and the formula types: the file type is the rule\'s type', () => {
    expect(ruleXml({ kind: 'expression', formula: 'MOD(A1,2)=0', priority: 3, stopIfTrue: true })).toBe('<cfRule type="expression" priority="3" stopIfTrue="1"><formula>MOD(A1,2)=0</formula></cfRule>');
    for (const fileType of ['containsBlanks', 'notContainsBlanks', 'containsErrors', 'notContainsErrors']) expect(ruleXml({ kind: 'expression', formula: 'ISERROR(A1)', fileType, priority: 1 })).toBe(`<cfRule type="${fileType}" priority="1"><formula>ISERROR(A1)</formula></cfRule>`);
  });

  it('top10, aboveAverage, duplicateValues and uniqueValues', () => {
    expect(ruleXml({ kind: 'top10', rank: 3, priority: 1 })).toBe('<cfRule type="top10" priority="1" rank="3"/>');
    expect(ruleXml({ kind: 'top10', rank: 20, percent: true, bottom: true, priority: 1 })).toBe('<cfRule type="top10" priority="1" percent="1" bottom="1" rank="20"/>');
    expect(ruleXml({ kind: 'aboveAverage', priority: 1 })).toBe('<cfRule type="aboveAverage" priority="1"/>');
    expect(ruleXml({ kind: 'aboveAverage', below: true, equalAverage: true, stdDev: 2, priority: 1 })).toBe('<cfRule type="aboveAverage" priority="1" aboveAverage="0" equalAverage="1" stdDev="2"/>');
    expect(ruleXml({ kind: 'duplicateValues', priority: 1 })).toBe('<cfRule type="duplicateValues" priority="1"/>');
    expect(ruleXml({ kind: 'duplicateValues', unique: true, priority: 1 })).toBe('<cfRule type="uniqueValues" priority="1"/>');
  });

  it('text rules: the formula is made again from the text, relative to the top left cell of the first range, a quote doubled', () => {
    const rules = ['contains', 'notContains', 'beginsWith', 'endsWith'].map((match) => ruleXml({ kind: 'containsText', match, text: 'a"b', priority: 1 }));
    expect(rules).toEqual([
      '<cfRule type="containsText" priority="1" operator="containsText" text="a&quot;b"><formula>NOT(ISERROR(SEARCH("a""b",A1)))</formula></cfRule>',
      '<cfRule type="notContainsText" priority="1" operator="notContains" text="a&quot;b"><formula>ISERROR(SEARCH("a""b",A1))</formula></cfRule>',
      '<cfRule type="beginsWith" priority="1" operator="beginsWith" text="a&quot;b"><formula>LEFT(A1,LEN("a""b"))="a""b"</formula></cfRule>',
      '<cfRule type="endsWith" priority="1" operator="endsWith" text="a&quot;b"><formula>RIGHT(A1,LEN("a""b"))="a""b"</formula></cfRule>',
    ]);
    const { xml } = write([{ ranges: [{ startRow: 4, startCol: 2, endRow: 8, endCol: 3 }, A1], rules: [{ kind: 'containsText', match: 'contains', text: 'x', priority: 1 }] }]);
    expect(xml).toContain('SEARCH("x",C5)');
  });

  it('timePeriod: the period and the formula the producers write for it', () => {
    for (const period of CF_TIME_PERIODS) {
      const xml = ruleXml({ kind: 'timePeriod', period, priority: 1 });
      expect(xml).toMatch(new RegExp(`^<cfRule type="timePeriod" priority="1" timePeriod="${period}"><formula>[^<]+</formula></cfRule>$`));
      expect(xml).toContain('A1');
    }
  });

  it('colorScale: two and three stops, thresholds then colours, colours as AARRGGBB', () => {
    expect(ruleXml({ kind: 'colorScale', stops: [{ value: value('min'), color: '#f8696b' }, { value: value('max'), color: '#63BE7B' }], priority: 1 })).toBe(
      '<cfRule type="colorScale" priority="1"><colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FFF8696B"/><color rgb="FF63BE7B"/></colorScale></cfRule>'
    );
    expect(
      ruleXml({ kind: 'colorScale', stops: [{ value: value('num', '0'), color: '#f00' }, { value: value('percentile', ' 50 '), color: '#80ffeb84' }, { value: { ...value('formula', '=$B$1'), gte: false }, color: '#000000' }], priority: 1 })
    ).toBe(
      '<cfRule type="colorScale" priority="1"><colorScale><cfvo type="num" val="0"/><cfvo type="percentile" val="50"/><cfvo type="formula" val="$B$1" gte="0"/><color rgb="FFFF0000"/><color rgb="80FFEB84"/><color rgb="FF000000"/></colorScale></cfRule>'
    );
  });

  it('dataBar: thresholds, colour, the lengths and showValue; no link without a twin', () => {
    expect(ruleXml({ kind: 'dataBar', min: value('min'), max: value('max'), color: '#638ec6', priority: 1 })).toBe('<cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar></cfRule>');
    expect(ruleXml({ kind: 'dataBar', min: value('num', '5'), max: value('percent', '90'), color: '#638ec6', minLength: 0, maxLength: 100, showValue: false, extId: '{E1B1C2D3-0001-4A00-8000-000000000001}', priority: 1 })).toBe(
      '<cfRule type="dataBar" priority="1"><dataBar minLength="0" maxLength="100" showValue="0"><cfvo type="num" val="5"/><cfvo type="percent" val="90"/><color rgb="FF638EC6"/></dataBar></cfRule>'
    );
  });

  it.each([...CF_ICON_SETS])('iconSet %s with %d thresholds', (iconSet, count) => {
    const thresholds = Array.from({ length: count }, (_, i) => value('percent', String(Math.round((i * 100) / count))));
    expect(ruleXml({ kind: 'iconSet', iconSet, thresholds, priority: 1 })).toBe(`<cfRule type="iconSet" priority="1"><iconSet iconSet="${iconSet}">${thresholds.map((t) => `<cfvo type="percent" val="${t.value}"/>`).join('')}</iconSet></cfRule>`);
  });

  it('iconSet: showValue, percent, reverse and gte', () => {
    expect(ruleXml({ kind: 'iconSet', iconSet: '3Arrows', thresholds: [value('percent', '0'), { ...value('num', '5'), gte: false }, value('formula', '$A$1')], showValue: false, percent: false, reverse: true, priority: 1 })).toBe(
      '<cfRule type="iconSet" priority="1"><iconSet iconSet="3Arrows" showValue="0" percent="0" reverse="1"><cfvo type="percent" val="0"/><cfvo type="num" val="5" gte="0"/><cfvo type="formula" val="$A$1"/></iconSet></cfRule>'
    );
  });
});

describe('what is not valid is left out and said so', () => {
  it.each([
    ['not a rule', null, 'rule 1 (unknown): it is not a rule; it was left out.'],
    ['a kind of the prototype', { kind: '__proto__', priority: 1 }, 'rule 1 (__proto__): its kind is not one the editor writes (__proto__); it was left out.'],
    ['no kind', { priority: 1 }, 'rule 1 (unknown): its kind is not one the editor writes (undefined); it was left out.'],
    ['a cellIs operator that is a text one', { kind: 'cellIs', operator: 'containsText', formulas: ['1'], priority: 1 }, 'rule 1 (cellIs): its operator is not one of the comparisons; it was left out.'],
    ['a cellIs with the wrong number of formulas', { kind: 'cellIs', operator: 'between', formulas: ['1'], priority: 1 }, 'rule 1 (cellIs): it needs 2 formula(s) that are valid (not empty, up to 8192 characters); it was left out.'],
    ['a cellIs formula that is not text', { kind: 'cellIs', operator: 'equal', formulas: [1], priority: 1 }, 'rule 1 (cellIs): it needs 1 formula(s) that are valid (not empty, up to 8192 characters); it was left out.'],
    ['a cellIs with formulas that is not a list', { kind: 'cellIs', operator: 'equal', formulas: '1', priority: 1 }, 'rule 1 (cellIs): it needs 1 formula(s) that are valid (not empty, up to 8192 characters); it was left out.'],
    ['an expression with no formula', { kind: 'expression', priority: 1 }, 'rule 1 (expression): its formula is not valid (not empty, up to 8192 characters); it was left out.'],
    ['an expression formula over 8192 characters', { kind: 'expression', formula: '1+'.repeat(4100), priority: 1 }, 'rule 1 (expression): its formula is not valid (not empty, up to 8192 characters); it was left out.'],
    ['an expression formula with a character XML cannot hold', { kind: 'expression', formula: 'A1\u0001', priority: 1 }, 'rule 1 (expression): its formula is not valid (not empty, up to 8192 characters); it was left out.'],
    ['a blank expression formula', { kind: 'expression', formula: ' = ', priority: 1 }, 'rule 1 (expression): its formula is not valid (not empty, up to 8192 characters); it was left out.'],
    ['a file type that is not one', { kind: 'expression', formula: '1', fileType: 'cellIs', priority: 1 }, 'rule 1 (expression): its type is not one of the formula types; it was left out.'],
    ['a file type that is not text', { kind: 'expression', formula: '1', fileType: 5, priority: 1 }, 'rule 1 (expression): its type is not one of the formula types; it was left out.'],
    ['a rank of 0', { kind: 'top10', rank: 0, priority: 1 }, 'rule 1 (top10): its rank is not a whole number from 1; it was left out.'],
    ['a rank that is not a number', { kind: 'top10', rank: '3', priority: 1 }, 'rule 1 (top10): its rank is not a whole number from 1; it was left out.'],
    ['a rank with a fraction', { kind: 'top10', rank: 2.5, priority: 1 }, 'rule 1 (top10): its rank is not a whole number from 1; it was left out.'],
    ['a standard deviation of 0', { kind: 'aboveAverage', stdDev: 0, priority: 1 }, 'rule 1 (aboveAverage): its number of standard deviations is not a whole number from 1; it was left out.'],
    ['a standard deviation that is not a number', { kind: 'aboveAverage', stdDev: 'x', priority: 1 }, 'rule 1 (aboveAverage): its number of standard deviations is not a whole number from 1; it was left out.'],
    ['a match that is not one', { kind: 'containsText', match: '__proto__', text: 'a', priority: 1 }, 'rule 1 (containsText): its match is not one of contains, notContains, beginsWith, endsWith; it was left out.'],
    ['a match that is not text', { kind: 'containsText', match: 5, text: 'a', priority: 1 }, 'rule 1 (containsText): its match is not one of contains, notContains, beginsWith, endsWith; it was left out.'],
    ['an empty text', { kind: 'containsText', match: 'contains', text: '', priority: 1 }, 'rule 1 (containsText): its text is empty; it was left out.'],
    ['a text that is not text', { kind: 'containsText', match: 'contains', text: 5, priority: 1 }, 'rule 1 (containsText): its text is empty; it was left out.'],
    ['a text over 255 characters', { kind: 'containsText', match: 'contains', text: 'x'.repeat(256), priority: 1 }, 'rule 1 (containsText): its text is over 255 characters; it was left out.'],
    ['a text with a lone surrogate', { kind: 'containsText', match: 'contains', text: 'a\ud800', priority: 1 }, 'rule 1 (containsText): its text has a character XML cannot hold; it was left out.'],
    ['a text with a control character', { kind: 'containsText', match: 'contains', text: 'a\u0002', priority: 1 }, 'rule 1 (containsText): its text has a character XML cannot hold; it was left out.'],
    ['a period that is not one', { kind: 'timePeriod', period: 'constructor', priority: 1 }, 'rule 1 (timePeriod): its period is not one of the time periods; it was left out.'],
    ['a colour scale of one stop', { kind: 'colorScale', stops: [{ value: value('min'), color: '#000000' }], priority: 1 }, 'rule 1 (colorScale): a colour scale has two or three stops; it was left out.'],
    ['a colour scale with no stops list', { kind: 'colorScale', priority: 1 }, 'rule 1 (colorScale): a colour scale has two or three stops; it was left out.'],
    ['a colour scale with a stop that is not one', { kind: 'colorScale', stops: [null, { value: value('max'), color: '#000000' }], priority: 1 }, 'rule 1 (colorScale): a stop of its colour scale is not valid (a threshold and a colour); it was left out.'],
    ['a colour scale colour that is not a colour', { kind: 'colorScale', stops: [{ value: value('min'), color: 'red' }, { value: value('max'), color: '#000000' }], priority: 1 }, 'rule 1 (colorScale): a stop of its colour scale is not valid (a threshold and a colour); it was left out.'],
    ['a threshold of an unknown type', { kind: 'colorScale', stops: [{ value: value('what'), color: '#000000' }, { value: value('max'), color: '#000000' }], priority: 1 }, 'rule 1 (colorScale): a stop of its colour scale is not valid (a threshold and a colour); it was left out.'],
    ['a threshold that is not an object', { kind: 'colorScale', stops: [{ value: 5, color: '#000000' }, { value: value('max'), color: '#000000' }], priority: 1 }, 'rule 1 (colorScale): a stop of its colour scale is not valid (a threshold and a colour); it was left out.'],
    ['a number threshold with no number', { kind: 'colorScale', stops: [{ value: value('num'), color: '#000000' }, { value: value('max'), color: '#000000' }], priority: 1 }, 'rule 1 (colorScale): a stop of its colour scale is not valid (a threshold and a colour); it was left out.'],
    ['a number threshold that is not a number', { kind: 'colorScale', stops: [{ value: value('num', '0x10'), color: '#000000' }, { value: value('max'), color: '#000000' }], priority: 1 }, 'rule 1 (colorScale): a stop of its colour scale is not valid (a threshold and a colour); it was left out.'],
    ['a formula threshold with no formula', { kind: 'colorScale', stops: [{ value: value('formula'), color: '#000000' }, { value: value('max'), color: '#000000' }], priority: 1 }, 'rule 1 (colorScale): a stop of its colour scale is not valid (a threshold and a colour); it was left out.'],
    ['a data bar with no colour', { kind: 'dataBar', min: value('min'), max: value('max'), priority: 1 }, 'rule 1 (dataBar): its minimum, maximum or colour is not valid; it was left out.'],
    ['a data bar length over 100', { kind: 'dataBar', min: value('min'), max: value('max'), color: '#000000', maxLength: 101, priority: 1 }, 'rule 1 (dataBar): its minimum or maximum length is not a whole number from 0 to 100; it was left out.'],
    ['a data bar length that is not a number', { kind: 'dataBar', min: value('min'), max: value('max'), color: '#000000', minLength: '5', priority: 1 }, 'rule 1 (dataBar): its minimum or maximum length is not a whole number from 0 to 100; it was left out.'],
    ['an icon set that is not one of the 17', { kind: 'iconSet', iconSet: '3Stars', thresholds: [value('min'), value('num', '1'), value('max')], priority: 1 }, 'rule 1 (iconSet): its icon set is not one of the 17 of the file format; it was left out.'],
    ['an icon set named like the prototype', { kind: 'iconSet', iconSet: '__proto__', thresholds: [], priority: 1 }, 'rule 1 (iconSet): its icon set is not one of the 17 of the file format; it was left out.'],
    ['an icon set with too few thresholds', { kind: 'iconSet', iconSet: '4Arrows', thresholds: [value('min'), value('num', '1'), value('max')], priority: 1 }, 'rule 1 (iconSet): an icon set of 4 icons has 4 valid thresholds; it was left out.'],
    ['an icon set with an invalid threshold', { kind: 'iconSet', iconSet: '3Arrows', thresholds: [value('min'), null, value('max')], priority: 1 }, 'rule 1 (iconSet): an icon set of 3 icons has 3 valid thresholds; it was left out.'],
    ['an icon set with thresholds that are not a list', { kind: 'iconSet', iconSet: '3Arrows', thresholds: 3, priority: 1 }, 'rule 1 (iconSet): an icon set of 3 icons has 3 valid thresholds; it was left out.'],
    ['a rule kept as written only, with no text', { kind: 'opaque', priority: 1 }, 'rule 1 (opaque): it is kept as written only, and has no valid original text; it was left out.'],
    ['a format that is not a format', { kind: 'duplicateValues', priority: 1, format: 5 }, 'rule 1 (duplicateValues): its format is not a format; it was left out.'],
  ])('leaves out %s', (_name, rule, message) => {
    expect(dropped(rule)).toEqual([`xlsx.cf.dropped: sheet "S": block 1: ${message}`]);
  });

  it('names the sheet in the file (shortened) and the rule and block', () => {
    const report = new CfReport();
    conditionalFormattingXml([{ ranges: [A1], rules: [] }, { ranges: [A1], rules: [{ kind: 'nope' }, { kind: 'duplicateValues', priority: 1 }, { kind: 'nope2' }] }], { sheetName: 'x'.repeat(100), styles: new StyleTable(), extLst: undefined, report });
    expect(report.messages()).toEqual([
      `xlsx.cf.dropped: sheet "${'x'.repeat(63)}…": block 2: rule 1 (nope): its kind is not one the editor writes (nope); it was left out.`,
      `xlsx.cf.dropped: sheet "${'x'.repeat(63)}…": block 2: rule 3 (nope2): its kind is not one the editor writes (nope2); it was left out.`,
    ]);
  });

  it('tells the first 20 one by one and counts the rest in one message that starts with the id too', () => {
    const report = new CfReport();
    const blocks = [{ ranges: [A1], rules: Array.from({ length: 30 }, () => ({ kind: 'nope' })) }];
    conditionalFormattingXml(blocks, { sheetName: 'S', styles: new StyleTable(), extLst: undefined, report });
    const messages = report.messages();
    expect(messages).toHaveLength(MAX_CF_MESSAGES + 1);
    expect(messages.every((m) => m.startsWith(`${CF_DROPPED_ID}: `))).toBe(true);
    expect(messages[MAX_CF_MESSAGES]).toBe('xlsx.cf.dropped: 10 more conditional format item(s) were left out (the first 20 are named above).');
  });

  it('writes nothing for a model that is not a list, blocks that are not blocks, and ranges that are not ranges, and says so', () => {
    expect(write(undefined).xml).toBeUndefined();
    expect(write([]).xml).toBeUndefined();
    expect(write('nope').report.messages()).toEqual(['xlsx.cf.dropped: sheet "S": the conditional formats are not a list; none was written.']);
    const bad = write([null, 5, { ranges: 1, rules: [] }, { ranges: [], rules: 'x' }, { ranges: [A1] }, { ranges: [{ startRow: 5, startCol: 0, endRow: 1, endCol: 0 }, { startRow: 0, startCol: 0, endRow: 1048576, endCol: 0 }, null, 'A1'], rules: [{ kind: 'duplicateValues', priority: 1 }] }]);
    expect(bad.xml).toBeUndefined();
    expect(bad.report.messages()).toEqual([
      'xlsx.cf.dropped: sheet "S": block 1: it is not a block of ranges and rules; it was left out.',
      'xlsx.cf.dropped: sheet "S": block 2: it is not a block of ranges and rules; it was left out.',
      'xlsx.cf.dropped: sheet "S": block 3: it is not a block of ranges and rules; it was left out.',
      'xlsx.cf.dropped: sheet "S": block 4: it is not a block of ranges and rules; it was left out.',
      'xlsx.cf.dropped: sheet "S": block 5: it is not a block of ranges and rules; it was left out.',
      'xlsx.cf.dropped: sheet "S": block 6: 4 range(s) are not ranges of the sheet and were left out.',
      'xlsx.cf.dropped: sheet "S": block 6: 1 rule(s) have no range of the sheet and were left out.',
    ]);
  });

  it('keeps the valid ranges of a block that has invalid ones, and the valid rules of a block that has invalid ones', () => {
    const { xml, report } = write([{ ranges: [A1, null, { startRow: 0, startCol: 1, endRow: 0, endCol: 1 }], rules: [{ kind: 'nope' }, { kind: 'duplicateValues', priority: 1 }] }]);
    expect(xml).toBe('<conditionalFormatting sqref="A1:A10 B1"><cfRule type="duplicateValues" priority="1"/></conditionalFormatting>');
    expect(report.messages()).toHaveLength(2);
  });

  it('writes a block of 1,024 ranges and leaves out the rest, and a block of no rule that can be written is not written', () => {
    const ranges = Array.from({ length: 1030 }, (_, i) => ({ startRow: i, startCol: 0, endRow: i, endCol: 0 }));
    const { xml, report } = write([{ ranges, rules: [{ kind: 'duplicateValues', priority: 1 }] }, { ranges: [A1], rules: [{ kind: 'nope' }] }]);
    expect((xml as string).match(/ /g)?.length).toBeGreaterThan(1023);
    expect((xml as string).split('<conditionalFormatting').length - 1).toBe(1);
    expect(xml).toContain(' A1024"');
    expect(xml).not.toContain('A1025');
    expect(report.messages()[0]).toBe('xlsx.cf.dropped: sheet "S": block 1: 6 range(s) past 1024 were left out.');
  });
});

describe('the blocks and the priorities', () => {
  it('groups the rules in a block for each block of the model, in order, and leaves out the blocks that have no rule', () => {
    const { xml } = write([
      { ranges: [A1], rules: [{ kind: 'duplicateValues', priority: 4 }, { kind: 'uniqueValues', priority: 9 }, { kind: 'top10', rank: 1, priority: 2 }] },
      { ranges: [], rules: [{ kind: 'duplicateValues', priority: 1 }] },
      { ranges: [{ startRow: 1, startCol: 1, endRow: 2, endCol: 2 }, { startRow: 5, startCol: 5, endRow: 5, endCol: 5 }], rules: [{ kind: 'duplicateValues', priority: 3 }] },
      { ranges: [A1], rules: [] },
    ]);
    expect(xml).toBe(
      '<conditionalFormatting sqref="A1:A10"><cfRule type="duplicateValues" priority="4"/><cfRule type="top10" priority="2" rank="1"/></conditionalFormatting>' +
        '<conditionalFormatting sqref="B2:C3 F6"><cfRule type="duplicateValues" priority="3"/></conditionalFormatting>'
    );
  });

  it('writes the priorities as the model has them when every one is a whole number of 32 bits that is 1 or more (the same one in two blocks)', () => {
    const { xml } = write([
      { ranges: [A1], rules: [{ kind: 'duplicateValues', priority: 5 }] },
      { ranges: [A1], rules: [{ kind: 'duplicateValues', priority: 5 }, { kind: 'duplicateValues', priority: 1 }, { kind: 'duplicateValues', priority: 2147483647 }] },
    ]);
    expect([...(xml as string).matchAll(/priority="(-?\d+)"/g)].map((m) => m[1])).toEqual(['5', '5', '1', '2147483647']);
  });

  it('numbers the rules 1.. in the order of their priority when one is 0 or less (the editor does not write what it cannot say Excel reads)', () => {
    const { xml } = write([
      { ranges: [A1], rules: [{ kind: 'duplicateValues', priority: 5 }, { kind: 'duplicateValues', priority: 0 }] },
      { ranges: [A1], rules: [{ kind: 'duplicateValues', priority: -2147483648 }, { kind: 'duplicateValues', priority: 2147483647 }] },
    ]);
    expect([...(xml as string).matchAll(/priority="(-?\d+)"/g)].map((m) => m[1])).toEqual(['3', '2', '1', '4']);
  });

  it('numbers the rules 1.. in the order of their priority when one is not valid (an invalid one last, ties in the order of the model)', () => {
    const rules = [30, 'x', 10, undefined, 10, 2147483648, 1.5, NaN].map((priority) => ({ kind: 'duplicateValues', priority }));
    const { xml } = write([{ ranges: [A1], rules: rules.slice(0, 4) }, { ranges: [A1], rules: rules.slice(4) }]);
    expect([...(xml as string).matchAll(/priority="(\d+)"/g)].map((m) => m[1])).toEqual(['3', '4', '1', '5', '2', '6', '7', '8']);
  });
});

describe('the differential formats', () => {
  it('gives each rule the dxfId of its format, equal formats one entry, a rule with no format (or an empty one) none, in the closed record the editor models', () => {
    const red = { style: { bold: true, fontColor: '#9c0006', backgroundColor: '#ffc7ce', border: { left: { style: 'thin', color: '#112233' }, bottom: { style: 'dashed' } } }, numberFormat: { code: '0.0' } };
    const { xml, styles } = write([
      {
        ranges: [A1],
        rules: [
          { kind: 'duplicateValues', priority: 1, format: red },
          { kind: 'duplicateValues', unique: true, priority: 2, format: JSON.parse(JSON.stringify(red)) },
          { kind: 'duplicateValues', priority: 3, format: { style: { italic: true } } },
          { kind: 'duplicateValues', priority: 4 },
          { kind: 'duplicateValues', priority: 5, format: {} },
          // (what a differential format may not carry is not written: the font face, the size, the alignment, the wrap)
          { kind: 'duplicateValues', priority: 7, format: { style: { border: {}, fontFamily: undefined } } },
          { kind: 'duplicateValues', priority: 6, format: { style: { fontFamily: 'Arial', fontSize: 20, horizontalAlign: 'center', wrapText: true, italic: true }, numberFormat: 5, extra: 1 } },
        ],
      },
    ]);
    expect([...(xml as string).matchAll(/(?:type="(\w+)" )(?:dxfId="(\d+)" )?priority="(\d)"/g)].map((m) => [m[1], m[2], m[3]])).toEqual([
      ['duplicateValues', '0', '1'],
      ['uniqueValues', '0', '2'],
      ['duplicateValues', '1', '3'],
      ['duplicateValues', undefined, '4'],
      ['duplicateValues', undefined, '5'],
      ['duplicateValues', undefined, '7'],
      ['duplicateValues', '1', '6'],
    ]);
    const dxfs = dxfsOf(styles);
    // (no empty dxf: a format that models nothing has no dxfId)
    expect(dxfs.map((d) => d.children.map((c) => c.name))).toEqual([['font', 'numFmt', 'fill', 'border'], ['font']]);
    expect(dxfs[0].children[3].children.map((c) => c.name)).toEqual(['left', 'bottom']);
  });

  it('leaves out a rule whose format would be the 64,001st, and writes one whose format is already in the table', () => {
    const styles = new StyleTable();
    for (let i = 0; i < MAX_DXFS; i++) styles.addDxf({ style: { fontColor: `#${i.toString(16).padStart(6, '0')}` } });
    const { xml, report } = write(
      [{ ranges: [A1], rules: [{ kind: 'duplicateValues', priority: 1, format: { style: { fontColor: '#fffffe' } } }, { kind: 'duplicateValues', priority: 2, format: { style: { fontColor: '#000007' } } }] }],
      undefined,
      new CfReport(),
      styles
    );
    expect(xml).toBe('<conditionalFormatting sqref="A1:A10"><cfRule type="duplicateValues" dxfId="7" priority="2"/></conditionalFormatting>');
    expect(report.messages()).toEqual(['xlsx.cf.dropped: sheet "S": block 1: rule 1 (duplicateValues): the workbook already has 64,000 differential formats, so its format cannot be written; it was left out.']);
  });
});

describe('the link to the Excel 2010 twin', () => {
  const guid = '{E1B1C2D3-0001-4A00-8000-000000000001}';
  const bar = (extId: unknown) => ({ kind: 'dataBar', min: value('min'), max: value('max'), color: '#638ec6', extId, priority: 1 });
  const link = `<extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:id>${guid}</x14:id></ext></extLst>`;

  it('is written for a data bar and an icon set when the kept extension list holds the GUID (in either case), and not otherwise', () => {
    expect(ruleXml(bar(guid))).not.toContain('extLst');
    for (const extLst of [`<extLst><ext><x14:cfRule id="${guid}"/></ext></extLst>`, `<extLst>${guid.toLowerCase()}</extLst>`]) {
      const { xml } = write([{ ranges: [A1], rules: [bar(guid)] }], extLst);
      expect(xml).toContain(`</dataBar>${link}</cfRule>`);
    }
    const set = { kind: 'iconSet', iconSet: '3Arrows', thresholds: [value('min'), value('num', '1'), value('max')], extId: guid, priority: 1 };
    expect(write([{ ranges: [A1], rules: [set] }], `<extLst>${guid}</extLst>`).xml).toContain(`</iconSet>${link}</cfRule>`);
    expect(write([{ ranges: [A1], rules: [bar('{E1B1C2D3-0001-4A00-8000-000000000009}')] }], `<extLst>${guid}</extLst>`).xml).not.toContain('extLst');
  });

  it('is not written when the kept extension list holds no GUID at all', () => {
    expect(write([{ ranges: [A1], rules: [bar(guid)] }], '<extLst><ext uri="u"><y:a xmlns:y="urn:y"/></ext></extLst>').xml).not.toContain('extLst');
  });

  it('is not written for a GUID that is not one, and not for a kind that has no twin', () => {
    for (const extId of ['{x}', 5, `${guid}</x14:id><evil/>`, undefined]) expect(write([{ ranges: [A1], rules: [bar(extId)] }], `<extLst>${guid}</extLst>`).xml).not.toContain('extLst');
    expect(write([{ ranges: [A1], rules: [{ kind: 'duplicateValues', priority: 1, extId: guid }] }], `<extLst>${guid}</extLst>`).xml).not.toContain('extLst');
  });
});

describe('rules kept as written', () => {
  it('writes a rule the editor models from its structured part, whatever its kept text says (a structural edit changed the formula): the formula, the thresholds, the flags and the start tag are the model\'s', () => {
    const rule = { kind: 'top10', rank: 9, priority: 7, stopIfTrue: true, format: { style: { bold: true } }, raw: '<cfRule type="top10" rank="3" bottom="1" priority="1" dxfId="5"/>' };
    expect(ruleXml(rule)).toBe('<cfRule type="top10" dxfId="0" priority="7" stopIfTrue="1" rank="9"/>');
    // (a range moved by an insert: the formula the editor renders for the anchor A2 is what is written, not the file's A1)
    const expr = { kind: 'expression', formula: 'A2>1', priority: 1, raw: '<cfRule type="expression" priority="1" xmlns:x14="urn:x14"><formula>A1&gt;1</formula><extLst><ext uri="{a}"><any/></ext></extLst></cfRule>' };
    const { xml, report } = one(expr, [{ startRow: 1, startCol: 0, endRow: 5, endCol: 0 }]);
    expect(report.messages()).toEqual([]);
    expect(xml).toBe('<conditionalFormatting sqref="A2:A6"><cfRule type="expression" priority="1" xmlns:x14="urn:x14"><formula>A2&gt;1</formula><extLst><ext uri="{a}"><any/></ext></extLst></cfRule></conditionalFormatting>');
    // (thresholds and colours too: the colour scale of the model, with the extension of the text kept)
    const scale = { kind: 'colorScale', priority: 2, stops: [{ value: value('min'), color: '#112233' }, { value: value('formula', 'B2'), color: '#445566' }], raw: '<cfRule type="colorScale" priority="2"><colorScale><cfvo type="min"/><cfvo type="formula" val="B1"/><color rgb="FF000000"/><color rgb="FF000000"/></colorScale><extLst><ext uri="{b}"><any/></ext></extLst></cfRule>' };
    expect(ruleXml(scale)).toBe('<cfRule type="colorScale" priority="2"><colorScale><cfvo type="min"/><cfvo type="formula" val="B2"/><color rgb="FF112233"/><color rgb="FF445566"/></colorScale><extLst><ext uri="{b}"><any/></ext></extLst></cfRule>');
  });

  it('does not repeat an attribute the writer made itself when the original text says another type (a peer can set any text)', () => {
    const cell = { kind: 'cellIs', operator: 'equal', formulas: ['1'], priority: 1, raw: '<cfRule type="expression" priority="1" operator="lessThan"><formula>A1</formula></cfRule>' };
    expect(ruleXml(cell)).toBe('<cfRule type="cellIs" priority="1" operator="equal"><formula>1</formula></cfRule>');
    const top = { kind: 'top10', rank: 5, priority: 1, raw: '<cfRule type="expression" priority="1" rank="9" aboveAverage="0"><formula>A1</formula></cfRule>' };
    expect(ruleXml(top)).toBe('<cfRule type="top10" priority="1" rank="5" aboveAverage="0"/>');
  });

  it('carries the attributes the type does not model and the namespace declarations of the text beside the structured part, and not the attributes the model owns (a text rule\'s own formula is made again)', () => {
    const rule = { kind: 'expression', formula: 'B1>0', priority: 4, raw: '<cfRule xmlns:q="urn:q" type="expression" priority="1" dxfId="9" stopIfTrue="1" percent="1" bottom="0"><formula>A1</formula></cfRule>' };
    expect(ruleXml(rule)).toBe('<cfRule type="expression" priority="4" xmlns:q="urn:q" percent="1" bottom="0"><formula>B1&gt;0</formula></cfRule>');
    const text = { kind: 'containsText', match: 'beginsWith', text: 'a', priority: 1, raw: '<cfRule type="beginsWith" operator="beginsWith" text="b" priority="3"><formula>LEFT(Z9,1)="b"</formula></cfRule>' };
    expect(ruleXml(text)).toBe('<cfRule type="beginsWith" priority="1" operator="beginsWith" text="a"><formula>LEFT(A1,LEN("a"))="a"</formula></cfRule>');
  });

  it('writes the link of a data bar once, made again from extId, with the other extensions of the text beside it, and drops the text\'s own link when the sheet\'s list does not hold the GUID', () => {
    const guid = '{E1B1C2D3-0001-4A00-8000-000000000001}';
    const own = `<ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:id>${guid}</x14:id></ext>`;
    const raw = `<cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar><extLst>${own}<ext uri="{c}"><any/></ext></extLst></cfRule>`;
    const bar = { kind: 'dataBar', min: value('min'), max: value('max'), color: '#638ec6', extId: guid, priority: 1, raw };
    const bare = '<cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar>';
    expect(write([{ ranges: [A1], rules: [bar] }], `<extLst>${guid}</extLst>`).xml).toContain(`${bare}<extLst>${own}<ext uri="{c}"><any/></ext></extLst></cfRule>`);
    expect(write([{ ranges: [A1], rules: [bar] }]).xml).toContain(`${bare}<extLst><ext uri="{c}"><any/></ext></extLst></cfRule>`);
  });

  it('writes a rule kept as written only (an opaque one) as its text with the start tag rewritten: the model\'s priority and stop flag and dxfId, in place of the file\'s', () => {
    const rule = { kind: 'opaque', priority: 7, stopIfTrue: true, format: { style: { bold: true } }, raw: '<cfRule type="top10" rank="3" bottom="1" priority="1" dxfId="5"/>' };
    expect(ruleXml(rule)).toBe('<cfRule type="top10" rank="3" bottom="1" dxfId="0" priority="7" stopIfTrue="1"/>');
  });

  it('writes a modelled rule whose structured part is not valid from its kept text, when that is valid', () => {
    const rule = { kind: 'top10', rank: 0, priority: 7, raw: '<cfRule type="top10" rank="3" bottom="1" priority="1"/>' };
    expect(ruleXml(rule)).toBe('<cfRule type="top10" rank="3" bottom="1" priority="7"/>');
  });

  it('refuses a rule kept as written that would make the file invalid, falling back to the structured part, and leaves out one that has none', () => {
    const structured = { kind: 'top10', rank: 9, priority: 7 };
    // each of these is not a cfRule the schema allows, or is not one element, or is unsafe
    const bad: Array<[string, string]> = [
      ['not one element (two)', '<cfRule type="top10" rank="3"/><cfRule type="top10" rank="3"/>'],
      ['text after the element', '<cfRule type="top10" rank="3"/>tail'],
      ['text before it', 'head<cfRule type="top10" rank="3"/>'],
      ['a document type', '<!DOCTYPE a [<!ENTITY e "x">]><cfRule type="top10" rank="3"/>'],
      ['an entity declaration', '<cfRule type="top10" rank="3"><!ENTITY e "x"></cfRule>'],
      ['a processing instruction', '<cfRule type="top10" rank="3"><?php x ?></cfRule>'],
      ['another root', '<foo type="top10" rank="3"/>'],
      ['another namespace', '<z:cfRule xmlns:z="urn:z" type="top10" rank="3"/>'],
      ['an attribute the schema has not', '<cfRule type="top10" rank="3" foo="bar"/>'],
      ['an attribute with a prefix whose local name the schema has', '<cfRule type="top10" x:rank="3" rank="3" xmlns:x="urn:x"/>'],
      ['an attribute with a prefix whose local name the schema has not', '<cfRule type="top10" rank="3" x:foo="bar" xmlns:x="urn:x"/>'],
      ['a type outside ST_CfType', '<cfRule type="somethingNew" rank="3"/>'],
      ['a rank that is not a number', '<cfRule type="top10" rank="x"/>'],
      ['a top10 with no rank', '<cfRule type="top10"/>'],
      ['no type', '<cfRule rank="3"/>'],
      ['a child the schema has not', '<cfRule type="top10" rank="3"><weird/></cfRule>'],
      ['children out of order', '<cfRule type="expression"><iconSet/><formula>1</formula></cfRule>'],
      ['a colour scale with one threshold', '<cfRule type="colorScale"><colorScale><cfvo type="min"/><color rgb="FF000000"/></colorScale></cfRule>'],
      ['a colour scale with a different number of colours', '<cfRule type="colorScale"><colorScale><cfvo type="min"/><cfvo type="max"/><cfvo type="max"/><color rgb="FF000000"/><color rgb="FF000000"/></colorScale></cfRule>'],
      ['a threshold with no type', '<cfRule type="dataBar"><dataBar><cfvo/><cfvo type="max"/><color rgb="FF000000"/></dataBar></cfRule>'],
      ['an icon set with an unknown name', '<cfRule type="iconSet"><iconSet iconSet="3Stars"><cfvo type="min"/><cfvo type="max"/><cfvo type="max"/></iconSet></cfRule>'],
      ['an icon set with the wrong number of thresholds', '<cfRule type="iconSet"><iconSet iconSet="4Arrows"><cfvo type="min"/><cfvo type="max"/><cfvo type="max"/></iconSet></cfRule>'],
      ['a cellIs with no operator', '<cfRule type="cellIs"><formula>1</formula></cfRule>'],
      ['a text rule with no text', '<cfRule type="beginsWith"><formula>1</formula></cfRule>'],
      ['a text rule with another operator', '<cfRule type="beginsWith" text="a" operator="endsWith"><formula>1</formula></cfRule>'],
      ['a time period rule with no period', '<cfRule type="timePeriod"/>'],
      ['a rule with a character XML cannot hold', '<cfRule type="top10" rank="3"><formula>\u0001</formula></cfRule>'],
      ['an unclosed element', '<cfRule type="top10" rank="3">'],
      ['text over 16 KiB', `<cfRule type="duplicateValues"><extLst><ext uri="u">${'x'.repeat(MAX_CF_RAW_CHARS)}</ext></extLst></cfRule>`],
      ['an unquoted attribute', '<cfRule type=top10/>'],
      ['a repeated attribute', '<cfRule type="top10" rank="3" rank="4"/>'],
      ['an & that is not a reference', '<cfRule type="top10" rank="3"><formula>a & b</formula></cfRule>'],
      ['an < in an attribute value', '<cfRule type="beginsWith" text="<" operator="beginsWith"><formula>1</formula></cfRule>'],
      ['an extension with two elements', '<cfRule type="top10" rank="3"><extLst><ext uri="u"><a/><b/></ext></extLst></cfRule>'],
      ['an extension with text', '<cfRule type="top10" rank="3"><extLst><ext uri="u">text<a/></ext></extLst></cfRule>'],
      ['a comment', '<cfRule type="top10" rank="3"><!-- c --></cfRule>'],
      ['a CDATA section', '<cfRule type="expression"><formula><![CDATA[1]]></formula></cfRule>'],
      ['a prefix that is not declared', '<cfRule type="top10" rank="3"><y:z/></cfRule>'],
      ['whitespace before the element', ' <cfRule type="top10" rank="3"/>'],
    ];
    for (const [name, text] of bad) {
      // a rule with a structured part is written from it
      const fallback = write([{ ranges: [A1], rules: [{ ...structured, raw: text }] }]);
      expect([name, fallback.xml]).toEqual([name, '<conditionalFormatting sqref="A1:A10"><cfRule type="top10" priority="7" rank="9"/></conditionalFormatting>']);
      expect(fallback.report.messages()).toHaveLength(1);
      expect(fallback.report.messages()[0]).toMatch(/^xlsx\.cf\.dropped: sheet "S": a conditional format rule \(top10\): its original text .*; it was written from what the editor models of it\.$/);
      // one that is only its text is left out
      const gone = write([{ ranges: [A1], rules: [{ kind: 'opaque', priority: 7, raw: text }] }]);
      expect([name, gone.xml]).toEqual([name, undefined]);
      expect(gone.report.messages()[0]).toMatch(/^xlsx\.cf\.dropped: sheet "S": block 1: rule 1 \(opaque\): its original text .*; it was left out\.$/);
    }
  });

  it('refuses a raw that is not text, and one that has a lone surrogate or control character; the same fallback', () => {
    const structured = { kind: 'top10', rank: 9, priority: 7 };
    for (const text of [5, {}, null, '\ud800<cfRule type="top10" rank="3"/>']) {
      const made = write([{ ranges: [A1], rules: [{ ...structured, raw: text }] }]);
      expect(made.xml).toContain('rank="9"');
    }
    expect(write([{ ranges: [A1], rules: [{ kind: 'opaque', priority: 7, raw: 5 }] }]).report.messages()[0]).toMatch(/its original text is not text; it was left out/);
  });

  it('writes a rule kept as written that is valid and of a kind the editor does not model (an opaque rule), with namespaces on it, and any attribute quoting', () => {
    const text = `<x:cfRule xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main" type='colorScale'><x:colorScale><x:cfvo type="min"/><x:cfvo type="num" val="5"/><x:cfvo type="max"/><x:color rgb="FF000000"/><x:color rgb="FF111111"/><x:color rgb="FF222222"/></x:colorScale><x:extLst><x:ext uri="{a}" xmlns:y="urn:y"><y:any><deep><deeper/></deep></y:any></x:ext></x:extLst></x:cfRule>`;
    expect(ruleXml({ kind: 'opaque', priority: 4, raw: text })).toBe(text.replace('type=\'colorScale\'>', "type='colorScale' priority=\"4\">"));
  });

  it('counts the raw text written against the workbook\'s cap, leaving out the rule that would pass it', () => {
    const report = new CfReport();
    report.raw = MAX_CF_RAW_WRITTEN - 5;
    const { xml } = write([{ ranges: [A1], rules: [{ kind: 'opaque', priority: 1, raw: '<cfRule type="top10" rank="3"/>' }, { kind: 'duplicateValues', priority: 2 }] }], undefined, report);
    expect(xml).toBe('<conditionalFormatting sqref="A1:A10"><cfRule type="duplicateValues" priority="2"/></conditionalFormatting>');
    expect(report.messages()).toEqual([expect.stringMatching(/rule 1 \(opaque\): the original text of the rules is past the 8388608 characters a file written here holds \(the default import limit maxCfRawChars\); it was left out\.$/)]);
  });
});

describe('the caps of a workbook', () => {
  it('leaves out the rules past the number a file written here holds (the default import limit), counted over all the sheets', () => {
    const report = new CfReport();
    report.rules = MAX_CF_RULES_WRITTEN - 1;
    const { xml } = write([{ ranges: [A1], rules: [{ kind: 'duplicateValues', priority: 1 }, { kind: 'duplicateValues', priority: 2 }] }], undefined, report);
    expect(xml).toBe('<conditionalFormatting sqref="A1:A10"><cfRule type="duplicateValues" priority="1"/></conditionalFormatting>');
    expect(report.messages()).toEqual([`xlsx.cf.dropped: sheet "S": block 1: rule 2 (duplicateValues) is past the ${MAX_CF_RULES_WRITTEN} rules a file written here holds (the default import limit maxCfRules); it was left out.`]);
  });

  it('leaves out the ranges past the number a file written here holds, with the rules that have none left', () => {
    const report = new CfReport();
    report.ranges = MAX_CF_RANGES_WRITTEN - 1;
    const { xml } = write([{ ranges: [A1], rules: [{ kind: 'duplicateValues', priority: 1 }] }, { ranges: [A1, A1], rules: [{ kind: 'duplicateValues', priority: 2 }] }], undefined, report);
    expect(xml).toBe('<conditionalFormatting sqref="A1:A10"><cfRule type="duplicateValues" priority="1"/></conditionalFormatting>');
    expect(report.messages().map((m) => m.replace(/^.*block \d+: /, ''))).toEqual([
      `its ranges are past the ${MAX_CF_RANGES_WRITTEN} a file written here holds (the default import limit maxCfRanges); they were left out.`,
      '1 rule(s) have no range of the sheet and were left out.',
    ]);
  });

  it('keeps the totals of the report across the calls of the sheets of one workbook', () => {
    const report = new CfReport();
    write([{ ranges: [A1], rules: [{ kind: 'duplicateValues', priority: 1 }, { kind: 'opaque', priority: 2, raw: '<cfRule type="top10" rank="3"/>' }] }], undefined, report);
    expect([report.rules, report.ranges, report.raw]).toEqual([2, 1, '<cfRule type="top10" rank="3"/>'.length]);
  });
});

describe('hostile models', () => {
  it('never throws, whatever the model holds', () => {
    const things: unknown[] = [null, undefined, 0, NaN, '', 'x', [], {}, { ranges: null }, { rules: null }, [[]], Symbol.iterator, () => 1, { kind: 'cellIs', get operator(): string { throw new Error('boom'); } }];
    for (const a of things) {
      for (const b of things) {
        expect(() => write([{ ranges: [a], rules: [b] }, a, b])).not.toThrow();
        expect(() => write(a)).not.toThrow();
      }
    }
  });

  it('writes the names of the prototype as the names they are (a kind, an operator, a period, an icon set, a match, a file type, an extId)', () => {
    for (const name of ['__proto__', 'constructor', 'toString', 'hasOwnProperty']) {
      for (const rule of [
        { kind: name },
        { kind: 'cellIs', operator: name, formulas: ['1'] },
        { kind: 'timePeriod', period: name },
        { kind: 'iconSet', iconSet: name, thresholds: [] },
        { kind: 'containsText', match: name, text: 'a' },
        { kind: 'expression', formula: '1', fileType: name },
        { kind: 'colorScale', stops: [{ value: { type: name }, color: '#000000' }, { value: value('max'), color: '#000000' }] },
      ]) {
        const { xml, report } = one({ ...rule, priority: 1 });
        expect(xml).toBeUndefined();
        expect(report.messages()).toHaveLength(1);
      }
    }
  });

  it('does not copy the fields of the model it does not know into the file (a format, a rule, a block)', () => {
    const { xml, styles } = write([{ ranges: [A1], extra: '"><evil/>', rules: [{ kind: 'duplicateValues', priority: 1, evil: '"/><x', format: JSON.parse('{"style":{"bold":true,"__proto__":{"fontColor":"#ff0000"},"evil":"x"},"evil":"y"}') }] }]);
    expect(xml).not.toContain('evil');
    expect(styles.xml()).not.toContain('evil');
    expect(styles.xml()).not.toContain('FFFF0000');
  });
});

// ---- the whole writer -----------------------------------------------------------------------------------------------------------------------

const sheetOf = (conditionalFormats: SpreadsheetConditionalFormat[], extra: Partial<SpreadsheetSheet> = {}): SpreadsheetSheet => ({ name: 'S', cells: new Map([['0:0', { value: 1 }]]), conditionalFormats, ...extra });

async function exported(input: SpreadsheetExportInput): Promise<{ bytes: Uint8Array; warnings: string[]; problems: string[] }> {
  const warnings: string[] = [];
  const bytes = await exportXlsx({ ...input, onWarning: (m) => warnings.push(m) });
  return { bytes, warnings, problems: await validateXlsxPackage(bytes) };
}

/** An import result as the input of an export (what the editor does with a file it opens and saves). */
const asInput = (r: Awaited<ReturnType<typeof importXlsx>>): SpreadsheetExportInput => ({ sheets: r.sheets, opaque: r.opaque, opaqueParts: r.opaqueParts, date1904: r.workbook?.date1904 });

const RULES: SpreadsheetCfRule[] = [
  { kind: 'cellIs', operator: 'between', formulas: ['1', '9'], priority: 1, format: { style: { fontColor: '#9c0006', backgroundColor: '#ffc7ce' } } },
  { kind: 'expression', formula: 'MOD(A1,2)=0', priority: 2, stopIfTrue: true, format: { style: { bold: true } } },
  { kind: 'expression', formula: 'LEN(TRIM(A1))=0', fileType: 'containsBlanks', priority: 3 },
  { kind: 'top10', rank: 3, percent: true, bottom: true, priority: 4 },
  { kind: 'aboveAverage', below: true, equalAverage: true, stdDev: 2, priority: 5 },
  { kind: 'duplicateValues', unique: true, priority: 6 },
  { kind: 'containsText', match: 'notContains', text: 'a "q"', priority: 7, format: { numberFormat: { code: '0.00' } } },
  { kind: 'timePeriod', period: 'lastWeek', priority: 8 },
  { kind: 'colorScale', stops: [{ value: { type: 'min' }, color: '#f8696b' }, { value: { type: 'percentile', value: '50' }, color: '#ffeb84' }, { value: { type: 'max' }, color: '#63be7b' }], priority: 9 },
  { kind: 'dataBar', min: { type: 'num', value: '0' }, max: { type: 'max' }, color: '#638ec6', minLength: 5, maxLength: 95, showValue: false, priority: 10 },
  { kind: 'iconSet', iconSet: '5Quarters', thresholds: [0, 20, 40, 60, 80].map((n) => ({ type: 'percent' as const, value: String(n) })), reverse: true, showValue: false, percent: false, priority: 11 },
  // (a colour scale of four stops is valid in the file format and is not one the editor models: kept as written)
  { kind: 'opaque', priority: 12, raw: `<cfRule type="colorScale"><colorScale>${'<cfvo type="min"/>'.repeat(4)}${'<color rgb="FF000000"/>'.repeat(4)}</colorScale></cfRule>` },
];

describe('through the writer and back through the reader', () => {
  it('writes every kind in a package the structural validator and the schema allow-list accept, and reads it back as it was', async () => {
    const { bytes, warnings, problems } = await exported({ sheets: [sheetOf([{ ranges: [A1, { startRow: 2, startCol: 3, endRow: 2, endCol: 3 }], rules: RULES }])] });
    expect(problems).toEqual([]);
    expect(warnings).toEqual([]);
    const back = (await importXlsx(bytes)).sheets[0];
    expect(back.conditionalFormats).toEqual([{ ranges: [A1, { startRow: 2, startCol: 3, endRow: 2, endCol: 3 }], rules: RULES }]);
  });

  it('writes a block for each block of the model, many of them in one worksheet, the same ranges in two blocks, and a pivot block', async () => {
    const blocks: SpreadsheetConditionalFormat[] = [
      { ranges: [A1], rules: [{ kind: 'duplicateValues', priority: 1 }] },
      { ranges: [A1], rules: [{ kind: 'duplicateValues', priority: 1 }] },
      { pivot: true, ranges: [A1], rules: [{ kind: 'opaque', priority: 2, raw: '<cfRule type="top10" rank="3"/>' }] },
    ];
    const { bytes, problems } = await exported({ sheets: [sheetOf(blocks)] });
    expect(problems).toEqual([]);
    expect((await importXlsx(bytes)).sheets[0].conditionalFormats).toEqual(blocks);
  });

  it('a rule the file gives no usable priority is applied on the first reading and stays the same through a round trip (a rule is not unapplied then applied by saving)', async () => {
    const made = await exported({ sheets: [sheetOf([{ ranges: [A1], rules: [{ kind: 'duplicateValues', priority: 1 }, { kind: 'top10', rank: 3, priority: 2 }] }])] });
    const zip = await JSZip.loadAsync(made.bytes);
    const xml = (await zip.file('xl/worksheets/sheet1.xml')?.async('string')) as string;
    zip.file('xl/worksheets/sheet1.xml', xml.replace(/ priority="2"/, ' priority="x"').replace(/ priority="1"/, ''));
    const first = await importXlsx(await zip.generateAsync({ type: 'uint8array' }));
    const rules = first.sheets[0].conditionalFormats?.[0].rules ?? [];
    expect(rules.map((r) => [r.kind, r.priority])).toEqual([['duplicateValues', 2147483647], ['top10', 2147483647]]);
    const again = await exported(asInput(first));
    expect(again.problems).toEqual([]);
    // (what is kept as written is no more than the rule: the element has valid attributes now)
    const bare = (rs: SpreadsheetCfRule[] | undefined) => (rs ?? []).map(({ raw: _raw, ...rest }) => rest);
    expect(bare((await importXlsx(again.bytes)).sheets[0].conditionalFormats?.[0].rules)).toEqual(bare(rules));
  });

  it('writes nothing for a sheet that has none, and the conditionalFormatting elements between mergeCells and the elements after them', async () => {
    const plain = await exported({ sheets: [sheetOf([])] });
    expect(plain.problems).toEqual([]);
    const zip = await JSZip.loadAsync(plain.bytes);
    expect(await zip.file('xl/worksheets/sheet1.xml')?.async('string')).not.toContain('conditionalFormatting');
    const merged = await exported({ sheets: [sheetOf([{ ranges: [A1], rules: [{ kind: 'duplicateValues', priority: 1 }] }], { mergedRanges: [{ startRow: 5, startCol: 5, endRow: 6, endCol: 6 }] })] });
    const xml = (await (await JSZip.loadAsync(merged.bytes)).file('xl/worksheets/sheet1.xml')?.async('string')) as string;
    expect(xml.indexOf('<mergeCells')).toBeLessThan(xml.indexOf('<conditionalFormatting'));
    expect(xml.indexOf('<conditionalFormatting')).toBeLessThan(xml.indexOf('<pageMargins'));
  });

  it('puts the dxfs in the styles part, deduplicated, with the count', async () => {
    const { bytes } = await exported({ sheets: [sheetOf([{ ranges: [A1], rules: RULES }]), { ...sheetOf([{ ranges: [A1], rules: [RULES[0], RULES[1]] }]), name: 'T' }] });
    const styles = (await (await JSZip.loadAsync(bytes)).file('xl/styles.xml')?.async('string')) as string;
    expect(styles).toMatch(/<dxfs count="3">/);
  });

  it('tells the warnings once for the workbook, over all its sheets, starting with the id', async () => {
    const bad = (n: number) => sheetOf([{ ranges: [A1], rules: Array.from({ length: n }, () => ({ kind: 'nope' }) as unknown as SpreadsheetCfRule) }]);
    const { warnings, problems } = await exported({ sheets: [bad(15), { ...bad(15), name: 'T' }] });
    expect(problems).toEqual([]);
    expect(warnings.filter((w) => w.startsWith('xlsx.cf.dropped: '))).toHaveLength(21);
    expect(warnings.filter((w) => w.includes('sheet "T"'))).toHaveLength(5);
    expect(warnings[20]).toBe('xlsx.cf.dropped: 10 more conditional format item(s) were left out (the first 20 are named above).');
  });

  it('writes the link to the Excel 2010 twin only when the kept extension list holds it (a data bar and an icon set of the fixture)', async () => {
    const first = await importXlsx(corpus('cf-x14.xlsx'));
    const { bytes, problems } = await exported(asInput(first));
    expect(problems).toEqual([]);
    const xml = (await (await JSZip.loadAsync(bytes)).file('xl/worksheets/sheet1.xml')?.async('string')) as string;
    expect(xml.match(/<x14:id>/g)).toHaveLength(2);
    // (the same file with its extension list gone: the links are not written)
    const without = await exported({ ...asInput(first), sheets: first.sheets.map((s) => ({ ...s, opaque: { ...s.opaque, fragments: (s.opaque?.fragments ?? []).filter((f) => f.element !== 'extLst') } })) });
    expect(without.problems).toEqual([]);
    expect(((await (await JSZip.loadAsync(without.bytes)).file('xl/worksheets/sheet1.xml')?.async('string')) as string).includes('x14:id')).toBe(false);
  });
});

/**
 * The conditional formats of the sheets with the kept text of a rule the editor models reduced to whether there is one (the writer makes such a rule from what it models, with the extras of that text after the attributes it
 * writes itself, so the order of the attributes in the text may be the writer's: from the second open on it does not change). The text of a rule kept as written only (`opaque`) is compared as it is.
 */
const plain = (sheets: SpreadsheetSheet[]) => sheets.map((s) => (s.conditionalFormats ?? []).map((b) => ({ ...b, rules: b.rules.map((r) => (r.kind === 'opaque' || r.raw === undefined ? r : { ...r, raw: 'kept' })) })));

describe('read(write(read(x))) is read(x)', () => {
  const sameAgain = async (first: Awaited<ReturnType<typeof importXlsx>>): Promise<void> => {
    const { bytes, problems } = await exported(asInput(first));
    expect(problems).toEqual([]);
    const second = await importXlsx(bytes);
    // (the formula of a text rule is the one the editor makes for its text, so the file's own, kept as `raw`, is not written back: the rule is the same without it)
    expect(plain(second.sheets)).toEqual(plain(first.sheets));
    // (and a third time: what the writer wrote does not change)
    const third = await importXlsx((await exported(asInput(second))).bytes);
    expect(third.sheets.map((s) => s.conditionalFormats)).toEqual(second.sheets.map((s) => s.conditionalFormats));
  };

  it.each(['cf-basic.xlsx', 'cf-x14.xlsx'])('%s', async (file) => {
    const first = await importXlsx(corpus(file));
    expect(first.sheets[0].conditionalFormats?.length).toBeGreaterThan(0);
    await sameAgain(first);
  });

  it('a file written here with every kind, and kept rules with namespaces, odd attribute order and a dxf order that changes', async () => {
    // (a top 10 rule with an attribute of the schema that its type does not model: the rule is applied and keeps its element; the attributes are in an order a producer may use)
    const odd = (n: number, dxf: number) => `<cfRule dxfId="${dxf}" priority="${n}" rank="3" equalAverage="1" type="top10"/>`;
    const zip = await JSZip.loadAsync(corpus('cf-basic.xlsx'));
    const sheet = (await zip.file('xl/worksheets/sheet1.xml')?.async('string')) as string;
    const styles = (await zip.file('xl/styles.xml')?.async('string')) as string;
    // the rules use the second differential format first, the first one later
    zip.file('xl/worksheets/sheet1.xml', sheet.replace('</worksheet>', `<conditionalFormatting sqref="G1">${odd(20, 1)}${odd(21, 0)}</conditionalFormatting></worksheet>`));
    zip.file('xl/styles.xml', styles);
    const bytes = await zip.generateAsync({ type: 'uint8array' });
    const first = await importXlsx(bytes);
    expect(first.sheets[0].conditionalFormats?.slice(-1)[0]?.rules.map((r) => r.raw)).toEqual(['<cfRule rank="3" equalAverage="1" type="top10"/>', '<cfRule rank="3" equalAverage="1" type="top10"/>']);
    await sameAgain(first);
    // (written from what the editor models, with the extra attribute after the ones it writes: the text of the element is the writer's from then on)
    const second = await importXlsx((await exported(asInput(first))).bytes);
    expect(second.sheets[0].conditionalFormats?.slice(-1)[0]?.rules.map((r) => r.raw)).toEqual(['<cfRule type="top10" rank="3" equalAverage="1"/>', '<cfRule type="top10" rank="3" equalAverage="1"/>']);
  });
});

describe('every fixture of the corpus and of the e2e files', () => {
  const roots = [resolve(__dirname, '../../../../../fixtures/xlsx'), resolve(__dirname, '../../../../../e2e/fixtures')];
  const files = roots.flatMap((root) => readdirSync(root).filter((f) => /\.xlsx$/.test(f)).map((f) => resolve(root, f)));

  it('has the files', () => {
    expect(files.length).toBeGreaterThan(50);
  });

  it('is written again as a package that passes the validator, and read again with the same conditional formats (the files that cannot be opened at all are the corpus\'s hostile ones)', async () => {
    let withFormats = 0;
    for (const file of files) {
      let first: Awaited<ReturnType<typeof importXlsx>>;
      try {
        first = await importXlsx(new Uint8Array(readFileSync(file)));
      } catch {
        continue;
      }
      const warnings: string[] = [];
      const bytes = await exportXlsx({ ...asInput(first), onWarning: (m) => warnings.push(m) });
      expect([file, await validateXlsxPackage(bytes)]).toEqual([file, []]);
      expect([file, warnings.filter((w) => w.startsWith('xlsx.cf.'))]).toEqual([file, []]);
      const second = await importXlsx(bytes);
      expect([file, plain(second.sheets)]).toEqual([file, plain(first.sheets)]);
      if (first.sheets.some((s) => s.conditionalFormats !== undefined)) withFormats++;
    }
    expect(withFormats).toBeGreaterThanOrEqual(2);
  }, 240_000);
});
