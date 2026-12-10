import type { SpreadsheetCfRule, SpreadsheetSheet } from '@b32nio/spindle-shared/export/xlsx';
import { DEFAULT_IMPORT_LIMITS, type ImportLimits } from '../../common/safe-zip';
import { importXlsx } from '../reader';
import { withoutComments } from '../cf-keep';
import { CF_ICON_SETS, CF_TIME_PERIODS, textRuleFormula } from '../cf-values';
import { DEFAULT_THEME_COLORS } from './colors';
import { DEFAULT_CF_COLORS, cfFormulaTexts, cfRuleFate, cfRuleTexts, parseCfRule, parseSqref } from './conditional-format';
import { readBudget, readSheet } from './sheet';
import { parseStyles } from './styles';
import { detectXlsxLoss } from '../loss';
import { corpus, el, MAIN_NS, REL_NS, relsXml, workbookZip } from './test-support';

type XmlElementLike = ReturnType<typeof el>;

// The conditional formatting of a sheet, as readSheet gives it (CfReader and parseCfRule): every kind, every attribute enumeration, every invalid value, what is kept as written, the dxf, the budgets.

const STYLES = `<dxfs count="3">
  <dxf><font><b/><i/><u val="double"/><strike/><color rgb="FF9C0006"/></font><numFmt numFmtId="164" formatCode="0.0\\ &quot;x&quot;"/><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill><border><left style="thin"><color rgb="FF112233"/></left><top style="none"/><bottom style="dashed"/></border></dxf>
  <dxf><font><b val="0"/><color theme="4" tint="0.5"/></font><fill><patternFill patternType="solid"><fgColor indexed="10"/></patternFill></fill></dxf>
  <dxf><fill><patternFill patternType="darkGrid"><fgColor rgb="FF010203"/><bgColor rgb="FF040506"/></patternFill></fill></dxf>
</dxfs>`;

interface ReadOptions {
  limits?: Partial<ImportLimits>;
  styles?: string;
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
      styles: parseStyles(el(`<styleSheet ${MAIN_NS}>${options.styles ?? STYLES}</styleSheet>`), DEFAULT_THEME_COLORS),
      sharedStrings: [],
      colors: { themeColors: DEFAULT_THEME_COLORS },
      budget,
      warn: (m) => warnings.push(m),
    }
  );
  return { sheet, warnings, loss: budget.loss };
}

const block = (rules: string, sqref = 'A1:A10', attrs = '') => `<conditionalFormatting sqref="${sqref}"${attrs}>${rules}</conditionalFormatting>`;
/** The rules of one block holding `rule`. */
const rulesOf = (rule: string, options?: ReadOptions): SpreadsheetCfRule[] => read(block(rule), options).sheet.conditionalFormats?.[0]?.rules ?? [];
const oneRule = (rule: string, options?: ReadOptions): SpreadsheetCfRule => {
  const rules = rulesOf(rule, options);
  expect(rules).toHaveLength(1);
  return rules[0];
};
/** A rule the file format does not allow is not kept (`xlsx.cf.unsupported`): the rules of its block are what is left (none here). */
const dropped = (rule: string, options?: ReadOptions): void => expect(rulesOf(rule, options)).toEqual([]);
/** A colour scale of four stops: valid by CT_ColorScale (two or more thresholds), not one the editor applies, so it is kept as written. */
const FOUR = `<colorScale>${'<cfvo type="num" val="1"/>'.repeat(4)}${'<color rgb="FF000000"/>'.repeat(4)}</colorScale>`;
const cfvo = (type: string, val?: string) => `<cfvo type="${type}"${val === undefined ? '' : ` val="${val}"`}/>`;

describe('the blocks', () => {
  it('reads the ranges of a block (a list, absolute references, single cells, any order of corners) and its rules, in file order, one entry for each block', () => {
    const { sheet, warnings } = read(
      block('<cfRule type="expression" priority="3"><formula>A1&gt;1</formula></cfRule><cfRule type="duplicateValues" priority="1"/>', 'A1:B2 $D$4 C9:C3\tF1\nG1') + block('<cfRule type="duplicateValues" priority="2"/>', 'Z9')
    );
    expect(warnings).toEqual([]);
    expect(sheet.conditionalFormats).toEqual([
      {
        ranges: [
          { startRow: 0, startCol: 0, endRow: 1, endCol: 1 },
          { startRow: 3, startCol: 3, endRow: 3, endCol: 3 },
          { startRow: 2, startCol: 2, endRow: 8, endCol: 2 },
          { startRow: 0, startCol: 5, endRow: 0, endCol: 5 },
          { startRow: 0, startCol: 6, endRow: 0, endCol: 6 },
        ],
        rules: [
          { kind: 'expression', formula: 'A1>1', priority: 3 },
          { kind: 'duplicateValues', priority: 1 },
        ],
      },
      { ranges: [{ startRow: 8, startCol: 25, endRow: 8, endCol: 25 }], rules: [{ kind: 'duplicateValues', priority: 2 }] },
    ]);
  });

  it('has no conditionalFormats for a sheet without blocks, and keeps the same priority in two blocks as it is', () => {
    expect(read('').sheet.conditionalFormats).toBeUndefined();
    const { sheet } = read(block('<cfRule type="duplicateValues" priority="5"/>') + block('<cfRule type="uniqueValues" priority="5"/>', 'B1'));
    expect(sheet.conditionalFormats?.map((b) => b.rules[0].priority)).toEqual([5, 5]);
  });

  it('reads blocks and rules written with a prefix (the main namespace under any prefix) and with no declaration at all', () => {
    const prefixed = `<x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:conditionalFormatting sqref="A1"><x:cfRule type="cellIs" priority="1" operator="equal"><x:formula>1</x:formula></x:cfRule></x:conditionalFormatting></x:worksheet>`;
    const sheet = readSheet(prefixed, { name: 'S', sheetId: 1, state: 'visible', relId: 'rId1', kind: 'worksheet', part: 'p', rels: [], commentParts: { threadedComments: [] } }, {
      styles: parseStyles(undefined, DEFAULT_THEME_COLORS),
      sharedStrings: [],
      colors: { themeColors: DEFAULT_THEME_COLORS },
      warn: () => {},
    });
    expect(sheet.conditionalFormats?.[0].rules).toEqual([{ kind: 'cellIs', operator: 'equal', formulas: ['1'], priority: 1 }]);
    const bare = `<worksheet><conditionalFormatting sqref="A1"><cfRule type="duplicateValues" priority="1"/></conditionalFormatting></worksheet>`;
    const read2 = readSheet(bare, { name: 'S', sheetId: 1, state: 'visible', relId: 'rId1', kind: 'worksheet', part: 'p', rels: [], commentParts: { threadedComments: [] } }, {
      styles: parseStyles(undefined, DEFAULT_THEME_COLORS),
      sharedStrings: [],
      colors: { themeColors: DEFAULT_THEME_COLORS },
      warn: () => {},
    });
    expect(read2.conditionalFormats).toHaveLength(1);
  });

  it('ignores a block of another namespace, and the x14 form in the sheet extension list (which stays kept as it is)', () => {
    const x14 = 'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"';
    const { sheet } = read(
      `<foo:conditionalFormatting xmlns:foo="urn:foo" sqref="A1"><foo:cfRule type="duplicateValues" priority="1"/></foo:conditionalFormatting>` +
        `<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" ${x14}><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule type="dataBar" id="{E1B1C2D3-0001-4A00-8000-000000000001}"><x14:dataBar/></x14:cfRule><xm:sqref>A2:A6</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>`
    );
    expect(sheet.conditionalFormats).toBeUndefined();
    expect(sheet.details?.extLst).toContain('x14:conditionalFormattings');
  });

  it('leaves out a block with no usable range with one warning, and counts the entries that are not ranges', () => {
    const { sheet, warnings } = read(block('<cfRule type="duplicateValues" priority="1"/>', '') + block('<cfRule type="duplicateValues" priority="2"/>', 'A1:B2:C3 ZZZZ1 A0') + block('<cfRule type="duplicateValues" priority="3"/>', 'A1 oops'));
    expect(sheet.conditionalFormats).toHaveLength(1);
    expect(sheet.conditionalFormats?.[0].rules[0].priority).toBe(3);
    expect(warnings).toEqual([
      'S: 2 conditional format block(s) have no usable range (sqref="..."); their rules were left out.',
      'S: 4 conditional format range(s) are not a range of the sheet (sqref); they were left out.',
      'S: 2 conditional format rule(s) are not valid for the file format (a type it does not define, or a value or an element it does not allow) or are in a block with no range of the sheet; such a rule was not kept (xlsx.cf.unsupported), and a rule the editor applies lost the part of it that is not valid.',
    ]);
    // (a block with no sqref attribute at all)
    expect(read('<conditionalFormatting><cfRule type="duplicateValues" priority="1"/></conditionalFormatting>').sheet.conditionalFormats).toBeUndefined();
  });

  it('keeps the rules of a pivot block as written only (not applied) and says so on the block; pivot="0" is no pivot block', () => {
    const { sheet } = read(block('<cfRule type="top10" priority="1" rank="3"/>', 'A1', ' pivot="1"') + block('<cfRule type="top10" priority="2" rank="3"/>', 'A2', ' pivot="0"') + block('<cfRule type="top10" priority="3" rank="3"/>', 'A3', ' pivot="x"'));
    const [pivot, plain, bad] = sheet.conditionalFormats ?? [];
    expect(pivot.pivot).toBe(true);
    expect(pivot.rules).toEqual([{ kind: 'opaque', priority: 1, raw: '<cfRule type="top10" rank="3"/>' }]);
    expect(plain.pivot).toBeUndefined();
    expect(plain.rules[0]).toEqual({ kind: 'top10', rank: 3, priority: 2 });
    expect(bad.pivot).toBeUndefined();
    expect(bad.rules[0].kind).toBe('top10');
    // (what a rule of a pivot block has of its own is kept: its priority, stop flag and format, when they are valid)
    const own = read(block('<cfRule type="top10" priority="x" rank="3" stopIfTrue="1" dxfId="1"/><cfRule type="top10" priority="8" rank="3" stopIfTrue="no" dxfId="x"/>', 'A1', ' pivot="1"')).sheet.conditionalFormats?.[0].rules;
    expect(own?.map((r) => [r.kind, r.priority, r.stopIfTrue, r.format === undefined ? 'no format' : 'format'])).toEqual([['opaque', 2147483647, true, 'format'], ['opaque', 8, undefined, 'no format']]);
  });

  it('ignores the white space between the elements of a block (pretty-printed files)', () => {
    const { sheet } = read('<conditionalFormatting sqref="A1">\n  <cfRule type="expression" priority="1">\n    <formula>A1&gt;1</formula>\n  </cfRule>\n  \n</conditionalFormatting>\n');
    expect(sheet.conditionalFormats?.[0].rules).toEqual([{ kind: 'expression', formula: 'A1>1', priority: 1 }]);
  });

  it('does not keep the extension list of a block or a foreign element inside it, and says so', () => {
    const { sheet, warnings } = read(block('<cfRule type="duplicateValues" priority="1"/><extLst><ext uri="{x}"><anything/></ext></extLst><foo:thing xmlns:foo="urn:f"/><foo:cfRule xmlns:foo="urn:f" type="duplicateValues" priority="2"/>'));
    expect(sheet.conditionalFormats?.[0].rules).toHaveLength(1);
    expect(warnings).toEqual(['S: 3 extension list(s) or foreign element(s) of conditional format blocks were not kept (xlsx.cf.unsupported).']);
  });
});

describe('sqref', () => {
  it('parses blank-separated ranges, counting the ones that are not ranges and the ones that do not fit', () => {
    expect(parseSqref('  A1   B2:C3\r\nD4 ', 10).ranges).toHaveLength(3);
    expect(parseSqref('', 10)).toEqual({ ranges: [], invalid: 0, leftOut: 0 });
    expect(parseSqref('   ', 10)).toEqual({ ranges: [], invalid: 0, leftOut: 0 });
    expect(parseSqref('A1 x A2 A3 A4', 2)).toMatchObject({ invalid: 1, leftOut: 2 });
    expect(parseSqref('A1 A2', 0)).toMatchObject({ ranges: [], leftOut: 2 });
    // (a block keeps 1,024 at most whatever the budget)
    expect(parseSqref(Array.from({ length: 1030 }, (_, i) => `A${i + 1}`).join(' '), 1e9)).toMatchObject({ leftOut: 6 });
    expect(parseSqref(Array.from({ length: 1030 }, (_, i) => `A${i + 1}`).join(' '), 1e9).ranges).toHaveLength(1024);
  });
});

describe('cellIs and expression', () => {
  it.each([
    ['lessThan', 1],
    ['lessThanOrEqual', 1],
    ['equal', 1],
    ['notEqual', 1],
    ['greaterThanOrEqual', 1],
    ['greaterThan', 1],
    ['between', 2],
    ['notBetween', 2],
  ])('cellIs %s has %d formula(s)', (operator, n) => {
    const formulas = Array.from({ length: n }, (_, i) => `<formula>${i + 7}</formula>`).join('');
    expect(oneRule(`<cfRule type="cellIs" priority="4" operator="${operator}" dxfId="1">${formulas}</cfRule>`)).toEqual({
      kind: 'cellIs',
      operator,
      formulas: Array.from({ length: n }, (_, i) => String(i + 7)),
      priority: 4,
      format: { style: { bold: false, fontColor: '#a2b8e2', backgroundColor: '#ff0000' } },
    });
  });

  it.each([
    ['no operator', '<cfRule type="cellIs" priority="1"><formula>1</formula></cfRule>'],
    ['an operator that is a text rule one', '<cfRule type="cellIs" priority="1" operator="containsText"><formula>1</formula></cfRule>'],
    ['an unknown operator', '<cfRule type="cellIs" priority="1" operator="__proto__"><formula>1</formula></cfRule>'],
    ['no formula', '<cfRule type="cellIs" priority="1" operator="equal"/>'],
    ['two formulas for one operand', '<cfRule type="cellIs" priority="1" operator="equal"><formula>1</formula><formula>2</formula></cfRule>'],
    ['one formula for between', '<cfRule type="cellIs" priority="1" operator="between"><formula>1</formula></cfRule>'],
  ])('is not kept (the file format does not allow it) with %s', (_name, rule) => {
    dropped(rule);
  });

  it.each([
    ['an empty formula', '<cfRule type="cellIs" priority="1" operator="equal"><formula> </formula></cfRule>'],
    ['a formula over 8192 characters', `<cfRule type="cellIs" priority="1" operator="equal"><formula>${'1+'.repeat(4100)}1</formula></cfRule>`],
  ])('is kept as written only with %s (valid for the file format, not one the editor applies)', (_name, rule) => {
    const parsed = oneRule(rule);
    expect(parsed.kind).toBe('opaque');
    expect(parsed.raw).toContain('<cfRule');
  });

  it('reads an expression and the four file types that are only a formula, and keeps the file type', () => {
    expect(oneRule('<cfRule type="expression" priority="2" stopIfTrue="1"><formula>MOD(A1,2)=0</formula></cfRule>')).toEqual({ kind: 'expression', formula: 'MOD(A1,2)=0', priority: 2, stopIfTrue: true });
    for (const fileType of ['containsBlanks', 'notContainsBlanks', 'containsErrors', 'notContainsErrors']) {
      expect(oneRule(`<cfRule type="${fileType}" priority="1"><formula>LEN(TRIM(A1))=0</formula></cfRule>`)).toEqual({ kind: 'expression', formula: 'LEN(TRIM(A1))=0', fileType, priority: 1 });
    }
    dropped('<cfRule type="expression" priority="1"/>');
    dropped('<cfRule type="expression" priority="1"><formula>1</formula><formula>2</formula></cfRule>');
  });

  it('keeps the formula text with its quotes and entities decoded, as a copy of its own', () => {
    const rule = oneRule('<cfRule type="expression" priority="1"><formula>A1=&quot;a&amp;b&quot;</formula></cfRule>');
    expect(rule).toMatchObject({ formula: 'A1="a&b"' });
  });
});

describe('priority, stopIfTrue and dxfId', () => {
  it('reads priorities as xsd:int (a sign allowed, the range of 32 bits), and applies a rule without a usable one as the last of the rules, kept as written', () => {
    expect(oneRule('<cfRule type="duplicateValues" priority="-5"/>').priority).toBe(-5);
    expect(oneRule('<cfRule type="duplicateValues" priority="+7"/>').priority).toBe(7);
    expect(oneRule('<cfRule type="duplicateValues" priority="2147483647"/>').priority).toBe(2147483647);
    for (const priority of ['', 'x', '1.0', '2147483648', '1e3', ' 1', '99999999999']) {
      const rule = oneRule(`<cfRule type="duplicateValues" priority="${priority}"/>`);
      expect(rule).toMatchObject({ kind: 'duplicateValues', priority: 2147483647, raw: '<cfRule type="duplicateValues"/>' });
    }
    expect(oneRule('<cfRule type="duplicateValues"/>')).toMatchObject({ kind: 'duplicateValues', priority: 2147483647 });
    // (a rule the editor does not model has no more than its text, still: a rank of 0)
    expect(oneRule('<cfRule type="top10" rank="0"/>')).toMatchObject({ kind: 'opaque', priority: 2147483647 });
  });

  it('reads stopIfTrue (1 and true; 0 and false are the default and are not kept) and keeps a value that is not a boolean as written', () => {
    expect(oneRule('<cfRule type="duplicateValues" priority="1" stopIfTrue="true"/>').stopIfTrue).toBe(true);
    const off = oneRule('<cfRule type="duplicateValues" priority="1" stopIfTrue="0"/>');
    expect(off.stopIfTrue).toBeUndefined();
    expect(off.raw).toBeUndefined();
    expect(oneRule('<cfRule type="duplicateValues" priority="1" stopIfTrue="false"/>').raw).toBeUndefined();
    const bad = oneRule('<cfRule type="duplicateValues" priority="1" stopIfTrue="yes"/>');
    expect(bad).toMatchObject({ kind: 'duplicateValues', raw: '<cfRule type="duplicateValues"/>' });
    expect(bad.stopIfTrue).toBeUndefined();
  });

  it('keeps the stopIfTrue and the priority of a rule that is only kept as written', () => {
    expect(oneRule(`<cfRule type="colorScale" priority="9" stopIfTrue="1" dxfId="1">${FOUR}</cfRule>`)).toMatchObject({ kind: 'opaque', priority: 9, stopIfTrue: true, format: { style: { bold: false } } });
    dropped('<cfRule type="nonsense" priority="9" stopIfTrue="1" dxfId="1"/>');
    dropped('<cfRule priority="9"/>');
    expect(oneRule('<cfRule type="duplicateValues" priority="1" dxfId="-1"/>')).toMatchObject({ kind: 'duplicateValues', raw: '<cfRule type="duplicateValues"/>' });
  });

  it('gives the rule the format of its dxfId, and warns once for each sheet of rules that name one the file does not have (or one that changes nothing the editor models: no warning)', () => {
    const { sheet, warnings } = read(block('<cfRule type="duplicateValues" priority="1" dxfId="7"/><cfRule type="duplicateValues" priority="2" dxfId="99999999999"/><cfRule type="duplicateValues" priority="3" dxfId="4"/>'), { styles: '<dxfs count="1"><dxf><alignment horizontal="center"/></dxf></dxfs>' });
    expect(sheet.conditionalFormats?.[0].rules.map((r) => r.format)).toEqual([undefined, undefined, undefined]);
    // (the second has an invalid dxfId, which is kept as written and counted too; the first and the third name entries that are not there)
    expect(warnings).toEqual(['S: 3 conditional format rule(s) name a differential format (dxfId) the file does not have; they have no format.']);
    expect(read(block('<cfRule type="duplicateValues" priority="1" dxfId="0"/>'), { styles: '<dxfs count="1"><dxf><alignment horizontal="center"/></dxf></dxfs>' }).warnings).toEqual([]);
  });

  it.each(['-1', '4294967296', 'x', '1.5', ''])('counts a dxfId of "%s" in the warning, in a rule the editor models and in one kept as written only (a pivot block)', (id) => {
    const warned = (xml: string, attrs = ''): string[] => read(block(xml, 'A1', attrs), { styles: '<dxfs count="1"><dxf><font><b/></font></dxf></dxfs>' }).warnings.filter((w) => w.includes('(dxfId)'));
    const one = ['S: 1 conditional format rule(s) name a differential format (dxfId) the file does not have; they have no format.'];
    expect(warned(`<cfRule type="duplicateValues" priority="1" dxfId="${id}"/>`)).toEqual(one);
    expect(warned(`<cfRule type="duplicateValues" priority="1" dxfId="${id}"/>`, ' pivot="1"')).toEqual(one);
  });

  it('reads the format of one dxfId once for all the rules that name it (they share it)', () => {
    const rules = rulesOf('<cfRule type="duplicateValues" priority="1" dxfId="0"/><cfRule type="uniqueValues" priority="2" dxfId="0"/>');
    expect(rules[0].format).toBe(rules[1].format);
  });
});

describe('the differential format (dxf)', () => {
  it('maps the font, number format, fill and borders a dxf sets to the editor\'s flat style (a fill with only a background colour is solid)', () => {
    expect(oneRule('<cfRule type="duplicateValues" priority="1" dxfId="0"/>').format).toEqual({
      style: {
        bold: true,
        italic: true,
        underline: true,
        underlineStyle: 'double',
        strikethrough: true,
        fontColor: '#9c0006',
        backgroundColor: '#ffc7ce',
        border: { left: { style: 'thin', color: '#112233' }, bottom: { style: 'dashed' } },
      },
      numberFormat: { code: '0.0 "x"' },
    });
  });

  it('resolves theme, tint and indexed colours; a solid fill with only a foreground colour shows that colour; "bold off" is kept as false', () => {
    expect(oneRule('<cfRule type="duplicateValues" priority="1" dxfId="1"/>').format).toEqual({ style: { bold: false, fontColor: '#a2b8e2', backgroundColor: '#ff0000' } });
  });

  it('keeps a pattern with its two colours (the pattern ink is black when the dxf names none), a gradient as its first stop, and nothing for a fill of no colour', () => {
    expect(oneRule('<cfRule type="duplicateValues" priority="1" dxfId="2"/>').format).toEqual({ style: { fillPattern: 'darkGrid', patternColor: '#010203', backgroundColor: '#040506' } });
    const styles = `<dxfs count="4">
      <dxf><fill><patternFill patternType="lightUp"/></fill></dxf>
      <dxf><fill><gradientFill><stop position="1"><color rgb="FF0000FF"/></stop><stop position="0"><color rgb="FFFF0000"/></stop></gradientFill></fill></dxf>
      <dxf><fill><patternFill patternType="solid"/></fill></dxf>
      <dxf><font><u/><color auto="1"/></font><border><left style="medium"/></border></dxf></dxfs>`;
    const rules = rulesOf([0, 1, 2, 3].map((i) => `<cfRule type="duplicateValues" priority="${i + 1}" dxfId="${i}"/>`).join(''), { styles });
    expect(rules.map((r) => r.format)).toEqual([{ style: { fillPattern: 'lightUp', patternColor: '#000000' } }, { style: { backgroundColor: '#ff0000' } }, undefined, { style: { underline: true, border: { left: { style: 'medium' } } } }]);
  });

  it('reads nothing of the alignment, protection and font face of a dxf, and no number format with no code or over 255 characters', () => {
    const styles = `<dxfs count="2"><dxf><font><name val="Arial"/><sz val="20"/></font><alignment horizontal="center"/><protection locked="0"/><numFmt numFmtId="170"/></dxf><dxf><numFmt numFmtId="171" formatCode="${'0'.repeat(300)}"/></dxf></dxfs>`;
    const rules = rulesOf('<cfRule type="duplicateValues" priority="1" dxfId="0"/><cfRule type="duplicateValues" priority="2" dxfId="1"/>', { styles });
    expect(rules.map((r) => r.format)).toEqual([undefined, undefined]);
  });

  it('uses the palette of the workbook for an indexed colour', () => {
    const styles = '<dxfs count="1"><dxf><font><color indexed="10"/></font></dxf></dxfs><colors><indexedColors>' + '<rgbColor rgb="FF000000"/>'.repeat(10) + '<rgbColor rgb="FF123456"/></indexedColors></colors>';
    expect(oneRule('<cfRule type="duplicateValues" priority="1" dxfId="0"/>', { styles }).format).toEqual({ style: { fontColor: '#123456' } });
  });
});

describe('top10, aboveAverage, duplicateValues', () => {
  it('reads top10 with its rank, percent and bottom', () => {
    expect(oneRule('<cfRule type="top10" priority="1" rank="3"/>')).toEqual({ kind: 'top10', rank: 3, priority: 1 });
    expect(oneRule('<cfRule type="top10" priority="1" rank="20" percent="1" bottom="true"/>')).toEqual({ kind: 'top10', rank: 20, percent: true, bottom: true, priority: 1 });
    expect(oneRule('<cfRule type="top10" priority="1" rank="20" percent="0" bottom="0"/>')).toEqual({ kind: 'top10', rank: 20, priority: 1 });
    expect(oneRule('<cfRule type="top10" priority="1" rank="4294967295"/>')).toMatchObject({ rank: 4294967295 });
  });

  it.each([' rank="0"'])('keeps a top10 with %j as written, not applied (valid for the file format: rank is an unsigned int)', (rank) => {
    expect(oneRule(`<cfRule type="top10" priority="1"${rank}/>`).kind).toBe('opaque');
  });

  it.each(['', ' rank="-1"', ' rank="x"', ' rank="4294967296"', ' rank="2.5"'])('does not keep a top10 with %j (the file format does not allow it)', (rank) => {
    dropped(`<cfRule type="top10" priority="1"${rank}/>`);
  });

  it('applies a top10 whose flag is not a boolean, and does not keep its element (it is not valid for the file format)', () => {
    const rule = oneRule('<cfRule type="top10" priority="1" rank="3" percent="maybe"/>');
    expect(rule).toMatchObject({ kind: 'top10', rank: 3 });
    expect(rule.raw).toBeUndefined();
  });

  it('reads aboveAverage (the default is above), equalAverage and stdDev', () => {
    expect(oneRule('<cfRule type="aboveAverage" priority="1"/>')).toEqual({ kind: 'aboveAverage', priority: 1 });
    expect(oneRule('<cfRule type="aboveAverage" priority="1" aboveAverage="0" equalAverage="1" stdDev="2"/>')).toEqual({ kind: 'aboveAverage', below: true, equalAverage: true, stdDev: 2, priority: 1 });
    expect(oneRule('<cfRule type="aboveAverage" priority="1" aboveAverage="1" equalAverage="0"/>')).toEqual({ kind: 'aboveAverage', priority: 1 });
    // (the schema's stdDev is an int: 0 and -1 are valid for it and the element is kept; the editor applies a count from 1, so it is not modelled there; the others are not valid and are not kept)
    for (const [stdDev, valid] of [['0', true], ['-1', true], ['x', false], ['2147483648', false]] as const) {
      const rule = oneRule(`<cfRule type="aboveAverage" priority="1" stdDev="${stdDev}"/>`);
      expect(rule).toMatchObject({ kind: 'aboveAverage' });
      expect(rule.raw).toEqual(valid ? `<cfRule type="aboveAverage" stdDev="${stdDev}"/>` : undefined);
    }
    expect(oneRule('<cfRule type="aboveAverage" priority="1" aboveAverage="x"/>').raw).toBeUndefined();
  });

  it('reads duplicateValues and uniqueValues', () => {
    expect(oneRule('<cfRule type="duplicateValues" priority="1"/>')).toEqual({ kind: 'duplicateValues', priority: 1 });
    expect(oneRule('<cfRule type="uniqueValues" priority="1"/>')).toEqual({ kind: 'duplicateValues', unique: true, priority: 1 });
  });
});

describe('text rules', () => {
  it.each([
    ['containsText', 'containsText', 'contains'],
    ['notContainsText', 'notContains', 'notContains'],
    ['beginsWith', 'beginsWith', 'beginsWith'],
    ['endsWith', 'endsWith', 'endsWith'],
  ])('%s: modelled from its text, whatever formula the file gives beside it (the writer makes the formula again from the text, relative to the first cell of the first range)', (type, operator, match) => {
    const text = 'a"b';
    const formula = textRuleFormula(match as 'contains', text, 'C5').replace(/&/g, '&amp;').replace(/</g, '&lt;');
    const element = `<cfRule type="${type}" priority="1" operator="${operator}" text="a&quot;b"><formula>${formula}</formula></cfRule>`;
    for (const tail of ['A1:A10', 'C5:D9']) {
      const { sheet } = read(block(element, tail));
      expect(sheet.conditionalFormats?.[0].rules[0]).toEqual({ kind: 'containsText', match, text, priority: 1 });
    }
  });

  it('writes the formulas the way producers do (doubling a quote), pinned as text', () => {
    expect(textRuleFormula('contains', 'a"b', 'B2')).toBe('NOT(ISERROR(SEARCH("a""b",B2)))');
    expect(textRuleFormula('notContains', 'x', 'B2')).toBe('ISERROR(SEARCH("x",B2))');
    expect(textRuleFormula('beginsWith', 'x', 'B2')).toBe('LEFT(B2,LEN("x"))="x"');
    expect(textRuleFormula('endsWith', 'x', 'B2')).toBe('RIGHT(B2,LEN("x"))="x"');
  });

  it('applies its text whatever its formula is (another one, none or two: the formula is the writer\'s to make again, and a count of formulas the type does not have is not kept); the operator may be absent', () => {
    const other = oneRule('<cfRule type="beginsWith" priority="1" operator="beginsWith" text="a"><formula>LEFT(A1,1)="a"</formula></cfRule>');
    expect(other).toEqual({ kind: 'containsText', match: 'beginsWith', text: 'a', priority: 1 });
    // (a text rule with no formula, or two, is not valid for the file format: the text is applied and the element is not kept)
    expect(oneRule('<cfRule type="beginsWith" priority="1" text="a"/>')).toMatchObject({ kind: 'containsText', match: 'beginsWith' });
    expect(oneRule('<cfRule type="beginsWith" priority="1" text="a"/>').raw).toBeUndefined();
    expect(oneRule('<cfRule type="beginsWith" priority="1" text="a"><formula>1</formula><formula>2</formula></cfRule>').raw).toBeUndefined();
  });

  it.each([
    ['no text', '<cfRule type="containsText" priority="1" operator="containsText"/>'],
    ['an empty text', '<cfRule type="containsText" priority="1" operator="containsText" text=""/>'],
    ['a text over 255 characters', `<cfRule type="containsText" priority="1" operator="containsText" text="${'x'.repeat(256)}"/>`],
    ['a text XML cannot hold', '<cfRule type="containsText" priority="1" operator="containsText" text="a&#1;b"/>'],
    ['another operator', '<cfRule type="containsText" priority="1" operator="endsWith" text="a"/>'],
  ])('does not keep a text rule with %s (it has no formula, which the file format needs)', (_name, rule) => {
    dropped(rule);
  });

  it('accepts a text of exactly 255 characters', () => {
    expect(oneRule(`<cfRule type="containsText" priority="1" text="${'x'.repeat(255)}"/>`)).toMatchObject({ kind: 'containsText' });
  });
});

describe('timePeriod', () => {
  it.each([...CF_TIME_PERIODS])('reads %s (the formula beside it is not kept: the writer makes it again)', (period) => {
    expect(oneRule(`<cfRule type="timePeriod" priority="1" timePeriod="${period}"><formula>FLOOR(A1,1)=TODAY()</formula></cfRule>`)).toEqual({ kind: 'timePeriod', period, priority: 1 });
  });

  it('does not keep a rule with no period, or one outside ST_TimePeriod', () => {
    dropped('<cfRule type="timePeriod" priority="1"/>');
    dropped('<cfRule type="timePeriod" priority="1" timePeriod="constructor"/>');
  });
});

describe('colorScale', () => {
  it('reads two and three stops with theme, indexed and tinted colours resolved', () => {
    expect(oneRule(`<cfRule type="colorScale" priority="1"><colorScale>${cfvo('min')}${cfvo('max')}<color rgb="FFF8696B"/><color theme="4"/></colorScale></cfRule>`)).toEqual({
      kind: 'colorScale',
      stops: [
        { value: { type: 'min' }, color: '#f8696b' },
        { value: { type: 'max' }, color: '#4472c4' },
      ],
      priority: 1,
    });
    const three = oneRule(`<cfRule type="colorScale" priority="1"><colorScale>${cfvo('num', '0')}${cfvo('percentile', ' 50 ')}${cfvo('formula', '$B$1')}<color indexed="2"/><color theme="4" tint="-0.5"/><color rgb="63BE7B"/></colorScale></cfRule>`);
    expect(three).toEqual({
      kind: 'colorScale',
      stops: [
        { value: { type: 'num', value: '0' }, color: '#ff0000' },
        { value: { type: 'percentile', value: '50' }, color: '#203864' },
        { value: { type: 'formula', value: '$B$1' }, color: '#63be7b' },
      ],
      priority: 1,
    });
  });

  it.each([
    ['one stop', `<colorScale>${cfvo('min')}<color rgb="FF000000"/></colorScale>`, false],
    ['four stops', `<colorScale>${cfvo('min')}${cfvo('num', '1')}${cfvo('num', '2')}${cfvo('max')}<color rgb="FF000000"/><color rgb="FF000000"/><color rgb="FF000000"/><color rgb="FF000000"/></colorScale>`, true],
    ['fewer colours than thresholds', `<colorScale>${cfvo('min')}${cfvo('max')}<color rgb="FF000000"/></colorScale>`, false],
    ['an automatic colour', `<colorScale>${cfvo('min')}${cfvo('max')}<color auto="1"/><color rgb="FF000000"/></colorScale>`, true],
    ['a colour that is not one (rgb is eight hexadecimal digits, ST_UnsignedIntHex)', `<colorScale>${cfvo('min')}${cfvo('max')}<color rgb="zz"/><color rgb="FF000000"/></colorScale>`, false],
    ['a threshold of an unknown type', `<colorScale>${cfvo('max-ish')}${cfvo('max')}<color rgb="FF000000"/><color rgb="FF000000"/></colorScale>`, false],
    ['a number threshold with no number', `<colorScale>${cfvo('num')}${cfvo('max')}<color rgb="FF000000"/><color rgb="FF000000"/></colorScale>`, true],
    ['a number threshold that is not a number', `<colorScale>${cfvo('percent', '0x10')}${cfvo('max')}<color rgb="FF000000"/><color rgb="FF000000"/></colorScale>`, true],
    ['a formula threshold with no formula', `<colorScale>${cfvo('formula')}${cfvo('max')}<color rgb="FF000000"/><color rgb="FF000000"/></colorScale>`, true],
    ['a formula threshold that is blank', `<colorScale>${cfvo('formula', '  ')}${cfvo('max')}<color rgb="FF000000"/><color rgb="FF000000"/></colorScale>`, true],
    ['a formula threshold over 8192 characters', `<colorScale>${cfvo('formula', 'A'.repeat(8193))}${cfvo('max')}<color rgb="FF000000"/><color rgb="FF000000"/></colorScale>`, true],
    ['a threshold whose gte is not a boolean', `<colorScale><cfvo type="min" gte="maybe"/>${cfvo('max')}<color rgb="FF000000"/><color rgb="FF000000"/></colorScale>`, false],
    ['no colorScale element', '', false],
  ])('a colour scale with %s: kept as written only when it is valid for the file format (%s)', (_name, scale, valid) => {
    const rule = `<cfRule type="colorScale" priority="1">${scale}</cfRule>`;
    if (valid) expect(oneRule(rule).kind).toBe('opaque');
    else dropped(rule);
  });

  it('keeps a second colorScale element, extra attributes and children of the scale, a threshold with a child or an attribute, and a colour with a child as not valid (the rule is applied from its first, the element is not kept), except a threshold with an extension list', () => {
    const scale = `<colorScale>${cfvo('min')}${cfvo('max')}<color rgb="FF000000"/><color rgb="FF111111"/></colorScale>`;
    // (two colour scales: more than the schema allows)
    dropped(`<cfRule type="colorScale" priority="1">${scale}${scale}</cfRule>`);
    for (const [inner, valid] of [
      [`<colorScale foo="1">${cfvo('min')}${cfvo('max')}<color rgb="FF000000"/><color rgb="FF111111"/></colorScale>`, false],
      [`<colorScale>${cfvo('min')}${cfvo('max')}<color rgb="FF000000"/><color rgb="FF111111"/><other/></colorScale>`, false],
      [`<colorScale><cfvo type="min"><extLst/></cfvo>${cfvo('max')}<color rgb="FF000000"/><color rgb="FF111111"/></colorScale>`, true],
      [`<colorScale><cfvo type="min" foo="1"/>${cfvo('max')}<color rgb="FF000000"/><color rgb="FF111111"/></colorScale>`, false],
      [`<colorScale>${cfvo('min')}${cfvo('max')}<color rgb="FF000000" foo="1"/><color rgb="FF111111"/></colorScale>`, false],
      [`<colorScale>${cfvo('min')}${cfvo('max')}<color rgb="FF000000"><x/></color><color rgb="FF111111"/></colorScale>`, false],
    ] as const) {
      const rule = oneRule(`<cfRule type="colorScale" priority="1">${inner}</cfRule>`);
      expect(rule.kind).toBe('colorScale');
      expect(rule.raw !== undefined).toBe(valid);
    }
  });

  it('keeps the gte of a threshold when it is off (the default, on, is not kept)', () => {
    const rule = oneRule(`<cfRule type="colorScale" priority="1"><colorScale><cfvo type="min" gte="1"/><cfvo type="max" gte="0"/><color rgb="FF000000"/><color rgb="FF111111"/></colorScale></cfRule>`);
    expect(rule).toMatchObject({ stops: [{ value: { type: 'min' } }, { value: { type: 'max', gte: false } }] });
    expect(rule.raw).toBeUndefined();
  });
});

describe('dataBar', () => {
  it('reads the thresholds, the colour, the lengths and showValue', () => {
    expect(oneRule(`<cfRule type="dataBar" priority="1"><dataBar>${cfvo('min')}${cfvo('max')}<color rgb="FF638EC6"/></dataBar></cfRule>`)).toEqual({ kind: 'dataBar', min: { type: 'min' }, max: { type: 'max' }, color: '#638ec6', priority: 1 });
    expect(oneRule(`<cfRule type="dataBar" priority="1"><dataBar minLength="0" maxLength="100" showValue="0">${cfvo('num', '5')}${cfvo('percent', '90')}<color theme="9"/></dataBar></cfRule>`)).toEqual({
      kind: 'dataBar',
      min: { type: 'num', value: '5' },
      max: { type: 'percent', value: '90' },
      color: '#70ad47',
      minLength: 0,
      maxLength: 100,
      showValue: false,
      priority: 1,
    });
    expect(oneRule(`<cfRule type="dataBar" priority="1"><dataBar showValue="true">${cfvo('min')}${cfvo('max')}<color rgb="FF000000"/></dataBar></cfRule>`).raw).toBeUndefined();
  });

  it.each([
    ['one threshold', `<dataBar>${cfvo('min')}<color rgb="FF000000"/></dataBar>`, false],
    ['three thresholds', `<dataBar>${cfvo('min')}${cfvo('num', '1')}${cfvo('max')}<color rgb="FF000000"/></dataBar>`, false],
    ['no colour', `<dataBar>${cfvo('min')}${cfvo('max')}</dataBar>`, false],
    ['two colours', `<dataBar>${cfvo('min')}${cfvo('max')}<color rgb="FF000000"/><color rgb="FF000000"/></dataBar>`, false],
    ['an unreadable colour', `<dataBar>${cfvo('min')}${cfvo('max')}<color/></dataBar>`, true],
    ['an invalid threshold', `<dataBar>${cfvo('what')}${cfvo('max')}<color rgb="FF000000"/></dataBar>`, false],
    ['an invalid second threshold', `<dataBar>${cfvo('min')}${cfvo('what')}<color rgb="FF000000"/></dataBar>`, false],
    ['no dataBar', '', false],
  ])('a data bar with %s: kept as written only when it is valid for the file format (%s)', (_name, bar, valid) => {
    const rule = `<cfRule type="dataBar" priority="1">${bar}</cfRule>`;
    if (valid) expect(oneRule(rule).kind).toBe('opaque');
    else dropped(rule);
  });

  it('applies a data bar whose lengths are over 100 or not numbers, or whose showValue is not a boolean, from the rest; the element is kept only when the file format allows it (a length over 100 is an unsigned int)', () => {
    for (const [attrs, valid] of [[' minLength="101"', true], [' maxLength="x"', false], [' showValue="maybe"', false], [' foo="1"', false]] as const) {
      const rule = oneRule(`<cfRule type="dataBar" priority="1"><dataBar${attrs}>${cfvo('min')}${cfvo('max')}<color rgb="FF000000"/></dataBar></cfRule>`);
      expect(rule).toMatchObject({ kind: 'dataBar', min: { type: 'min' } });
      expect((rule as { minLength?: number }).minLength).toBeUndefined();
      expect(rule.raw !== undefined).toBe(valid);
    }
    const extra = oneRule(`<cfRule type="dataBar" priority="1"><dataBar>${cfvo('min')}${cfvo('max')}<color rgb="FF000000"/><extra/></dataBar></cfRule>`);
    expect(extra.raw).toBeUndefined();
  });
});

describe('iconSet', () => {
  it.each([...CF_ICON_SETS])('reads %s with its %d thresholds', (iconSet, count) => {
    const values = Array.from({ length: count }, (_, i) => cfvo('percent', String(Math.round((i * 100) / count)))).join('');
    const rule = oneRule(`<cfRule type="iconSet" priority="1"><iconSet iconSet="${iconSet}">${values}</iconSet></cfRule>`);
    expect(rule).toMatchObject({ kind: 'iconSet', iconSet });
    expect((rule as { thresholds: unknown[] }).thresholds).toHaveLength(count);
    expect(rule.raw).toBeUndefined();
  });

  it('takes 3TrafficLights1 when the set is not named, and reads showValue, percent, reverse and gte', () => {
    expect(oneRule(`<cfRule type="iconSet" priority="1"><iconSet>${cfvo('percent', '0')}${cfvo('percent', '33')}${cfvo('percent', '67')}</iconSet></cfRule>`)).toMatchObject({ kind: 'iconSet', iconSet: '3TrafficLights1' });
    expect(oneRule(`<cfRule type="iconSet" priority="1"><iconSet iconSet="3Arrows" showValue="0" percent="0" reverse="1"><cfvo type="percent" val="0"/><cfvo type="num" val="5" gte="0"/><cfvo type="formula" val="$A$1"/></iconSet></cfRule>`)).toEqual({
      kind: 'iconSet',
      iconSet: '3Arrows',
      thresholds: [{ type: 'percent', value: '0' }, { type: 'num', value: '5', gte: false }, { type: 'formula', value: '$A$1' }],
      showValue: false,
      percent: false,
      reverse: true,
      priority: 1,
    });
    const defaults = oneRule(`<cfRule type="iconSet" priority="1"><iconSet iconSet="3Arrows" showValue="1" percent="1" reverse="0">${cfvo('min')}${cfvo('num', '1')}${cfvo('max')}</iconSet></cfRule>`);
    expect(defaults.raw).toBeUndefined();
  });

  it.each([
    ['an unknown set (Excel 2010 has more)', `<iconSet iconSet="3Stars">${cfvo('min')}${cfvo('num', '1')}${cfvo('max')}</iconSet>`],
    ['a name from the prototype', `<iconSet iconSet="__proto__">${cfvo('min')}${cfvo('num', '1')}${cfvo('max')}</iconSet>`],
    ['too few thresholds for the set', `<iconSet iconSet="4Arrows">${cfvo('min')}${cfvo('num', '1')}${cfvo('max')}</iconSet>`],
    ['too many thresholds for the set', `<iconSet iconSet="3Arrows">${cfvo('min')}${cfvo('num', '1')}${cfvo('num', '2')}${cfvo('max')}</iconSet>`],
    ['an invalid threshold', `<iconSet iconSet="3Arrows">${cfvo('min')}${cfvo('nope')}${cfvo('max')}</iconSet>`],
    ['no iconSet element', ''],
  ])('does not keep an icon set with %s (the file format does not allow it)', (_name, set) => {
    dropped(`<cfRule type="iconSet" priority="1">${set}</cfRule>`);
  });

  it('applies an icon set with a flag that is not a boolean, an extra attribute or an extra child, and does not keep its element (not valid for the file format)', () => {
    const three = `${cfvo('min')}${cfvo('num', '1')}${cfvo('max')}`;
    for (const [attrs, inner] of [[' showValue="maybe"', ''], [' percent="maybe"', ''], [' reverse="maybe"', ''], [' foo="1"', ''], ['', '<extra/>']]) {
      const rule = oneRule(`<cfRule type="iconSet" priority="1"><iconSet iconSet="3Arrows"${attrs}>${three}${inner}</iconSet></cfRule>`);
      expect(rule.kind).toBe('iconSet');
      expect(rule.raw).toBeUndefined();
    }
  });
});

describe('what is kept as written', () => {
  it('keeps a rule that is valid for the file format and not one the editor models as an opaque rule with its own element, a copy standing alone', () => {
    const rule = oneRule(`<cfRule type="colorScale" priority="2" operator="equal">${FOUR}</cfRule>`);
    expect(rule).toEqual({ kind: 'opaque', priority: 2, raw: `<cfRule type="colorScale" operator="equal">${FOUR}</cfRule>` });
  });

  it('does not keep a rule of an unknown type (or none): a rule the file format does not define cannot be written back (xlsx.cf.unsupported)', () => {
    const { sheet, warnings } = read(block('<cfRule type="somethingNew" priority="2" foo="bar"><formula>1</formula><weird a="1"/></cfRule><cfRule priority="2"/><cfRule type="duplicateValues" priority="3"/>'));
    expect(sheet.conditionalFormats?.[0].rules).toEqual([{ kind: 'duplicateValues', priority: 3 }]);
    expect(warnings).toEqual(['S: 2 conditional format rule(s) are not valid for the file format (a type it does not define, or a value or an element it does not allow) or are in a block with no range of the sheet; such a rule was not kept (xlsx.cf.unsupported), and a rule the editor applies lost the part of it that is not valid.']);
    for (const name of ['__proto__', 'constructor', 'toString']) dropped(`<cfRule type="${name}" priority="2"/>`);
  });

  it('keeps a modelled rule with an attribute of another type or an element the schema allows there as written too (one that is applied); an unknown attribute or child is not valid and is not kept', () => {
    for (const [rule, valid] of [
      ['<cfRule type="duplicateValues" priority="1" rank="3"/>', true],
      ['<cfRule type="duplicateValues" priority="1" foo="bar"/>', false],
      ['<cfRule type="duplicateValues" priority="1"><formula>1</formula></cfRule>', true],
      ['<cfRule type="duplicateValues" priority="1"><x:thing xmlns:x="urn:x"/></cfRule>', false],
      ['<cfRule type="expression" priority="1"><formula>1</formula><colorScale/></cfRule>', false],
    ] as const) {
      const parsed = oneRule(rule);
      expect(parsed.kind).not.toBe('opaque');
      // (the raw text has not the attributes the rule has fields for)
      expect(parsed.raw).toBe(valid ? rule.replace(' priority="1"', '') : undefined);
    }
  });

  it('copies the namespace declarations the rule uses onto it, from the worksheet and from the block, so it stands alone', () => {
    const { sheet } = read(`<conditionalFormatting xmlns:b="urn:block" sqref="A1"><cfRule type="duplicateValues" priority="1"><extLst><ext uri="{x}"><b:note xmlns:z="urn:z" z:a="1"/></ext><ext uri="{y}"><w:thing/></ext></extLst></cfRule></conditionalFormatting>`, { rootAttrs: ' xmlns:w="urn:w" xmlns:unused="urn:unused"' });
    expect(sheet.conditionalFormats?.[0].rules[0].raw).toBe('<cfRule xmlns:b="urn:block" xmlns:w="urn:w" type="duplicateValues"><extLst><ext uri="{x}"><b:note xmlns:z="urn:z" z:a="1"/></ext><ext uri="{y}"><w:thing/></ext></extLst></cfRule>');
  });

  it('models the link to the Excel 2010 twin of a data bar or icon set as extId, not as raw, and keeps any other extension as written', () => {
    const link = (guid: string, uri = '{B025F937-C7B1-47D3-B67F-A62EFF666E3E}', prefix = 'x14') =>
      `<extLst><ext uri="${uri}" xmlns:${prefix}="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><${prefix}:id>${guid}</${prefix}:id></ext></extLst>`;
    const bar = (ext: string) => `<cfRule type="dataBar" priority="1"><dataBar>${cfvo('min')}${cfvo('max')}<color rgb="FF638EC6"/></dataBar>${ext}</cfRule>`;
    const guid = '{E1B1C2D3-0001-4A00-8000-000000000001}';
    const ok = oneRule(bar(link(guid)));
    expect(ok).toMatchObject({ kind: 'dataBar', extId: guid });
    expect(ok.raw).toBeUndefined();
    // (any prefix, the uri in lower case, the GUID with blanks around it)
    expect(oneRule(bar(link(` ${guid.toLowerCase()} `, '{b025f937-c7b1-47d3-b67f-a62eff666e3e}', 'q'))).raw).toBeUndefined();
    expect(oneRule(`<cfRule type="iconSet" priority="1"><iconSet iconSet="3Arrows">${cfvo('min')}${cfvo('num', '1')}${cfvo('max')}</iconSet>${link(guid)}</cfRule>`)).toMatchObject({ kind: 'iconSet', extId: guid });
    // (an extension the editor does not model as the link is kept as written when the schema allows it: an `ext` has a `uri`, one element inside, no text)
    for (const [ext, valid] of [
      [link('{not-a-guid}'), true],
      [link(`${guid}x`), true],
      [link(guid, '{00000000-0000-0000-0000-000000000000}'), true],
      [`<extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" xmlns:y="urn:other"><y:id>${guid}</y:id></ext></extLst>`, true],
      [`<extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" foo="1" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:id>${guid}</x14:id></ext></extLst>`, false],
      [`<extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:id>${guid}</x14:id><x14:more/></ext></extLst>`, false],
      [`<extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:id a="1">${guid}</x14:id></ext></extLst>`, true],
      [`<extLst foo="1"/>`, false],
      [`<extLst><ext uri="{other}"/></extLst>`, false],
    ] as const) {
      const rule = oneRule(bar(ext));
      expect(rule).toMatchObject({ kind: 'dataBar' });
      expect((rule as { extId?: string }).extId).toBeUndefined();
      expect(rule.raw !== undefined).toBe(valid);
    }
    // (a link that is not alone, a second link, a link on another kind of rule)
    const both = oneRule(bar(`<extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:id>${guid}</x14:id></ext><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:id>{E1B1C2D3-0001-4A00-8000-000000000002}</x14:id></ext></extLst>`));
    expect(both).toMatchObject({ extId: guid });
    expect(both.raw).toBeDefined();
    const other = oneRule(`<cfRule type="duplicateValues" priority="1">${link(guid)}</cfRule>`);
    expect(other.kind).toBe('duplicateValues');
    expect(other.raw).toBeDefined();
  });

  it('does not model a rule with more than 64 elements as a tree: it is kept as written only (and the elements past the cap cost nothing)', () => {
    const many = '<extLst>' + '<ext uri="{a}"><e/></ext>'.repeat(40) + '</extLst>';
    const rule = oneRule(`<cfRule type="dataBar" priority="1"><dataBar>${cfvo('min')}${cfvo('max')}<color rgb="FF000000"/></dataBar>${many}</cfRule>`);
    expect(rule.kind).toBe('opaque');
    expect(rule.raw).toContain('<ext uri="{a}"><e/></ext>');
    // (a rule of exactly the cap is read: the rule, the list and 31 extensions of two elements are 64)
    const ext = (n: number): string => `<extLst>${'<ext uri="{a}"><e/></ext>'.repeat(n)}</extLst>`;
    const exact = oneRule(`<cfRule type="duplicateValues" priority="1">${ext(31)}</cfRule>`);
    expect(exact.kind).toBe('duplicateValues');
    const over = oneRule(`<cfRule type="duplicateValues" priority="1">${ext(32)}</cfRule>`);
    expect(over.kind).toBe('opaque');
    // (one that is over the cap and not valid for the file format is not kept either)
    dropped(`<cfRule type="duplicateValues" priority="1"><extLst>${'<ext/>'.repeat(70)}</extLst></cfRule>`);
  });

  it('does not keep the comments inside a kept rule (they carry nothing, and the element is written back without them)', () => {
    const rule = oneRule(`<cfRule type="colorScale" priority="1"><!-- c -->${FOUR}<!-- d --></cfRule>`);
    expect(rule.raw).toBe(`<cfRule type="colorScale">${FOUR}</cfRule>`);
    expect(withoutComments('<a><!-- never closed')).toBe('<a><!-- never closed');
    expect(withoutComments('<a/>')).toBe('<a/>');
  });

  it('does not hold the part alive through what it keeps (the raw text, the formula and the extId are copies of their own)', () => {
    const rule = oneRule('<cfRule type="expression" priority="1" rank="3"><formula>' + 'A1+'.repeat(10) + '1</formula></cfRule>');
    expect(typeof rule.raw).toBe('string');
    expect(rule).toMatchObject({ kind: 'expression' });
  });
});

describe('parseCfRule (the shared reading, as the loss detector uses it)', () => {
  it('reads an element tree with the namespaces as codes, in the default colours', () => {
    const parsed = parseCfRule(el(`<cfRule ${MAIN_NS} type="colorScale" priority="2"><colorScale><cfvo type="min"/><cfvo type="max"/><color theme="5"/><color rgb="FF000000"/></colorScale></cfRule>`), DEFAULT_CF_COLORS);
    expect(parsed).toEqual({
      rule: { kind: 'colorScale', priority: 2, stops: [{ value: { type: 'min' }, color: '#ed7d31' }, { value: { type: 'max' }, color: '#000000' }] },
      raw: false,
    });
    expect(parseCfRule(el(`<cfRule ${MAIN_NS} priority="1" dxfId="3"/>`), DEFAULT_CF_COLORS)).toEqual({ rule: { kind: 'opaque', priority: 1 }, dxfId: 3, raw: true });
  });

  it('does not take a child of another namespace for one of the rule', () => {
    const parsed = parseCfRule(el(`<cfRule ${MAIN_NS} xmlns:z="urn:z" type="expression" priority="1"><z:formula>1</z:formula><formula>2</formula></cfRule>`), DEFAULT_CF_COLORS);
    expect(parsed).toMatchObject({ rule: { kind: 'expression', formula: '2' }, raw: true });
  });
});

describe('the formulas of a rule, and a host that cannot keep some of them (S17)', () => {
  const rule = (xml: string): SpreadsheetCfRule => parseCfRule(el(xml), DEFAULT_CF_COLORS).rule;
  const bar = (max: string): string => `<dataBar><cfvo type="min"/>${max}<color rgb="FF638EC6"/></dataBar>`;

  it('cfFormulaTexts gives the formulas a rule is evaluated from, in order, as the file has them, and none for a kind without', () => {
    expect(cfFormulaTexts(rule(`<cfRule ${MAIN_NS} type="cellIs" operator="between" priority="1"><formula>1</formula><formula>B1+1</formula></cfRule>`))).toEqual(['1', 'B1+1']);
    expect(cfFormulaTexts(rule(`<cfRule ${MAIN_NS} type="expression" priority="1"><formula>A1&gt;1</formula></cfRule>`))).toEqual(['A1>1']);
    expect(cfFormulaTexts(rule(`<cfRule ${MAIN_NS} type="colorScale" priority="1"><colorScale><cfvo type="formula" val="C1"/><cfvo type="num" val="5"/><color rgb="FF000000"/><color rgb="FFFFFFFF"/></colorScale></cfRule>`))).toEqual(['C1']);
    expect(cfFormulaTexts(rule(`<cfRule ${MAIN_NS} type="dataBar" priority="1">${bar('<cfvo type="formula" val="D1"/>')}</cfRule>`))).toEqual(['D1']);
    expect(cfFormulaTexts(rule(`<cfRule ${MAIN_NS} type="iconSet" priority="1"><iconSet iconSet="3Arrows"><cfvo type="percent" val="0"/><cfvo type="formula" val="E1"/><cfvo type="formula" val="F1"/></iconSet></cfRule>`))).toEqual(['E1', 'F1']);
    expect(cfFormulaTexts(rule(`<cfRule ${MAIN_NS} type="top10" priority="1" rank="3"/>`))).toEqual([]);
    expect(cfFormulaTexts(rule(`<cfRule ${MAIN_NS} type="containsText" operator="containsText" text="a" priority="1"><formula>NOT(ISERROR(SEARCH("a",A1)))</formula></cfRule>`))).toEqual([]);
  });

  it('cfRuleFate: a rule with a formula the host cannot keep is kept (not applied), one whose formulas it keeps is applied, and without a host only the rules the reader keeps as written are kept', () => {
    const expr = (f: string): XmlElementLike => el(`<cfRule ${MAIN_NS} type="expression" priority="1"><formula>${f}</formula></cfRule>`);
    const usable = (f: string): boolean => !f.startsWith('BAD');
    expect(cfRuleFate(expr('BAD(A1)'), false, usable)).toBe('kept');
    expect(cfRuleFate(expr('A1&gt;1'), false, usable)).toBe('applied');
    expect(cfRuleFate(expr('BAD(A1)'), false)).toBe('applied');
    // (a formula over the bound the host gives: the host cuts the rule, whatever the rest says)
    expect(cfRuleFate(expr('A1&gt;1'), false, usable, undefined, 3)).toBe('tooLong');
    expect(cfRuleFate(expr('A1&gt;1'), false, usable, undefined, 4)).toBe('applied');
    // (a type the file format does not define cannot be kept, whatever the host says; a pivot block's rule is kept when its element is valid, and is not when it is not)
    expect(cfRuleFate(el(`<cfRule ${MAIN_NS} type="futureKind" priority="1"/>`), false, () => true)).toBe('unsupported');
    expect(cfRuleFate(expr('A1&gt;1'), true, () => true)).toBe('kept');
    expect(cfRuleFate(el(`<cfRule ${MAIN_NS} type="futureKind" priority="1"/>`), true, () => true)).toBe('unsupported');
    // (a rule with more than the editor models: kept when the element is valid, lost when it is not; one that is modelled whole is applied)
    expect(cfRuleFate(el(`<cfRule ${MAIN_NS} type="colorScale" priority="1">${FOUR}</cfRule>`), false)).toBe('kept');
    expect(cfRuleFate(el(`<cfRule ${MAIN_NS} type="top10" priority="1" rank="3" foo="1"/>`), false)).toBe('unsupported');
    expect(cfRuleFate(el(`<cfRule ${MAIN_NS} type="top10" priority="1" rank="3"/>`), false)).toBe('applied');
    // (a rule that is modelled and has more than the editor models, with a host that says which formulas it keeps: applied when it keeps them, kept as written when it does not)
    const extra = (f: string): XmlElementLike => el(`<cfRule ${MAIN_NS} type="expression" priority="1" rank="3"><formula>${f}</formula></cfRule>`);
    expect(cfRuleFate(extra('A1&gt;1'), false, usable)).toBe('applied');
    expect(cfRuleFate(extra('BAD(1)'), false, usable)).toBe('kept');
    expect(cfRuleFate(extra('BAD(1)'), false)).toBe('applied');
    // the formula of a threshold counts
    expect(cfRuleFate(el(`<cfRule ${MAIN_NS} type="dataBar" priority="1">${bar('<cfvo type="formula" val="BAD(1)"/>')}</cfRule>`), false, usable)).toBe('kept');
    expect(cfRuleFate(el(`<cfRule ${MAIN_NS} type="dataBar" priority="1">${bar('<cfvo type="max"/>')}</cfRule>`), false, usable)).toBe('applied');
  });
});

describe('the budgets', () => {
  const dup = (n: number, first = 1) => Array.from({ length: n }, (_, i) => `<cfRule type="duplicateValues" priority="${first + i}"/>`).join('');

  it('keeps the rules up to maxCfRules over the package, leaves the rest out (not built), and counts them in one loss item with one warning', () => {
    const { sheet, warnings, loss } = read(block(dup(3)) + block(dup(3, 4), 'B1'), { limits: { maxCfRules: 4 } });
    expect(sheet.conditionalFormats?.map((b) => b.rules.length)).toEqual([3, 1]);
    expect(warnings).toEqual(['S: conditional format rules past the import limit maxCfRules (4, for the workbook), or in blocks whose ranges were all past maxCfRanges, were left out; the other sheets that lose some are counted in the import report.']);
    expect(loss.items()).toMatchObject([{ id: 'xlsx.package.sizeLimit', label: 'conditional format rule(s) left out', count: 2, where: ['S'], effect: expect.stringMatching(/^lost: .*maxCfRules \(4\).*raise it with the `limits` option/) }]);
    expect(read(block(dup(2)), { limits: { maxCfRules: 0 } }).sheet.conditionalFormats).toBeUndefined();
  });

  it('keeps the ranges up to maxCfRanges over the package (a block counts once however many rules it has), and one block at most 1,024', () => {
    const { sheet, warnings, loss } = read(block(dup(5), 'A1 A2 A3') + block(dup(1, 6), 'B1 B2'), { limits: { maxCfRanges: 4 } });
    expect(sheet.conditionalFormats?.map((b) => b.ranges.length)).toEqual([3, 1]);
    expect(warnings).toEqual(['S: conditional format ranges past the import limit maxCfRanges (1000000, for the workbook) or 1024 in one block were left out; the rules of those blocks apply to fewer cells than the file says.'.replace('1000000', '4')]);
    expect(loss.items()).toMatchObject([{ label: 'conditional format range(s) left out', count: 1 }]);
    const wide = read(block(dup(1), Array.from({ length: 1100 }, (_, i) => `A${i + 1}`).join(' ')));
    expect(wide.sheet.conditionalFormats?.[0].ranges).toHaveLength(1024);
    expect(wide.loss.items()[0]).toMatchObject({ count: 76 });
  });

  it('a block whose ranges are all cut has no usable range and its rules are left out, counted (the rules and the ranges) in the loss report and the warnings', () => {
    const { sheet, warnings, loss } = read(block(dup(1), 'A1') + block(dup(2, 2), 'B1 B2'), { limits: { maxCfRanges: 1 } });
    expect(sheet.conditionalFormats).toHaveLength(1);
    expect(loss.items().map((i) => [i.id, i.label, i.count])).toEqual([
      ['xlsx.package.sizeLimit', 'conditional format rule(s) left out', 2],
      ['xlsx.package.sizeLimit', 'conditional format range(s) left out', 2],
    ]);
    expect(warnings.some((w) => w.includes('maxCfRules')) && warnings.some((w) => w.includes('maxCfRanges'))).toBe(true);
    // (a block with ranges left out and no rule kept still counts them)
    expect(read(block(dup(1), 'A1 A2 A3'), { limits: { maxCfRanges: 2, maxCfRules: 0 } }).loss.items().map((i) => [i.label, i.count])).toEqual([['conditional format rule(s) left out', 1], ['conditional format range(s) left out', 1]]);
  });

  it('gives its warnings to the sheet warning sink the package caps (warnSheet) when it has one', () => {
    const sheetWarnings: string[] = [];
    const other: string[] = [];
    readSheet(
      `<worksheet ${MAIN_NS}><sheetData/>${block('<cfRule type="duplicateValues" priority="1"/>', '')}</worksheet>`,
      { name: 'S', sheetId: 1, state: 'visible', relId: 'rId1', kind: 'worksheet', part: 'p', rels: [], commentParts: { threadedComments: [] } },
      { styles: parseStyles(undefined, DEFAULT_THEME_COLORS), sharedStrings: [], colors: { themeColors: DEFAULT_THEME_COLORS }, warn: (m) => other.push(m), warnSheet: (m) => sheetWarnings.push(m) }
    );
    expect(other).toEqual([]);
    expect(sheetWarnings.length).toBeGreaterThan(0);
  });

  it('keeps raw text up to maxCfRawChars over the package: a modelled rule loses its raw text, a rule that is only raw text is left out, both counted', () => {
    const rawRule = (n: number) => `<cfRule type="top10" priority="${n}" rank="3" operator="equal"/>`;
    const opaque = (n: number) => `<cfRule type="colorScale" priority="${n}">${FOUR}</cfRule>`;
    const length = rawRule(1).length;
    const { sheet, warnings, loss } = read(block(rawRule(1) + rawRule(2) + opaque(3) + dup(1, 4)), { limits: { maxCfRawChars: length + 5 } });
    const rules = sheet.conditionalFormats?.[0].rules ?? [];
    expect(rules.map((r) => [r.kind, r.raw === undefined ? 'no raw' : 'raw'])).toEqual([['top10', 'raw'], ['top10', 'no raw'], ['duplicateValues', 'no raw']]);
    expect(warnings).toEqual([
      `S: the original text of conditional format rules past the import limit maxCfRawChars (${length + 5}, for the workbook) or over 16384 characters was not kept; a rule that only exists as that text was left out.`,
      'S: 1 conditional format rule(s) were left out: kept as written only, and the text is over the bound.',
    ]);
    expect(loss.items()).toMatchObject([{ label: 'conditional format rule(s) not kept as written', count: 2, effect: expect.stringMatching(/^lost: .*maxCfRawChars/) }]);
  });

  it('keeps one rule\'s raw text up to 16,384 characters, and not more (also when the budget would hold it)', () => {
    const fits = `<cfRule type="colorScale" priority="1">${FOUR}<extLst><ext uri="{u}"><a>${'x'.repeat(16_384 - 460)}</a></ext></extLst></cfRule>`;
    expect(fits.length).toBeLessThanOrEqual(16_384);
    expect(oneRule(fits).raw).toBe(fits.replace(' priority="1"', ''));
    const tooBig = `<cfRule type="colorScale" priority="1">${FOUR}<extLst><ext uri="{u}"><a>${'x'.repeat(16_400)}</a></ext></extLst></cfRule>`;
    const { sheet, loss } = read(block(tooBig + '<cfRule type="top10" priority="2" rank="3" operator="equal"/>'));
    expect(sheet.conditionalFormats?.[0].rules.map((r) => r.kind)).toEqual(['top10']);
    expect(loss.has('cfRaw')).toBe(true);
  });

  it('counts a rule as a scanned element: past maxScannedElements the rest of the sheet is not read', () => {
    const { sheet, warnings } = read(block(dup(10)), { limits: { maxScannedElements: 5 } });
    expect(warnings.some((w) => /maxScannedElements/.test(w))).toBe(true);
    expect((sheet.conditionalFormats?.[0].rules.length ?? 0) < 10).toBe(true);
  });

  it('draws the rules of all the sheets of a package on one budget', async () => {
    const bytes = corpus('cf-basic.xlsx');
    const whole = await importXlsx(bytes);
    const count = whole.sheets[0].conditionalFormats?.reduce((n, b) => n + b.rules.length, 0) ?? 0;
    expect(count).toBe(15);
    const cut = await importXlsx(bytes, { limits: { maxCfRules: 4 } });
    expect(cut.sheets[0].conditionalFormats?.reduce((n, b) => n + b.rules.length, 0)).toBe(4);
    expect(cut.limitLoss).toMatchObject([{ id: 'xlsx.package.sizeLimit', label: 'conditional format rule(s) left out', count: 11, where: ['CF'] }]);
    expect(cut.warnings.filter((w) => /maxCfRules/.test(w))).toHaveLength(1);
  });
});

describe('hostile names', () => {
  it('reads attribute names and values that are names of the prototype as what they are', () => {
    const rule = oneRule('<cfRule type="expression" priority="1" __proto__="x" constructor="y" toString="z"><formula>1</formula></cfRule>');
    expect(rule).toMatchObject({ kind: 'expression', formula: '1' });
    // (names the schema does not have are not valid attributes: the rule is applied and its element is not kept)
    expect(rule.raw).toBeUndefined();
    expect(Object.getPrototypeOf(rule)).toBe(Object.prototype);
    expect(({} as Record<string, unknown>).x).toBeUndefined();
    for (const name of ['__proto__', 'constructor', 'toString', 'hasOwnProperty']) {
      dropped(`<cfRule type="cellIs" priority="1" operator="${name}"><formula>1</formula></cfRule>`);
      dropped(`<cfRule type="timePeriod" priority="1" timePeriod="${name}"/>`);
      dropped(`<cfRule type="iconSet" priority="1"><iconSet iconSet="${name}">${cfvo('min')}${cfvo('max')}</iconSet></cfRule>`);
      expect(oneRule(`<cfRule type="top10" priority="1" rank="3" ${name}="1"/>`)).toMatchObject({ kind: 'top10' });
      expect(oneRule(`<cfRule type="top10" priority="1" rank="3" ${name}="1"/>`).raw).toBeUndefined();
      dropped(`<cfRule type="colorScale" priority="1"><colorScale>${cfvo(name)}${cfvo('max')}<color rgb="FF000000"/><color rgb="FF000000"/></colorScale></cfRule>`);
    }
    // the sheet's own name, and a name that is the text of a formula
    const { sheet } = read(block(`<cfRule type="expression" priority="1"><formula>__proto__</formula></cfRule>`));
    expect(sheet.conditionalFormats?.[0].rules[0]).toMatchObject({ formula: '__proto__' });
    expect(Object.keys(sheet.conditionalFormats?.[0] ?? {}).sort()).toEqual(['ranges', 'rules']);
  });

  it('reads blocks in a namespace whose prefix is a name of the prototype', () => {
    const xml = `<__proto__:worksheet xmlns:__proto__="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><__proto__:conditionalFormatting sqref="A1"><__proto__:cfRule type="duplicateValues" priority="1"/></__proto__:conditionalFormatting></__proto__:worksheet>`;
    const sheet = readSheet(xml, { name: 'constructor', sheetId: 1, state: 'visible', relId: 'rId1', kind: 'worksheet', part: 'p', rels: [], commentParts: { threadedComments: [] } }, {
      styles: parseStyles(undefined, DEFAULT_THEME_COLORS),
      sharedStrings: [],
      colors: { themeColors: DEFAULT_THEME_COLORS },
      warn: () => {},
    });
    expect(sheet.conditionalFormats).toHaveLength(1);
  });
});

describe('the fixtures', () => {
  it('reads cf-basic.xlsx: every kind, the formats of its two differential formats, nothing kept as written but the begins-with rule whose formula is the fixture\'s own', async () => {
    const result = await importXlsx(corpus('cf-basic.xlsx'));
    const rules = (result.sheets[0].conditionalFormats ?? []).flatMap((b) => b.rules);
    expect(rules.map((r) => r.kind)).toEqual([
      'cellIs', 'expression', 'top10', 'top10', 'aboveAverage', 'duplicateValues', 'duplicateValues', 'containsText', 'containsText', 'expression', 'expression', 'timePeriod', 'colorScale', 'dataBar', 'iconSet',
    ]);
    expect(rules.filter((r) => r.raw !== undefined).map((r) => r.priority)).toEqual([]);
    expect(rules[0].format).toEqual({ style: { fontColor: '#9c0006', backgroundColor: '#ffc7ce' } });
    expect(rules[1].format).toEqual({ style: { bold: true, fontColor: '#006100', backgroundColor: '#c6efce' } });
    expect(rules[1].stopIfTrue).toBe(true);
    expect(result.warnings).toEqual([]);
  });

  it('reads cf-x14.xlsx: the data bar and the icon set with their links, and the Excel 2010 form stays in the extension list', async () => {
    const result = await importXlsx(corpus('cf-x14.xlsx'));
    const rules = (result.sheets[0].conditionalFormats ?? []).flatMap((b) => b.rules) as SpreadsheetCfRule[];
    expect(rules.map((r) => [r.kind, (r as { extId?: string }).extId, r.raw])).toEqual([
      ['dataBar', '{E1B1C2D3-0001-4A00-8000-000000000001}', undefined],
      ['iconSet', '{E1B1C2D3-0002-4A00-8000-000000000002}', undefined],
    ]);
    expect(result.sheets[0].details?.extLst).toContain('x14:conditionalFormattings');
  });
});

describe('the reader and the loss detector agree on what is kept as written and what is not kept', () => {
  const kept = (sheets: SpreadsheetSheet[]): number => sheets.reduce((n, s) => n + (s.conditionalFormats ?? []).reduce((m, b) => m + b.rules.filter((r) => r.kind === 'opaque').length, 0), 0);
  const item = async (bytes: Uint8Array, id: string): Promise<number> => (await detectXlsxLoss(bytes, { detail: 'full' })).items.find((i) => i.id === id)?.count ?? 0;
  const reported = (bytes: Uint8Array): Promise<number> => item(bytes, 'xlsx.conditionalFormatting');
  /** What the reader says it did not keep (the count in its warning). */
  const notKept = (warnings: readonly string[]): number => Number(/^S: (\d+) conditional format rule\(s\) are not valid/.exec(warnings.find((w) => /are not valid for the file format/.test(w)) ?? '')?.[1] ?? 0);

  it.each(['cf-basic.xlsx', 'cf-x14.xlsx'])('%s', async (file) => {
    const bytes = corpus(file);
    expect(await reported(bytes)).toBe(kept((await importXlsx(bytes)).sheets));
  });

  it('a sheet with a rule of every kind of form: unknown, invalid, pivot, over the element cap, modelled, in blocks the reader keeps and in ones it does not', async () => {
    const bar = '<dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar>';
    const rules = [
      '<cfRule type="futureKind" priority="1"/>',
      '<cfRule type="top10" priority="2" rank="0"/>',
      '<cfRule type="top10" priority="3" rank="2"/>',
      `<cfRule type="dataBar" priority="4">${bar}</cfRule>`,
      `<cfRule type="dataBar" priority="5">${bar}<extLst>${'<ext/>'.repeat(70)}</extLst></cfRule>`,
      `<cfRule type="dataBar" priority="9">${bar}<extLst>${'<ext uri="{a}"><e/></ext>'.repeat(40)}</extLst></cfRule>`,
      `<cfRule type="iconSet" priority="6"><iconSet iconSet="3Stars"><cfvo type="min"/><cfvo type="max"/><cfvo type="max"/></iconSet></cfRule>`,
      '<cfRule type="cellIs" operator="equal" priority="7"><formula>1</formula></cfRule>',
      '<cfRule type="expression" priority="8"/>',
      '<cfRule type="top10" priority="10" rank="3" foo="1"/>',
    ].join('');
    const sheet = `<worksheet ${MAIN_NS}><sheetData/>${block(rules, 'A1')}${block(rules, 'B1', ' pivot="1"')}${block(rules, 'oops')}${block(rules, '')}</worksheet>`;
    const bytes = await workbookZip('<sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets>', [['rId1', 'worksheet', 'worksheets/sheet1.xml']], { 'xl/worksheets/sheet1.xml': sheet, 'xl/worksheets/_rels/sheet1.xml.rels': relsXml([]) });
    const result = await importXlsx(bytes);
    const count = kept(result.sheets);
    // (block A1: rank 0 and the rule over the cap with a valid extension list are kept; block B1, all kept as written: rank 0, rank 2, the two data bars with valid elements and the cellIs)
    expect(count).toBe(2 + 5);
    expect(await reported(bytes)).toBe(count);
    // (not kept: block A1, the unknown type, the over-the-cap one with an invalid list, the unknown set, the expression with no formula, and the top10 with an attribute the schema has not, which is applied and loses it; block B1: the same five, as the pivot block's rules are all kept as written when valid)
    // (and the ten rules of each of the two blocks with no range of the sheet, 'oops' and no sqref: not kept either)
    expect(await item(bytes, 'xlsx.cf.unsupported')).toBe(5 + 5 + 10 + 10);
    expect(notKept(result.warnings)).toBe(5 + 5 + 10 + 10);
  });
});

describe('cfRuleTexts', () => {
  const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  it('gives the text the reader keeps of each rule of each block of the main namespace, in order, and nothing for the blocks of the extension list or another namespace', () => {
    const xml =
      `<worksheet xmlns="${NS}" xmlns:q="urn:q"><sheetData/>` +
      '<conditionalFormatting sqref="A1"><!-- c --><cfRule type="top10" priority="3" rank="1"/><other/><cfRule type="x" priority="1"><q:e/></cfRule></conditionalFormatting>' +
      '<z:conditionalFormatting xmlns:z="urn:z"><z:cfRule/></z:conditionalFormatting>' +
      `<conditionalFormatting sqref="B1"><cfRule type="duplicateValues" priority="2">${'<e/>'.repeat(5000)}</cfRule></conditionalFormatting>` +
      '<extLst><ext><conditionalFormatting><cfRule/></conditionalFormatting></ext></extLst></worksheet>';
    expect(cfRuleTexts(xml)).toEqual([['<cfRule type="top10" rank="1"/>', '<cfRule xmlns:q="urn:q" type="x"><q:e/></cfRule>'], [undefined]]);
    expect(cfRuleTexts('<worksheet/>')).toEqual([]);
  });
});
