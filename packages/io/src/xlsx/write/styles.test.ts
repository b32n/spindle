import type { SpreadsheetCellStyle, SpreadsheetCell, SpreadsheetNumberFormat } from '@b32nio/spindle-shared/export/xlsx';
import { parseXml, type XmlElement } from '../xml';
import { importXlsx } from '../reader';
import { validateXlsxPackage } from '../validate-package';
import { exportXlsx } from '../writer';
import { alignmentXml, borderXml, fillXml, fontXml, MAX_CELL_FORMATS, MAX_DXFS, MAX_FORMAT_CODE, MAX_NUMBER_FORMATS, StyleTable } from './styles';

// `styles.xml` (S14): fonts, fills, borders, number formats and cell formats, each written once; the limits of Excel; the differential formats.

const style = (s: unknown): SpreadsheetCellStyle => s as SpreadsheetCellStyle;
const child = (el: XmlElement | null | undefined, name: string): XmlElement[] => el?.children.filter((c) => c.name === name) ?? [];
const sheet = (table: StyleTable): XmlElement | null => parseXml(table.xml());
const list = (table: StyleTable, group: string): XmlElement[] => child(sheet(table), group)[0]?.children ?? [];

describe('fontXml', () => {
  it('is nothing for a style that sets no font property', () => {
    expect(fontXml({})).toBeUndefined();
    expect(fontXml({ backgroundColor: '#ffffff', wrapText: true })).toBeUndefined();
  });
  it('writes only what is set: a style with only bold is <font><b/></font>', () => {
    expect(fontXml({ bold: true })).toBe('<font><b/></font>');
    expect(fontXml({ italic: true })).toBe('<font><i/></font>');
    expect(fontXml({ strikethrough: true })).toBe('<font><strike/></font>');
    expect(fontXml({ underline: true })).toBe('<font><u/></font>');
    expect(fontXml({ fontSize: 12 })).toBe('<font><sz val="12"/></font>');
    expect(fontXml({ fontColor: '#ff0000' })).toBe('<font><color rgb="FFFF0000"/></font>');
    expect(fontXml({ fontFamily: 'Arial' })).toBe('<font><name val="Arial"/></font>');
  });
  it('says false as an explicit off value, so a cell can switch off what a default turns on', () => {
    expect(fontXml({ bold: false, italic: false, strikethrough: false, underline: false })).toBe('<font><b val="0"/><i val="0"/><strike val="0"/><u val="none"/></font>');
  });
  it('writes the children in the order of the schema (b, i, strike, u, sz, color, name) whatever the order of the keys', () => {
    const xml = fontXml({ fontFamily: 'Arial', fontColor: '#000', fontSize: 9, underline: true, strikethrough: true, italic: true, bold: true });
    expect(xml).toBe('<font><b/><i/><strike/><u/><sz val="9"/><color rgb="FF000000"/><name val="Arial"/></font>');
  });
  it('writes the kinds of underline and ignores a kind that is not one or has no underline', () => {
    for (const kind of ['double', 'singleAccounting', 'doubleAccounting'] as const) expect(fontXml({ underline: true, underlineStyle: kind })).toBe(`<font><u val="${kind}"/></font>`);
    expect(fontXml({ underline: true, underlineStyle: 'wavy' as never })).toBe('<font><u/></font>');
    expect(fontXml({ underline: true, underlineStyle: 5 as never })).toBe('<font><u/></font>');
    expect(fontXml({ underline: false, underlineStyle: 'double' })).toBe('<font><u val="none"/></font>');
    expect(fontXml({ underlineStyle: 'double' })).toBeUndefined();
  });
  it('takes a font size from 1 to 409 (a fraction too) and nothing else', () => {
    expect(fontXml({ fontSize: 1 })).toBe('<font><sz val="1"/></font>');
    expect(fontXml({ fontSize: 409 })).toBe('<font><sz val="409"/></font>');
    expect(fontXml({ fontSize: 10.5 })).toBe('<font><sz val="10.5"/></font>');
    for (const fontSize of [0, 0.99, 409.01, 410, -5, NaN, Infinity, -Infinity, '11', null, {}, true]) expect(fontXml(style({ fontSize }))).toBeUndefined();
  });
  it('writes a colour as ARGB from #rgb, #rrggbb and #aarrggbb (also without the #), and nothing for text that is not a colour', () => {
    expect(fontXml({ fontColor: '#abc' })).toContain('rgb="FFAABBCC"');
    expect(fontXml({ fontColor: '#a1b2c3' })).toContain('rgb="FFA1B2C3"');
    expect(fontXml({ fontColor: '#80a1b2c3' })).toContain('rgb="80A1B2C3"');
    expect(fontXml({ fontColor: 'a1b2c3' })).toContain('rgb="FFA1B2C3"');
    for (const fontColor of ['', 'red', '#ggg', '#12345', '#1234567', '#123456789', 'rgb(1,2,3)', ' #fff', '#fff ', 5, null, {}, ['#fff']]) expect(fontXml(style({ fontColor }))).toBeUndefined();
  });
  it('writes a font name of 1 to 31 characters XML can hold, escaped, and no name for any other', () => {
    expect(fontXml({ fontFamily: 'a'.repeat(31) })).toBe(`<font><name val="${'a'.repeat(31)}"/></font>`);
    expect(fontXml({ fontFamily: 'A & "B" <C>' })).toBe('<font><name val="A &amp; &quot;B&quot; &lt;C&gt;"/></font>');
    for (const fontFamily of ['', 'a'.repeat(32), 'a\u0001', 'a\uD800', 'a\uFFFF', 5, null, {}]) expect(fontXml(style({ fontFamily }))).toBeUndefined();
  });
  it('writes no property for a value that is not what it says (a string for a boolean, 1 for true)', () => {
    expect(fontXml(style({ bold: 'true', italic: 1, strikethrough: null, underline: 'yes' }))).toBeUndefined();
  });
});

describe('fillXml', () => {
  it('is nothing without a pattern with a colour or a background', () => {
    expect(fillXml({})).toBeUndefined();
    expect(fillXml({ fillPattern: 'darkGray' })).toBeUndefined();
    expect(fillXml({ patternColor: '#ff0000' })).toBeUndefined();
    expect(fillXml({ fillPattern: 'solid', backgroundColor: 'nope' })).toBeUndefined();
  });
  it('writes a background as a solid fill with the automatic background colour', () => {
    expect(fillXml({ backgroundColor: '#ff0000' })).toBe('<fill><patternFill patternType="solid"><fgColor rgb="FFFF0000"/><bgColor indexed="64"/></patternFill></fill>');
    expect(fillXml({ backgroundColor: '#f00' })).toContain('rgb="FFFF0000"');
  });
  it('writes a pattern with its colour (the foreground) and the background behind it', () => {
    expect(fillXml({ fillPattern: 'lightGrid', patternColor: '#00ff00', backgroundColor: '#0000ff' })).toBe('<fill><patternFill patternType="lightGrid"><fgColor rgb="FF00FF00"/><bgColor rgb="FF0000FF"/></patternFill></fill>');
    expect(fillXml({ fillPattern: 'gray125', patternColor: '#00ff00' })).toBe('<fill><patternFill patternType="gray125"><fgColor rgb="FF00FF00"/></patternFill></fill>');
  });
  it('knows each of the 19 pattern names and falls back to the solid background for one it does not know', () => {
    const patterns = ['none', 'solid', 'mediumGray', 'darkGray', 'lightGray', 'darkHorizontal', 'darkVertical', 'darkDown', 'darkUp', 'darkGrid', 'darkTrellis', 'lightHorizontal', 'lightVertical', 'lightDown', 'lightUp', 'lightGrid', 'lightTrellis', 'gray125', 'gray0625'];
    for (const p of patterns) expect(fillXml({ fillPattern: p, patternColor: '#000' })).toContain(`patternType="${p}"`);
    for (const p of ['wavy', '', 'SOLID', '__proto__', 'constructor', 5, null]) expect(fillXml(style({ fillPattern: p, patternColor: '#000', backgroundColor: '#fff' }))).toContain('patternType="solid"');
    expect(fillXml(style({ fillPattern: 'wavy', patternColor: '#000' }))).toBeUndefined();
  });
  it('ignores a background that is not a colour but keeps the pattern', () => {
    expect(fillXml(style({ fillPattern: 'darkUp', patternColor: '#000', backgroundColor: 'nope' }))).toBe('<fill><patternFill patternType="darkUp"><fgColor rgb="FF000000"/></patternFill></fill>');
  });
});

describe('borderXml', () => {
  it('is nothing for no border, and for a border that is not an object', () => {
    expect(borderXml({})).toBeUndefined();
    for (const border of [null, 'thin', 5, true]) expect(borderXml(style({ border }))).toBeUndefined();
  });
  it('writes the sides in the order left, right, top, bottom, diagonal, empty for a side not set', () => {
    expect(borderXml({ border: {} })).toBe('<border><left/><right/><top/><bottom/><diagonal/></border>');
    expect(borderXml({ border: { bottom: { style: 'thin' }, top: { style: 'double', color: '#ff0000' }, left: { style: 'hair' }, right: { style: 'thick' } } })).toBe(
      '<border><left style="hair"/><right style="thick"/><top style="double"><color rgb="FFFF0000"/></top><bottom style="thin"/><diagonal/></border>'
    );
  });
  it('knows the thirteen line styles and writes thin for a style that is not one', () => {
    for (const s of ['thin', 'hair', 'dotted', 'dashed', 'dashDot', 'dashDotDot', 'double', 'medium', 'mediumDashed', 'mediumDashDot', 'mediumDashDotDot', 'slantDashDot', 'thick']) {
      expect(borderXml({ border: { top: { style: s as never } } })).toContain(`<top style="${s}"/>`);
    }
    for (const s of ['none', 'wavy', '', 5, undefined, null, '__proto__']) expect(borderXml({ border: { top: { style: s as never } } })).toContain('<top style="thin"/>');
  });
  it('writes a side that is not an object as an empty one, and a colour that is not one as none', () => {
    expect(borderXml(style({ border: { left: null, right: 'thin', top: 5, bottom: { style: 'thin', color: 'nope' } } }))).toBe('<border><left/><right/><top/><bottom style="thin"/><diagonal/></border>');
    expect(borderXml(style({ border: { left: { style: 'thin', color: 5 } } }))).toContain('<left style="thin"/>');
  });
});

describe('alignmentXml', () => {
  it('is nothing when the style sets no alignment', () => {
    expect(alignmentXml({})).toBeUndefined();
    expect(alignmentXml({ bold: true })).toBeUndefined();
    expect(alignmentXml(style({ horizontalAlign: 'justify', verticalAlign: 'baseline', wrapText: 'yes', indent: '1', textRotation: '5', shrinkToFit: false }))).toBeUndefined();
  });
  it('writes each property, vertical middle as center, and booleans as 1 and 0', () => {
    expect(alignmentXml({ horizontalAlign: 'left' })).toBe('<alignment horizontal="left"/>');
    expect(alignmentXml({ horizontalAlign: 'center' })).toBe('<alignment horizontal="center"/>');
    expect(alignmentXml({ horizontalAlign: 'right' })).toBe('<alignment horizontal="right"/>');
    expect(alignmentXml({ verticalAlign: 'top' })).toBe('<alignment vertical="top"/>');
    expect(alignmentXml({ verticalAlign: 'middle' })).toBe('<alignment vertical="center"/>');
    expect(alignmentXml({ verticalAlign: 'bottom' })).toBe('<alignment vertical="bottom"/>');
    expect(alignmentXml({ wrapText: true })).toBe('<alignment wrapText="1"/>');
    expect(alignmentXml({ wrapText: false })).toBe('<alignment wrapText="0"/>');
    expect(alignmentXml({ shrinkToFit: true })).toBe('<alignment shrinkToFit="1"/>');
  });
  it('writes the attributes in a fixed order (horizontal, vertical, textRotation, wrapText, indent, shrinkToFit)', () => {
    expect(alignmentXml({ shrinkToFit: true, indent: 2, wrapText: true, textRotation: 45, verticalAlign: 'middle', horizontalAlign: 'right' })).toBe(
      '<alignment horizontal="right" vertical="center" textRotation="45" wrapText="1" indent="2" shrinkToFit="1"/>'
    );
  });
  it('writes a negative rotation the way the file counts it: 90 minus the rotation (-1 is 91, -90 is 180)', () => {
    expect(alignmentXml({ textRotation: -1 })).toBe('<alignment textRotation="91"/>');
    expect(alignmentXml({ textRotation: -30 })).toBe('<alignment textRotation="120"/>');
    expect(alignmentXml({ textRotation: -90 })).toBe('<alignment textRotation="180"/>');
    expect(alignmentXml({ textRotation: 0 })).toBe('<alignment textRotation="0"/>');
    expect(alignmentXml({ textRotation: 90 })).toBe('<alignment textRotation="90"/>');
  });
  it('clamps a rotation to -90..90, rounds a fraction, and writes none for a number that is not finite', () => {
    expect(alignmentXml({ textRotation: 500 })).toBe('<alignment textRotation="90"/>');
    expect(alignmentXml({ textRotation: -500 })).toBe('<alignment textRotation="180"/>');
    expect(alignmentXml({ textRotation: 44.6 })).toBe('<alignment textRotation="45"/>');
    expect(alignmentXml({ textRotation: -0.4 })).toBe('<alignment textRotation="0"/>');
    for (const textRotation of [NaN, Infinity, -Infinity]) expect(alignmentXml({ textRotation })).toBeUndefined();
  });
  it('clamps an indent to a whole number from 0 to 250 and writes 0 for a number that is not finite', () => {
    expect(alignmentXml({ indent: 3.9 })).toBe('<alignment indent="3"/>');
    expect(alignmentXml({ indent: 250 })).toBe('<alignment indent="250"/>');
    expect(alignmentXml({ indent: 1e9 })).toBe('<alignment indent="250"/>');
    expect(alignmentXml({ indent: -4 })).toBe('<alignment indent="0"/>');
    expect(alignmentXml({ indent: NaN })).toBe('<alignment indent="0"/>');
    expect(alignmentXml({ indent: Infinity })).toBe('<alignment indent="0"/>');
  });
  it('knows no alignment by a key that is on Object.prototype', () => {
    for (const k of ['__proto__', 'constructor', 'toString', 'hasOwnProperty']) {
      expect(alignmentXml(style({ horizontalAlign: k, verticalAlign: k }))).toBeUndefined();
    }
  });
});

describe('StyleTable.numberFormatId', () => {
  it('is 0 (General) for no format, an empty or missing code, or something that is not a format', () => {
    const t = new StyleTable();
    for (const f of [undefined, null, {}, { code: '' }, { code: 5 }, { code: null }, 'x', 5, []]) expect(t.numberFormatId(f as never)).toBe(0);
    expect(t.numberFormatId({ code: 'General' })).toBe(0);
  });
  it('gives the built-in id for a built-in code and writes no numFmt for it', () => {
    const t = new StyleTable();
    const builtin: Array<[string, number]> = [['0', 1], ['0.00', 2], ['#,##0', 3], ['#,##0.00', 4], ['0%', 9], ['0.00%', 10], ['0.00E+00', 11], ['# ?/?', 12], ['# ??/??', 13], ['#,##0_);(#,##0)', 37], ['#,##0_);[Red](#,##0)', 38], ['#,##0.00_);(#,##0.00)', 39], ['#,##0.00_);[Red](#,##0.00)', 40], ['mm:ss', 45], ['[h]:mm:ss', 46], ['##0.0E+0', 48], ['@', 49]];
    for (const [code, id] of builtin) expect(t.numberFormatId({ code })).toBe(id);
    expect(t.xml()).not.toContain('numFmts');
  });
  it('writes dates and times as custom codes (the built-in ids 14 to 22 depend on the locale)', () => {
    const t = new StyleTable();
    expect(t.numberFormatId({ code: 'm/d/yyyy' })).toBe(164);
    expect(t.numberFormatId({ code: 'h:mm' })).toBe(165);
  });
  it('gives custom ids from 164, in the order first met, and the same id for the same code', () => {
    const t = new StyleTable();
    expect(t.numberFormatId({ code: '0.0' })).toBe(164);
    expect(t.numberFormatId({ code: '0.000' })).toBe(165);
    expect(t.numberFormatId({ code: '0.0' })).toBe(164);
    expect(t.numberFormatId({ code: '0.0000' })).toBe(166);
    expect(list(t, 'numFmts').map((n) => n.attrs)).toEqual([
      { numFmtId: '164', formatCode: '0.0' },
      { numFmtId: '165', formatCode: '0.000' },
      { numFmtId: '166', formatCode: '0.0000' },
    ]);
    expect(child(sheet(t), 'numFmts')[0].attrs.count).toBe('3');
  });
  it('escapes a code (quotes, ampersands, angle brackets) and the parser gives it back', () => {
    const t = new StyleTable();
    const code = '"$"#,##0.00 "a&b" <x>\t';
    t.numberFormatId({ code });
    expect(list(t, 'numFmts')[0].attrs.formatCode).toBe(code);
  });
  it('is case sensitive: codes that differ by case are different formats', () => {
    const t = new StyleTable();
    expect(t.numberFormatId({ code: 'yyyy' })).not.toBe(t.numberFormatId({ code: 'YYYY' }));
  });
  it('writes a code of 255 characters and none of 256 (that cannot be written: not counted as lost)', () => {
    const t = new StyleTable();
    expect(MAX_FORMAT_CODE).toBe(255);
    expect(t.numberFormatId({ code: '0'.repeat(255) + '.' })).toBeUndefined();
    expect(t.numberFormatId({ code: `"${'a'.repeat(253)}"` })).toBe(164);
    expect(t.numberFormatId({ code: 'x'.repeat(256) })).toBeUndefined();
    expect(t.lost).toEqual({ numberFormats: 0, cellFormats: 0, dxfs: 0 });
  });
  it('leaves out a code XML cannot hold', () => {
    const t = new StyleTable();
    for (const code of ['0\u0001', '0\uD800', '0\uFFFF', '\u0000']) expect(t.numberFormatId({ code })).toBeUndefined();
    expect(t.formatCount).toBe(1);
    expect(t.numberFormatId({ code: '0\t0' })).toBe(164);
  });
  it('keeps at most 200 custom formats: the 201st is not written and is counted, each time it is asked for; the 200 stay', () => {
    const t = new StyleTable();
    expect(MAX_NUMBER_FORMATS).toBe(200);
    for (let i = 0; i < 200; i++) expect(t.numberFormatId({ code: `0.${'0'.repeat(i % 50)}"${i}"` })).toBe(164 + i);
    expect(t.lost.numberFormats).toBe(0);
    expect(t.numberFormatId({ code: '"one too many"' })).toBeUndefined();
    expect(t.numberFormatId({ code: '"one too many"' })).toBeUndefined();
    expect(t.numberFormatId({ code: '"another"' })).toBeUndefined();
    expect(t.lost.numberFormats).toBe(3);
    // a code that is already there still has its id, and a built-in one is not a custom format
    expect(t.numberFormatId({ code: `0.${'0'.repeat(7)}"7"` })).toBe(171);
    expect(t.numberFormatId({ code: '0.00' })).toBe(2);
    expect(t.lost.numberFormats).toBe(3);
    expect(list(t, 'numFmts')).toHaveLength(200);
    expect(list(t, 'numFmts')[199].attrs.numFmtId).toBe('363');
  });
});

describe('StyleTable.format', () => {
  it('is 0, the default format, for no style and no number format, an empty style, and a style that sets nothing it knows', () => {
    const t = new StyleTable();
    expect(t.format(undefined, undefined)).toBe(0);
    expect(t.format({}, undefined)).toBe(0);
    expect(t.format({}, { code: 'General' })).toBe(0);
    expect(t.format({}, { code: '' })).toBe(0);
    expect(t.format(style({ bold: 'yes', fontColor: 'red', fillPattern: 'wavy', textRotation: NaN }), undefined)).toBe(0);
    expect(t.format(style(null), undefined)).toBe(0);
    expect(t.format(style('bold'), undefined)).toBe(0);
    expect(t.format(style(5), undefined)).toBe(0);
    expect(t.formatCount).toBe(1);
  });
  it('gives the next index to a new look and the same index to the same look, whatever the object', () => {
    const t = new StyleTable();
    const a = t.format({ bold: true }, undefined);
    const b = t.format({ italic: true }, undefined);
    expect([a, b]).toEqual([1, 2]);
    expect(t.format({ bold: true }, undefined)).toBe(1);
    expect(t.format({ italic: true }, undefined)).toBe(2);
    expect(t.format({ bold: true, wrapText: undefined as never }, undefined)).toBe(1);
    expect(t.formatCount).toBe(3);
  });
  it('looks one style object up by identity, and by the number format with it', () => {
    const t = new StyleTable();
    const s = { bold: true };
    const plain = t.format(s, undefined);
    const money = t.format(s, { code: '0.00' });
    const other = t.format(s, { code: '0.000' });
    expect(new Set([plain, money, other]).size).toBe(3);
    expect(t.format(s, undefined)).toBe(plain);
    expect(t.format(s, { code: '0.00' })).toBe(money);
    expect(t.format(s, { code: '0.000' })).toBe(other);
    expect(t.format(s, { code: '0.00' } as SpreadsheetNumberFormat)).toBe(money);
    expect(t.formatCount).toBe(4);
  });
  it('gives a number format alone a format of its own, and the same one for the same code', () => {
    const t = new StyleTable();
    expect(t.format(undefined, { code: '0.0' })).toBe(1);
    expect(t.format(undefined, { code: '0.0' })).toBe(1);
    expect(t.format({}, { code: '0.0' })).toBe(1);
    expect(t.format(undefined, { code: '0.00' })).toBe(2);
    expect(t.format(undefined, { code: '0.0' })).toBe(1);
  });
  it('writes the xf with its ids and the apply flags for exactly what it sets, and the alignment inside', () => {
    const t = new StyleTable();
    t.format({ bold: true, backgroundColor: '#fff', border: { top: { style: 'thin' } }, horizontalAlign: 'center' }, { code: '0.0' });
    t.format({ wrapText: true }, undefined);
    t.format(undefined, { code: '0%' });
    const xfs = list(t, 'cellXfs');
    expect(xfs).toHaveLength(4);
    expect(xfs[0].attrs).toEqual({ numFmtId: '0', fontId: '0', fillId: '0', borderId: '0', xfId: '0' });
    expect(xfs[1].attrs).toEqual({ numFmtId: '164', fontId: '1', fillId: '2', borderId: '1', xfId: '0', applyNumberFormat: '1', applyFont: '1', applyFill: '1', applyBorder: '1', applyAlignment: '1' });
    expect(xfs[1].children[0]).toMatchObject({ name: 'alignment', attrs: { horizontal: 'center' } });
    expect(xfs[2].attrs).toEqual({ numFmtId: '0', fontId: '0', fillId: '0', borderId: '0', xfId: '0', applyAlignment: '1' });
    expect(xfs[3].attrs).toEqual({ numFmtId: '9', fontId: '0', fillId: '0', borderId: '0', xfId: '0', applyNumberFormat: '1' });
  });
  it('writes a font, a fill and a border once for all the formats that use them (dedupe)', () => {
    const t = new StyleTable();
    const red = { fontColor: '#ff0000' };
    t.format({ ...red, bold: true }, undefined);
    t.format({ bold: true }, undefined);
    t.format({ bold: true, fontColor: '#ff0000' }, undefined);
    t.format({ bold: true, backgroundColor: '#00ff00' }, undefined);
    t.format({ italic: true, backgroundColor: '#00ff00' }, undefined);
    t.format({ italic: true, backgroundColor: '#00ff00', border: { top: { style: 'thin' } } }, undefined);
    t.format({ wrapText: true, border: { top: { style: 'thin' } } }, undefined);
    t.format({ wrapText: true, border: {} }, undefined);
    t.format({ horizontalAlign: 'left', border: {} }, undefined);
    expect(t.formatCount).toBe(1 + 8);
    // the default font, then: red+bold, bold, bold+green fill uses font `bold`, italic
    expect(list(t, 'fonts').map((f) => f.children.map((c) => c.name).join(','))).toEqual(['sz,name,family', 'b,color', 'b', 'i']);
    // two fills every file starts with, then the green one
    expect(list(t, 'fills')).toHaveLength(3);
    // the empty border is the default one (id 0), and the thin top one is the only other
    expect(list(t, 'borders')).toHaveLength(2);
    expect(list(t, 'borders')[1].children[2].attrs.style).toBe('thin');
    const ids = list(t, 'cellXfs').map((x) => [x.attrs.fontId, x.attrs.fillId, x.attrs.borderId].join('/'));
    expect(ids).toEqual(['0/0/0', '1/0/0', '2/0/0', '2/2/0', '3/2/0', '3/2/1', '0/0/1', '0/0/0', '0/0/0']);
    expect(new Set(list(t, 'cellXfs').map((x) => JSON.stringify([x.attrs, x.children.map((c) => c.attrs)]))).size).toBe(9);
  });
  it('has a default font, two default fills (none, gray125) and one default border before anything of the cells', () => {
    const t = new StyleTable();
    expect(list(t, 'fonts')).toHaveLength(1);
    expect(list(t, 'fills').map((f) => child(f, 'patternFill')[0].attrs.patternType)).toEqual(['none', 'gray125']);
    expect(list(t, 'borders')).toHaveLength(1);
    expect(list(t, 'cellXfs')).toHaveLength(1);
    expect(list(t, 'cellStyleXfs')).toHaveLength(1);
    expect(list(t, 'cellStyles')[0].attrs).toEqual({ name: 'Normal', xfId: '0', builtinId: '0' });
  });
  it('keeps a style object that is changed after it was seen at the format it had (the model is a snapshot)', () => {
    const t = new StyleTable();
    const s: SpreadsheetCellStyle = { bold: true };
    const first = t.format(s, undefined);
    s.italic = true;
    expect(t.format(s, undefined)).toBe(first);
  });
  it('treats style objects with hostile keys as styles', () => {
    const t = new StyleTable();
    const hostile = JSON.parse('{"__proto__":{"bold":true},"constructor":1,"toString":2,"bold":true}');
    expect(t.format(hostile, undefined)).toBe(1);
    expect(t.format(Object.create({ bold: true }), undefined)).toBe(1);
  });
  it('writes at most 64,000 cell formats: the next distinct look has the default format and is counted; a look already there keeps its index', () => {
    const t = new StyleTable();
    expect(MAX_CELL_FORMATS).toBe(64_000);
    let lastIndex = 0;
    for (let i = 0; i < 63_999; i++) lastIndex = t.format({ fontSize: 1 + i / 1000 }, undefined);
    expect(lastIndex).toBe(63_999);
    expect(t.formatCount).toBe(64_000);
    expect(t.lost.cellFormats).toBe(0);
    const over = { fontSize: 200 };
    expect(t.format(over, undefined)).toBe(0);
    expect(t.format(over, undefined)).toBe(0);
    expect(t.format({ fontSize: 201 }, undefined)).toBe(0);
    expect(t.format({ fontSize: 1 + 5 / 1000 }, undefined)).toBe(6);
    expect(t.format({ fontSize: 1 }, undefined)).toBe(1);
    expect(t.formatCount).toBe(64_000);
    expect(t.lost.cellFormats).toBe(2);
    expect(list(t, 'cellXfs')).toHaveLength(64_000);
    expect(child(sheet(t), 'cellXfs')[0].attrs.count).toBe('64000');
  });
  it('counts a number format over the 200 as lost, and the cell has the look without it', () => {
    const t = new StyleTable();
    for (let i = 0; i < 200; i++) t.format({ bold: true }, { code: `0"${i}"` });
    expect(t.lost.numberFormats).toBe(0);
    const index = t.format({ bold: true }, { code: '0"over"' });
    expect(t.lost.numberFormats).toBe(1);
    // the look without a number format: the xf of `bold` alone
    expect(list(t, 'cellXfs')[index].attrs).toMatchObject({ numFmtId: '0', applyFont: '1' });
    expect(index).toBe(201);
    // a cell with only the lost number format has the default format
    expect(t.format(undefined, { code: '0"over again"' })).toBe(0);
    expect(t.lost.numberFormats).toBe(2);
  });
});

describe('StyleTable.defaultFormat', () => {
  it('is 0 for no format and for what is not one, else the format of its style and number format', () => {
    const t = new StyleTable();
    for (const f of [undefined, null, 'x', 5, true]) expect(t.defaultFormat(f as never)).toBe(0);
    expect(t.defaultFormat({})).toBe(0);
    expect(t.defaultFormat({ style: { bold: true } })).toBe(1);
    expect(t.defaultFormat({ numberFormat: { code: '0.0' } })).toBe(2);
    expect(t.defaultFormat({ style: { bold: true }, numberFormat: { code: '0.0' } })).toBe(3);
    expect(t.defaultFormat({ style: { bold: true } })).toBe(1);
  });
});

describe('StyleTable.addDxf', () => {
  it('gives indexes from 0 in the order added, and null (no dxf is written) for nothing', () => {
    const t = new StyleTable();
    expect(t.addDxf({})).toBeNull();
    expect(t.addDxf({ style: {}, numberFormat: { code: 'General' } })).toBeNull();
    expect(t.addDxf({ style: { bold: true } })).toBe(0);
    expect(t.addDxf({ style: { italic: true } })).toBe(1);
    const dxfs = list(t, 'dxfs');
    expect(dxfs).toHaveLength(2);
    expect(dxfs[0].children).toHaveLength(1);
    expect(child(sheet(t), 'dxfs')[0].attrs.count).toBe('2');
  });
  it('is deduplicated (equal differential formats are one entry), and does not touch fonts, fills, borders or cell formats', () => {
    const t = new StyleTable();
    expect([t.addDxf({ style: { bold: true } }), t.addDxf({ style: { bold: true } }), t.addDxf({ style: { bold: false } })]).toEqual([0, 0, 1]);
    expect(list(t, 'dxfs')).toHaveLength(2);
    expect(list(t, 'fonts')).toHaveLength(1);
    expect(list(t, 'fills')).toHaveLength(2);
    expect(list(t, 'borders')).toHaveLength(1);
    expect(t.formatCount).toBe(1);
  });
  it('writes a border with the sides the style sets only', () => {
    const t = new StyleTable();
    t.addDxf({ style: { border: { top: { style: 'thin' }, left: { style: 'dashed', color: '#112233' } } } });
    expect(t.addDxf({ style: { border: {} } })).toBeNull();
    const dxfs = list(t, 'dxfs');
    expect(child(dxfs[0], 'border')[0].children.map((c) => c.name)).toEqual(['left', 'top']);
    expect(child(child(dxfs[0], 'border')[0], 'left')[0].attrs.style).toBe('dashed');
    expect(dxfs).toHaveLength(1);
  });
  it('keeps at most MAX_DXFS differential formats: the next one is not written, undefined, and counted; an equal one is still found', () => {
    const t = new StyleTable();
    for (let i = 0; i < MAX_DXFS; i++) expect(t.addDxf({ style: { fontColor: `#${i.toString(16).padStart(6, '0')}` } })).toBe(i);
    expect(t.addDxf({ style: { fontColor: '#ffffff' } })).toBeUndefined();
    expect(t.lost.dxfs).toBe(1);
    expect(t.addDxf({ style: { fontColor: '#000005' } })).toBe(5);
    expect(t.lost.dxfs).toBe(1);
  });
  it('writes the parts in the order of the schema: font, numFmt, fill, alignment, border', () => {
    const t = new StyleTable();
    t.addDxf({
      style: { border: { top: { style: 'thin' } }, horizontalAlign: 'right', backgroundColor: '#ff0000', bold: true },
      numberFormat: { code: '0.0' },
    });
    expect(list(t, 'dxfs')[0].children.map((c) => c.name)).toEqual(['font', 'numFmt', 'fill', 'alignment', 'border']);
    expect(list(t, 'dxfs')[0].children[1].attrs).toEqual({ numFmtId: '164', formatCode: '0.0' });
  });
  it('writes a solid fill with its colour as both the foreground and the background (a dxf shows the background one)', () => {
    const t = new StyleTable();
    t.addDxf({ style: { backgroundColor: '#336699' } });
    const patternFill = child(list(t, 'dxfs')[0].children[0], 'patternFill')[0];
    expect(patternFill.attrs.patternType).toBe('solid');
    expect(child(patternFill, 'fgColor')[0].attrs.rgb).toBe('FF336699');
    expect(child(patternFill, 'bgColor')[0].attrs.rgb).toBe('FF336699');
    expect(child(patternFill, 'bgColor')[0].attrs.indexed).toBeUndefined();
  });
  it('leaves a pattern fill with its own two colours', () => {
    const t = new StyleTable();
    t.addDxf({ style: { fillPattern: 'darkGrid', patternColor: '#112233', backgroundColor: '#445566' } });
    const patternFill = child(list(t, 'dxfs')[0].children[0], 'patternFill')[0];
    expect(child(patternFill, 'fgColor')[0].attrs.rgb).toBe('FF112233');
    expect(child(patternFill, 'bgColor')[0].attrs.rgb).toBe('FF445566');
  });
  it('writes a built-in number format with its id and code, nothing for General, and a custom one with a new id shared with the cells', () => {
    const t = new StyleTable();
    t.addDxf({ numberFormat: { code: '0.00' } });
    expect(t.addDxf({ numberFormat: { code: 'General' } })).toBeNull();
    t.addDxf({ numberFormat: { code: '0.0' } });
    t.format({ bold: true }, { code: '0.0' });
    const dxfs = list(t, 'dxfs');
    expect(dxfs).toHaveLength(2);
    expect(dxfs[0].children[0].attrs).toEqual({ numFmtId: '2', formatCode: '0.00' });
    expect(dxfs[1].children[0].attrs).toEqual({ numFmtId: '164', formatCode: '0.0' });
    expect(list(t, 'numFmts')).toHaveLength(1);
  });
  it('writes no number format for a code that cannot be written, or over the 200, and counts the latter', () => {
    const t = new StyleTable();
    for (let i = 0; i < 200; i++) t.numberFormatId({ code: `0"${i}"` });
    t.addDxf({ numberFormat: { code: '0"over"' } });
    t.addDxf({ numberFormat: { code: '0\u0001' } });
    t.addDxf({ numberFormat: { code: 'x'.repeat(300) } });
    t.addDxf({ numberFormat: { code: 5 as never } });
    t.addDxf({ numberFormat: undefined });
    for (const d of list(t, 'dxfs')) expect(d.children).toEqual([]);
    expect(t.lost.numberFormats).toBe(1);
  });
  it('escapes the code', () => {
    const t = new StyleTable();
    t.addDxf({ numberFormat: { code: '"a&b" <x>' } });
    expect(list(t, 'dxfs')[0].children[0].attrs.formatCode).toBe('"a&b" <x>');
  });
});

describe('StyleTable.xml', () => {
  it('writes the groups in the order of CT_Stylesheet, each with the count of what it holds', () => {
    const t = new StyleTable();
    t.format({ bold: true, backgroundColor: '#fff', border: {} }, { code: '0.0' });
    t.addDxf({ style: { italic: true } });
    const root = sheet(t);
    expect(root?.name).toBe('styleSheet');
    expect(root?.children.map((c) => c.name)).toEqual(['numFmts', 'fonts', 'fills', 'borders', 'cellStyleXfs', 'cellXfs', 'cellStyles', 'dxfs', 'tableStyles']);
    for (const group of root?.children ?? []) if (group.attrs.count !== undefined) expect(Number(group.attrs.count)).toBe(group.children.length);
    expect(child(root, 'tableStyles')[0].attrs).toEqual({ count: '0', defaultTableStyle: 'TableStyleMedium2', defaultPivotStyle: 'PivotStyleLight16' });
  });
  it('writes no numFmts for none, and an empty dxfs with count 0', () => {
    const root = sheet(new StyleTable());
    expect(root?.children.map((c) => c.name)).not.toContain('numFmts');
    expect(child(root, 'dxfs')[0].attrs.count).toBe('0');
  });
  it('is the same text for the same calls, and can be asked for twice', () => {
    const make = (): StyleTable => {
      const t = new StyleTable();
      t.format({ bold: true }, { code: '0.0' });
      t.addDxf({ style: { italic: true } });
      return t;
    };
    expect(make().xml()).toBe(make().xml());
    const t = make();
    expect(t.xml()).toBe(t.xml());
  });
  it('starts with the declaration and the main namespace', () => {
    expect(new StyleTable().xml().startsWith('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">')).toBe(true);
  });
});

describe('the styles exportXlsx writes, read back by the repo reader', () => {
  const cellOf = async (cell: SpreadsheetCell, extra: Partial<Parameters<typeof exportXlsx>[0]['sheets'][number]> = {}): Promise<SpreadsheetCell | undefined> => {
    const bytes = await exportXlsx({ sheets: [{ name: 'A', cells: new Map([['0:0', cell]]), ...extra }] });
    expect(await validateXlsxPackage(bytes)).toEqual([]);
    return (await importXlsx(bytes)).sheets[0].cells.get('0:0');
  };

  it('keeps a style of every property, with the colours as #rrggbb', async () => {
    const full: SpreadsheetCellStyle = {
      bold: true,
      italic: true,
      underline: true,
      underlineStyle: 'double',
      strikethrough: true,
      fontFamily: 'Arial',
      fontSize: 14,
      fontColor: '#123456',
      backgroundColor: '#abcdef',
      horizontalAlign: 'right',
      verticalAlign: 'top',
      wrapText: true,
      indent: 2,
      textRotation: 30,
      border: { top: { style: 'thin', color: '#ff0000' }, bottom: { style: 'double' }, left: { style: 'hair', color: '#00ff00' }, right: { style: 'thick' } },
    };
    const cell = await cellOf({ value: 'x', style: full, numberFormat: { code: '#,##0.00' } });
    expect(cell?.style).toMatchObject(full);
    expect(cell?.numberFormat).toEqual({ code: '#,##0.00' });
  });
  it('keeps vertical middle (written as center) and a negative rotation (written as 90 minus it)', async () => {
    const cell = await cellOf({ value: 'x', style: { verticalAlign: 'middle', textRotation: -30 } });
    expect(cell?.style).toMatchObject({ verticalAlign: 'middle', textRotation: -30 });
  });
  it('keeps a pattern fill and a sparse font (only bold)', async () => {
    const pattern = await cellOf({ value: 'x', style: { fillPattern: 'lightGrid', patternColor: '#112233', backgroundColor: '#445566' } });
    expect(pattern?.style).toMatchObject({ fillPattern: 'lightGrid', patternColor: '#112233', backgroundColor: '#445566' });
    const bold = await cellOf({ value: 'x', style: { bold: true } });
    expect(bold?.style).toEqual({ bold: true });
  });
  it('writes only the numbers of the formats it uses, and a custom code comes back as it went', async () => {
    const cell = await cellOf({ value: 1, numberFormat: { code: '[Red]0.0;"neg" 0' } });
    expect(cell?.numberFormat).toEqual({ code: '[Red]0.0;"neg" 0' });
  });
});
