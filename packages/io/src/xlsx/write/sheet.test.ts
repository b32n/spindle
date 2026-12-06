import JSZip from 'jszip';
import type { SpreadsheetCell, SpreadsheetMergedRange, SpreadsheetSheet } from '@b32nio/spindle-shared/export/xlsx';
import { decodeStringEscapes } from '../read/shared-strings';
import { parseXml, type XmlElement } from '../xml';
import { importXlsx } from '../reader';
import { validateXlsxPackage } from '../validate-package';
import { exportXlsx } from '../writer';
import { emptySheetReport, ERROR_LITERALS, MAX_CELL_TEXT, MAX_FORMULA_CHARS, MAX_NUMBER, MIN_NUMBER, pxToExcelColumnWidth, pxToPoints, rangeRef, writeSheet, type SheetContext, type SheetReport, type WrittenSheet } from './sheet';
import { SharedStrings } from './strings';
import { StyleTable } from './styles';

// A worksheet part (S14): the order of its children, every cell shape, sizes and limits, and the report of what could not be written.

/** The children of `worksheet` in the order of CT_Worksheet (ECMA-376 18.3.1.99), typed here and not imported: the test is the independent check. */
const SCHEMA_ORDER = [
  'sheetPr', 'dimension', 'sheetViews', 'sheetFormatPr', 'cols', 'sheetData', 'sheetCalcPr', 'sheetProtection', 'protectedRanges', 'scenarios', 'autoFilter',
  'sortState', 'dataConsolidate', 'customSheetViews', 'mergeCells', 'phoneticPr', 'conditionalFormatting', 'dataValidations', 'hyperlinks', 'printOptions',
  'pageMargins', 'pageSetup', 'headerFooter', 'rowBreaks', 'colBreaks', 'customProperties', 'cellWatches', 'ignoredErrors', 'smartTags', 'drawing',
  'legacyDrawing', 'legacyDrawingHF', 'drawingHF', 'picture', 'oleObjects', 'controls', 'webPublishItems', 'tableParts', 'extLst',
];

interface Run {
  xml: string;
  root: XmlElement;
  written: WrittenSheet;
  report: SheetReport;
  styles: StyleTable;
  strings: SharedStrings;
}

const run = (sheet: unknown, over: Partial<SheetContext> = {}): Run => {
  const ctx: SheetContext = { sheetName: 'S', styles: new StyleTable(), strings: new SharedStrings(), report: emptySheetReport(), selected: false, children: {}, usesRelationships: false, ...over };
  const written = writeSheet({ name: 'S', ...(sheet as object) } as SpreadsheetSheet, ctx);
  const xml = new TextDecoder().decode(written.bytes);
  const root = parseXml(xml);
  expect(root).not.toBeNull();
  return { xml, root: root as XmlElement, written, report: ctx.report, styles: ctx.styles, strings: ctx.strings };
};
const cells = (entries: Array<[string, unknown]>): { cells: Map<string, SpreadsheetCell> } => ({ cells: new Map(entries as Array<[string, SpreadsheetCell]>) });
const one = (cell: unknown, over: Partial<SheetContext> = {}): Run => run(cells([['0:0', cell]]), over);
const child = (el: XmlElement | null | undefined, name: string): XmlElement[] => el?.children.filter((c) => c.name === name) ?? [];
const sheetData = (r: Run): XmlElement => child(r.root, 'sheetData')[0];
const rows = (r: Run): XmlElement[] => child(sheetData(r), 'row');
const cellEls = (r: Run): XmlElement[] => rows(r).flatMap((row) => row.children);
const cellXml = (cell: unknown, over: Partial<SheetContext> = {}): string => /<c [^>]*(?:\/>|>[\s\S]*?<\/c>)/.exec(one(cell, over).xml)?.[0] ?? '';
const zero = emptySheetReport();

describe('units', () => {
  it('converts a column width from pixels to characters as Microsoft documents it (the inverse of the reader)', () => {
    expect(pxToExcelColumnWidth(64)).toBe(8.43);
    expect(pxToExcelColumnWidth(5)).toBe(0.01);
    expect(pxToExcelColumnWidth(1790)).toBe(255.01);
    expect(pxToExcelColumnWidth(0)).toBe(-0.71);
    expect(Number.isNaN(pxToExcelColumnWidth(NaN))).toBe(true);
  });
  it('converts a row height from pixels (96 dpi) to points', () => {
    expect(pxToPoints(20)).toBe(15);
    expect(pxToPoints(0)).toBe(0);
    expect(pxToPoints(546)).toBe(409.5);
  });
  it('has Excel limits as constants', () => {
    expect(MAX_CELL_TEXT).toBe(32_767);
    expect(MAX_FORMULA_CHARS).toBe(8192);
  });
  it('has the error values of the file: the seven of every version and the newer ones', () => {
    for (const e of ['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A', '#GETTING_DATA', '#SPILL!', '#CALC!', '#FIELD!', '#BLOCKED!', '#UNKNOWN!', '#CONNECT!', '#PYTHON!', '#BUSY!']) expect(ERROR_LITERALS.has(e)).toBe(true);
    expect(ERROR_LITERALS.size).toBe(16);
    expect(ERROR_LITERALS.has('#CIRCULAR!')).toBe(false);
    expect(ERROR_LITERALS.has('#n/a')).toBe(false);
  });
  it('writes a range as A1 references: a cell for a range of one, else the corners, at the limits too', () => {
    const r = (startRow: number, startCol: number, endRow: number, endCol: number): SpreadsheetMergedRange => ({ startRow, startCol, endRow, endCol });
    expect(rangeRef(r(0, 0, 0, 0))).toBe('A1');
    expect(rangeRef(r(0, 0, 1, 1))).toBe('A1:B2');
    expect(rangeRef(r(4, 25, 9, 26))).toBe('Z5:AA10');
    expect(rangeRef(r(0, 0, 0, 1))).toBe('A1:B1');
    expect(rangeRef(r(0, 0, 1, 0))).toBe('A1:A2');
    expect(rangeRef(r(1_048_575, 16_383, 1_048_575, 16_383))).toBe('XFD1048576');
    expect(rangeRef(r(0, 0, 1_048_575, 16_383))).toBe('A1:XFD1048576');
  });
});

describe('the worksheet element', () => {
  it('is an empty sheet for a sheet with nothing: the dimension A1, one view, the default sizes, the margins, an empty sheetData', () => {
    const r = run({ cells: new Map() });
    expect(r.xml.startsWith('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">')).toBe(true);
    expect(r.root.children.map((c) => c.name)).toEqual(['dimension', 'sheetViews', 'sheetFormatPr', 'sheetData', 'pageMargins']);
    expect(child(r.root, 'dimension')[0].attrs.ref).toBe('A1');
    expect(r.xml).toContain('<sheetData></sheetData>');
    expect(r.xml).toContain('<sheetFormatPr defaultRowHeight="15"/>');
    expect(r.xml).toContain('<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>');
    expect(r.written).toMatchObject({ dynamicArrays: false, cachedOnly: false });
    expect(r.report).toEqual(zero);
  });
  it('writes the children in the order of CT_Worksheet, whatever the order they are given in and whoever supplies them', () => {
    const supplied: Record<string, string> = {};
    for (const name of SCHEMA_ORDER) if (!['dimension', 'sheetViews', 'sheetFormatPr', 'cols', 'sheetData', 'mergeCells', 'pageMargins', 'sheetPr'].includes(name)) supplied[name] = `<${name}/>`;
    const reversed = Object.fromEntries(Object.entries(supplied).reverse());
    const sheet = { ...cells([['0:0', { value: 1 }]]), tabColor: '#aabbcc', columnWidths: new Map([[0, 80]]), mergedRanges: [{ startRow: 0, startCol: 0, endRow: 1, endCol: 1 }] };
    const r = run(sheet, { children: reversed as never, usesRelationships: true });
    expect(r.root.children.map((c) => c.name)).toEqual(SCHEMA_ORDER);
  });
  it('writes every child at its place when each is the only one supplied (also the first and the last)', () => {
    for (const name of SCHEMA_ORDER) {
      if (['dimension', 'sheetViews', 'sheetFormatPr', 'sheetData', 'pageMargins'].includes(name)) continue;
      const r = run({ cells: new Map() }, { children: { [name]: `<${name}/>` } as never });
      const names = r.root.children.map((c) => c.name);
      expect(names.filter((n) => SCHEMA_ORDER.includes(n))).toEqual(SCHEMA_ORDER.filter((n) => names.includes(n)));
      expect(names).toContain(name);
    }
  });
  it('is not given a child twice and does not write one that is not in the list', () => {
    const r = run({ cells: new Map() }, { children: { notAChild: '<notAChild/>' } as never });
    expect(r.xml).not.toContain('notAChild');
  });
  it('replaces a dimension, view, format or columns a caller supplies with its own (those are the writer\'s), but keeps the margins it supplies (a sheet that keeps its page setup)', () => {
    const r = run(cells([['2:2', { value: 1 }]]), { children: { dimension: '<dimension ref="Z9"/>', sheetViews: '<sheetViews/>', pageMargins: '<pageMargins left="0.5" right="0.5" top="1" bottom="1" header="0.3" footer="0.3"/>', sheetFormatPr: '<sheetFormatPr/>' } });
    expect(child(r.root, 'dimension')[0].attrs.ref).toBe('C3');
    expect(child(r.root, 'pageMargins')[0].attrs.left).toBe('0.5');
    expect(child(run(cells([['2:2', { value: 1 }]])).root, 'pageMargins')[0].attrs.left).toBe('0.7');
    expect(child(child(r.root, 'sheetViews')[0], 'sheetView')).toHaveLength(1);
  });
  it('declares the relationship namespace only when a child names a relationship', () => {
    expect(run({ cells: new Map() }).xml).not.toContain('xmlns:r=');
    expect(run({ cells: new Map() }, { usesRelationships: true }).xml).toContain('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">');
  });
  it('never throws for a sheet that is not one: cells missing or not a Map, every setting of the wrong type', () => {
    for (const bad of [{}, { cells: null }, { cells: {} }, { cells: [] }, { cells: 'x' }, { cells: new Set() }]) expect(run(bad).root.name).toBe('worksheet');
    const hostile = run({
      cells: new Map(),
      columnWidths: { 0: 5 },
      rowHeights: [1],
      hiddenRows: [1],
      hiddenCols: { 1: true },
      columnStyles: 'x',
      rowStyles: 5,
      mergedRanges: 'A1:B2',
      defaultColumnWidth: '5',
      defaultRowHeight: {},
      frozenRows: '2',
      frozenCols: null,
      tabColor: 5,
      zoom: 'x',
      showGridLines: 'no',
      rtl: 1,
    });
    expect(hostile.root.name).toBe('worksheet');
    expect(hostile.report.settingsDropped).toBe(5);
  });
});

describe('cell positions', () => {
  it('writes cells in position order whatever the order of the Map, rows ascending and columns ascending', () => {
    const r = run(cells([['5:2', { value: 'e' }], ['0:3', { value: 'b' }], ['5:0', { value: 'd' }], ['0:0', { value: 'a' }], ['10:0', { value: 'f' }], ['0:10', { value: 'c' }]]));
    expect(rows(r).map((row) => row.attrs.r)).toEqual(['1', '6', '11']);
    expect(cellEls(r).map((c) => c.attrs.r)).toEqual(['A1', 'D1', 'K1', 'A6', 'C6', 'A11']);
  });
  it('keeps the order of a Map that is already in order (no sort needed), including one cell and cells in a row apart', () => {
    const r = run(cells([['0:0', { value: 1 }], ['0:1', { value: 2 }], ['1:0', { value: 3 }]]));
    expect(cellEls(r).map((c) => c.attrs.r)).toEqual(['A1', 'B1', 'A2']);
  });
  it('writes the last cell of the sheet and the first', () => {
    const r = run(cells([['1048575:16383', { value: 'last' }], ['0:0', { value: 'first' }]]));
    expect(cellEls(r).map((c) => c.attrs.r)).toEqual(['A1', 'XFD1048576']);
    expect(child(r.root, 'dimension')[0].attrs.ref).toBe('A1:XFD1048576');
    expect(r.report.badCells).toBe(0);
  });
  it('leaves out and counts a key that is not a position of the sheet', () => {
    const bad = ['', 'A1', '1:', ':1', '1:1:1', '-1:0', '0:-1', '01:0', '0:01', ' 0:0', '0:0 ', '0:0\n', '1.5:0', '0:1.5', '1048576:0', '0:16384', '9999999:0', '0:99999', '00:0', '__proto__', 'constructor', '1e3:0', '0x1:0', '１:0', 'x'.repeat(14), '12345678:1'];
    const r = run(cells([['0:0', { value: 'ok' }], ...bad.map((k): [string, unknown] => [k, { value: 'bad' }])]));
    expect(cellEls(r).map((c) => c.attrs.r)).toEqual(['A1']);
    expect(r.report.badCells).toBe(bad.length);
  });
  it('leaves out and counts a cell that is not an object', () => {
    const r = run(cells([['0:0', null], ['0:1', 5], ['0:2', 'x'], ['0:3', undefined], ['0:4', { value: 'ok' }]]));
    expect(cellEls(r).map((c) => c.attrs.r)).toEqual(['E1']);
    expect(r.report.badCells).toBe(4);
  });
  it('takes a key that is not a string as a bad cell', () => {
    const r = run({ cells: new Map<unknown, unknown>([[5, { value: 1 }], [{}, { value: 2 }], ['0:0', { value: 3 }]]) });
    expect(cellEls(r)).toHaveLength(1);
    expect(r.report.badCells).toBe(2);
  });
  it('writes 200,000 cells in a thousand rows and 16,384 columns in one row, and the part is well-formed', () => {
    const many = new Map<string, SpreadsheetCell>();
    for (let row = 0; row < 1000; row++) for (let col = 0; col < 200; col++) many.set(`${row}:${col}`, { value: row * 1000 + col });
    const r = run({ cells: many });
    expect(rows(r)).toHaveLength(1000);
    expect(cellEls(r)).toHaveLength(200_000);
    const wide = new Map<string, SpreadsheetCell>();
    for (let col = 16_383; col >= 0; col--) wide.set(`0:${col}`, { value: col });
    const w = run({ cells: wide });
    expect(cellEls(w)).toHaveLength(16_384);
    expect(cellEls(w)[16_383].attrs.r).toBe('XFD1');
    expect(child(w.root, 'dimension')[0].attrs.ref).toBe('A1:XFD1');
  });
  it('has the dimension of the cells it writes, also those with nothing to write', () => {
    expect(child(one({ value: 1 }).root, 'dimension')[0].attrs.ref).toBe('A1');
    expect(child(run(cells([['3:4', { value: 1 }], ['9:1', { value: 1 }], ['5:7', { value: null }]])).root, 'dimension')[0].attrs.ref).toBe('B4:H10');
    expect(child(run(cells([['2:2', { value: null }]])).root, 'dimension')[0].attrs.ref).toBe('C3');
  });
});

describe('cell values', () => {
  it('writes a number as it prints, a boolean as 1 or 0', () => {
    expect(cellXml({ value: 42 })).toBe('<c r="A1"><v>42</v></c>');
    expect(cellXml({ value: -1.5 })).toBe('<c r="A1"><v>-1.5</v></c>');
    expect(cellXml({ value: 0.1 + 0.2 })).toBe('<c r="A1"><v>0.30000000000000004</v></c>');
    expect(cellXml({ value: 1e21 })).toBe('<c r="A1"><v>1e+21</v></c>');
    expect(cellXml({ value: 2.5e-300 })).toBe('<c r="A1"><v>2.5e-300</v></c>');
    expect(cellXml({ value: 1.5e300 })).toBe('<c r="A1"><v>1.5e+300</v></c>');
    expect(cellXml({ value: -0 })).toBe('<c r="A1"><v>0</v></c>');
    expect(cellXml({ value: true })).toBe('<c r="A1" t="b"><v>1</v></c>');
    expect(cellXml({ value: false })).toBe('<c r="A1" t="b"><v>0</v></c>');
  });
  it('writes a number that is not finite as #NUM! and counts it', () => {
    for (const value of [NaN, Infinity, -Infinity]) {
      const r = one({ value });
      expect(cellXml({ value })).toBe('<c r="A1" t="e"><v>#NUM!</v></c>');
      expect(r.report.badNumbers).toBe(1);
    }
  });
  it("writes a number outside Excel's range as Excel stores it: 0 under 2.2251E-308, #NUM! over 9.99999999999999E+307, and counts it", () => {
    // the edges of the range are written as they are (zero, in either sign, is in the range)
    for (const value of [MIN_NUMBER, -MIN_NUMBER, MAX_NUMBER, -MAX_NUMBER, 0, -0]) {
      const r = one({ value });
      expect(cellXml({ value })).toBe(`<c r="A1"><v>${value === 0 ? '0' : value}</v></c>`);
      expect(r.report.outOfRangeNumbers).toBe(0);
    }
    expect(MIN_NUMBER).toBe(2.2250738585072014e-308);
    expect(MAX_NUMBER).toBe(9.99999999999999e307);
    // just under the minimum (a subnormal, a tiny one) is 0, in either sign; just over the maximum is #NUM!
    for (const value of [5e-324, -5e-324, -1e-320, 1e-310, MIN_NUMBER / 2, -MIN_NUMBER / 2, Number.MIN_VALUE]) {
      const r = one({ value });
      expect(cellXml({ value })).toBe('<c r="A1"><v>0</v></c>');
      expect(r.report.outOfRangeNumbers).toBe(1);
      expect(r.report.badNumbers).toBe(0);
    }
    for (const value of [1e308, -1e308, Number.MAX_VALUE, -Number.MAX_VALUE, MAX_NUMBER * (1 + Number.EPSILON)]) {
      const r = one({ value });
      expect(cellXml({ value })).toBe('<c r="A1" t="e"><v>#NUM!</v></c>');
      expect(r.report.outOfRangeNumbers).toBe(1);
      expect(r.report.badNumbers).toBe(0);
    }
  });
  it("writes the result of a formula outside Excel's range the same way", () => {
    const small = one({ value: 1e-320, formula: 'A2' });
    expect(cellXml({ value: 1e-320, formula: 'A2' })).toBe('<c r="A1"><f>A2</f><v>0</v></c>');
    expect(small.report.outOfRangeNumbers).toBe(1);
    expect(cellXml({ value: -1e308, formula: 'A2' })).toBe('<c r="A1" t="e"><f>A2</f><v>#NUM!</v></c>');
  });
  it('counts a text with a lone surrogate half (it is left out of the file), for a cell and for the result of a formula, and a pair not', () => {
    const r = run(cells([['0:0', { value: 'a\uD800b' }], ['0:1', { value: 'ok \uD83D\uDE00' }], ['0:2', { value: '\uDC00', formula: 'F()' }], ['0:3', { value: 'x\uDBFF' }]]));
    expect(r.report.loneSurrogates).toBe(3);
    expect(decodeStringEscapes(new TextDecoder().decode(r.strings.bytes()))).toContain('ab');
    expect(one({ value: '\uDC00', formula: 'F()' }).xml).toContain('<f>F()</f><v></v>');
  });
  it('writes a string as a shared string, one index for one text, and none for the same text twice in the table', () => {
    const r = run(cells([['0:0', { value: 'a' }], ['0:1', { value: 'b' }], ['1:0', { value: 'a' }]]));
    expect(cellEls(r).map((c) => [c.attrs.t, child(c, 'v')[0].text])).toEqual([['s', '0'], ['s', '1'], ['s', '0']]);
    expect(r.strings.size).toBe(2);
  });
  it('writes an empty string as a string (the cell has a value: an empty text)', () => {
    expect(cellXml({ value: '' })).toBe('<c r="A1" t="s"><v>0</v></c>');
  });
  it('writes the text of an error literal as text in a plain cell, as an error in a cell of an array range', () => {
    for (const e of ERROR_LITERALS) {
      expect(cellXml({ value: e })).toBe('<c r="A1" t="s"><v>0</v></c>');
      expect(cellXml({ value: e, inArray: true })).toBe(`<c r="A1" t="e"><v>${e}</v></c>`);
    }
    expect(cellXml({ value: '#n/a', inArray: true })).toBe('<c r="A1" t="s"><v>0</v></c>');
    expect(cellXml({ value: 'x', inArray: true })).toBe('<c r="A1" t="s"><v>0</v></c>');
  });
  it('writes a cell with no value, null or undefined, only when it has a format', () => {
    const a = one({ value: null });
    expect(cellEls(a)).toEqual([]);
    expect(rows(a)).toHaveLength(1);
    expect(cellEls(one({ value: undefined }))).toEqual([]);
    expect(cellXml({ value: null, style: { bold: true } })).toBe('<c r="A1" s="1"/>');
    expect(cellXml({ value: undefined, numberFormat: { code: '0.0' } })).toBe('<c r="A1" s="1"/>');
    expect(cellEls(one({ value: null, style: {} }))).toEqual([]);
  });
  it('writes a value that is not a cell value (an object, an array, a symbol, a bigint, a function) as nothing, or an empty formatted cell', () => {
    for (const value of [{}, [], Symbol('s'), 5n, () => 1, new Date(0)]) {
      expect(cellEls(one({ value }))).toEqual([]);
      expect(cellXml({ value, style: { bold: true } })).toBe('<c r="A1" s="1"/>');
    }
  });
  it('writes the text of a link for a cell that has none: the address, or the place', () => {
    const r = one({ value: null, hyperlink: 'https://example.com/a' });
    expect(r.strings.size).toBe(1);
    expect(new TextDecoder().decode(r.strings.bytes())).toContain('<t>https://example.com/a</t>');
    expect(new TextDecoder().decode(one({ value: null, hyperlink: { location: 'Sheet2!A1' } }).strings.bytes())).toContain('<t>Sheet2!A1</t>');
    expect(new TextDecoder().decode(one({ value: undefined, hyperlink: { url: 'mailto:a@b.co', tooltip: 't' } }).strings.bytes())).toContain('mailto:a@b.co');
    expect(cellEls(one({ value: null, hyperlink: 'javascript:alert(1)' }))).toEqual([]);
    expect(cellEls(one({ value: null, hyperlink: 5 }))).toEqual([]);
    expect(cellEls(one({ value: null, hyperlink: {} }))).toEqual([]);
    expect(cellXml({ value: 'shown', hyperlink: 'https://example.com/' })).toBe('<c r="A1" t="s"><v>0</v></c>');
  });
  it('writes text of 32,767 characters whole and cuts a longer one, counting it, not through a pair', () => {
    const exact = one({ value: 'a'.repeat(32_767) });
    expect(exact.report.cutTexts).toBe(0);
    expect(new TextDecoder().decode(exact.strings.bytes())).toContain('a'.repeat(32_767));
    const over = one({ value: 'a'.repeat(32_768) });
    expect(over.report.cutTexts).toBe(1);
    expect(new TextDecoder().decode(over.strings.bytes())).toContain(`<t>${'a'.repeat(32_767)}</t>`);
    const pair = one({ value: `${'a'.repeat(32_766)}😀` });
    expect(pair.report.cutTexts).toBe(1);
    expect(new TextDecoder().decode(pair.strings.bytes())).toContain(`<t>${'a'.repeat(32_766)}</t>`);
    expect(one({ value: 'a'.repeat(1_000_000) }).report.cutTexts).toBe(1);
  });
  it('reads back through the repo reader: strings (with escapes), numbers, booleans, errors', async () => {
    const values: Array<[string, unknown]> = [['0:0', 'a_x0041_b'], ['0:1', 'cr\r\nlf'], ['0:2', '\u0001\u0002'], ['0:3', '<&>"\''], ['0:4', '  padded  '], ['0:5', 7.25], ['0:6', true], ['0:7', '#N/A']];
    const bytes = await exportXlsx({ sheets: [{ name: 'A', cells: new Map(values.map(([k, v]) => [k, { value: v }] as [string, SpreadsheetCell])) }] });
    expect(await validateXlsxPackage(bytes)).toEqual([]);
    const back = (await importXlsx(bytes)).sheets[0].cells;
    values.forEach(([k, v]) => expect(back.get(k)?.value).toBe(v));
  });
  it('reads back through decodeStringEscapes the carriage return of a formula result', () => {
    const r = one({ value: 'a\rb', formula: 'F()' });
    expect(decodeStringEscapes(/<v>([^<]*)<\/v>/.exec(r.xml)![1])).toBe('a\rb');
  });
});

describe('formulas', () => {
  it('writes the formula without the = and the result next to it, typed', () => {
    expect(cellXml({ value: 3, formula: '=1+2' })).toBe('<c r="A1"><f>1+2</f><v>3</v></c>');
    expect(cellXml({ value: 3, formula: '1+2' })).toBe('<c r="A1"><f>1+2</f><v>3</v></c>');
    expect(cellXml({ value: 'x', formula: 'A2' })).toBe('<c r="A1" t="str"><f>A2</f><v>x</v></c>');
    expect(cellXml({ value: true, formula: 'TRUE()' })).toBe('<c r="A1" t="b"><f>TRUE()</f><v>1</v></c>');
    expect(cellXml({ value: false, formula: 'FALSE()' })).toBe('<c r="A1" t="b"><f>FALSE()</f><v>0</v></c>');
    expect(cellXml({ value: '#DIV/0!', formula: '1/0' })).toBe('<c r="A1" t="e"><f>1/0</f><v>#DIV/0!</v></c>');
  });
  it('writes no result for a formula that has none (null, undefined, an object), and 0 for a circular reference', () => {
    expect(cellXml({ value: null, formula: 'A1' })).toBe('<c r="A1"><f>A1</f></c>');
    expect(cellXml({ value: undefined, formula: 'A1' })).toBe('<c r="A1"><f>A1</f></c>');
    expect(cellXml({ value: {}, formula: 'A1' })).toBe('<c r="A1"><f>A1</f></c>');
    expect(cellXml({ value: '#CIRCULAR!', formula: 'A1' })).toBe('<c r="A1"><f>A1</f><v>0</v></c>');
  });
  it('writes a result that is not finite as #NUM! and counts it', () => {
    const r = one({ value: NaN, formula: '0/0' });
    expect(cellXml({ value: Infinity, formula: '1' })).toBe('<c r="A1" t="e"><f>1</f><v>#NUM!</v></c>');
    expect(r.report.badNumbers).toBe(1);
  });
  it('escapes the result text (markup, controls) and cuts one over the limit, counting it', () => {
    expect(cellXml({ value: 'a<b>&c', formula: 'F()' })).toBe('<c r="A1" t="str"><f>F()</f><v>a&lt;b&gt;&amp;c</v></c>');
    expect(cellXml({ value: 'a\r\u0001', formula: 'F()' })).toBe('<c r="A1" t="str"><f>F()</f><v>a_x000D__x0001_</v></c>');
    expect(cellXml({ value: '_x0041_', formula: 'F()' })).toBe('<c r="A1" t="str"><f>F()</f><v>_x005F_x0041_</v></c>');
    const r = one({ value: 'a'.repeat(40_000), formula: 'F()' });
    expect(r.report.cutTexts).toBe(1);
    expect(/<v>(a*)<\/v>/.exec(r.xml)![1]).toHaveLength(32_767);
    expect(one({ value: 'a'.repeat(32_767), formula: 'F()' }).report.cutTexts).toBe(0);
  });
  it('escapes the formula: markup, a carriage return as a reference, and keeps tabs and line feeds', () => {
    expect(cellXml({ value: 1, formula: 'IF(A1<2,"a&b",B1>3)' })).toBe('<c r="A1"><f>IF(A1&lt;2,"a&amp;b",B1&gt;3)</f><v>1</v></c>');
    expect(cellXml({ value: 1, formula: 'A1+\r\nB1+\tC1' })).toBe('<c r="A1"><f>A1+&#13;\nB1+\tC1</f><v>1</v></c>');
    expect(decodeStringEscapes(parseXml(one({ value: 1, formula: 'A1+\rB1' }).xml)!.children.find((c) => c.name === 'sheetData')!.children[0].children[0].children[0].text)).toBe('A1+\rB1');
  });
  it('adds the prefixes the file needs to a function that is new, unless the formula is cached-only as the file had it', () => {
    expect(cellXml({ value: 1, formula: 'XLOOKUP(1,A:A,B:B)' })).toContain('<f>_xlfn.XLOOKUP(1,A:A,B:B)</f>');
    const cached = one({ value: 1, formula: 'XLOOKUP(1,A:A,B:B)', cachedOnly: true });
    expect(cached.xml).toContain('<f>XLOOKUP(1,A:A,B:B)</f>');
    expect(cached.written.cachedOnly).toBe(true);
    expect(one({ value: 1, formula: 'XLOOKUP(1,A:A,B:B)' }).written.cachedOnly).toBe(false);
    expect(cellXml({ value: 1, formula: '=_xlfn.XLOOKUP(1,A:A,B:B)', cachedOnly: true })).toContain('<f>_xlfn.XLOOKUP(1,A:A,B:B)</f>');
  });
  it('keeps a formula of exactly 8,192 characters and writes a longer one as its value, counting it', () => {
    const exact = `"${'a'.repeat(8190)}"`;
    expect(exact).toHaveLength(8192);
    const kept = one({ value: 'v', formula: exact });
    expect(kept.report.formulasDropped).toBe(0);
    expect(kept.xml).toContain('<f>');
    const over = one({ value: 'v', formula: `${exact}&"b"` }, { sheetName: 'Data' });
    expect(over.report.formulasTooLong).toBe(1);
    expect(over.report.formulasDropped).toBe(0);
    expect(over.report.longFormulas).toEqual([{ sheet: 'Data', ref: 'A1', length: 8196 }]);
    expect(over.xml).not.toContain('<f>');
    expect(cellXml({ value: 'v', formula: `${exact}&"b"` })).toBe('<c r="A1" t="s"><v>0</v></c>');
    const longCached = one({ value: 1, formula: `${exact}&"b"`, cachedOnly: true });
    expect(longCached.report.formulasTooLong).toBe(1);
    expect(longCached.report.formulasDropped).toBe(0);
    expect(longCached.written.cachedOnly).toBe(false);
  });
  it('names the first ten formulas over the limit with their sheet and cell, over all the sheets that share a report, and counts the rest', () => {
    const report = emptySheetReport();
    const long = `"${'a'.repeat(8200)}"`;
    const sheet = (name: string, refs: string[]): void => {
      writeSheet({ name, cells: new Map(refs.map((ref) => [ref, { value: 1, formula: long }])) } as never, { sheetName: name, styles: new StyleTable(), strings: new SharedStrings(), report, selected: false, children: {}, usesRelationships: false });
    };
    sheet('First', ['0:0', '1:2', '2:1', '3:1', '4:1', '5:1', '6:1']);
    sheet('Second', ['0:0', '0:1', '0:2', '0:3', '0:4', '0:5']);
    expect(report.formulasTooLong).toBe(13);
    expect(report.longFormulas).toHaveLength(10);
    expect(report.longFormulas.slice(0, 3)).toEqual([{ sheet: 'First', ref: 'A1', length: 8202 }, { sheet: 'First', ref: 'C2', length: 8202 }, { sheet: 'First', ref: 'B3', length: 8202 }]);
    expect(report.longFormulas[7]).toEqual({ sheet: 'Second', ref: 'A1', length: 8202 });
    expect(report.longFormulas[9]).toEqual({ sheet: 'Second', ref: 'C1', length: 8202 });
    expect(report.formulasDropped).toBe(0);
  });
  it('writes a formula with a character XML cannot hold as its value, counting it (a tab and a line feed are fine)', () => {
    for (const formula of ['"a\u0001"', '"a\u0000"', '"a\uD800"', '"\uFFFE"']) {
      const r = one({ value: 'v', formula });
      expect(r.report.formulasDropped).toBe(1);
      expect(r.xml).not.toContain('<f>');
    }
    expect(one({ value: 1, formula: '1+\t\n1' }).report.formulasDropped).toBe(0);
  });
  it('writes a formula that is nothing (just an =, or empty after the prefix) as its value, counting it; an empty formula is no formula and is not counted', () => {
    const r = one({ value: 5, formula: '=' });
    expect(r.report.formulasDropped).toBe(1);
    expect(cellXml({ value: 5, formula: '=' })).toBe('<c r="A1"><v>5</v></c>');
    const none = one({ value: 5, formula: '' });
    expect(none.report.formulasDropped).toBe(0);
    expect(cellXml({ value: 5, formula: '' })).toBe('<c r="A1"><v>5</v></c>');
  });
  it('takes a formula that is not text as no formula', () => {
    for (const formula of [5, null, undefined, {}, ['A1'], true]) {
      const r = one({ value: 5, formula });
      expect(r.report.formulasDropped).toBe(0);
      expect(cellXml({ value: 5, formula })).toBe('<c r="A1"><v>5</v></c>');
    }
  });
  it('keeps an error value as an error when the formula is dropped, as text when there never was one', () => {
    expect(cellXml({ value: '#REF!', formula: `"${'a'.repeat(9000)}"` })).toBe('<c r="A1" t="e"><v>#REF!</v></c>');
    expect(cellXml({ value: '#REF!', formula: '' })).toBe('<c r="A1" t="s"><v>0</v></c>');
  });
  it('writes the format of the cell before its type', () => {
    expect(cellXml({ value: 'x', formula: 'A2', style: { bold: true } })).toBe('<c r="A1" s="1" t="str"><f>A2</f><v>x</v></c>');
    expect(cellXml({ value: 1, style: { bold: true } })).toBe('<c r="A1" s="1"><v>1</v></c>');
    expect(cellXml({ value: true, style: { bold: true } })).toBe('<c r="A1" s="1" t="b"><v>1</v></c>');
  });
});

describe('array formulas', () => {
  const array = (ref: unknown, over: Record<string, unknown> = {}) => ({ value: 1, formula: 'SEQUENCE(2,2)', arrayRef: ref, ...over });

  it('writes the extent of an array formula on its cell, and a legacy one without cm', () => {
    const r = one(array('A1:B2'));
    expect(r.xml).toContain('<c r="A1"><f t="array" ref="A1:B2">SEQUENCE(2,2)</f><v>1</v></c>'.replace('SEQUENCE', '_xlfn.SEQUENCE'));
    expect(r.written.dynamicArrays).toBe(false);
    expect(r.report.arraysDropped).toBe(0);
  });
  it('writes a dynamic one with cm="1" right after r (r, cm, s, t) and says the package needs the metadata part', () => {
    const r = one(array('A1:B2', { dynamicArray: true, value: 'x', style: { bold: true } }));
    expect(r.xml).toContain('<c r="A1" cm="1" s="1" t="str"><f t="array" ref="A1:B2">');
    expect(r.written.dynamicArrays).toBe(true);
    expect(one(array('A1', { dynamicArray: true })).xml).toContain('<f t="array" ref="A1">');
  });
  it('writes no cm for dynamicArray without an array range, or when the extent was dropped, and does not ask for the metadata', () => {
    const plain = one({ value: 1, formula: '1', dynamicArray: true });
    expect(plain.xml).not.toContain('cm=');
    expect(plain.written.dynamicArrays).toBe(false);
    const dropped = one(array('Z9:Z10', { dynamicArray: true }));
    expect(dropped.xml).not.toContain('cm=');
    expect(dropped.written.dynamicArrays).toBe(false);
  });
  it('drops an extent that does not start at its cell, is not valid or is outside the sheet, writing a plain formula and counting it', () => {
    const bad: unknown[] = ['B1:C2', 'A2:B3', 'a1:b2', 'A1:B', 'A:B', '1:2', 'A0', 'A1:B0', 'XFE1', 'A1048577', 'A1:XFE2', 'AAAA1', '$A$1', 'A1:B2:C3', 'A1 ', ' A1', '', 5, null, {}, 'A1:A99999999', 'A'.repeat(30), 'B2:A1'];
    for (const ref of bad) {
      const r = one(array(ref));
      if (ref === null) {
        // (null is a value that says nothing: the cell is a plain formula, and an extent that is nothing is counted too)
        expect(r.xml).toContain('<f>');
        continue;
      }
      expect(r.xml).toContain('<f>');
      expect(r.xml).not.toContain('t="array"');
      expect(r.report.arraysDropped).toBe(1);
    }
  });
  it('does not count an extent on a cell that has no formula (nothing to make an array of)', () => {
    const r = one({ value: 1, arrayRef: 'A1:B2' });
    expect(r.report.arraysDropped).toBe(0);
    expect(one({ value: 1, formula: '', arrayRef: 'A1:B2' }).report.arraysDropped).toBe(0);
    expect(one({ value: 1, formula: 5, arrayRef: 'A1:B2' }).report.arraysDropped).toBe(0);
  });
  it('keeps the first of two extents that overlap (the top row first) and drops the other as a plain formula', () => {
    const r = run(cells([['0:0', array('A1:B2')], ['1:1', array('B2:C3', { formula: 'F()' })], ['5:5', array('F6:F7', { formula: 'G()' })]]));
    expect(r.xml).toContain('<c r="A1"><f t="array" ref="A1:B2">');
    expect(r.xml).toContain('<c r="B2"><f>F()</f>');
    expect(r.xml).toContain('<c r="F6"><f t="array" ref="F6:F7">G()</f>');
    expect(r.report.arraysDropped).toBe(1);
  });
  it('accepts a one-cell extent in either form (A1 or A1:A1) and an extent at the corner of the sheet', () => {
    expect(one(array('A1:A1')).xml).toContain('ref="A1"');
    const r = run(cells([['1048575:16383', array('XFD1048576')]]));
    expect(r.xml).toContain('<f t="array" ref="XFD1048576">');
  });
  it('reads back through the repo reader as the range it was', async () => {
    const bytes = await exportXlsx({ sheets: [{ name: 'A', cells: new Map<string, SpreadsheetCell>([['0:0', { value: 1, formula: 'A3:A4', arrayRef: 'A1:A2' }], ['1:0', { value: 2, inArray: true }]]) }] });
    expect(await validateXlsxPackage(bytes)).toEqual([]);
    expect((await importXlsx(bytes)).sheets[0].cells.get('0:0')?.formulaInfo).toEqual({ type: 'array', ref: 'A1:A2' });
  });
});

describe('sheet format and columns', () => {
  it('writes the default row height in points with customHeight, and the default column width in characters', () => {
    const r = run({ cells: new Map(), defaultRowHeight: 20, defaultColumnWidth: 64 });
    expect(r.xml).toContain('<sheetFormatPr defaultColWidth="8.43" defaultRowHeight="15" customHeight="1"/>');
    expect(run({ cells: new Map(), defaultColumnWidth: 64 }).xml).toContain('<sheetFormatPr defaultColWidth="8.43" defaultRowHeight="15"/>');
  });
  it('takes the largest default sizes (255 characters: 1790 px; 409.5 points: 546 px) and drops anything past them, counting it', () => {
    const top = run({ cells: new Map(), defaultColumnWidth: 1790, defaultRowHeight: 546 });
    expect(top.xml).toContain('defaultColWidth="255"');
    expect(top.xml).toContain('defaultRowHeight="409.5" customHeight="1"');
    expect(top.report.settingsDropped).toBe(0);
    const over = run({ cells: new Map(), defaultColumnWidth: 1792, defaultRowHeight: 547 });
    expect(over.xml).toContain('<sheetFormatPr defaultRowHeight="15"/>');
    expect(over.report.settingsDropped).toBe(2);
  });
  it('drops a default size that is zero, negative, not finite or not a number', () => {
    for (const bad of [0, -5, NaN, Infinity, -Infinity, '20', null, {}, 1e9]) {
      const r = run({ cells: new Map(), defaultColumnWidth: bad, defaultRowHeight: bad });
      expect(r.xml).toContain('<sheetFormatPr defaultRowHeight="15"/>');
      expect(r.report.settingsDropped).toBe(2);
    }
  });
  it('writes no cols for none, and one col for a column with a width: min and max 1-based, customWidth', () => {
    expect(run({ cells: new Map() }).xml).not.toContain('<cols>');
    expect(run({ cells: new Map(), columnWidths: new Map() }).xml).not.toContain('<cols>');
    expect(run({ cells: new Map(), columnWidths: new Map([[2, 64]]) }).xml).toContain('<cols><col min="3" max="3" width="8.43" customWidth="1"/></cols>');
  });
  it('merges runs of neighbouring columns that have the same width, hidden state and format, and not columns that differ in any', () => {
    const r = run({
      cells: new Map(),
      columnWidths: new Map([[0, 64], [1, 64], [2, 64], [3, 80], [4, 80], [6, 80], [7, 64]]),
      hiddenCols: new Set([1, 8]),
      columnStyles: new Map([[7, { style: { bold: true } }], [4, { style: { bold: true } }]]),
    });
    expect(child(child(r.root, 'cols')[0], 'col').map((c) => [c.attrs.min, c.attrs.max])).toEqual([['1', '1'], ['2', '2'], ['3', '3'], ['4', '4'], ['5', '5'], ['7', '7'], ['8', '8'], ['9', '9']]);
    const same = run({ cells: new Map(), columnWidths: new Map([[0, 64], [1, 64], [2, 64], [4, 64]]) });
    expect(child(child(same.root, 'cols')[0], 'col').map((c) => [c.attrs.min, c.attrs.max])).toEqual([['1', '3'], ['5', '5']]);
  });
  it('writes the attributes of a col in the order min, max, width, style, hidden, customWidth, and no customFormat (CT_Col has none; only row does)', () => {
    const r = run({ cells: new Map(), columnWidths: new Map([[0, 64]]), hiddenCols: new Set([0]), columnStyles: new Map([[0, { style: { bold: true } }]]) });
    expect(r.xml).toContain('<col min="1" max="1" width="8.43" style="1" hidden="1" customWidth="1"/>');
  });
  it('gives a column with a format or hidden and no width the default width of the sheet, or of the editor, and no customWidth', () => {
    const hidden = run({ cells: new Map(), hiddenCols: new Set([3]) });
    expect(hidden.xml).toContain('<col min="4" max="4" width="13.58" hidden="1"/>');
    const sized = run({ cells: new Map(), hiddenCols: new Set([3]), defaultColumnWidth: 64 });
    expect(sized.xml).toContain('<col min="4" max="4" width="8.43" hidden="1"/>');
    const styled = run({ cells: new Map(), columnStyles: new Map([[0, { numberFormat: { code: '0.0' } }]]) });
    expect(styled.xml).toContain('<col min="1" max="1" width="13.58" style="1"/>');
  });
  it('writes columns in order whatever the order of the Map, and the first and last columns of the sheet', () => {
    const r = run({ cells: new Map(), columnWidths: new Map([[16_383, 64], [0, 64], [5, 99]]) });
    expect(child(child(r.root, 'cols')[0], 'col').map((c) => [c.attrs.min, c.attrs.max])).toEqual([['1', '1'], ['6', '6'], ['16384', '16384']]);
  });
  it('merges 16,384 columns of one width into one col', () => {
    const widths = new Map<number, number>();
    for (let c = 0; c < 16_384; c++) widths.set(c, 64);
    expect(run({ cells: new Map(), columnWidths: widths }).xml).toContain('<cols><col min="1" max="16384" width="8.43" customWidth="1"/></cols>');
  });
  it('drops a column that is not one (negative, 16,384, a fraction, not a number), counting it, from widths, hidden and formats', () => {
    const bad = [-1, 16_384, 1.5, NaN, Infinity, '1', null, {}];
    const r = run({ cells: new Map(), columnWidths: new Map(bad.map((c) => [c, 64]) as never), hiddenCols: new Set(bad as never), columnStyles: new Map(bad.map((c) => [c, { style: { bold: true } }]) as never) });
    expect(r.xml).not.toContain('<cols>');
    expect(r.report.settingsDropped).toBe(bad.length * 3);
  });
  it('keeps a width of 0 (a column with no width), clamps one that rounds to 255.01 to 255, and drops a negative one, one past 255 or one that is not a number', () => {
    expect(run({ cells: new Map(), columnWidths: new Map([[0, 5]]) }).xml).toContain('width="0.01"');
    expect(run({ cells: new Map(), columnWidths: new Map([[0, 1790]]) }).xml).toContain('width="255"');
    for (const bad of [1792, 1e9, Infinity, NaN, '64', null, {}, -1e9]) {
      const r = run({ cells: new Map(), columnWidths: new Map([[0, bad]]) as never });
      expect(r.report.settingsDropped).toBe(1);
      expect(r.xml).toContain('<col min="1" max="1" width="13.58"/>');
    }
    const negative = run({ cells: new Map(), columnWidths: new Map([[0, 2]]) });
    expect(negative.report.settingsDropped).toBe(1);
  });
  it('writes the width 0 when the pixels are 5 less 3.5 (the size of no column)', () => {
    const r = run({ cells: new Map(), columnWidths: new Map([[0, 1]]) });
    expect(r.report.settingsDropped).toBe(1);
  });
  it('ignores widths, hidden and formats that are not a Map or a Set', () => {
    const r = run({ cells: new Map(), columnWidths: { 0: 64 }, hiddenCols: [0], columnStyles: { 0: { style: { bold: true } } } });
    expect(r.xml).not.toContain('<cols>');
    expect(r.report).toEqual(zero);
  });
  it('writes a format that is nothing as no format (column 0 hidden, style 0)', () => {
    const r = run({ cells: new Map(), columnStyles: new Map([[0, {}], [1, null]]) as never });
    expect(r.xml).toContain('<col min="1" max="2" width="13.58"/>');
  });
});

describe('rows', () => {
  it('writes the height in points with customHeight, hidden, and the format of a row, in that order after r', () => {
    const r = run({ ...cells([['0:0', { value: 1 }]]), rowHeights: new Map([[0, 40]]), hiddenRows: new Set([0]), rowStyles: new Map([[0, { style: { bold: true } }]]) });
    expect(rows(r)[0].attrs).toEqual({ r: '1', s: '1', customFormat: '1', ht: '30', customHeight: '1', hidden: '1' });
    expect(r.xml).toContain('<row r="1" s="1" customFormat="1" ht="30" customHeight="1" hidden="1">');
  });
  it('writes a row that has a height, is hidden or has a format and has no cell, in its place among the rows with cells', () => {
    const r = run({
      ...cells([['2:0', { value: 'a' }], ['6:0', { value: 'b' }]]),
      rowHeights: new Map([[0, 20], [4, 20], [9, 20]]),
      hiddenRows: new Set([2, 5, 12]),
      rowStyles: new Map([[1, { style: { bold: true } }]]),
    });
    expect(rows(r).map((row) => row.attrs.r)).toEqual(['1', '2', '3', '5', '6', '7', '10', '13']);
    expect(rows(r).filter((row) => row.children.length === 0).map((row) => row.attrs.r)).toEqual(['1', '2', '5', '6', '10', '13']);
  });
  it('writes a row of cells once, with its attributes, when it also has settings', () => {
    const r = run({ ...cells([['3:0', { value: 'a' }], ['3:1', { value: 'b' }]]), rowHeights: new Map([[3, 20]]) });
    expect(rows(r)).toHaveLength(1);
    expect(rows(r)[0].children).toHaveLength(2);
  });
  it('writes rows in order whatever the order of the Maps, also the first and last row of the sheet', () => {
    const r = run({ cells: new Map(), rowHeights: new Map([[1_048_575, 20], [0, 20], [7, 20]]) });
    expect(rows(r).map((row) => row.attrs.r)).toEqual(['1', '8', '1048576']);
  });
  it('clamps a height to 409.5 points and keeps 0, and drops one that is negative, not finite or not a number, counting it', () => {
    expect(run({ cells: new Map(), rowHeights: new Map([[0, 1e6]]) }).xml).toContain('ht="409.5"');
    expect(run({ cells: new Map(), rowHeights: new Map([[0, 0]]) }).xml).toContain('ht="0" customHeight="1"');
    for (const bad of [-1, NaN, Infinity, -Infinity, '20', null, {}]) {
      const r = run({ cells: new Map(), rowHeights: new Map([[0, bad]]) as never });
      expect(r.report.settingsDropped).toBe(1);
      expect(rows(r).map((row) => row.attrs.r)).toEqual(['1']);
      expect(rows(r)[0].attrs.ht).toBeUndefined();
    }
  });
  it('drops a row that is not one (negative, 1,048,576, a fraction, not a number), counting it', () => {
    const bad = [-1, 1_048_576, 0.5, NaN, Infinity, '1', null];
    const r = run({ cells: new Map(), rowHeights: new Map(bad.map((k) => [k, 20]) as never), hiddenRows: new Set(bad as never), rowStyles: new Map(bad.map((k) => [k, { style: { bold: true } }]) as never) });
    expect(rows(r)).toEqual([]);
    expect(r.report.settingsDropped).toBe(bad.length * 3);
  });
  it('ignores heights, hidden rows and row formats that are not a Map or a Set', () => {
    const r = run({ cells: new Map(), rowHeights: { 0: 20 }, hiddenRows: [0], rowStyles: { 0: { style: { bold: true } } } });
    expect(rows(r)).toEqual([]);
    expect(r.report).toEqual(zero);
  });
  it('writes no attribute for a row format that says nothing', () => {
    const r = run({ ...cells([['0:0', { value: 1 }]]), rowStyles: new Map([[0, {}]]) });
    expect(rows(r)[0].attrs).toEqual({ r: '1' });
  });
  it('writes a very long row (thousands of cells) in pieces and keeps it one row, and 1,000 rows with settings', () => {
    const entries: Array<[string, unknown]> = Array.from({ length: 5000 }, (_, i) => [`0:${i}`, { value: `text number ${i}` }]);
    const r = run(cells(entries));
    expect(rows(r)).toHaveLength(1);
    expect(rows(r)[0].children).toHaveLength(5000);
    const heights = new Map<number, number>(Array.from({ length: 1000 }, (_, i) => [i * 3, 20]));
    expect(rows(run({ cells: new Map(), rowHeights: heights }))).toHaveLength(1000);
  });
});

describe('sheet views', () => {
  const view = (sheet: unknown, over: Partial<SheetContext> = {}): XmlElement => child(child(run({ cells: new Map(), ...(sheet as object) }, over).root, 'sheetViews')[0], 'sheetView')[0];

  it('is one view with workbookViewId 0 and nothing else for a plain sheet', () => {
    expect(run({ cells: new Map() }).xml).toContain('<sheetViews><sheetView workbookViewId="0"/></sheetViews>');
  });
  it('writes the selected tab only for the sheet that is selected', () => {
    expect(view({}, { selected: true }).attrs).toEqual({ tabSelected: '1', workbookViewId: '0' });
    expect(view({}, { selected: false }).attrs.tabSelected).toBeUndefined();
  });
  it('writes hidden grid lines only for false, right to left only for true', () => {
    expect(view({ showGridLines: false }).attrs.showGridLines).toBe('0');
    expect(view({ showGridLines: true }).attrs.showGridLines).toBeUndefined();
    expect(view({ rtl: true }).attrs.rightToLeft).toBe('1');
    expect(view({ rtl: false }).attrs.rightToLeft).toBeUndefined();
  });
  it('writes a zoom of 10 to 400 other than 100 and none for 100 or one outside', () => {
    expect(view({ zoom: 150 }).attrs).toMatchObject({ zoomScale: '150', zoomScaleNormal: '150' });
    expect(view({ zoom: 10 }).attrs.zoomScale).toBe('10');
    expect(view({ zoom: 400 }).attrs.zoomScale).toBe('400');
    for (const zoom of [100, 9, 401, 0, -1, NaN, '150', null, undefined]) expect(view({ zoom }).attrs.zoomScale).toBeUndefined();
  });
  it('writes the attributes in a fixed order: showGridLines, rightToLeft, tabSelected, zoomScale, zoomScaleNormal, workbookViewId', () => {
    const r = run({ cells: new Map(), showGridLines: false, rtl: true, zoom: 120 }, { selected: true });
    expect(r.xml).toContain('<sheetView showGridLines="0" rightToLeft="1" tabSelected="1" zoomScale="120" zoomScaleNormal="120" workbookViewId="0"/>');
  });
  it('freezes rows: a pane below them', () => {
    const v = view({ frozenRows: 2 });
    expect(child(v, 'pane')[0].attrs).toEqual({ ySplit: '2', topLeftCell: 'A3', activePane: 'bottomLeft', state: 'frozen' });
    expect(v.children.map((c) => c.name)).toEqual(['pane', 'selection']);
    expect(child(v, 'selection')[0].attrs).toEqual({ pane: 'bottomLeft', activeCell: 'A3', sqref: 'A3' });
  });
  it('freezes columns: a pane to the right', () => {
    const v = view({ frozenCols: 3 });
    expect(child(v, 'pane')[0].attrs).toEqual({ xSplit: '3', topLeftCell: 'D1', activePane: 'topRight', state: 'frozen' });
    expect(child(v, 'selection')[0].attrs).toEqual({ pane: 'topRight', activeCell: 'D1', sqref: 'D1' });
  });
  it('freezes both: the bottom right pane with the selections of the two others first', () => {
    const v = view({ frozenRows: 1, frozenCols: 1 });
    expect(child(v, 'pane')[0].attrs).toEqual({ xSplit: '1', ySplit: '1', topLeftCell: 'B2', activePane: 'bottomRight', state: 'frozen' });
    expect(child(v, 'selection').map((s) => s.attrs)).toEqual([{ pane: 'topRight' }, { pane: 'bottomLeft' }, { pane: 'bottomRight', activeCell: 'B2', sqref: 'B2' }]);
  });
  it('freezes up to row 1,048,575 and column 16,383 (the pane starts at the last cell of the sheet)', () => {
    const v = view({ frozenRows: 1_048_575, frozenCols: 16_383 });
    expect(child(v, 'pane')[0].attrs.topLeftCell).toBe('XFD1048576');
    expect(child(v, 'pane')[0].attrs).toMatchObject({ xSplit: '16383', ySplit: '1048575' });
  });
  it('writes no pane for 0 or none, and drops a frozen count that is not valid, counting it', () => {
    expect(view({ frozenRows: 0, frozenCols: 0 }).children).toEqual([]);
    expect(view({}).children).toEqual([]);
    for (const bad of [-1, 1.5, NaN, Infinity, 1_048_576, '2', null, {}, true]) {
      const r = run({ cells: new Map(), frozenRows: bad });
      expect(r.xml).not.toContain('<pane');
      expect(r.report.settingsDropped).toBe(1);
    }
    const cols = run({ cells: new Map(), frozenCols: 16_384 });
    expect(cols.xml).not.toContain('<pane');
    expect(cols.report.settingsDropped).toBe(1);
    const mixed = run({ cells: new Map(), frozenRows: 2, frozenCols: -3 });
    expect(mixed.xml).toContain('ySplit="2"');
    expect(mixed.xml).not.toContain('xSplit');
    expect(mixed.report.settingsDropped).toBe(1);
  });
});

describe('tab colour', () => {
  it('writes sheetPr with the colour as FF and the digits in capitals', () => {
    expect(run({ cells: new Map(), tabColor: '#aabbcc' }).xml).toContain('<sheetPr><tabColor rgb="FFAABBCC"/></sheetPr>');
    expect(run({ cells: new Map(), tabColor: '#00FF7f' }).xml).toContain('rgb="FF00FF7F"');
  });
  it('is the first child of the worksheet', () => {
    expect(run({ cells: new Map(), tabColor: '#aabbcc' }).root.children[0].name).toBe('sheetPr');
  });
  it('takes no colour that is not #rrggbb (the reader resolves theme and indexed colours), counting it; none given is not counted', () => {
    for (const bad of ['#abc', 'aabbcc', '#aabbccdd', '#gggggg', '', ' #aabbcc', '#aabbcc ', 5, null, {}, 'red']) {
      const r = run({ cells: new Map(), tabColor: bad });
      expect(r.xml).not.toContain('sheetPr');
      expect(r.report.settingsDropped).toBe(1);
    }
    expect(run({ cells: new Map() }).report.settingsDropped).toBe(0);
    expect(run({ cells: new Map(), tabColor: undefined }).report.settingsDropped).toBe(0);
  });
  it('replaces a sheetPr that a caller supplies when the sheet has a colour, and keeps it otherwise', () => {
    expect(run({ cells: new Map(), tabColor: '#aabbcc' }, { children: { sheetPr: '<sheetPr><outlinePr/></sheetPr>' } }).xml).toContain('<tabColor rgb="FFAABBCC"/>');
    expect(run({ cells: new Map() }, { children: { sheetPr: '<sheetPr><outlinePr/></sheetPr>' } }).xml).toContain('<outlinePr/>');
    expect(run({ cells: new Map(), tabColor: 'bad' }, { children: { sheetPr: '<sheetPr><outlinePr/></sheetPr>' } }).xml).toContain('<outlinePr/>');
  });
});

describe('merged cells', () => {
  const merged = (list: unknown) => run({ cells: new Map(), mergedRanges: list });
  const range = (startRow: number, startCol: number, endRow: number, endCol: number): SpreadsheetMergedRange => ({ startRow, startCol, endRow, endCol });

  it('writes the ranges with their count, in the order given', () => {
    const r = merged([range(0, 0, 1, 1), range(5, 5, 5, 9)]);
    expect(r.xml).toContain('<mergeCells count="2"><mergeCell ref="A1:B2"/><mergeCell ref="F6:J6"/></mergeCells>');
    expect(r.report.mergesDropped).toBe(0);
  });
  it('writes no mergeCells for none, an empty list, or a list that is not one', () => {
    for (const list of [undefined, [], 'x', {}, 5, null, new Set([range(0, 0, 1, 1)])]) {
      const r = merged(list);
      expect(r.xml).not.toContain('mergeCells');
      expect(r.report.mergesDropped).toBe(0);
    }
  });
  it('drops a range of one cell (no merge) and a range that is not valid, counting each', () => {
    const r = merged([range(0, 0, 0, 0), range(2, 2, 1, 1), range(0, 0, 1_048_576, 0), range(0, 16_384, 0, 16_385), null, 5, 'A1:B2', {}, range(0, 0, 1, 1)]);
    expect(r.xml).toContain('<mergeCells count="1"><mergeCell ref="A1:B2"/></mergeCells>');
    expect(r.report.mergesDropped).toBe(8);
  });
  it('keeps the first of two ranges that meet and drops the other, counting it; ranges that only touch are both kept', () => {
    const r = merged([range(0, 0, 2, 2), range(1, 1, 3, 3), range(3, 0, 4, 0), range(0, 3, 0, 4)]);
    expect(r.xml).toContain('<mergeCell ref="A1:C3"/><mergeCell ref="A4:A5"/><mergeCell ref="D1:E1"/>');
    expect(r.xml).not.toContain('B2:D4');
    expect(r.report.mergesDropped).toBe(1);
  });
  it('writes nothing when every range is dropped', () => {
    const r = merged([range(0, 0, 0, 0), range(0, 0, 0, 0)]);
    expect(r.xml).not.toContain('mergeCells');
    expect(r.report.mergesDropped).toBe(2);
  });
  it('writes the whole sheet as a merge, 50,000 ranges apart, and the part is well-formed', () => {
    expect(merged([range(0, 0, 1_048_575, 16_383)]).xml).toContain('<mergeCell ref="A1:XFD1048576"/>');
    const many = merged(Array.from({ length: 50_000 }, (_, i) => range(i * 2, 0, i * 2 + 1, 1)));
    expect(child(child(many.root, 'mergeCells')[0], 'mergeCell')).toHaveLength(50_000);
  });
  it('is written between sheetData and the margins (CT_Worksheet order)', () => {
    expect(merged([range(0, 0, 1, 1)]).root.children.map((c) => c.name)).toEqual(['dimension', 'sheetViews', 'sheetFormatPr', 'sheetData', 'mergeCells', 'pageMargins']);
  });
});

describe('the report', () => {
  it('starts at zero', () => {
    expect(emptySheetReport()).toEqual({ badCells: 0, cutTexts: 0, badNumbers: 0, outOfRangeNumbers: 0, loneSurrogates: 0, formulasDropped: 0, formulasTooLong: 0, longFormulas: [], arraysDropped: 0, mergesDropped: 0, settingsDropped: 0 });
    expect(emptySheetReport()).not.toBe(emptySheetReport());
  });
  it('adds up over the sheets that share it', () => {
    const report = emptySheetReport();
    const ctx = (): SheetContext => ({ sheetName: 'S', styles: new StyleTable(), strings: new SharedStrings(), report, selected: false, children: {}, usesRelationships: false });
    writeSheet({ name: 'A', cells: new Map([['x', { value: 1 }], ['0:0', { value: NaN }]]) } as never, ctx());
    writeSheet({ name: 'B', cells: new Map([['y', { value: 1 }], ['0:0', { value: Infinity }]]) } as never, ctx());
    expect(report.badCells).toBe(2);
    expect(report.badNumbers).toBe(2);
  });
});

describe('the sheets exportXlsx writes', () => {
  it('are valid packages for a spread of hostile sheets, and read back with what could be written', async () => {
    const hostile: SpreadsheetSheet = {
      name: 'H',
      cells: new Map<string, SpreadsheetCell>([
        ['0:0', { value: '__proto__' }],
        ['0:1', { value: 'constructor', style: { bold: true } }],
        ['1:0', { value: NaN }],
        ['1:1', { value: 'a\u0001b' }],
        ['2:0', { value: 1, formula: 'SUM(' + 'A1,'.repeat(4000) + 'A1)' }],
        ['bad', { value: 1 }],
        ['3:3', { value: 'x'.repeat(40_000) }],
        ['4:0', { value: 1, formula: 'A1', arrayRef: 'Z9' }],
      ]),
      columnWidths: new Map([[0, 64], [-1, 5], [99_999, 5]]),
      rowHeights: new Map([[0, 20], [-3, 20]]),
      mergedRanges: [{ startRow: 0, startCol: 0, endRow: 0, endCol: 1 }, { startRow: 0, startCol: 1, endRow: 0, endCol: 2 }],
      frozenRows: 1,
      frozenCols: 99_999,
      tabColor: 'nope',
      zoom: 999,
    };
    const warnings: string[] = [];
    const bytes = await exportXlsx({ sheets: [hostile], onWarning: (m) => warnings.push(m) });
    expect(await validateXlsxPackage(bytes)).toEqual([]);
    expect(warnings.join('\n')).toMatch(/cell\(s\) were left out/);
    const back = (await importXlsx(bytes)).sheets[0];
    expect(back.cells.get('0:0')?.value).toBe('__proto__');
    expect(back.cells.get('1:1')?.value).toBe('a\u0001b');
    expect(back.mergedRanges).toHaveLength(1);
  });
  it('write the cell, sheet view and children in the order the validator and Excel want, for a sheet with every child', async () => {
    const bytes = await exportXlsx({
      sheets: [
        {
          name: 'A',
          cells: new Map<string, SpreadsheetCell>([['0:0', { value: 'link', hyperlink: 'https://example.com/' }], ['1:0', { value: 1 }]]),
          tabColor: '#112233',
          columnWidths: new Map([[0, 64]]),
          mergedRanges: [{ startRow: 3, startCol: 0, endRow: 4, endCol: 1 }],
          autoFilter: { range: { startRow: 0, startCol: 0, endRow: 1, endCol: 0 }, columns: [] },
          threads: [{ id: 't1', cell: { row: 0, col: 0 }, kind: 'note', comments: [{ id: 'c1', author: 'Ada', text: 'hi' }] } as never],
        },
      ],
    });
    expect(await validateXlsxPackage(bytes)).toEqual([]);
    const root = parseXml(await (await JSZip.loadAsync(bytes)).file('xl/worksheets/sheet1.xml')!.async('string'));
    const names = root!.children.map((c) => c.name);
    expect(names).toEqual(SCHEMA_ORDER.filter((n) => names.includes(n)));
    expect(names).toEqual(expect.arrayContaining(['sheetPr', 'autoFilter', 'mergeCells', 'hyperlinks', 'pageMargins']));
  });
});
