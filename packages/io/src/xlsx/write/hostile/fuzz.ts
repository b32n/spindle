import type { SpreadsheetCell, SpreadsheetCellStyle, SpreadsheetCfRule, SpreadsheetDataValidation, SpreadsheetConditionalFormat, SpreadsheetCommentThread, SpreadsheetExportInput, SpreadsheetFilterCriteria, SpreadsheetMergedRange, SpreadsheetSheet } from '@b32nio/spindle-shared/export/xlsx';

// ---------------------------------------------------------------------------
// Hostile models for the writer, made from a seed: the same seed is the same model (a small fixed generator, no clock, no `Math.random`).
// A model holds what the editor can hold or a hostile document or peer can make it hold: odd sheet names, every kind of value (the
// extremes of numbers, text with what XML cannot hold, lone surrogates), looks, column and row formats, merges, links, filters, sorts, notes
// and threads with every kind of date, defined names. `fuzz.test.ts` writes a few dozen of them and checks each package with the structural
// validator; `scripts/xlsx-fidelity/xsd-check.mts` writes 300 and checks them against the schema files.
// ---------------------------------------------------------------------------

/** A small generator (mulberry32): a function giving the next number in [0, 1). */
export function generator(seed: number): () => number {
  let a = seed >>> 0;
  return () => {
    a = (a + 0x6d2b79f5) >>> 0;
    let t = a;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

const NAMES = ['Sheet1', 'Data', 'a'.repeat(40), 'x[1]', 'Q:3*?', "'quoted'", 'History', 'História', 'back\\slash', 'a/b', '', ' ', 'Dup', 'dup', 'DUP', '😀😀😀😀😀😀😀😀😀😀😀😀😀😀😀😀😀'];
const NUMBERS = [0, -0, 1, -1, 0.1, 1e21, 1e-7, 5e-324, -1e-320, 1.7976931348623157e308, 9.99e307, 123456789.12345679, Number.NaN, Infinity, -Infinity, 2 ** 53];
const TEXTS = ['', 'text', ' lead', 'trail ', 'two\nlines', 'tab\t', '<&>"\'', '\u0001control', '\ud800lone', '\udc00lone', '😀', '=SUM(A1)', '#DIV/0!', '_x0041_', '\uFFFE\uFFFF', 'x'.repeat(33_000)];
const FORMULAS = ['A1+1', 'SUM(A1:A3)', '"text"&B1', 'IF(A1>1,"a","b")', 'x'.repeat(8_300), 'SUM(', ''];
const FORMATS = ['0.00', '#,##0', 'yyyy-mm-dd', '@', '[Red]0.0;[Blue]-0.0', '0.00%', 'General', '"x"0', '[$-409]d mmm', '\\0\\0'];
const COLORS = ['#ff0000', '#00ff00', '#123456', '#ABCDEF', 'red', '#12', 'rgb(1,2,3)', ''];
const BORDERS = ['thin', 'hair', 'dotted', 'dashed', 'dashDot', 'dashDotDot', 'double', 'medium', 'mediumDashed', 'mediumDashDot', 'mediumDashDotDot', 'slantDashDot', 'thick'] as const;
const DATES = ['2024-01-02T03:04:05Z', '2024-01-02T03:04:05', '2024-01-02T03:04:05.678+02:00', '2024-01-02', 'not a date', '', '0000-01-01T00:00:00Z', '+275760-09-13T00:00:00.000Z'];
const AUTHORS = ['Ann', 'Bob', '', 'A'.repeat(300), 'Ünï', '<&>', '\u0001x'];
// network-allow: addresses as test data for the writer's link check, never requested
const URLS = ['https://example.com/a', 'mailto:a@example.com', 'javascript:alert(1)', 'http://a b', '', 'https://example.com/' + 'p'.repeat(2_100), '#Sheet1!A1'];

const DV_TYPES = ['none', 'whole', 'decimal', 'list', 'date', 'time', 'textLength', 'custom', 'whole', 'list', 'custom', 'nope', 5, undefined];
const DV_OPERATORS = ['between', 'notBetween', 'equal', 'notEqual', 'lessThan', 'lessThanOrEqual', 'greaterThan', 'greaterThanOrEqual', 'near', 5, undefined];
const DV_FORMULAS = ['1', '=10', '"Yes,No"', '$A$1:$A$9', 'Other!A1:A3', '"say ""hi"""', 'ISNUMBER(A1)', 'IFS(A1=1,2)', '', ' ', 'x'.repeat(8_300), 'A1\u0001', 'SUM(', 5, null, undefined];
const DV_TEXTS = ['', 'ok', 'x'.repeat(32), 'x'.repeat(33), 'y'.repeat(255), 'y'.repeat(256), '<&>"\'', 'two\nlines', '\u0001control', '\ud800lone', 5, null, undefined];
const CF_FORMULAS = ['A1>1', '=MOD(A1,2)=0', '$B$1+IFS(A1=1,2)', 'A1>1', '1', 'SUM(A:A)', '', ' ', 'x'.repeat(8_300), 'A1\u0001', '"a""b"', 'SUM('];
const CF_VALUES = [{ type: 'min' }, { type: 'max' }, { type: 'min' }, { type: 'max' }, { type: 'percent', value: '50' }, { type: 'num', value: '7' }, { type: 'num', value: '5' }, { type: 'num', value: 'x' }, { type: 'percent', value: ' 50 ' }, { type: 'percentile', value: '1e2' }, { type: 'formula', value: '$A$1' }, { type: 'formula' }, { type: 'what' }, { type: 'num', value: '3', gte: false }, null, 5];
const CF_RAWS = [
  '<cfRule type="top10" rank="3"/>',
  '<cfRule type="colorScale"><colorScale><cfvo type="min"/><cfvo type="max"/><cfvo type="max"/><cfvo type="max"/><color rgb="FF000000"/><color rgb="FF000000"/><color rgb="FF000000"/><color rgb="FF000000"/></colorScale></cfRule>',
  '<cfRule type="expression"><formula>A1&gt;1</formula><extLst><ext uri="u"><y:a xmlns:y="urn:y"/></ext></extLst></cfRule>',
  '<cfRule type="expression"><formula>A1&gt;1</formula><extLst><ext uri="u"><a/><b/></ext></extLst></cfRule>',
  '<cfRule type="expression"><formula>A1&gt;1</formula><extLst><ext uri="u">text<y:a xmlns:y="urn:y"/></ext></extLst></cfRule>',
  '<x:cfRule xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main" type="duplicateValues"/>',
  '<cfRule type="top10" rank="3"/><cfRule type="top10" rank="3"/>',
  '<cfRule type="top10" rank="x"/>',
  '<cfRule type="nope"/>',
  '<!DOCTYPE a><cfRule type="top10" rank="3"/>',
  '<cfRule type="top10" rank="3" bogus="1"/>',
  '<cfRule type="expression"><formula>a & b</formula></cfRule>',
  '',
  'text',
  5,
];

/** A model for `seed`: one to four sheets, each as big as a few hundred cells at most. */
export function fuzzModel(seed: number): SpreadsheetExportInput {
  const next = generator(seed);
  const chance = (p: number): boolean => next() < p;
  const int = (n: number): number => Math.floor(next() * n);
  const pick = <T>(list: readonly T[]): T => list[int(list.length)];
  const some = <T>(max: number, make: (i: number) => T): T[] => Array.from({ length: int(max + 1) }, (_, i) => make(i));
  const range = (): SpreadsheetMergedRange => {
    const startRow = int(30);
    const startCol = int(12);
    return { startRow, startCol, endRow: startRow + int(4), endCol: startCol + int(4) };
  };
  const style = (): SpreadsheetCellStyle => ({
    ...(chance(0.4) && { bold: chance(0.5), italic: chance(0.5), underline: chance(0.5), strikethrough: chance(0.3) }),
    ...(chance(0.2) && { underlineStyle: pick(['double', 'singleAccounting', 'doubleAccounting'] as const) }),
    ...(chance(0.3) && { fontFamily: pick(['Arial', 'Calibri', '<b>', '']), fontSize: pick([0, 1, 8, 11, 72, 409, 410, -3, 10.5]) }),
    ...(chance(0.3) && { fontColor: pick(COLORS), backgroundColor: pick(COLORS) }),
    ...(chance(0.2) && { fillPattern: pick(['solid', 'gray125', 'lightUp', 'nope']), patternColor: pick(COLORS) }),
    ...(chance(0.3) && { horizontalAlign: pick(['left', 'center', 'right'] as const), verticalAlign: pick(['top', 'middle', 'bottom'] as const) }),
    ...(chance(0.2) && { wrapText: chance(0.5), shrinkToFit: chance(0.5), indent: pick([0, 1, 15, 16, 250, -1]), textRotation: pick([0, 45, 90, 180, 255, -90, 91]) }),
    ...(chance(0.3) && { border: { top: { style: pick(BORDERS), color: pick(COLORS) }, bottom: { style: pick(BORDERS) }, ...(chance(0.5) && { left: { style: pick(BORDERS) }, right: { style: pick(BORDERS), color: pick(COLORS) } }) } }),
  });
  const cell = (): SpreadsheetCell => {
    const kind = int(6);
    const c: SpreadsheetCell = { value: kind === 0 ? pick(NUMBERS) : kind === 1 ? pick(TEXTS) : kind === 2 ? chance(0.5) : kind === 3 ? null : kind === 4 ? int(100000) / 7 : int(10) };
    if (chance(0.2)) c.formula = pick(FORMULAS);
    if (c.formula !== undefined && chance(0.2)) c.cachedOnly = true;
    if (c.formula !== undefined && chance(0.15)) c.arrayRef = chance(0.5) ? 'A1:B2' : 'not a range';
    if (c.formula !== undefined && chance(0.1)) c.dynamicArray = true;
    if (chance(0.1)) c.inArray = true;
    if (chance(0.3)) c.style = style();
    if (chance(0.25)) c.numberFormat = { code: pick(FORMATS) };
    if (chance(0.1)) c.hyperlink = chance(0.5) ? pick(URLS) : { url: pick(URLS), location: pick(['Sheet1!A1', '', 'x']), tooltip: pick(['tip', '', '<t>']) };
    return c;
  };
  const thread = (): SpreadsheetCommentThread => ({
    row: pick([0, 1, 29, 1048575, -1, 3.5]),
    col: pick([0, 1, 11, 16383, -1]),
    kind: pick(['note', 'threaded'] as const),
    ...(chance(0.3) && { resolved: true as const }),
    comments: some(3, () => ({ author: pick(AUTHORS), ...(chance(0.3) && { authorId: pick(['id1', '', '{x}']) }), text: pick(TEXTS), ...(chance(0.5) && { date: pick(DATES) }) })),
  });
  const filterCriteria = (): SpreadsheetFilterCriteria =>
    pick<SpreadsheetFilterCriteria>([
      { kind: 'values', values: ['a', 'b', ''], ...(chance(0.5) && { blank: true as const }) },
      { kind: 'values', values: [], dateGroups: [{ year: 2024, month: 1, day: 2, grouping: 'day' }, { year: 2023, grouping: 'year' }] },
      { kind: 'custom', items: [{ operator: 'greaterThan', value: '1' }, { operator: 'equal', value: 'x' }], ...(chance(0.5) && { and: true as const }) },
      { kind: 'top10', top: chance(0.5), percent: chance(0.5), value: pick([1, 10, 0, 1000]) },
      { kind: 'dynamic', type: pick(['today', 'aboveAverage', 'nope']), ...(chance(0.5) && { value: 1 }) },
      { kind: 'color', cellColor: chance(0.5), ...(chance(0.7) && { color: pick(['#ff0000', '#00AA11', '#000000', 'red', '#fff', '#ff00zz']) }) },
      { kind: 'icon', iconSet: pick(['3Arrows', '5Quarters', '3Stars', '3Triangles', '5Boxes', 'NoIcons', 'nope']), iconId: pick([0, 2, 4, 9, 4294967295]) },
    ]);
  // conditional formats: every kind with values that are valid and that are not, formats, kept rules (valid and not), links to twins, odd priorities and ranges
  const cfValue = (): unknown => pick(CF_VALUES);
  const cfRule = (): SpreadsheetCfRule => {
    const kind = pick(['cellIs', 'cellIs', 'expression', 'top10', 'aboveAverage', 'duplicateValues', 'containsText', 'containsText', 'timePeriod', 'colorScale', 'colorScale', 'dataBar', 'dataBar', 'dataBar', 'iconSet', 'iconSet', 'opaque', 'nope', '__proto__']);
    const rule: Record<string, unknown> = { kind, priority: pick([1, 2, 2, 3, 40, -5, 2147483647, 2147483648, 1.5, 'x', undefined, Number.NaN]) };
    if (chance(0.15)) rule.stopIfTrue = pick([true, false, 'yes']);
    if (chance(0.4)) rule.format = pick([{ style: style(), ...(chance(0.5) && { numberFormat: { code: pick(FORMATS) } }) }, { style: style() }, { style: { bold: true } }, {}, 5, null]);
    if (kind === 'cellIs') Object.assign(rule, { operator: pick(['greaterThan', 'greaterThan', 'between', 'notBetween', 'equal', 'containsText', 'x']), formulas: Array.from({ length: pick([1, 1, 2, 2, 0, 3]) }, () => pick(CF_FORMULAS)) });
    if (kind === 'expression') Object.assign(rule, { formula: pick(CF_FORMULAS), ...(chance(0.3) && { fileType: pick(['containsBlanks', 'containsErrors', 'cellIs', 5]) }) });
    if (kind === 'top10') Object.assign(rule, { rank: pick([1, 3, 10, 0, -1, 2.5, 'x', 4294967295]), ...(chance(0.3) && { percent: true }), ...(chance(0.3) && { bottom: true }) });
    if (kind === 'aboveAverage') Object.assign(rule, { ...(chance(0.4) && { below: true }), ...(chance(0.4) && { equalAverage: true }), ...(chance(0.4) && { stdDev: pick([1, 3, 0, -1, 'x']) }) });
    if (kind === 'duplicateValues' && chance(0.5)) rule.unique = true;
    if (kind === 'containsText') Object.assign(rule, { match: pick(['contains', 'notContains', 'beginsWith', 'endsWith', 'x']), text: pick(['a', 'a"b', '', 'x'.repeat(300), 'x'.repeat(255), '\u0001', '\ud800', 5, '<&>']) });
    if (kind === 'timePeriod') rule.period = pick(['today', 'thisWeek', 'last7Days', 'nextMonth', 'x', 5]);
    if (kind === 'colorScale') rule.stops = Array.from({ length: pick([2, 3, 3, 1, 4]) }, () => ({ value: cfValue(), color: pick(COLORS) }));
    if (kind === 'dataBar') Object.assign(rule, { min: cfValue(), max: cfValue(), color: pick(COLORS), ...(chance(0.4) && { minLength: pick([0, 10, 100, 101, -1, 'x']) }), ...(chance(0.4) && { maxLength: pick([0, 90, 100, 101]) }), ...(chance(0.3) && { showValue: false }), ...(chance(0.3) && { extId: pick(['{E1B1C2D3-0001-4A00-8000-000000000001}', '{x}', 5]) }) });
    if (kind === 'iconSet') Object.assign(rule, { iconSet: pick(['3Arrows', '4Rating', '5Quarters', '3Stars', '__proto__', 5]), thresholds: Array.from({ length: pick([3, 3, 4, 5, 2]) }, cfValue), ...(chance(0.3) && { showValue: false }), ...(chance(0.3) && { percent: false }), ...(chance(0.3) && { reverse: true }) });
    if (chance(0.3)) rule.raw = pick(CF_RAWS);
    return rule as unknown as SpreadsheetCfRule;
  };
  const cfBlock = (): SpreadsheetConditionalFormat => ({
    ranges: some(3, () => pick([range(), range(), { startRow: 5, startCol: 5, endRow: 1, endCol: 1 }, { startRow: 0, startCol: 0, endRow: 1048576, endCol: 0 }, null as unknown as SpreadsheetMergedRange])),
    rules: some(4, cfRule),
    ...(chance(0.1) && { pivot: true as const }),
  });
  const sheet = (index: number): SpreadsheetSheet => {
    const cells = new Map<string, SpreadsheetCell>();
    for (let i = int(300); i >= 0; i--) cells.set(`${int(40)}:${int(14)}`, cell());
    if (chance(0.1)) cells.set(pick(['1048575:16383', '0:16383', '1048575:0', '1048576:0', '0:16384']), cell());
    const s: SpreadsheetSheet = { name: chance(0.7) ? `Sheet${index + 1}` : pick(NAMES), cells };
    if (chance(0.5)) s.columnWidths = new Map(some(8, () => [int(14), pick([0, 8, 64, 100, 7000, -5, 12.5])] as const));
    if (chance(0.4)) s.rowHeights = new Map(some(8, () => [int(40), pick([0, 15, 20, 410, -5, 22.25])] as const));
    if (chance(0.3)) s.hiddenRows = new Set(some(5, () => int(40)));
    if (chance(0.3)) s.hiddenCols = new Set(some(5, () => int(14)));
    // a format given to a whole column or row: the kind of thing a sheet file spells out with a `style` on its `col` and `row`
    if (chance(0.6)) s.columnStyles = new Map(some(6, () => [int(14), { ...(chance(0.7) && { style: style() }), ...(chance(0.5) && { numberFormat: { code: pick(FORMATS) } }) }] as const));
    if (chance(0.4)) s.rowStyles = new Map(some(6, () => [int(40), { ...(chance(0.7) && { style: style() }), ...(chance(0.5) && { numberFormat: { code: pick(FORMATS) } }) }] as const));
    if (chance(0.2)) s.defaultColumnWidth = pick([64, 0, 7000, -1]);
    if (chance(0.2)) s.defaultRowHeight = pick([20, 0, 500, -1]);
    if (chance(0.4)) {
      s.frozenRows = pick([0, 1, 5, 1_048_576]);
      s.frozenCols = pick([0, 1, 3, 16_384]);
    }
    if (chance(0.2)) s.visibility = pick(['visible', 'hidden', 'veryHidden'] as const);
    if (chance(0.3)) s.tabColor = pick(COLORS);
    if (chance(0.3)) s.zoom = pick([100, 10, 400, 9, 401, 55.5, 0]);
    if (chance(0.3)) s.showGridLines = chance(0.5);
    if (chance(0.2)) s.rtl = true;
    if (chance(0.4)) s.mergedRanges = some(6, range);
    if (chance(0.3)) s.autoFilter = { range: range(), columns: some(3, (i) => ({ column: i, criteria: filterCriteria(), ...(chance(0.2) && { hiddenButton: true as const }) })), ...(chance(0.2) && { incomplete: true as const }) };
    if (chance(0.3)) s.sortState = { range: range(), ...(chance(0.3) && { columnSort: true as const }), ...(chance(0.3) && { caseSensitive: true as const }), conditions: some(3, (i) => ({ column: i, ...(chance(0.5) && { descending: true as const }), ...(chance(0.2) && { sortBy: pick(['cellColor', 'fontColor', 'icon'] as const) }), ...(chance(0.3) && { color: pick(['#ff0000', 'red']) }), ...(chance(0.2) && { iconSet: pick(['3Arrows', '3Stars', 'nope']), iconId: pick([0, 2, 5]) }), ...(chance(0.1) && { customList: pick(['a,b', '', 'x'.repeat(300)]) }) })) };
    if (chance(0.4)) s.threads = some(6, thread);
    if (chance(0.6)) s.conditionalFormats = some(4, cfBlock);
    // data validations (S18): every type and operator, values that are valid and values that are not, flags, messages over the limits, odd ranges, the settings of the list
    if (chance(0.6)) {
      s.dataValidations = some(5, () => {
        const dv: Record<string, unknown> = { ranges: some(3, () => pick([range(), range(), { startRow: 5, startCol: 5, endRow: 1, endCol: 1 }, { startRow: 0, startCol: 0, endRow: 1048576, endCol: 0 }, null])), type: pick(DV_TYPES) };
        if (chance(0.6)) dv.operator = pick(DV_OPERATORS);
        if (chance(0.8)) dv.formula1 = pick(DV_FORMULAS);
        if (chance(0.5)) dv.formula2 = pick(DV_FORMULAS);
        for (const flag of ['allowBlank', 'hideDropDown', 'showInputMessage', 'showErrorMessage']) if (chance(0.4)) dv[flag] = pick([true, false, 'yes']);
        if (chance(0.3)) dv.errorStyle = pick(['warning', 'information', 'stop', 'loud', 5]);
        if (chance(0.1)) dv.imeMode = pick(['off', 'hiragana', 'x', 5]);
        for (const field of ['errorTitle', 'error', 'promptTitle', 'prompt']) if (chance(0.4)) dv[field] = pick(DV_TEXTS);
        return dv as unknown as SpreadsheetDataValidation;
      });
      if (chance(0.5)) s.dataValidationSettings = pick([{ disablePrompts: true, xWindow: 3, yWindow: 4 }, { xWindow: -1 }, { yWindow: 4294967296 }, { disablePrompts: 'x' }, {}, 5, null] as never);
    }
    if (chance(0.4)) s.opaque = { fragments: [{ element: 'extLst', xml: '<extLst><ext uri="{u}"><y:g xmlns:y="urn:y">{E1B1C2D3-0001-4A00-8000-000000000001}</y:g></ext></extLst>' }] };
    return s;
  };
  const sheets = Array.from({ length: 1 + int(4) }, (_, i) => sheet(i));
  const input: SpreadsheetExportInput = { sheets };
  if (chance(0.5)) input.definedNames = some(4, (i) => ({ name: pick([`Name${i}`, 'A1', '_xlnm.Print_Area', '1bad', '', 'x'.repeat(300)]), formula: pick(['Sheet1!$A$1:$B$2', '"text"', '1+1', '']), ...(chance(0.5) && { sheetIndex: pick([0, 1, 9, -1]) }), ...(chance(0.2) && { hidden: true }), ...(chance(0.2) && { comment: pick(['c', '<&>', '']) }) }));
  if (chance(0.4)) input.metadata = { title: pick(['T', '', '\u0001x']), creator: pick(['C', '<&>']), ...(chance(0.5) && { created: new Date(Date.UTC(2024, 0, 2, 3, 4, 5)), modified: pick([new Date(Number.NaN), new Date(Date.UTC(2025, 5, 6))]) }), ...(chance(0.3) && { application: 'App', appVersion: '1.0' }) };
  if (chance(0.3)) input.activeSheetIndex = pick([0, 1, 7, -1]);
  if (chance(0.2)) input.date1904 = true;
  if (chance(0.2)) input.calc = pick([{}, { fullCalcOnLoad: true }, { calcId: 191029, calcMode: 'manual', refMode: 'R1C1', iterate: true, iterateCount: 50, iterateDelta: 0.01, fullPrecision: false, calcOnSave: false, concurrentCalc: false, forceFullCalc: true }]);
  return input;
}
