import { readdirSync, readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import type { SpreadsheetCell, SpreadsheetCellStyle, SpreadsheetImportResult, SpreadsheetSheet } from '@b32nio/spindle-shared/export/xlsx';
import { ImportError } from '../common/import-error';
import { importXlsx } from './reader';
import { oldReader as importXlsxExceljs } from './oracle/old-reader';
import { isDateFormat } from './read/cell-style';
import { checkLinkAddress } from './links';
import { numberFormatCode } from './read/styles';
import { corpus, MAIN_NS, REL_NS, workbookZip } from './read/test-support';
import { exportXlsx } from './writer';
import { validateXlsxPackage } from './validate-package';

// ---------------------------------------------------------------------------
// The differential test (S2): the own reader (`importXlsx`) against what the `exceljs` reader it replaced gave (`importXlsxExceljs` here is the frozen oracle of
// `oracle/`: `exceljs` was removed in S14, its results over these files are kept as data) over the whole corpus and the e2e files. On everything the old reader produced the output must
// be identical, apart from the differences below (the generated workbooks at the end are held to the model they were made from instead). Each is an improvement, named here, and a difference that is not one of them
// fails the test; the corpus run also pins how often each one happens, so a new difference cannot hide among the old ones.
//
//   colourResolved          a theme, indexed or tinted colour (font, fill, border) the old reader dropped is now its #rrggbb
//   sharedFormulaExpanded   a cell of a shared formula group the old reader read as a plain value (it could not find the
//                           master) now has its formula, moved by its distance from the master
//   falsyResult             a formula whose saved result is 0 or FALSE had the value null (the old reader dropped a falsy result)
//   formulaKept             a cell that is a hyperlink and a formula keeps both (the old reader kept the link and the value)
//   linkOnRange             a link on a range (`A1:B3`) reaches every cell of it (the old reader only linked a cell named
//                           alone)
//   linkObject              a link with a tooltip (S10) is an object `{ url, tooltip }`; the old reader gave the address alone
//   linkInternal            an internal link (`location`, S10) is `{ location }`; the old reader gave no link
//   linkRefused             a link whose address is not http, https, mailto or tel (a script, file or relative address, one with a control character
//                           or over 2,083 characters, S10) is not a link of the editor: the cell keeps its text only
//   linkEncoded             a mailto or tel address with plain spaces is written with each space as %20 (S10, `xlsx.links.addressEncoded`); the old reader
//                           gave the address as typed
//   builtinFormat           a built-in number format id shows its en-US code (the table of `styles-scan`, as the loss
//                           detector uses it) where the old reader used its own table (`mm-dd-yy` for id 14) or had none
//   dateFloat               a date serial (a cell whose number format is a date format) that went through a JavaScript Date
//                           and back differs by under a millisecond; the new reader returns the number as written
//   escapeKept              a number format code whose backslash escapes are kept where the backslash is what makes the character
//                           a literal (`0\\ \\d`, `0.0\\"`, `0\\.00`): the old reader dropped every escape (its `numfmt-xform.js`
//                           regex), which changed what such a code means; the two differ only by those escapes, and the code
//                           must be one of ESCAPE_IMPROVEMENTS, each with its reason
//   date1904Kept           in a 1904 workbook (S7) a number whose format the old reader took for a date is kept as the file has it: the
//                           old reader moved it by 1462 days to a 1900 serial; the own reader keeps the serial and the workbook says
//                           `date1904`, so the editor counts from 1904-01-01 and writes the file back unshifted
//   hiddenActive            the active tab is a hidden or very hidden sheet (S7): the old reader made it the active sheet, the own reader never does (the next sheet with a tab is)
//   sheetProperties         a sheet's visibility (hidden, very hidden), tab colour, zoom, hidden grid lines or right-to-left view (S7): the old reader had no such fields
//   patternFill             a pattern fill (`darkGray`, `lightGrid`...) the old reader dropped: the style has `fillPattern` and `patternColor`
//   borderStyle             a border side of one of the seven line styles the old reader's set lacked (`hair`, `dashDot`, `dashDotDot`,
//                           `mediumDashed`, `mediumDashDot`, `mediumDashDotDot`, `slantDashDot`), which it read as `thin`
//   textLayout              an underline variant (`underlineStyle`), an indent or shrink-to-fit the old reader dropped
//   lineFormats             a sheet's column and row default formats and its default column width and row height (the old
//                           reader had no such fields)
//   sizePastLastCell        a column's width or hidden state, or a row's height or hidden state, past the last cell: the old reader dropped
//                           them (it stopped at the last cell), the own reader keeps them as it keeps the default formats of the same columns and rows
//   comments                a sheet's notes and threaded comments (S9, `threads`): the old reader imported no comments at all
//   newWarning              a warning the old reader did not have, of one of the kinds listed in NEW_WARNINGS (a missing
//                           relationship, a duplicate sheet name, a damaged sheet, a cell that is not a number or a date, content kept as
//                           written (S15) that was left out: a part nothing names, an element that is not valid); any
//                           other new warning is a difference that fails the test
//
// What the old reader could not read at all (it threw) is listed separately: the own reader must read it or refuse it with an
// ImportError. The other way round is a regression: where the old reader read a file the own reader must too, and where both
// throw the error code must be the same. A file for which that does not hold is named in REFUSED_NOW or CODE_DIFFERENCES below,
// with the reason; nothing else is allowed, and an entry that stops being true fails the test.
// ---------------------------------------------------------------------------

interface Entry {
  id: string;
  filename: string;
  generatedAtRuntime?: boolean;
  expectImportError?: boolean;
}
const manifest = JSON.parse(readFileSync(resolve(__dirname, '../../../../fixtures/xlsx/manifest.json'), 'utf8')) as { fixtures: Entry[] };
/**
 * Fixtures added to the corpus after the oracle was frozen: the old reader was never run on them and cannot be (it is gone), so they have no entry and are not
 * compared. Each is held to its own goldens (`fixtures/xlsx/goldens`), and the test below keeps this list honest: the oracle has no entry for exactly these.
 */
const AFTER_THE_ORACLE: ReadonlySet<string> = new Set(['formula-too-long', 'filters-icons-x14', 'filters-colour', 'opaque-extras', 'edge-opaque-hostile', 'grid-objects', 'grid-hostile-svg', 'grid-svg-budget', 'grid-svg-gradient', 'grid-charts', 'cf-rules', 'cf-kept', 'cf-hostile', 'dv-rules', 'dv-kept', 'dv-hostile']);
const committed = manifest.fixtures.filter((f) => !f.generatedAtRuntime && !AFTER_THE_ORACLE.has(f.id));

type Category =
  | 'colourResolved'
  | 'sharedFormulaExpanded'
  | 'falsyResult'
  | 'formulaKept'
  | 'linkOnRange'
  | 'linkObject'
  | 'linkInternal'
  | 'linkRefused'
  | 'linkEncoded'
  | 'builtinFormat'
  | 'dateFloat'
  | 'patternFill'
  | 'borderStyle'
  | 'textLayout'
  | 'lineFormats'
  | 'sizePastLastCell'
  | 'escapeKept'
  | 'date1904Kept'
  | 'sheetProperties'
  | 'hiddenActive'
  | 'comments'
  | 'newWarning';

/**
 * The codes (as the own reader gives them, backslashes kept) that differ from the old reader's on purpose, each with why. The old
 * reader's code is the same with every `\\x` replaced by `x`. `notDate`: the old code reads as a date (a day, month or hour letter
 * that the escape had made a literal), so in a 1904 workbook the old reader moved its numbers by 1462 days.
 */
const ESCAPE_IMPROVEMENTS: Record<string, { reason: string; notDate?: boolean }> = {
  '0.0\\"': { reason: 'inches: the escaped quote is a literal; unescaped it leaves an unbalanced quote that may make the exported file invalid' },
  '0 \\m': { reason: 'an escaped m is the letter, not a month token', notDate: true },
  '0 \\d': { reason: 'an escaped d is the letter, not a day token', notDate: true },
  '0\\h': { reason: 'an escaped h is the letter, not an hour token', notDate: true },
  '\\*0\\*': { reason: 'escaped asterisks are literals; unescaped they are fill syntax' },
  '\\@': { reason: 'an escaped at sign is a literal, not the text placeholder' },
  '0\\.00': { reason: 'an escaped dot is a literal, not the decimal point' },
  '0\\,0': { reason: 'an escaped comma is a literal, not the thousands separator' },
  '0\\%': { reason: 'an escaped percent sign is a literal, it does not scale by 100' },
  '0\\\\': { reason: 'an escaped backslash is a literal; unescaped it escapes whatever follows' },
  '"C:\\Temp"0': { reason: 'a backslash inside quotes is a backslash, not an escape' },
};

const dropEscapes = (code: string): string => code.replace(/\\(.)/g, '$1');

/** The old reader's test for a date format (`exceljs`'s `isDateFmt`): `y m d h M s b` outside `[...]` and quotes, case-sensitive. */
const oldIsDate = (code: string): boolean => /[ymdhMsb]/.test(code.replace(/\[[^\]]*]/g, '').replace(/"[^"]*"/g, ''));

/** Files the old reader read and the own reader refuses, by id, with why. (Empty rows are not allowed: a regression is not an exception.) */
const REFUSED_NOW: Record<string, string> = {
  'edge-no-workbook':
    'a package whose root relationship names a workbook part that is not there: the old reader returned no sheets (the editor layer then raised "The file contains no worksheets."); the own reader refuses it as corrupt, with a message that says what is missing. A file that cannot be opened either way.',
};

/** Files both readers refuse with different codes, by id: the old code, the new one, and why. */
const CODE_DIFFERENCES: Record<string, { old: string; new: string; reason: string }> = {};

/** The kinds of warning the own reader adds. */
const NEW_WARNINGS: RegExp[] = [
  /^The workbook has more than one sheet named /,
  /^The sheet ".*" has no usable relationship \(/,
  /^[^:]+: \d+ hyperlink\(s\) with .* were kept as plain text /,
  /^The hyperlink at .* names the relationship .*, which the sheet does not have\.$/,
  /^The sheet ".*" is not well-formed XML; it was read as far as the damage/,
  /^[^!]+![A-Z]+\d+: ".*" is not a (number|date); imported as text$/,
  // kept content (S15): the old reader kept none, so what the own reader cannot keep (a part no relationship names) is told
  /^.+: part was not kept: no relationship of the workbook or of a kept sheet or part names it\.$/,
];

/** The old reader's name for a built-in number format, and the code the own reader gives it. */
const BUILTIN_RENAMES: Record<string, string> = {
  'mm-dd-yy': 'm/d/yyyy',
  'm/d/yy "h":mm': 'm/d/yyyy h:mm',
  '#,##0 ;(#,##0)': '#,##0_);(#,##0)',
  '#,##0 ;[Red](#,##0)': '#,##0_);[Red](#,##0)',
  '#,##0.00 ;(#,##0.00)': '#,##0.00_);(#,##0.00)',
  '#,##0.00 ;[Red](#,##0.00)': '#,##0.00_);[Red](#,##0.00)',
  mmss: 'mm:ss.0',
  'mmss.0': 'mm:ss.0',
};

/** What the e2e files show of the named improvements: the files with column or row default formats or a default column width (S6), and the chart part of the frozen features workbook that no drawing names (told, S15); the rest are identical. */
const E2E_IMPROVEMENTS: Record<string, number> = { lineFormats: 5, newWarning: 1 };

const addressOf = (key: string): string => {
  const [r, c] = key.split(':').map(Number);
  let letters = '';
  for (let n = c + 1; n > 0; n = Math.floor((n - 1) / 26)) letters = String.fromCharCode(65 + ((n - 1) % 26)) + letters;
  return `${letters}${r + 1}`;
};

/** The old reader's cell with everything the own reader adds on the side removed. */
const plain = (c: SpreadsheetCell | undefined): SpreadsheetCell | undefined => {
  if (c === undefined) return undefined;
  const { styleIndex: _s, sharedString: _h, formulaInfo: _f, ...rest } = c;
  return rest;
};

const COLOUR_KEYS = ['fontColor', 'backgroundColor'] as const;

/** The border line styles the old reader's set lacked (it read them as `thin`). */
const NEW_BORDER_STYLES: ReadonlySet<string> = new Set(['hair', 'dashDot', 'dashDotDot', 'mediumDashed', 'mediumDashDot', 'mediumDashDotDot', 'slantDashDot']);

function compareStyle(o: SpreadsheetCellStyle | undefined, n: SpreadsheetCellStyle | undefined, seen: Category[]): string | undefined {
  const strip = (s: SpreadsheetCellStyle | undefined, isNew: boolean): Record<string, unknown> => {
    if (s === undefined) return {};
    const { fontColor: _a, backgroundColor: _b, border, ...rest } = s;
    const out: Record<string, unknown> = { ...rest };
    if (isNew) {
      // the named improvements: what the old reader had no field for (taken out, and counted)
      if (out.fillPattern !== undefined) {
        delete out.fillPattern;
        delete out.patternColor;
        seen.push('patternFill');
      }
      for (const key of ['underlineStyle', 'indent', 'shrinkToFit']) {
        if (out[key] !== undefined) {
          delete out[key];
          seen.push('textLayout');
        }
      }
    }
    if (border) {
      const sides: Record<string, unknown> = {};
      for (const side of ['top', 'right', 'bottom', 'left'] as const) {
        const b = border[side];
        if (!b) continue;
        if (isNew && NEW_BORDER_STYLES.has(b.style)) {
          sides[side] = { style: 'thin' };
          seen.push('borderStyle');
        } else sides[side] = { style: b.style };
      }
      out.border = sides;
    }
    return out;
  };
  const so = strip(o, false);
  const sn = strip(n, true);
  if (JSON.stringify(so) !== JSON.stringify(sn)) return `style ${JSON.stringify(so)} vs ${JSON.stringify(sn)}`;
  // colours: what the old reader had, the new one has too, and it may have more
  let added = false;
  for (const key of COLOUR_KEYS) {
    if (o?.[key] !== undefined && o[key] !== n?.[key]) return `${key} ${o[key]} vs ${n?.[key]}`;
    if (o?.[key] === undefined && n?.[key] !== undefined) added = true;
  }
  for (const side of ['top', 'right', 'bottom', 'left'] as const) {
    const oc = o?.border?.[side]?.color;
    const nc = n?.border?.[side]?.color;
    if (oc !== undefined && oc !== nc) return `border ${side} colour ${oc} vs ${nc}`;
    if (oc === undefined && nc !== undefined) added = true;
  }
  if (added) seen.push('colourResolved');
  return undefined;
}

/** A day, in serial units, is 86,400,000 ms: a round trip through a JavaScript Date is good to a millisecond. */
const ONE_MS = 1 / 86_400_000;

function compareCell(
  key: string,
  sheet: SpreadsheetSheet,
  o: SpreadsheetCell,
  n: SpreadsheetCell,
  newStyleIndex: number | undefined,
  newStyles: SpreadsheetImportResult['styles'],
  oldWarnings: string[],
  seen: Category[],
  date1904: boolean
): string | undefined {
  const at = `${sheet.name}!${addressOf(key)}`;
  if (o.value !== n.value) {
    // (the old reader's text of a link may be a Date, when the cell is a number with a date format)
    if ((o.value as unknown) instanceof Date && typeof n.value === 'number' && isDateFormat(n.numberFormat?.code) && Math.abs((o.value as unknown as Date).getTime() / 86_400_000 + 25_569 - n.value) <= 1e-6) seen.push('dateFloat');
    else if (typeof o.value === 'number' && typeof n.value === 'number' && isDateFormat(n.numberFormat?.code) && Math.abs(o.value - n.value) <= ONE_MS) seen.push('dateFloat');
    else if (date1904 && typeof o.value === 'number' && typeof n.value === 'number' && o.value - n.value === 1462 && o.numberFormat !== undefined && oldIsDate(o.numberFormat.code)) seen.push('date1904Kept');
    else if (o.value === null && (n.value === 0 || n.value === false || n.value === '') && o.formula === n.formula) seen.push('falsyResult');
    else return `${at}: value ${JSON.stringify(o.value)} vs ${JSON.stringify(n.value)}`;
  }
  if (o.formula !== n.formula) {
    if (o.formula === undefined && n.formula !== undefined && oldWarnings.some((w) => w.startsWith(`${at}: shared formula`))) seen.push('sharedFormulaExpanded');
    else if (o.formula === undefined && n.formula !== undefined && o.hyperlink !== undefined) seen.push('formulaKept');
    else return `${at}: formula ${o.formula} vs ${n.formula}`;
  }
  const link = n.hyperlink;
  if (typeof link === 'object') {
    const ranged = (sheet.details?.hyperlinks ?? []).some((h) => h.ref.includes(':') && h.target === link.url);
    if (link.url !== undefined && o.hyperlink === link.url) seen.push('linkObject');
    else if (link.url !== undefined && o.hyperlink === undefined && ranged) seen.push('linkOnRange');
    else if (link.location !== undefined && o.hyperlink === undefined) seen.push('linkInternal');
    else return `${at}: hyperlink ${o.hyperlink} vs ${JSON.stringify(link)}`;
  } else if (o.hyperlink !== n.hyperlink) {
    const ranged = (sheet.details?.hyperlinks ?? []).some((h) => h.ref.includes(':') && h.target === n.hyperlink);
    if (o.hyperlink === undefined && ranged) seen.push('linkOnRange');
    else if (o.hyperlink !== undefined && n.hyperlink === undefined && !checkLinkAddress(o.hyperlink).ok) seen.push('linkRefused');
    else if (typeof o.hyperlink === 'string' && n.hyperlink === o.hyperlink.split(' ').join('%20') && /^(?:mailto|tel):/i.test(o.hyperlink)) seen.push('linkEncoded');
    else return `${at}: hyperlink ${o.hyperlink} vs ${n.hyperlink}`;
  }
  const oc = o.numberFormat?.code;
  const nc = n.numberFormat?.code;
  if (oc !== nc) {
    // a built-in id: the new code is the table's code for the id of the cell's format, and the old one was missing or its own name for it
    const id = newStyleIndex === undefined ? undefined : newStyles?.cellXfs[newStyleIndex]?.numFmtId;
    const builtin = id === undefined || newStyles === undefined || newStyles.numFmts.some((f) => f.id === id) ? undefined : numberFormatCode(newStyles, id);
    if (nc !== undefined && nc === builtin && (oc === undefined || BUILTIN_RENAMES[oc] === nc)) seen.push('builtinFormat');
    else if (nc !== undefined && oc !== undefined && ESCAPE_IMPROVEMENTS[nc] !== undefined && dropEscapes(nc) === oc) seen.push('escapeKept');
    else return `${at}: number format ${oc} vs ${nc}`;
  }
  const style = compareStyle(o.style, n.style, seen);
  return style === undefined ? undefined : `${at}: ${style}`;
}

/** Differences between the two results: those that are not one of the named improvements, and the named ones that were seen. */
function compare(o: SpreadsheetImportResult, n: SpreadsheetImportResult): { unexplained: string[]; seen: Category[] } {
  const unexplained: string[] = [];
  const seen: Category[] = [];
  if (o.activeSheetIndex !== n.activeSheetIndex) {
    // the old reader's active sheet is one that has no tab in the editor: the own reader's is the next one that has
    if (o.activeSheetIndex !== undefined && n.sheets[o.activeSheetIndex]?.visibility !== undefined) seen.push('hiddenActive');
    else unexplained.push(`active sheet ${o.activeSheetIndex} vs ${n.activeSheetIndex}`);
  }
  if (o.sheets.length !== n.sheets.length) return { unexplained: [`${o.sheets.length} sheets vs ${n.sheets.length}`], seen };
  o.sheets.forEach((os, i) => {
    const ns = n.sheets[i];
    if (os.name !== ns.name) unexplained.push(`sheet ${i} name ${os.name} vs ${ns.name}`);
    const keys = new Set([...os.cells.keys(), ...ns.cells.keys()]);
    for (const key of keys) {
      const oc = plain(os.cells.get(key));
      const nc = plain(ns.cells.get(key));
      const newStyleIndex = ns.cells.get(key)?.styleIndex;
      if (oc === undefined || nc === undefined) unexplained.push(`${os.name}!${addressOf(key)}: ${oc === undefined ? 'only in the new reader' : 'only in the old reader'}`);
      else {
        const problem = compareCell(key, ns, oc, nc, newStyleIndex, n.styles, o.warnings, seen, n.workbook?.date1904 === true);
        if (problem) unexplained.push(problem);
      }
    }
    // (the 15 points / 20 pixels every file spells out is the editor's own default, not a difference)
    if ((os as SpreadsheetSheet).threads === undefined && ns.threads !== undefined) seen.push('comments');
    else if (asJsonThreads(os.threads) !== asJsonThreads(ns.threads)) unexplained.push(`${os.name}.threads differ`);
    if (ns.visibility !== undefined || ns.tabColor !== undefined || ns.zoom !== undefined || ns.showGridLines !== undefined || ns.rtl !== undefined) seen.push('sheetProperties');
    if (ns.columnStyles || ns.rowStyles || ns.defaultColumnWidth !== undefined || (ns.defaultRowHeight !== undefined && ns.defaultRowHeight !== 20)) seen.push('lineFormats');
    const asJson = (v: unknown) => JSON.stringify(v, (_k, x) => (x instanceof Map ? [...x] : x instanceof Set ? [...x] : x));
    // the last cell (both readers have the same cells here: a difference in them is reported above)
    let lastRow = -1;
    let lastCol = -1;
    for (const key of ns.cells.keys()) {
      const [r, c] = key.split(':').map(Number);
      lastRow = Math.max(lastRow, r);
      lastCol = Math.max(lastCol, c);
    }
    const pastLastCell: Record<string, { last: number; index: (e: unknown) => number }> = {
      columnWidths: { last: lastCol, index: (e) => (e as [number, number])[0] },
      rowHeights: { last: lastRow, index: (e) => (e as [number, number])[0] },
      hiddenCols: { last: lastCol, index: (e) => e as number },
      hiddenRows: { last: lastRow, index: (e) => e as number },
    };
    for (const field of ['columnWidths', 'rowHeights', 'hiddenCols', 'hiddenRows', 'frozenRows', 'frozenCols', 'mergedRanges'] as const) {
      if (asJson(os[field] ?? null) === asJson(ns[field] ?? null)) continue;
      // a size or a hidden state past the last cell: what the old reader has is what the new one has up to the last cell, and the new one has more past it
      const rule = pastLastCell[field];
      const oldEntries = rule ? [...((os[field] ?? []) as Iterable<unknown>)] : [];
      const newEntries = rule ? [...((ns[field] ?? []) as Iterable<unknown>)] : [];
      if (rule && asJson(newEntries.filter((e) => rule.index(e) <= rule.last)) === asJson(oldEntries) && newEntries.some((e) => rule.index(e) > rule.last)) seen.push('sizePastLastCell');
      else unexplained.push(`${os.name}.${field} ${asJson(os[field])} vs ${asJson(ns[field])}`);
    }
  });
  // warnings: those of the old reader that are still true remain; the shared-formula ones go with the formulas they were about
  for (const w of o.warnings) {
    if (!n.warnings.includes(w) && !/shared formula without a resolvable expression/.test(w)) unexplained.push(`old warning missing: ${w}`);
  }
  for (const w of n.warnings.filter((x) => !o.warnings.includes(x))) {
    if (NEW_WARNINGS.some((re) => re.test(w))) seen.push('newWarning');
    else unexplained.push(`new warning of no listed kind: ${w}`);
  }
  return { unexplained, seen };
}

const asJsonThreads = (v: unknown): string => JSON.stringify(v ?? null);

const tally = (seen: Category[]): Record<string, number> => {
  const out: Record<string, number> = {};
  for (const c of seen) out[c] = (out[c] ?? 0) + 1;
  return out;
};

describe('differential: own reader against the exceljs reader, over the corpus', () => {
  const both = async (bytes: Uint8Array) => {
    const o = await importXlsxExceljs(bytes).then((r) => ({ r }), (e: unknown) => ({ e }));
    const n = await importXlsx(bytes).then((r) => ({ r }), (e: unknown) => ({ e }));
    return { o, n };
  };

  it('has the corpus it expects', () => {
    expect(committed.length).toBeGreaterThanOrEqual(40);
  });

  it('leaves out only the fixtures the oracle has no entry for (added after it was frozen), and every other file of the manifest has one', async () => {
    for (const f of manifest.fixtures.filter((x) => AFTER_THE_ORACLE.has(x.id))) {
      await expect(importXlsxExceljs(corpus(f.filename))).rejects.toThrow(/frozen oracle has no entry/);
    }
    expect([...AFTER_THE_ORACLE].filter((id) => !manifest.fixtures.some((f) => f.id === id))).toEqual([]);
    for (const f of committed) await importXlsxExceljs(corpus(f.filename)).catch((e: Error) => expect(e.message).not.toMatch(/frozen oracle has no entry/));
  });

  it.each(committed.map((f) => [f.id, f.filename]))('%s: identical output where the old reader had output, apart from the named improvements', async (id, filename) => {
    const { o, n } = await both(corpus(filename));
    // the own reader never throws anything but an ImportError
    if ('e' in n) expect(n.e).toBeInstanceOf(ImportError);
    if ('e' in o) {
      // the old reader threw: the own reader reads the file, or refuses it with the same code (unless the difference is listed)
      if ('e' in n) {
        const listed = CODE_DIFFERENCES[id];
        const codes = { old: (o.e as ImportError).code, new: (n.e as ImportError).code };
        if (listed === undefined) expect(codes.new).toBe(codes.old);
        else expect(codes).toEqual({ old: listed.old, new: listed.new });
      } else expect(CODE_DIFFERENCES[id]).toBeUndefined();
      return;
    }
    if ('e' in n) {
      // the old reader read the file: the own reader must too, unless the file is listed with the reason
      expect({ id, refused: REFUSED_NOW[id] === undefined ? (n.e as ImportError).message : REFUSED_NOW[id] }).toEqual({ id, refused: REFUSED_NOW[id] });
      return;
    }
    expect(REFUSED_NOW[id]).toBeUndefined();
    const { unexplained } = compare(o.r, n.r);
    expect(unexplained).toEqual([]);
  });

  it('lists exceptions that are true: each file of REFUSED_NOW and CODE_DIFFERENCES is in the corpus and behaves as listed', async () => {
    const ids = new Map(committed.map((f) => [f.id, f.filename]));
    for (const id of Object.keys(REFUSED_NOW)) {
      expect(ids.has(id)).toBe(true);
      const { o, n } = await both(corpus(ids.get(id) as string));
      expect('r' in o && 'e' in n).toBe(true);
      expect(REFUSED_NOW[id].length).toBeGreaterThan(40);
    }
    for (const [id, listed] of Object.entries(CODE_DIFFERENCES)) {
      expect(ids.has(id)).toBe(true);
      const { o, n } = await both(corpus(ids.get(id) as string));
      expect([(o as { e: ImportError }).e.code, (n as { e: ImportError }).e.code]).toEqual([listed.old, listed.new]);
      expect(listed.reason.length).toBeGreaterThan(40);
    }
  });

  it('compares the error code where both readers throw: the corpus has three such files and they agree', async () => {
    const rows: Array<[string, string, string]> = [];
    for (const f of committed) {
      const { o, n } = await both(corpus(f.filename));
      if ('e' in o && 'e' in n) rows.push([f.id, (o.e as ImportError).code, (n.e as ImportError).code]);
    }
    expect(rows).toEqual([
      ['edge-truncated-zip', 'corrupt', 'corrupt'],
      ['edge-encrypted', 'encrypted', 'encrypted'],
      ['edge-legacy-xls', 'legacy-binary', 'legacy-binary'],
    ]);
  });

  it('pins every named improvement over the corpus', async () => {
    const seen: Category[] = [];
    for (const f of committed) {
      const { o, n } = await both(corpus(f.filename));
      if ('r' in o && 'r' in n) seen.push(...compare(o.r, n.r).seen);
    }
    // (falsyResult was 7 until the xlsxwriter-rich SORT probe saved its real result "N" instead of xlsxwriter's placeholder 0)
    // (S8b: the implicit-intersection fixture saves two formulas whose result in the plan's Excel values is 0, IF(A1:A3>1,1,0) in F1 and IF(Col>1,1,0) in H1: 6 became 8)
    // (S10: the links file has 5 internal links, 3 with a tooltip or a formula, 3 cells that only a range link reaches, 9 addresses refused, a tel address with plain spaces written as %20, a formula cell with a link, and the 3 warnings that count those refused by kind)
    // (S6: the styles-theme and styles-basic files carry the pattern fills, border styles, indent and shrink-to-fit the old reader dropped; a pattern
    // or gradient fill's colours count as resolved colours too)
    expect(tally(seen)).toEqual({ borderStyle: 28, builtinFormat: 8, colourResolved: 16, comments: 3, date1904Kept: 12, falsyResult: 8, formulaKept: 1, lineFormats: 4, linkEncoded: 1, linkInternal: 5, linkObject: 3, linkOnRange: 3, linkRefused: 9, newWarning: 4, patternFill: 12, sharedFormulaExpanded: 4, hiddenActive: 1, sheetProperties: 11, sizePastLastCell: 2, textLayout: 2 });
  });

  it('lists the files the old reader could not read: the own reader reads them or refuses them with an ImportError', async () => {
    const rows: Array<[string, string, string]> = [];
    for (const f of committed) {
      const { o, n } = await both(corpus(f.filename));
      if (!('e' in o)) continue;
      if ('e' in n) {
        expect(n.e).toBeInstanceOf(ImportError);
        rows.push([f.id, 'old throws', `new refuses (${(n.e as ImportError).code})`]);
      } else rows.push([f.id, 'old throws', `new reads ${n.r.sheets.length} sheet(s), ${n.r.sheets.reduce((a, s) => a + s.cells.size, 0)} cell(s)`]);
    }
    expect(rows).toEqual([
      ['openpyxl-image', 'old throws', 'new reads 1 sheet(s), 25 cell(s)'],
      ['openpyxl-chart', 'old throws', 'new reads 1 sheet(s), 25 cell(s)'],
      ['openpyxl-comment', 'old throws', 'new reads 1 sheet(s), 25 cell(s)'],
      ['edge-truncated-zip', 'old throws', 'new refuses (corrupt)'],
      ['edge-invalid-xml', 'old throws', 'new reads 1 sheet(s), 0 cell(s)'],
      ['edge-encrypted', 'old throws', 'new refuses (encrypted)'],
      ['edge-legacy-xls', 'old throws', 'new refuses (legacy-binary)'],
      ['edge-duplicate-sheet-names', 'old throws', 'new reads 3 sheet(s), 3 cell(s)'],
      ['edge-index-out-of-range', 'old throws', 'new reads 1 sheet(s), 2 cell(s)'],
    ]);
  });

  it('shows the improvements the corpus has no example of: a link on a formula cell, a link on a range, a cached empty string', async () => {
    const bytes = await workbookZip(
      '<sheets><sheet name="L" sheetId="1" r:id="rId1"/></sheets>',
      [['rId1', 'worksheet', 'worksheets/sheet1.xml']],
      {
        'xl/worksheets/sheet1.xml':
          `<worksheet ${MAIN_NS} ${REL_NS}><sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c><c r="C1"><f>A1+1</f><v>2</v></c><c r="D1" t="str"><f>"x"&amp;""</f><v></v></c></row></sheetData>` +
          '<hyperlinks><hyperlink ref="A1:B1" r:id="rId1"/><hyperlink ref="C1" r:id="rId1"/></hyperlinks></worksheet>',
        'xl/worksheets/_rels/sheet1.xml.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/" TargetMode="External"/></Relationships>',
      }
    );
    const o = await importXlsxExceljs(bytes);
    const n = await importXlsx(bytes);
    const { unexplained, seen } = compare(o, n);
    expect(unexplained).toEqual([]);
    expect(tally(seen)).toEqual({ formulaKept: 1, linkOnRange: 2, falsyResult: 1 });
  });

  it('reads a frozenSplit pane (ECMA-376 18.3.1.66: frozen, split before it was frozen) as frozen, as the old reader does: no difference to name', async () => {
    const bytes = await workbookZip(
      '<sheets><sheet name="F" sheetId="1" r:id="rId1"/></sheets>',
      [['rId1', 'worksheet', 'worksheets/sheet1.xml']],
      { 'xl/worksheets/sheet1.xml': `<worksheet ${MAIN_NS} ${REL_NS}><sheetViews><sheetView workbookViewId="0"><pane xSplit="2" ySplit="3" topLeftCell="C4" activePane="bottomRight" state="frozenSplit"/></sheetView></sheetViews><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>` }
    );
    const o = await importXlsxExceljs(bytes);
    const n = await importXlsx(bytes);
    expect([o.sheets[0].frozenRows, o.sheets[0].frozenCols]).toEqual([3, 2]);
    expect([n.sheets[0].frozenRows, n.sheets[0].frozenCols]).toEqual([3, 2]);
    expect(compare(o, n)).toEqual({ unexplained: [], seen: [] });
  });

  it('imports the three openpyxl files that made the old reader throw (probe 1)', async () => {
    for (const filename of ['openpyxl-image.xlsx', 'openpyxl-chart.xlsx', 'openpyxl-comment.xlsx']) {
      const { o, n } = await both(corpus(filename));
      expect('e' in o).toBe(true);
      expect('r' in n).toBe(true);
      if ('r' in n) expect(n.r.sheets[0].cells.get('0:0')).toMatchObject({ value: 'Region' });
    }
  });
});

// ---------------------------------------------------------------------------
// The files the end-to-end specs open (e2e/fixtures, and the workbooks e2e/sheets build in the test itself). The corpus alone let a
// regression through: LibreOffice escapes every literal in a number format (`\$#,##0.00`), no corpus file does, and the old reader
// dropped the backslashes the editor's format mapping expects. These run the same comparison, with no named improvement beyond
// the corpus ones, and pin the improvements that show up.
// ---------------------------------------------------------------------------

const E2E_FIXTURES = resolve(__dirname, '../../../../e2e/fixtures');
const ORACLE_DIR = resolve(__dirname, 'oracle');
/** The LibreOffice fixture is the e2e folder's own; the other fixture is kept here as `exceljs` wrote it (the one in the e2e folder is now written without it). */
const e2eFiles = ['exceljs-frozen.xlsx', 'styled-multisheet.xlsx'];
const e2eBytes = (filename: string): Uint8Array => new Uint8Array(readFileSync(resolve(filename === 'exceljs-frozen.xlsx' ? ORACLE_DIR : E2E_FIXTURES, filename)));

/** The workbooks the e2e specs build in the test itself, as the `exceljs` writer wrote them (frozen: e2e/sheets/number-formats.spec.ts and import-loss.spec.ts). */
async function e2eWorkbooks(): Promise<Array<[string, Uint8Array]>> {
  return [
    ['number-formats.spec: formats.xlsx', new Uint8Array(readFileSync(resolve(ORACLE_DIR, 'e2e-formats.xlsx')))],
    ['import-loss.spec: features.xlsx', new Uint8Array(readFileSync(resolve(ORACLE_DIR, 'e2e-features.xlsx')))],
  ];
}

describe('differential: the files the end-to-end specs open', () => {
  it('finds the e2e fixtures', () => {
    expect(readdirSync(E2E_FIXTURES)).toContain('styled-multisheet.xlsx');
    expect(readdirSync(ORACLE_DIR)).toEqual(expect.arrayContaining(['exceljs-frozen.xlsx', 'e2e-formats.xlsx', 'e2e-features.xlsx']));
  });

  const check = async (name: string, bytes: Uint8Array) => {
    const o = await importXlsxExceljs(bytes);
    const n = await importXlsx(bytes);
    const { unexplained, seen } = compare(o, n);
    expect({ name, unexplained }).toEqual({ name, unexplained: [] });
    return seen;
  };

  it.each(e2eFiles)('%s: identical output apart from the named improvements', async (filename) => {
    await check(filename, e2eBytes(filename));
  });

  it('the workbooks the e2e specs build: identical output apart from the named improvements', async () => {
    for (const [name, bytes] of await e2eWorkbooks()) await check(name, bytes);
  });

  it('pins the improvements the e2e files show', async () => {
    const seen: Category[] = [];
    for (const f of e2eFiles) seen.push(...(await check(f, e2eBytes(f))));
    for (const [name, bytes] of await e2eWorkbooks()) seen.push(...(await check(name, bytes)));
    expect(tally(seen)).toEqual(E2E_IMPROVEMENTS);
  });

  it('S-FIO-01: the LibreOffice file keeps the codes LibreOffice escapes, as the old reader unescaped them', async () => {
    const n = await importXlsx(e2eBytes('styled-multisheet.xlsx'));
    const sales = n.sheets.find((s) => s.name === 'Sales') as SpreadsheetSheet;
    expect(sales.cells.get('1:2')?.numberFormat).toEqual({ code: '$#,##0.00' });
    expect(sales.cells.get('1:5')?.numberFormat).toEqual({ code: 'yyyy-mm-dd' });
    expect(sales.cells.get('1:6')?.numberFormat).toEqual({ code: '#,##0.0" kg"' });
    // the workbook's styles keep the code as the file writes it
    expect(n.styles?.numFmts.find((f) => f.id === 165)?.code).toBe('\\$#,##0.00');
  });
});

describe('differential: the escapes the own reader keeps (escapeKept)', () => {
  const NS = `xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"`;
  const attr = (code: string): string => code.replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;');
  /** A one-cell workbook with the number format `code` written as given and the value 7, in the 1900 or 1904 date system. */
  const book = (code: string, date1904: boolean) =>
    workbookZip(
      '<sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets>',
      [['rId1', 'worksheet', 'worksheets/sheet1.xml'], ['rId2', 'styles', 'styles.xml']],
      {
        'xl/workbook.xml': `<workbook ${NS} ${REL_NS}><workbookPr${date1904 ? ' date1904="1"' : ''}/><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`,
        'xl/styles.xml': `<styleSheet ${NS}><numFmts count="1"><numFmt numFmtId="170" formatCode="${attr(code)}"/></numFmts><cellXfs><xf/><xf numFmtId="170"/></cellXfs></styleSheet>`,
        'xl/worksheets/sheet1.xml': `<worksheet ${NS}><sheetData><row r="1"><c r="A1" s="1"><v>7</v></c></row></sheetData></worksheet>`,
      }
    );

  it.each(Object.entries(ESCAPE_IMPROVEMENTS))('%s: %s', async (code, { reason, notDate }) => {
    expect(reason.length).toBeGreaterThan(10);
    for (const date1904 of [false, true]) {
      const bytes = await book(code, date1904);
      const o = await importXlsxExceljs(bytes);
      const n = await importXlsx(bytes);
      const { unexplained, seen } = compare(o, n);
      expect(unexplained).toEqual([]);
      // the old code is the new one without its escapes, and the new one is kept as written (no escape of a plain character in these)
      expect(o.sheets[0].cells.get('0:0')?.numberFormat?.code).toBe(dropEscapes(code));
      expect(n.sheets[0].cells.get('0:0')?.numberFormat?.code).toBe(code);
      expect(seen).toEqual(date1904 && notDate ? ['date1904Kept', 'escapeKept'] : ['escapeKept']);
      expect(n.sheets[0].cells.get('0:0')?.value).toBe(7);
      if (date1904 && notDate) expect(o.sheets[0].cells.get('0:0')?.value).toBe(7 + 1462);
    }
  });

  it('is no wider than the table: a code that is not listed, or that differs by more than its escapes, or a 1462 difference without a date letter, is a difference', () => {
    const one = (value: number, code?: string): SpreadsheetImportResult => ({ sheets: [{ name: 'S', cells: new Map([['0:0', { value, ...(code === undefined ? {} : { numberFormat: { code } }) }]]) }], warnings: [], workbook: { date1904: true } as SpreadsheetImportResult['workbook'] });
    expect(compare(one(1, '0.0"'), one(1, '0.0\\"')).seen).toEqual(['escapeKept']);
    expect(compare(one(1, '0 d'), one(1, '0 \\d')).seen).toEqual(['escapeKept']);
    expect(compare(one(1463, '0 d'), one(1, '0 \\d')).seen).toEqual(['date1904Kept', 'escapeKept']);
    // not listed
    expect(compare(one(1, '0 q'), one(1, '0 \\q')).unexplained).toHaveLength(1);
    // listed, but the old code is not the new one without its escapes
    expect(compare(one(1, '0.1'), one(1, '0.0\\"')).unexplained).toHaveLength(1);
    // no old code at all
    expect(compare(one(1), one(1, '0.0\\"')).unexplained).toHaveLength(1);
    // a 1462 difference where the code is not listed as a non-date, or has no date letter once unescaped
    expect(compare(one(1463, '0 q'), one(1, '0 \\q')).unexplained.length).toBeGreaterThan(0);
    expect(compare(one(1463, '0.0"'), one(1, '0.0\\"')).unexplained.length).toBeGreaterThan(0);
    expect(compare(one(1463), one(1)).unexplained).toHaveLength(1);
    expect(compare(one(1464, '0 d'), one(1, '0 \\d')).unexplained.length).toBeGreaterThan(0);
    expect(compare(one(1463, '0 d'), { sheets: [{ name: 'S', cells: new Map([['0:0', { value: 1 }]]) }], warnings: [], workbook: { date1904: true } as SpreadsheetImportResult['workbook'] }).unexplained.length).toBeGreaterThan(0);
  });
});

describe('differential: upper-case date letters (a serial is kept as written in both systems)', () => {
  const NS = `xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"`;
  const attr = (code: string): string => code.replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;');
  const book = (code: string, date1904: boolean) =>
    workbookZip(
      '<sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets>',
      [['rId1', 'worksheet', 'worksheets/sheet1.xml'], ['rId2', 'styles', 'styles.xml']],
      {
        'xl/workbook.xml': `<workbook ${NS} ${REL_NS}><workbookPr${date1904 ? ' date1904="1"' : ''}/><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`,
        'xl/styles.xml': `<styleSheet ${NS}><numFmts count="1"><numFmt numFmtId="170" formatCode="${attr(code)}"/></numFmts><cellXfs><xf/><xf numFmtId="170"/></cellXfs></styleSheet>`,
        'xl/worksheets/sheet1.xml': `<worksheet ${NS}><sheetData><row r="1"><c r="A1" s="1"><v>7</v></c></row></sheetData></worksheet>`,
      }
    );

  it.each(['DD', 'DDDD', 'H', 'S', 'YYYY', 'YY', 'HH:SS', 'BBBB'])('%s: the serial 7 is 7 in both date systems: the old reader did not move it either', async (code) => {
    expect(oldIsDate(code)).toBe(false);
    expect(isDateFormat(code)).toBe(true);
    for (const date1904 of [false, true]) {
      const bytes = await book(code, date1904);
      const o = await importXlsxExceljs(bytes);
      const n = await importXlsx(bytes);
      const { unexplained, seen } = compare(o, n);
      expect(unexplained).toEqual([]);
      expect(seen).toEqual([]);
      expect(o.sheets[0].cells.get('0:0')?.value).toBe(7);
      expect(n.sheets[0].cells.get('0:0')?.value).toBe(7);
    }
  });

  it('is no wider than its name: only a code the old reader saw as a date, in a 1904 workbook, with a 1462 difference, is date1904Kept', () => {
    const one = (value: number, code: string, date1904 = true): SpreadsheetImportResult => ({ sheets: [{ name: 'S', cells: new Map([['0:0', { value, numberFormat: { code } }]]) }], warnings: [], workbook: { date1904 } as SpreadsheetImportResult['workbook'] });
    expect(compare(one(1469, 'dd'), one(7, 'dd')).seen).toEqual(['date1904Kept']);
    // the old reader did not see a date (upper-case letters only, or no date letter): a difference of 1462 is not explained
    expect(compare(one(1469, 'DD'), one(7, 'DD')).unexplained).toHaveLength(1);
    expect(compare(one(1469, '0.00'), one(7, '0.00')).unexplained).toHaveLength(1);
    // a different distance, or a 1900 workbook
    expect(compare(one(1470, 'dd'), one(7, 'dd')).unexplained).toHaveLength(1);
    expect(compare(one(1469, 'dd', false), one(7, 'dd', false)).unexplained).toHaveLength(1);
  });
});

describe('differential: the named improvements are no wider than their names', () => {
  const xfs = (numFmtId: number) => ({ numFmtId } as never);
  const styles = { numFmts: [{ id: 164, code: '0.0" kg"' }], cellXfs: [xfs(0), xfs(14), xfs(164), xfs(4)] } as unknown as NonNullable<SpreadsheetImportResult['styles']>;
  const result = (cell: SpreadsheetCell, extra: Partial<SpreadsheetSheet> = {}, warnings: string[] = [], withStyles = true): SpreadsheetImportResult => ({
    sheets: [{ name: 'S', cells: new Map([['0:0', cell]]), ...extra }],
    warnings,
    ...(withStyles ? { styles } : {}),
  });
  const diff = (o: SpreadsheetCell, n: SpreadsheetCell, extra: Partial<SpreadsheetSheet> = {}, ow: string[] = [], nw: string[] = []) => compare(result(o, {}, ow, false), result(n, extra, nw));

  it('dateFloat: only a date-formatted cell, and only by under a millisecond', () => {
    const date = { numberFormat: { code: 'yyyy-mm-dd' } };
    expect(diff({ value: 45000.123456789, ...date }, { value: 45000.123456789 + 1e-9, ...date })).toEqual({ unexplained: [], seen: ['dateFloat'] });
    expect(diff({ value: 45000.5 }, { value: 45000.5 + 1e-9 }).unexplained).toHaveLength(1);
    expect(diff({ value: 45000.5, numberFormat: { code: '0.00' } }, { value: 45000.5 + 1e-9, numberFormat: { code: '0.00' } }).unexplained).toHaveLength(1);
    expect(diff({ value: 45000.5, ...date }, { value: 45000.5 + 1e-6, ...date }).unexplained).toHaveLength(1);
    expect(diff({ value: 1, ...date }, { value: 2, ...date }).unexplained).toHaveLength(1);
  });

  it('builtinFormat: only the table code of the built-in id of the cell, where the old code was missing or its own name', () => {
    // id 14 is m/d/yyyy; the old reader said mm-dd-yy, or nothing
    expect(diff({ value: 1, numberFormat: { code: 'mm-dd-yy' } }, { value: 1, styleIndex: 1, numberFormat: { code: 'm/d/yyyy' } })).toEqual({ unexplained: [], seen: ['builtinFormat'] });
    expect(diff({ value: 1 }, { value: 1, styleIndex: 1, numberFormat: { code: 'm/d/yyyy' } }).seen).toEqual(['builtinFormat']);
    // any other new code is a difference: a wrong one for the id, an old code that is not its rename, no format index, a custom format, an unknown index
    expect(diff({ value: 1 }, { value: 1, styleIndex: 1, numberFormat: { code: 'dd/mm/yyyy' } }).unexplained).toHaveLength(1);
    expect(diff({ value: 1, numberFormat: { code: '0.00' } }, { value: 1, styleIndex: 1, numberFormat: { code: 'm/d/yyyy' } }).unexplained).toHaveLength(1);
    expect(diff({ value: 1 }, { value: 1, numberFormat: { code: 'm/d/yyyy' } }).unexplained).toHaveLength(1);
    expect(diff({ value: 1 }, { value: 1, styleIndex: 2, numberFormat: { code: '0.0" kg"' } }).unexplained).toHaveLength(1);
    expect(diff({ value: 1 }, { value: 1, styleIndex: 9, numberFormat: { code: '0' } }).unexplained).toHaveLength(1);
    expect(compare(result({ value: 1 }, {}, [], false), result({ value: 1, styleIndex: 1, numberFormat: { code: 'm/d/yyyy' } }, {}, [], false)).unexplained).toHaveLength(1);
  });

  it('sizePastLastCell: only entries past the last cell, with everything up to it equal', () => {
    const sized = (extra: Partial<SpreadsheetSheet>) => compare(result({ value: 1 }, {}, [], false), result({ value: 1 }, extra));
    const none = result({ value: 1 }, {}, [], false);
    const withOld = (old: Partial<SpreadsheetSheet>, extra: Partial<SpreadsheetSheet>) => compare({ ...none, sheets: [{ ...none.sheets[0], ...old }] }, result({ value: 1 }, extra));
    // the last cell is A1: a width, a height and a hidden state past it
    expect(sized({ columnWidths: new Map([[3, 90]]) })).toEqual({ unexplained: [], seen: ['sizePastLastCell'] });
    expect(sized({ rowHeights: new Map([[5, 30]]), hiddenRows: new Set([5]), hiddenCols: new Set([2]) }).seen).toEqual(['sizePastLastCell', 'sizePastLastCell', 'sizePastLastCell']);
    // one the old reader had, kept; a change of it, or an entry of it dropped, is a difference; so is one within the sheet that only the new reader has
    expect(withOld({ columnWidths: new Map([[0, 80]]) }, { columnWidths: new Map([[0, 80], [4, 90]]) }).seen).toEqual(['sizePastLastCell']);
    expect(withOld({ columnWidths: new Map([[0, 80]]) }, { columnWidths: new Map([[0, 85], [4, 90]]) }).unexplained).toHaveLength(1);
    expect(withOld({ columnWidths: new Map([[0, 80]]) }, { columnWidths: new Map([[4, 90]]) }).unexplained).toHaveLength(1);
    expect(sized({ columnWidths: new Map([[0, 90]]) }).unexplained).toHaveLength(1);
    expect(sized({ hiddenRows: new Set([0]) }).unexplained).toHaveLength(1);
    // the same sizes on both sides, or other fields, are not named by it
    expect(withOld({ columnWidths: new Map([[0, 80]]) }, { columnWidths: new Map([[0, 80]]) }).seen).toEqual([]);
    expect(sized({ frozenRows: 3 }).unexplained).toHaveLength(1);
  });

  it('newWarning: only the listed kinds', () => {
    const kinds = [
      'The workbook has more than one sheet named "A"; one was renamed "A (2)".',
      'The sheet "Dangling" has no usable relationship (rId99).',
      'The hyperlink at A1 names the relationship rId9, which the sheet does not have.',
      'The sheet "S" is not well-formed XML; it was read as far as the damage (3 cells).',
      'S!B2: "12abc" is not a number; imported as text',
      'S!B2: "2020-02-30" is not a date; imported as text',
      'xl/charts/chart1.xml: part was not kept: no relationship of the workbook or of a kept sheet or part names it.',
    ];
    for (const w of kinds) expect(diff({ value: 1 }, { value: 1 }, {}, [], [w])).toEqual({ unexplained: [], seen: ['newWarning'] });
    expect(diff({ value: 1 }, { value: 1 }, {}, [], ['something new']).unexplained).toEqual(['new warning of no listed kind: something new']);
    expect(diff({ value: 1 }, { value: 1 }, {}, ['kept'], ['kept', 'S: formulas left out, their values kept: 1 over 8192 characters.']).unexplained).toHaveLength(1);
  });
});

// ---------------------------------------------------------------------------
// Generated workbooks: a seeded generator makes workbooks, the package writer writes them and the own reader reads them back: what comes
// back is the model that was written. (Before S14 these were also read by the `exceljs` reader; that comparison needed the `exceljs`
// writer's bytes, which are not what the package writer makes, so the model itself is the oracle.) A fixed seed: the same workbooks every run.
// ---------------------------------------------------------------------------

function rng(seed: number): () => number {
  let s = seed >>> 0;
  return () => {
    s = (s + 0x6d2b79f5) >>> 0;
    let t = Math.imul(s ^ (s >>> 15), 1 | s);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

const FORMATS = ['0', '0.00', '#,##0.00', '0%', 'yyyy-mm-dd', 'm/d/yyyy h:mm', '0.0" kg"', '@', 'h:mm:ss'];
const COLOURS = ['#ff0000', '#00ff00', '#0000ff', '#123456', '#abcdef'];
const BORDERS = ['thin', 'medium', 'thick', 'dashed', 'dotted', 'double'] as const;
const WORDS = ['alpha', 'beta', 'gamma', 'x & y', '<tag>', 'a "quote"', 'ünï', '  spaced  ', 'line\nbreak'];

function generateSheet(name: string, next: () => number): SpreadsheetSheet {
  const pick = <T>(xs: readonly T[]): T => xs[Math.floor(next() * xs.length)];
  const cells = new Map<string, SpreadsheetCell>();
  const rows = 3 + Math.floor(next() * 12);
  const cols = 2 + Math.floor(next() * 6);
  for (let r = 0; r < rows; r++) {
    for (let c = 0; c < cols; c++) {
      if (next() < 0.25) continue;
      const kind = next();
      const cell: SpreadsheetCell = { value: null };
      if (kind < 0.35) cell.value = Math.round(next() * 1e6) / 100 - 2000;
      else if (kind < 0.6) cell.value = pick(WORDS);
      else if (kind < 0.7) cell.value = next() < 0.5;
      else if (kind < 0.8) {
        cell.formula = `SUM(A1:A${r + 1})*${c + 1}`;
        cell.value = next() < 0.2 ? 0 : Math.round(next() * 1000);
      } else if (kind < 0.88) cell.value = pick(WORDS).trim() || 'x';
      else cell.value = Math.floor(next() * 100000);
      if (next() < 0.3) cell.numberFormat = { code: pick(FORMATS) };
      if (next() < 0.5) {
        const style: SpreadsheetCellStyle = {};
        if (next() < 0.3) style.bold = true;
        if (next() < 0.2) style.italic = true;
        if (next() < 0.2) style.underline = true;
        if (next() < 0.1) style.strikethrough = true;
        if (next() < 0.3) style.fontFamily = pick(['Arial', 'Calibri', 'Times New Roman']);
        if (next() < 0.3) style.fontSize = pick([8, 10, 11, 14, 24]);
        if (next() < 0.3) style.fontColor = pick(COLOURS);
        if (next() < 0.3) style.backgroundColor = pick(COLOURS);
        if (next() < 0.3) style.horizontalAlign = pick(['left', 'center', 'right'] as const);
        if (next() < 0.3) style.verticalAlign = pick(['top', 'middle', 'bottom'] as const);
        if (next() < 0.2) style.wrapText = true;
        if (next() < 0.15) style.textRotation = pick([0, 45, 90, -45, -90]);
        if (next() < 0.25) {
          style.border = {};
          for (const side of ['top', 'right', 'bottom', 'left'] as const) if (next() < 0.6) style.border[side] = { style: pick(BORDERS), color: next() < 0.5 ? pick(COLOURS) : undefined };
        }
        if (Object.keys(style).length > 0) cell.style = style;
      }
      if (next() < 0.05 && cell.formula === undefined) cell.hyperlink = `https://example.com/${r}/${c}`;
      cells.set(`${r}:${c}`, cell);
    }
  }
  const sheet: SpreadsheetSheet = { name, cells };
  if (next() < 0.6) {
    sheet.columnWidths = new Map();
    for (let c = 0; c < cols; c++) if (next() < 0.5) sheet.columnWidths.set(c, 40 + Math.floor(next() * 300));
  }
  if (next() < 0.6) {
    sheet.rowHeights = new Map();
    for (let r = 0; r < rows; r++) if (next() < 0.3) sheet.rowHeights.set(r, 16 + Math.floor(next() * 60));
  }
  if (next() < 0.3) sheet.hiddenCols = new Set([Math.floor(next() * cols)]);
  if (next() < 0.3) sheet.hiddenRows = new Set([Math.floor(next() * rows)]);
  if (next() < 0.4) {
    sheet.frozenRows = Math.floor(next() * 3);
    sheet.frozenCols = Math.floor(next() * 3);
  }
  if (next() < 0.4 && rows > 3 && cols > 3) {
    const r = Math.floor(next() * (rows - 2));
    const c = Math.floor(next() * (cols - 2));
    sheet.mergedRanges = [{ startRow: r, startCol: c, endRow: r + 1, endCol: c + 1 }];
  }
  return sheet;
}

describe('generated workbooks: what the writer writes the own reader reads back as the model had it', () => {
  it.each(Array.from({ length: 40 }, (_, i) => i + 1))('seed %i', async (seed) => {
    const next = rng(seed);
    const sheets = Array.from({ length: 1 + Math.floor(next() * 3) }, (_, i) => generateSheet(`Sheet ${i + 1}`, next));
    const active = Math.floor(next() * sheets.length);
    const bytes = await exportXlsx({ sheets, activeSheetIndex: active });
    expect(await validateXlsxPackage(bytes)).toEqual([]);
    const back = await importXlsx(bytes);
    expect(back.warnings).toEqual([]);
    expect(back.activeSheetIndex).toBe(active);
    expect(back.sheets.map((s) => s.name)).toEqual(sheets.map((s) => s.name));
    for (const [i, sheet] of sheets.entries()) {
      const read = back.sheets[i];
      // (a cell that holds nothing, no value, formula, format or link, is not in the file; an empty border is no border)
      // (and the cells a merged range covers, the first one aside, are dropped by the reader: they cannot be seen or edited)
      const covered = (key: string): boolean => {
        const [r, c] = key.split(':').map(Number);
        return (sheet.mergedRanges ?? []).some((m) => r >= m.startRow && r <= m.endRow && c >= m.startCol && c <= m.endCol && (r !== m.startRow || c !== m.startCol));
      };
      const held = [...sheet.cells].filter(([key]) => !covered(key)).filter(([, c]) => c.value !== null || c.formula !== undefined || c.numberFormat !== undefined || c.hyperlink !== undefined || Object.entries(c.style ?? {}).some(([k, v]) => k !== 'border' || Object.keys(v as object).length > 0));
      expect([...read.cells.keys()].sort()).toEqual(held.map(([k]) => k).sort());
      for (const [key, cell] of held) {
        const got = read.cells.get(key) as SpreadsheetCell;
        expect(got.value).toBe(cell.value);
        if (cell.formula !== undefined) expect(got.formula).toBe(cell.formula);
        if (cell.numberFormat !== undefined) expect(got.numberFormat).toEqual(cell.numberFormat);
        if (cell.hyperlink !== undefined) expect(got.hyperlink).toBe(cell.hyperlink);
        if (cell.style !== undefined) {
          const wanted = JSON.parse(JSON.stringify(cell.style)) as Record<string, unknown>;
          if (Object.keys((wanted.border ?? {}) as object).length === 0) delete wanted.border;
          expect(got.style ?? {}).toMatchObject(wanted);
        }
      }
      for (const [col, px] of sheet.columnWidths ?? []) expect(read.columnWidths?.get(col)).toBe(px);
      for (const [row, px] of sheet.rowHeights ?? []) expect(read.rowHeights?.get(row)).toBe(px);
      expect(read.hiddenCols ?? new Set()).toEqual(sheet.hiddenCols ?? new Set());
      expect(read.hiddenRows ?? new Set()).toEqual(sheet.hiddenRows ?? new Set());
      expect(read.mergedRanges ?? []).toEqual(sheet.mergedRanges ?? []);
      expect(read.frozenRows ?? 0).toBe(sheet.frozenRows ?? 0);
      expect(read.frozenCols ?? 0).toBe(sheet.frozenCols ?? 0);
    }
  });

  it('is deterministic: the same workbook gives the same bytes', async () => {
    const next = rng(7);
    const sheets = [generateSheet('A', next), generateSheet('B', next)];
    const first = await exportXlsx({ sheets });
    expect(await exportXlsx({ sheets })).toEqual(first);
  });
});

describe('differential: hiddenActive is no wider than its name', () => {
  const result = (active: number | undefined, visibility: Array<SpreadsheetSheet['visibility']>): SpreadsheetImportResult => ({
    sheets: visibility.map((v, i) => ({ name: `S${i}`, cells: new Map(), ...(v === undefined ? {} : { visibility: v }) })),
    warnings: [],
    activeSheetIndex: active,
  });

  it('is the old active sheet being hidden in the new result, whatever the new active sheet is', () => {
    expect(compare(result(0, [undefined, undefined]), result(1, ['hidden', undefined]))).toEqual({ unexplained: [], seen: ['hiddenActive', 'sheetProperties'] });
    expect(compare(result(1, [undefined, undefined]), result(0, [undefined, 'veryHidden'])).seen).toContain('hiddenActive');
  });

  it('is not a visible old active sheet, and not an old active sheet that is missing', () => {
    expect(compare(result(0, [undefined, undefined]), result(1, [undefined, undefined])).unexplained).toEqual(['active sheet 0 vs 1']);
    expect(compare(result(undefined, [undefined, undefined]), result(1, [undefined, undefined])).unexplained).toEqual(['active sheet undefined vs 1']);
    expect(compare(result(5, [undefined, undefined]), result(1, [undefined, undefined])).unexplained).toEqual(['active sheet 5 vs 1']);
  });
});
