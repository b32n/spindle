import { zipOf, relsXml, MAIN_NS, REL_NS } from '../../../io/src/xlsx/read/test-support';
import { address, rowOf } from '../../../io/src/xlsx/worker/stream-support';
import type { ImportFromXlsxOptions } from '../export/xlsx';

// Packages for the tests of the editor's open that are about the model it builds from the cells (not the reader's result): cells with styles and number formats, formulas (shared, array, with names the engine
// reads as ranges), defined names, a filter, links, merges, a cell reference twice, a sheet cut by the cell limit. Each shape is a package and the options of the open.

export interface BookSheet {
  /** The `<sheetData>` rows. */
  data: string;
  head?: string;
  tail?: string;
  /** External hyperlink targets by relationship id. */
  links?: Record<string, string>;
  name?: string;
}

export interface StyledBook {
  sheets: BookSheet[];
  /** The workbook's own elements after `<sheets>`: defined names, calculation settings. */
  workbook?: string;
}

/** Eight cell formats: 0 plain, 1 bold, 2 yellow fill, 3 `0.00 "kg"`, 4 a date, 5 bold on yellow with a border and the `kg` format, 6 percent, 7 red italic Arial 12. */
const STYLES =
  `<styleSheet ${MAIN_NS}>` +
  '<numFmts count="2"><numFmt numFmtId="164" formatCode="0.00&quot; kg&quot;"/><numFmt numFmtId="165" formatCode="yyyy\\-mm\\-dd"/></numFmts>' +
  '<fonts count="3"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font><font><i/><color rgb="FFFF0000"/><sz val="12"/><name val="Arial"/></font></fonts>' +
  '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/></patternFill></fill></fills>' +
  '<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border><left style="thin"><color rgb="FF000000"/></left><right/><top/><bottom/><diagonal/></border></borders>' +
  '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
  '<cellXfs count="8">' +
  '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
  '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>' +
  '<xf numFmtId="0" fontId="0" fillId="2" borderId="0" xfId="0" applyFill="1"/>' +
  '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' +
  '<xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' +
  '<xf numFmtId="164" fontId="1" fillId="2" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"/>' +
  '<xf numFmtId="10" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' +
  '<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/>' +
  '</cellXfs></styleSheet>';

/** The bytes of a workbook package with styles, the given sheets (`S1`, `S2`...) and shared strings. */
export async function styledBook(spec: StyledBook): Promise<Uint8Array> {
  const files: Record<string, string> = {
    '_rels/.rels': relsXml([['rId1', 'officeDocument', 'xl/workbook.xml']]),
    'xl/workbook.xml': `<workbook ${MAIN_NS} ${REL_NS}><sheets>${spec.sheets.map((s, i) => `<sheet name="${s.name ?? `S${i + 1}`}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('')}</sheets>${spec.workbook ?? ''}</workbook>`,
    'xl/styles.xml': STYLES,
    'xl/sharedStrings.xml': `<sst ${MAIN_NS} count="3" uniqueCount="3"><si><t>one</t></si><si><t>two &amp; three</t></si><si><t>${'x'.repeat(1500)}</t></si></sst>`,
  };
  const rels: Array<[string, string, string, string?]> = spec.sheets.map((_, i) => [`rId${i + 1}`, 'worksheet', `worksheets/sheet${i + 1}.xml`]);
  rels.push(['rIdT', 'styles', 'styles.xml'], ['rIdS', 'sharedStrings', 'sharedStrings.xml']);
  files['xl/_rels/workbook.xml.rels'] = relsXml(rels);
  spec.sheets.forEach((sheet, i) => {
    files[`xl/worksheets/sheet${i + 1}.xml`] = `<worksheet ${MAIN_NS} ${REL_NS}>${sheet.head ?? ''}<sheetData>${sheet.data}</sheetData>${sheet.tail ?? ''}</worksheet>`;
    if (sheet.links !== undefined) {
      files[`xl/worksheets/_rels/sheet${i + 1}.xml.rels`] = relsXml(Object.entries(sheet.links).map(([id, target]) => [id, 'hyperlink', target, 'External'] as [string, string, string, string]));
    }
  });
  return zipOf(files);
}

/** A cell at a 0-based position: `value` is the text of `<v>`, `s` its format (0 to 7), `f` the inner text of `<f>` (with its attributes), `t` the type. */
export const cell = (row: number, col: number, value?: number | string, o: { s?: number; f?: string; t?: string } = {}): string => {
  const attrs = `${o.s === undefined ? '' : ` s="${o.s}"`}${o.t === undefined ? '' : ` t="${o.t}"`}`;
  const formula = o.f === undefined ? '' : o.f.startsWith('<') ? o.f : `<f>${o.f}</f>`;
  return `<c r="${address(row, col)}"${attrs}>${formula}${value === undefined ? '' : `<v>${value}</v>`}</c>`;
};

/** `rows` rows of `cols` cells, each a number with a format that depends on where it is (`pick`), row-major. */
export function styledGrid(rows: number, cols: number, pick: (row: number, col: number) => { s?: number; f?: string } = (r, c) => ({ s: (r + c) % 8 })): string {
  let out = '';
  for (let r = 0; r < rows; r++) out += rowOf(r + 1, ...Array.from({ length: cols }, (_, c) => cell(r, c, r * 10 + c, pick(r, c))));
  return out;
}

export interface Shape {
  book: StyledBook;
  options?: ImportFromXlsxOptions;
}

const LINKS = { rId1: 'https://example.com/a', rId2: 'mailto:me@example.com', rId3: 'javascript:alert(1)' };
const merges = (...refs: string[]): string => `<mergeCells count="${refs.length}">${refs.map((r) => `<mergeCell ref="${r}"/>`).join('')}</mergeCells>`;
const links = (...items: Array<[string, string]>): string => `<hyperlinks>${items.map(([ref, attrs]) => `<hyperlink ref="${ref}" ${attrs}/>`).join('')}</hyperlinks>`;

/** The shapes of the model: what the incremental build of a sheet could get wrong. */
export const SHAPES: Record<string, Shape> = {
  // a cell reference that comes again after the first was sent (and styled, with a formula): the pools and the formulas are the last cell's
  'a cell replaced by a plain one and by a styled one': {
    book: {
      sheets: [
        {
          data:
            rowOf(1, cell(0, 0, 1, { s: 7, f: 'B1+1' }), cell(0, 1, 2), cell(0, 2, 3, { s: 6 }), cell(0, 3, 4)) +
            styledGrid(6, 4).replace(/<row r="1">.*?<\/row>/, '') +
            rowOf(8, cell(0, 0, 'back'), cell(0, 1, 5, { s: 5, f: 'SUM(A1:A3)' }), cell(0, 3, 9, { s: 3 })),
        },
      ],
    },
  },
  // the cells a merge covers go: their formats are not in the pools, their rows and columns have no ids unless something else has them
  'merged cells with formats of their own': {
    book: { sheets: [{ data: styledGrid(10, 4, (r, c) => ({ s: r === 0 ? 1 : 2 + ((r * 4 + c) % 6) })), tail: merges('A3:D8', 'B1:C1') }] },
  },
  'links over cells with formats and formulas': {
    book: {
      sheets: [
        {
          data: styledGrid(8, 4, (r, c) => ({ s: (r * c) % 8, ...(c === 2 ? { f: `A${r + 1}*2` } : {}) })),
          tail: links(['A1:D3', 'r:id="rId1"'], ['C2:C6', 'r:id="rId2" tooltip="t"'], ['B7', 'location="S1!A1" display="d"'], ['D8', 'r:id="rId3"']),
          links: LINKS,
        },
      ],
    },
  },
  'a filter over formatted cells with hidden rows': {
    book: {
      sheets: [
        {
          data:
            rowOf(1, cell(0, 0, 'h', { t: 'inlineStr', f: undefined }).replace('<v>h</v>', '<is><t>h</t></is>'), cell(0, 1, 0, { s: 3 })) +
            Array.from({ length: 9 }, (_, i) => `<row r="${i + 2}"${i % 3 === 0 ? ' hidden="1"' : ''}>${cell(i + 1, 0, i + 1, { s: 3 })}${cell(i + 1, 1, i * 7 % 5, { s: 4 })}</row>`).join(''),
          tail: '<autoFilter ref="A1:B10"><filterColumn colId="0"><filters><filter val="2"/><filter val="3"/></filters></filterColumn></autoFilter>',
        },
      ],
    },
  },
  'formulas, shared strings and formats with names, a legacy array and a calculation on load': {
    book: {
      workbook:
        '<definedNames><definedName name="Col">S1!$A$1:$A$5</definedName><definedName name="Ten">10</definedName></definedNames><calcPr calcId="1" fullCalcOnLoad="1"/>',
      sheets: [
        {
          data:
            rowOf(1, cell(0, 0, 0, { t: 's', s: 1 }).replace('<v>0</v>', '<v>0</v>'), cell(0, 1, 1, { t: 's' }), cell(0, 2, 2, { t: 's' }), cell(0, 3, 1.5, { s: 3, f: 'ROUND(Col,0)' })) +
            rowOf(2, cell(1, 0, 2, { f: '<f t="shared" ref="A2:A5" si="0">A1+1</f>' }), cell(1, 1, 3, { f: 'Col+1' }), cell(1, 2, 4, { f: 'Ten*2', s: 6 }), cell(1, 3, 5, { f: '_xlfn.NOSUCH(1)' })) +
            rowOf(3, cell(2, 0, 3, { f: '<f t="shared" si="0"/>' }), cell(2, 1, 1, { f: '<f t="array" ref="B3:C4">A1:A2</f>' }), cell(2, 2, 7, { s: 2 }), cell(2, 3, 'x', { t: 'str', f: '"a"&"b"' })) +
            rowOf(4, cell(3, 0, 4, { f: '<f t="shared" si="0"/>' }), cell(3, 1, 9), cell(3, 2, 8, { s: 5 }), cell(3, 3, 1, { t: 'b' })) +
            rowOf(5, cell(4, 0, 5, { f: '<f t="shared" si="0"/>' }), cell(4, 1, '#N/A', { t: 'e' }), cell(4, 2, '2020-02-29', { t: 'd' }), cell(4, 3, 6, { s: 7 })),
        },
        { data: rowOf(1, cell(0, 0, 1, { f: 'S1!A2+Ten' }), cell(0, 1, 2, { s: 2 })) },
      ],
    },
  },
  'a sheet cut by the cell limit, with formats': {
    book: { sheets: [{ data: styledGrid(12, 4, (r, c) => ({ s: 1 + ((r + c) % 7) })) }, { data: styledGrid(3, 3) }] },
    options: { limits: { maxTotalCells: 10 } },
  },
  // the legacy array over cells of the file: the cells under its range are the engine's, and their rows and columns are not ids of the sheet
  'a legacy array formula over formatted cells': {
    book: {
      sheets: [
        {
          data:
            rowOf(1, cell(0, 0, 1, { f: '<f t="array" ref="A1:B2">C1:D2</f>', s: 1 }), cell(0, 1, 2, { s: 2 }), cell(0, 2, 5), cell(0, 3, 6)) +
            rowOf(2, cell(1, 0, 3, { s: 3 }), cell(1, 1, 4, { s: 4 }), cell(1, 2, 7), cell(1, 3, 8)) +
            rowOf(30, cell(29, 5, 'far', { t: 'inlineStr' }).replace('<v>far</v>', '<is><t>far</t></is>')),
        },
      ],
    },
  },
  'formats and an extent far from the data': {
    book: {
      sheets: [
        { head: '<cols><col min="1" max="3" width="12" style="3"/></cols>', data: styledGrid(3, 3) + rowOf(4900, cell(4899, 40, 'far', { t: 's', s: 5 })) },
        { head: '<cols><col min="2" max="2" width="9" style="5"/></cols>', data: styledGrid(2, 2, () => ({ s: 6 })) },
      ],
    },
  },
  'two sheets that share the formats, a format limit that cuts the later ones': {
    book: { sheets: [{ data: styledGrid(4, 4, (r, c) => ({ s: (r + c) % 4 })) }, { data: styledGrid(4, 4, (r, c) => ({ s: 7 - ((r + c) % 4) })) }] },
    options: { maxStyles: 5 },
  },
  'cells out of order and twice, with formats': {
    book: {
      sheets: [
        {
          data:
            rowOf(5, cell(4, 1, 1, { s: 2 }), cell(4, 0, 2, { s: 3 })) +
            rowOf(2, cell(1, 3, 3, { s: 4 }), cell(1, 0, 4, { s: 5 })) +
            rowOf(5, cell(4, 0, 'again', { t: 'inlineStr', s: 6 }).replace('<v>again</v>', '<is><t>again</t></is>')) +
            styledGrid(3, 3) +
            rowOf(2, cell(1, 3, 33)),
        },
      ],
    },
  },
  // a calculation on load is dropped from the settings when a formula is kept as saved: the formula is in a plain sheet, so it is the build that knows
  'a calculation on load with a formula kept as saved in a plain sheet': {
    book: {
      workbook: '<calcPr calcId="1" fullCalcOnLoad="1"/>',
      sheets: [{ data: rowOf(1, cell(0, 0, 1), cell(0, 1, 5, { f: '_xlfn.NOSUCH(A1)' }), cell(0, 2, 6, { f: 'A1+1' })) }],
    },
  },
  // more cells than a slice of the build, with formats and formulas of every kind in one plain sheet, in two sheets
  'a plain sheet of more than two slices, with formats and formulas': {
    book: {
      workbook: '<definedNames><definedName name="Col">S1!$A$1:$A$9</definedName></definedNames>',
      sheets: [
        { data: styledGrid(60, 40, (r, c) => ({ s: (r * 3 + c) % 8, ...(c % 7 === 3 ? { f: `A${r + 1}*2` } : c === 5 ? { f: 'Col+1' } : {}) })) },
        { data: styledGrid(30, 40, (r, c) => ({ s: (r + c) % 3, ...(c % 5 === 0 ? { f: `SUM(A1:B${r + 1})` } : {}) })) },
      ],
    },
  },
  'formulas recalculated on load, with the formats of cells that are replaced': {
    book: {
      sheets: [
        {
          data:
            rowOf(1, cell(0, 0, 1, { s: 5, f: 'B1+1' }), cell(0, 1, 2, { s: 2 })) +
            styledGrid(4, 3).replace(/<row r="1">.*?<\/row>/, '') +
            rowOf(9, cell(0, 0, 9, { s: 6, f: 'B1+2' })),
        },
      ],
    },
    options: { recalculateOnLoad: true },
  },
};
