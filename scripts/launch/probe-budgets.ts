/**
 * The over-limit XLSX packages of the L11 reader-budget probes: for each budget of the XLSX reader (`ImportLimits`, the limits that are not the
 * safe zip's), a package that goes over the limit by a small margin, built at run time from the limit the built importer ships (never a figure
 * written here), with the writer of `probe-zip.ts` (a part of hundreds of MB is given as pieces and deflated a block at a time, so the harness
 * holds the compressed file and one block, not the XML). Nothing here imports an importer: the package is not built by the code it judges.
 *
 * Each spec says what the reader does at that limit: all of them cut and report (a loss item with the label below), none refuses the file; and
 * what it costs: the bytes one unit of the limit may take in memory, which the memory bound of the probe is derived from.
 */
import { NS_MAIN, NS_OD, NS_REL, XML, content, rels } from './probe-package';
import { noise, type ZipPart } from './probe-zip';
import type { ShippedLimits } from './safety';

/** What the result of an import held, counted from it (see `safety.ts`: `ImportOutcome.kept`). */
export type KeptName = 'cells' | 'sheets' | 'comments' | 'commentChars' | 'objects' | 'images' | 'opaqueParts' | 'opaqueBytes' | 'opaquePartBytes';

export interface BudgetSpec {
  /** The shipped limit the package goes over (a name in `DEFAULT_IMPORT_LIMITS`). */
  limit: string;
  /** What the package is, for the page. */
  what: string;
  /** The label of the loss item (`xlsx.package.sizeLimit`) the reader reports the cut with. */
  cut: string;
  /** What the result must hold at most, each named count against the shipped limit it is bounded by. */
  kept?: Array<{ name: KeptName; limit: string }>;
  /**
   * What one unit of the limit may cost in memory: its weight in bytes and where that comes from (`basis`: the limit's own documentation, or what the
   * file takes for it), and how many times that the probe is allowed: 1 for a figure that is itself a bound, more for an estimate (the part being read is
   * held beside what it makes, and the allocator adds its own).
   */
  cost: { bytes: number; times: number; unit: string; basis: string };
  build(l: ShippedLimits): ZipPart[];
}

const MIB = 1024 * 1024;
const NS_XDR = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const MAIN_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml';
const SHEET_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml';
const DRAWING_TYPE = 'application/vnd.openxmlformats-officedocument.drawing+xml';

// ---- text in pieces ---------------------------------------------------------------------------------------------------------------

type Pieces = () => Iterable<string>;

/** `count` items of `make(i)`, a few thousand to a piece. */
function* items(count: number, make: (i: number) => string): Generator<string> {
  const per = 4096;
  for (let from = 0; from < count; from += per) {
    let text = '';
    for (let i = from; i < Math.min(count, from + per); i++) text += make(i);
    yield text;
  }
}

function* join(...parts: Array<string | Iterable<string>>): Generator<string> {
  for (const part of parts) {
    if (typeof part === 'string') yield part;
    else yield* part;
  }
}

/**
 * `chars` characters of filler that compress about 25 to 1, as real text does and unlike one repeated character (which the compression ratio limit
 * refuses): runs of `x` with a pseudo-random letter every 16th character (a fixed generator, so the file is the same every time).
 */
export function filler(chars: number): string {
  let seed = 7;
  const blocks: string[] = new Array(Math.ceil(chars / 16));
  for (let i = 0; i < blocks.length; i++) {
    seed = (Math.imul(seed, 1103515245) + 12345) & 0x7fffffff;
    blocks[i] = `xxxxxxxxxxxxxxx${String.fromCharCode(97 + (seed % 26))}`;
  }
  return blocks.join('').slice(0, chars);
}

/** The column letters of a 1-based column number. */
const columnName = (n: number): string => {
  let name = '';
  for (let c = n; c > 0; c = Math.floor((c - 1) / 26)) name = String.fromCharCode(65 + ((c - 1) % 26)) + name;
  return name;
};

// ---- the package -----------------------------------------------------------------------------------------------------------------

interface Sheet {
  /** What is inside `<worksheet>` (it declares the `r` prefix of the relationships). */
  inner: Pieces;
  /** The sheet's relationships part, as text or pieces. */
  rels?: ZipPart['data'];
}

const sheetOf = (inner: Pieces, relationships?: ZipPart['data']): Sheet => ({ inner, ...(relationships === undefined ? {} : { rels: relationships }) });
const sheetData = (rows: string): string => `<sheetData>${rows}</sheetData>`;
const oneCell = '<row r="1"><c r="A1"><v>1</v></c></row>';

/** A package of these worksheets and the parts besides them (a part of `extra` is one the sheets' relationships name). */
function workbook(sheets: Sheet[], extra: ZipPart[] = [], overrides: Array<[string, string]> = []): ZipPart[] {
  const parts: ZipPart[] = [
    {
      name: '[Content_Types].xml',
      data: content([['xl/workbook.xml', MAIN_TYPE], ...sheets.map((_, i): [string, string] => [`xl/worksheets/sheet${i + 1}.xml`, SHEET_TYPE]), ...overrides]),
    },
    { name: '_rels/.rels', data: rels([['rId1', 'officeDocument', 'xl/workbook.xml']]) },
    { name: 'xl/workbook.xml', data: `${XML}<workbook xmlns="${NS_MAIN}" xmlns:r="${NS_OD}"><sheets>${sheets.map((_, i) => `<sheet name="S${i + 1}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('')}</sheets></workbook>` },
    { name: 'xl/_rels/workbook.xml.rels', data: rels(sheets.map((_, i) => [`rId${i + 1}`, 'worksheet', `worksheets/sheet${i + 1}.xml`])) },
  ];
  sheets.forEach((sheet, i) => {
    const head = `${XML}<worksheet xmlns="${NS_MAIN}" xmlns:r="${NS_OD}">`;
    parts.push({ name: `xl/worksheets/sheet${i + 1}.xml`, data: { pieces: () => join(head, sheet.inner(), '</worksheet>') } });
    if (sheet.rels !== undefined) parts.push({ name: `xl/worksheets/_rels/sheet${i + 1}.xml.rels`, data: sheet.rels });
  });
  return [...parts, ...extra];
}

/** A relationships part of `count` entries, each of `kind` to `target(i)`: the entries a reader reads and has no use for. */
const manyRels = (count: number, kind: string, target: (i: number) => string): ZipPart['data'] => ({
  pieces: () => join(`${XML}<Relationships xmlns="${NS_REL}">`, items(count, (i) => `<Relationship Id="x${i}" Type="${NS_OD}/${kind}" Target="${target(i)}"/>`), '</Relationships>'),
});

/** `count` sheets of the same shape, `make(i)` giving the sheet's inner text. */
const manySheets = (count: number, make: (i: number) => Pieces): Sheet[] => Array.from({ length: count }, (_, i) => sheetOf(make(i)));

// ---- cells, rows, columns ----------------------------------------------------------------------------------------------------------

/** `total` numeric cells, fifteen to a row (columns A to O), as a sheet of data has them. */
function* numberCells(total: number): Generator<string> {
  yield '<sheetData>';
  const rows = Math.ceil(total / 15);
  yield* items(rows, (r) => {
    let row = `<row r="${r + 1}">`;
    for (let c = 0; c < 15 && r * 15 + c < total; c++) row += `<c r="${columnName(c + 1)}${r + 1}"><v>${r * 15 + c}</v></c>`;
    return `${row}</row>`;
  });
  yield '</sheetData>';
}

/** Empty cell elements, written `<c/>` or `<c />` by a fixed pseudo-random choice (so the part compresses about 30 to 1, as a real one does, and is not refused by the ratio limit), a thousand to a row, until `elements` cells and rows are there. */
function* emptyCells(elements: number): Generator<string> {
  yield '<sheetData>';
  const perRow = 1_000;
  const rows = Math.ceil(elements / (perRow + 1));
  let seed = 11;
  let left = elements;
  yield* items(rows, () => {
    let row = '<row>';
    left--;
    for (let c = 0; c < perRow && left > 0; c++, left--) {
      seed = (Math.imul(seed, 1103515245) + 12345) & 0x7fffffff;
      row += (seed >> 16) & 1 ? '<c/>' : '<c />';
    }
    return `${row}</row>`;
  });
  yield '</sheetData>';
}

/** A sheet of `count` rows (from the first) that have a height and no cell. */
const heightRows = (count: number): Pieces => () => join('<sheetData>', items(count, (i) => `<row r="${i + 1}" ht="${15 + (i % 3)}" customHeight="1"/>`), '</sheetData>');

/** The most rows (and merged ranges) a sheet has. */
const SHEET_ROWS = 1_048_576;
/** The most `<col>` ranges one sheet's `cols` part is read for. */
const SHEET_COLUMNS = 16_384;

/** A shared formula whose text is `chars` characters long (`1+1+...+1`), over `cells` cells of a column: each cell of the group is given its own copy when the file is read. */
const sharedFormulas = (cells: number, chars: number): Pieces => () =>
  join(
    '<sheetData>',
    items(cells, (i) => (i === 0 ? `<row r="1"><c r="A1"><f t="shared" ref="A1:A${cells}" si="0">${'1+'.repeat((chars - 1) / 2)}1</f><v>1</v></c></row>` : `<row r="${i + 1}"><c r="A${i + 1}"><f t="shared" si="0"/><v>1</v></c></row>`)),
    '</sheetData>'
  );

/** The characters of text a formula of the formula probes has, and what each expanded copy costs besides (`FORMULA_OVERHEAD` of the reader: a string's own weight, counted as 16 characters). */
const FORMULA_CHARS = 8_001;
const FORMULA_COST = FORMULA_CHARS + 16;

// ---- comments, filters, conditional formats, data validations ---------------------------------------------------------------

const commentsPart = (body: Pieces): ZipPart['data'] => ({ pieces: () => join(`${XML}<comments xmlns="${NS_MAIN}"><authors><author>A</author></authors><commentList>`, body(), '</commentList></comments>') });
const commentRels = rels([['c1', 'comments', '../comments1.xml']]);
const COMMENT_CHARS = 32_767;

/** A sheet with a cell, then a block of `tag` elements. */
const cell1 = (after: Pieces): Pieces => () => join(sheetData(oneCell), after());

/** Elements of `tag` that each hold up to `perBlock` ranges in `sqref` (the last holds the rest of `count`), with `rule(i)` inside the `i`th. */
function* blocksOfRanges(tag: string, attrs: string, count: number, perBlock: number, rule: (i: number) => string): Generator<string> {
  const blocks = Math.ceil(count / perBlock);
  yield* items(blocks, (b) => {
    const n = Math.min(perBlock, count - b * perBlock);
    let sqref = '';
    for (let i = 0; i < n; i++) sqref += `${i === 0 ? '' : ' '}A${b * perBlock + i + 1}`;
    return `<${tag}${attrs} sqref="${sqref}">${rule(b)}</${tag}>`;
  });
}

/** The ranges one conditional format or data validation keeps at most (the reader's own cap on a block). */
const RANGES_PER_BLOCK = 1_024;
const CF_FOUR_STOPS = `<colorScale>${'<cfvo type="num" val="1"/>'.repeat(4)}${'<color rgb="FF000000"/>'.repeat(4)}</colorScale>`;
const cfRawRule = (i: number, chars: number): string => `<cfRule type="colorScale" priority="${i + 1}">${CF_FOUR_STOPS}<extLst><ext uri="u"><x>${filler(chars)}</x></ext></extLst></cfRule>`;
const CF_RAW_FILLER = 15_300;

// ---- kept parts, drawings, images ---------------------------------------------------------------------------------------------

const drawingOf = (anchors: Pieces): ZipPart['data'] => ({ pieces: () => join(`${XML}<xdr:wsDr xmlns:xdr="${NS_XDR}" xmlns:a="${NS_A}" xmlns:r="${NS_OD}">`, anchors(), '</xdr:wsDr>') });
const corner = (col: number, row: number): string => `<xdr:from><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>`;
const pictureAnchor = (rid: string, i: number): string =>
  `<xdr:oneCellAnchor>${corner(i % 100, Math.floor(i / 100))}<xdr:ext cx="10" cy="10"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="p${i}" descr="d"/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="${rid}"/></xdr:blipFill></xdr:pic><xdr:clientData/></xdr:oneCellAnchor>`;
const shapeAnchor = (i: number): string =>
  `<xdr:oneCellAnchor>${corner(i % 100, Math.floor(i / 100))}<xdr:ext cx="10" cy="10"/><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="3" name="s${i}"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp><xdr:clientData/></xdr:oneCellAnchor>`;

/** A sheet that keeps the drawing `n` (`xl/drawings/drawing<n>.xml`) and the relationship to it. */
const drawingSheet = (n: number): Sheet => sheetOf(() => join(sheetData(oneCell), '<drawing r:id="rId1"/>'), rels([['rId1', 'drawing', `../drawings/drawing${n}.xml`]]));
const drawingType = (n: number): [string, string] => [`xl/drawings/drawing${n}.xml`, DRAWING_TYPE];

/** A PNG signature and header for a picture of `width` x `height` pixels (the reader takes the size from it and decodes nothing), padded to `size` bytes with bytes that do not compress. */
export function png(width: number, height: number, size = 0): Uint8Array {
  const be32 = (n: number): number[] => [(n >>> 24) & 255, (n >>> 16) & 255, (n >>> 8) & 255, n & 255];
  const header = Uint8Array.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, ...be32(13), 0x49, 0x48, 0x44, 0x52, ...be32(width), ...be32(height), 8, 6, 0, 0, 0, 0, 0, 0, 0]);
  if (size <= header.length) return header;
  const out = noise(size);
  out.set(header);
  return out;
}

/** A drawing of `anchors` that names one picture, `xl/media/p1.png`, with the sheet and the parts of its package. */
function pictures(anchors: number, images: Uint8Array[]): ZipPart[] {
  return workbook(
    [drawingSheet(1)],
    [
      { name: 'xl/drawings/drawing1.xml', data: drawingOf(() => items(anchors, (i) => pictureAnchor(`rId${(i % images.length) + 1}`, i))) },
      { name: 'xl/drawings/_rels/drawing1.xml.rels', data: rels(images.map((_, i) => [`rId${i + 1}`, 'image', `../media/p${i + 1}.png`])) },
      ...images.map((data, i) => ({ name: `xl/media/p${i + 1}.png`, data })),
    ],
    [drawingType(1)]
  );
}

/** A kept part of `bytes` bytes of well-formed XML (a kept part is parsed, and one that is not well-formed is left out as invalid). */
const keptPart = (bytes: number, mark: number): { pieces: Pieces } => ({ pieces: () => [`<p n="${mark}">`, filler(bytes - `<p n="${mark}">`.length - 4), '</p>'] });

/** Sheets that each keep a drawing, which names `parts(i)` parts (`xl/media/k<i>_<j>.xml`) of `bytes(j)` bytes: the kept parts of a package, grouped in elements. */
function keptParts(elements: number, parts: (element: number) => number[]): ZipPart[] {
  const extra: ZipPart[] = [];
  const sheets: Sheet[] = [];
  for (let e = 0; e < elements; e++) {
    const sizes = parts(e);
    sheets.push(drawingSheet(e + 1));
    extra.push(
      { name: `xl/drawings/drawing${e + 1}.xml`, data: `${XML}<xdr:wsDr xmlns:xdr="${NS_XDR}"/>` },
      { name: `xl/drawings/_rels/drawing${e + 1}.xml.rels`, data: rels(sizes.map((_, j) => [`r${j}`, 'x', `../media/k${e}_${j}.xml`])) },
      ...sizes.map((size, j) => ({ name: `xl/media/k${e}_${j}.xml`, data: size <= 64 ? `<p n="${e}_${j}"/>` : keptPart(size, e * 1000 + j) }))
    );
  }
  return workbook(sheets, extra, Array.from({ length: elements }, (_, e) => drawingType(e + 1)));
}

// ---- the specs ---------------------------------------------------------------------------------------------------------------------


export const BUDGETS: BudgetSpec[] = [
  {
    limit: 'maxTotalCells',
    what: 'one sheet of 5,000,001 numeric cells (the limit is 5,000,000)',
    cut: 'sheet(s) cut at the cell limit',
    kept: [{ name: 'cells', limit: 'maxTotalCells' }],
    cost: { bytes: 512, times: 1, unit: 'cells', basis: '512 bytes for each (BYTES_PER_CELL of the importer, the cost its memory budget option turns into a cell limit)' },
    build: (l) => workbook([sheetOf(() => numberCells(l.maxTotalCells + 1))]),
  },
  {
    limit: 'maxScannedElements',
    what: 'one sheet of 16,777,217 cell and row elements, every cell empty (`<c/>`) and none kept (the limit is 16,777,216)',
    cut: 'sheet(s) cut at the scan limit',
    cost: { bytes: 8, times: 4, unit: 'elements', basis: '8 bytes for each (what an element takes in the text of this file, which the scan reads whole)' },
    build: (l) => workbook([sheetOf(() => emptyCells(l.maxScannedElements + 1))]),
  },
  {
    limit: 'maxSheets',
    what: '1,001 worksheets of one cell each (the limit is 1,000)',
    cut: 'worksheet(s) not read',
    kept: [{ name: 'sheets', limit: 'maxSheets' }],
    cost: { bytes: 32768, times: 4, unit: 'worksheets', basis: "32 KB for each (a worksheet's entry in the result, its cell map and its state while it is read)" },
    build: (l) => workbook(manySheets(l.maxSheets + 1, () => () => sheetData(oneCell))),
  },
  {
    limit: 'maxRows',
    what: 'three sheets of rows that have a height and no cell, 2,097,153 rows over them (the limit is 2,097,152)',
    cut: 'row(s) with settings left out',
    cost: { bytes: 150, times: 4, unit: 'rows', basis: '150 bytes for each (an entry of a cell-less row with settings, as the limit documents it)' },
    build: (l) => {
      const sheets = Math.ceil((l.maxRows + 1) / SHEET_ROWS);
      return workbook(Array.from({ length: sheets }, (_, i) => sheetOf(heightRows(Math.min(SHEET_ROWS, l.maxRows + 1 - i * SHEET_ROWS)))));
    },
  },
  {
    limit: 'maxColumns',
    what: '64 sheets, each with one `<col>` over all 16,384 columns and a cell in column XFD, which costs 16,385 column settings each (1,048,640 over them; the limit is 1,048,576)',
    cut: 'column setting(s) left out',
    cost: { bytes: 100, times: 4, unit: 'column settings', basis: '100 bytes for each (an entry of the result, as the limit documents it)' },
    build: (l) =>
      workbook(
        manySheets(Math.floor(l.maxColumns / (SHEET_COLUMNS + 1)) + 1, () => () => `<cols><col min="1" max="${SHEET_COLUMNS}" width="10"/></cols>${sheetData('<row r="1"><c r="XFD1"><v>1</v></c></row>')}`)
      ),
  },
  {
    limit: 'maxRanges',
    what: 'two sheets with 1,048,576 merged ranges on the first and one on the second (1,048,577; the limit is 1,048,576)',
    cut: 'merged range(s) and hyperlink(s) left out',
    cost: { bytes: 100, times: 4, unit: 'ranges', basis: '100 bytes for each (a range object, as the limit documents it)' },
    build: (l) => {
      const merges = (count: number): Pieces => () => join(sheetData(oneCell), `<mergeCells count="${count}">`, items(count, (i) => `<mergeCell ref="A${i + 1}:B${i + 1}"/>`), '</mergeCells>');
      return workbook([sheetOf(merges(Math.min(SHEET_ROWS, l.maxRanges))), sheetOf(merges(l.maxRanges + 1 - Math.min(SHEET_ROWS, l.maxRanges)))]);
    },
  },
  {
    limit: 'maxExtensionChars',
    what: 'nine sheets whose extension lists (`extLst`) hold 67,109,864 characters together, none over the 8 Mi characters a sheet keeps (the limit is 67,108,864)',
    cut: 'extension list(s) not kept',
    cost: { bytes: 2, times: 4, unit: 'characters', basis: '2 bytes for each (a character is 2 bytes at most, as the limit documents it)' },
    build: (l) => {
      const per = 8 * MIB - 1_000;
      const total = l.maxExtensionChars + 1_000;
      const lists = Math.ceil(total / per);
      const text = (i: number): string => {
        const chars = i < lists - 1 ? per : total - per * (lists - 1);
        return `<extLst><ext uri="x">${filler(chars - '<extLst><ext uri="x"></ext></extLst>'.length)}</ext></extLst>`;
      };
      return workbook(manySheets(lists, (i) => () => join('<sheetData/>', [text(i)])));
    },
  },
  {
    limit: 'maxSheetFormulaChars',
    what: 'one sheet whose shared formula of 8,001 characters is expanded into 4,186 cells: 33,559,162 characters, 4,730 over the 33,554,432 (32 Mi) one sheet may spend',
    cut: 'formula(s) not imported',
    cost: { bytes: 2, times: 4, unit: 'characters', basis: '2 bytes for each (the text of an expanded formula, as the limit counts it)' },
    build: (l) => workbook([sheetOf(sharedFormulas(Math.floor(l.maxSheetFormulaChars / FORMULA_COST) + 2, FORMULA_CHARS))]),
  },
  {
    limit: 'maxFormulaChars',
    what: 'three sheets of shared formulas of 8,001 characters, 8,372 expanded copies: each sheet under the limit of a sheet (4,184 copies of 33,543,128 characters at most) and 67,118,324 characters in all, 9,460 over the 67,108,864 (64 Mi) the package may spend',
    cut: 'formula(s) not imported',
    cost: { bytes: 2, times: 4, unit: 'characters', basis: '2 bytes for each (the text of an expanded formula, as the limit counts it)' },
    build: (l) => {
      // the first cell of a group is the master, which is not expanded: a sheet of `n` cells spends `n - 1` copies
      const perSheet = Math.floor(l.maxSheetFormulaChars / FORMULA_COST) - 1;
      const copies = Math.floor(l.maxFormulaChars / FORMULA_COST) + 2;
      const sheets = Math.ceil(copies / perSheet);
      return workbook(Array.from({ length: sheets }, (_, i) => sheetOf(sharedFormulas(Math.min(perSheet, copies - i * perSheet) + 1, FORMULA_CHARS))));
    },
  },
  {
    limit: 'maxPartElements',
    what: 'a styles part of 1,000,002 elements (a million fonts; the limit is 1,000,000 elements for a part)',
    cut: 'part(s) over the element limit',
    cost: { bytes: 420, times: 2, unit: 'elements', basis: '420 bytes for each (the memory an element costs the reader, as measured and documented with the limit)' },
    build: (l) => [
      ...workbook([sheetOf(() => sheetData(oneCell))], [], [['xl/styles.xml', 'application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml']]),
      { name: 'xl/styles.xml', data: { pieces: () => join(`${XML}<styleSheet xmlns="${NS_MAIN}"><fonts count="${l.maxPartElements}">`, items(l.maxPartElements, () => '<font/>'), '</fonts></styleSheet>') } },
    ],
  },
  {
    limit: 'maxRelationships',
    what: 'two sheets whose relationships parts hold 999,998 and 48,579 entries, 1,048,577 together (the limit is 1,048,576), each part under the element limit',
    cut: 'part(s) with relationships not read',
    cost: { bytes: 420, times: 2, unit: 'entries', basis: '420 bytes for each (an entry is read as an element, which the limit on elements documents at about 420 bytes)' },
    build: (l) => {
      const first = l.maxPartElements - 2;
      return workbook([sheetOf(() => sheetData(oneCell), manyRels(first, 'image', (i) => `t${i}.xml`)), sheetOf(() => sheetData(oneCell), manyRels(l.maxRelationships + 1 - first, 'image', (i) => `t${i}.xml`))]);
    },
  },
  {
    limit: 'maxComments',
    what: 'one comments part of 100,001 notes (the limit is 100,000)',
    cut: 'comment(s) not imported',
    kept: [{ name: 'comments', limit: 'maxComments' }],
    cost: { bytes: 600, times: 4, unit: 'comments', basis: "600 bytes for each (a comment in the editor's model, as the limit documents it)" },
    build: (l) => workbook([sheetOf(() => sheetData(oneCell), commentRels)], [{ name: 'xl/comments1.xml', data: commentsPart(() => items(l.maxComments + 1, (i) => `<comment ref="A${i + 1}" authorId="0"><text><t>x</t></text></comment>`)) }]),
  },
  {
    limit: 'maxCommentChars',
    what: '514 notes of 32,767 characters each, 16,842,238 characters of text (the limit is 16,777,216): the 513th is cut to what is left of the budget and the 514th has none',
    cut: 'comment(s) not imported',
    kept: [{ name: 'commentChars', limit: 'maxCommentChars' }],
    cost: { bytes: 2, times: 4, unit: 'characters', basis: '2 bytes for each (a character is 2 bytes at most)' },
    build: (l) => {
      const text = filler(COMMENT_CHARS);
      return workbook([sheetOf(() => sheetData(oneCell), commentRels)], [
        { name: 'xl/comments1.xml', data: commentsPart(() => items(Math.floor(l.maxCommentChars / COMMENT_CHARS) + 2, (i) => `<comment ref="A${i + 1}" authorId="0"><text><t>${text}</t></text></comment>`)) },
      ]);
    },
  },
  {
    limit: 'maxFilterItems',
    what: 'one filter column of 100,001 values (the limit is 100,000)',
    cut: 'filter value(s) and sort condition(s) left out',
    cost: { bytes: 510, times: 4, unit: 'filter items', basis: '510 bytes for each (a value is at most 255 characters of 2 bytes, as the limit documents it)' },
    build: (l) => workbook([sheetOf(() => join(sheetData(oneCell), '<autoFilter ref="A1:A2"><filterColumn colId="0"><filters>', items(l.maxFilterItems + 1, (i) => `<filter val="v${i}"/>`), '</filters></filterColumn></autoFilter>'))]),
  },
  {
    limit: 'maxCfRules',
    what: 'one conditional format of 100,001 rules (the limit is 100,000)',
    cut: 'conditional format rule(s) left out',
    cost: { bytes: 500, times: 4, unit: 'rules', basis: "500 bytes for each (a rule in the editor's model, a few hundred as the limit documents it)" },
    build: (l) => workbook([sheetOf(cell1(() => join('<conditionalFormatting sqref="A1:A10">', items(l.maxCfRules + 1, (i) => `<cfRule type="duplicateValues" priority="${i + 1}"/>`), '</conditionalFormatting>')))]),
  },
  {
    limit: 'maxCfRanges',
    what: '977 conditional formats of up to 1,024 ranges each, 1,000,001 ranges in all (the limit is 1,000,000)',
    cut: 'conditional format range(s) left out',
    cost: { bytes: 100, times: 4, unit: 'ranges', basis: '100 bytes for each (a range object, as the limit documents it)' },
    build: (l) => workbook([sheetOf(cell1(() => blocksOfRanges('conditionalFormatting', '', l.maxCfRanges + 1, RANGES_PER_BLOCK, (b) => `<cfRule type="duplicateValues" priority="${b + 1}"/>`)))]),
  },
  {
    limit: 'maxCfRawChars',
    what: '539 conditional format rules of about 15,600 characters each that the editor keeps as written (a colour scale of four stops with an extension list), 8.41 million characters in all (the limit is 8 Mi, 8,388,608)',
    cut: 'conditional format rule(s) not kept as written',
    cost: { bytes: 2, times: 4, unit: 'characters', basis: '2 bytes for each (a character is 2 bytes at most, as the limit documents it)' },
    build: (l) => {
      const one = cfRawRule(0, CF_RAW_FILLER);
      const rules = Math.floor(l.maxCfRawChars / one.length) + 2;
      return workbook([sheetOf(cell1(() => join('<conditionalFormatting sqref="A1">', items(rules, (i) => cfRawRule(i, CF_RAW_FILLER)), '</conditionalFormatting>')))]);
    },
  },
  {
    limit: 'maxDvRules',
    what: 'one data validations element of 100,001 rules (the limit is 100,000)',
    cut: 'data validation rule(s) left out',
    cost: { bytes: 500, times: 4, unit: 'rules', basis: "500 bytes for each (a rule in the editor's model, a few hundred as the limit documents it)" },
    build: (l) => workbook([sheetOf(cell1(() => join(`<dataValidations count="${l.maxDvRules + 1}">`, items(l.maxDvRules + 1, (i) => `<dataValidation type="none" sqref="A${i + 1}"/>`), '</dataValidations>')))]),
  },
  {
    limit: 'maxDvRanges',
    what: '977 data validations of up to 1,024 ranges each, 1,000,001 ranges in all (the limit is 1,000,000)',
    cut: 'data validation range(s) left out',
    cost: { bytes: 100, times: 4, unit: 'ranges', basis: '100 bytes for each (a range object, as the limit documents it)' },
    build: (l) =>
      workbook([
        sheetOf(cell1(() => join(`<dataValidations count="${Math.ceil((l.maxDvRanges + 1) / RANGES_PER_BLOCK)}">`, blocksOfRanges('dataValidation', ' type="none"', l.maxDvRanges + 1, RANGES_PER_BLOCK, () => ''), '</dataValidations>'))),
      ]),
  },
  {
    limit: 'maxOpaquePartBytes',
    what: 'a part that a drawing names, one byte over 16 MB (the limit is 16 MB for a part kept as written)',
    cut: 'part(s) and element(s) kept as written that are over a limit',
    kept: [{ name: 'opaquePartBytes', limit: 'maxOpaquePartBytes' }],
    cost: { bytes: 2, times: 4, unit: 'bytes', basis: '2 bytes for each (a kept part is held as bytes and as parsed text; a part over the limit is left out whole)' },
    build: (l) => keptParts(1, () => [l.maxOpaquePartBytes + 1]),
  },
  {
    limit: 'maxOpaqueTotalBytes',
    what: 'two drawings that each keep two parts of 16 MB (the limit for a part), over 64 MB together by the drawings themselves (the limit is 64 MB for the parts kept as written)',
    cut: 'part(s) and element(s) kept as written that are over a limit',
    kept: [{ name: 'opaqueBytes', limit: 'maxOpaqueTotalBytes' }],
    cost: { bytes: 2, times: 4, unit: 'bytes', basis: '2 bytes for each (a kept part is held as bytes and as parsed text; an element that does not fit is left out whole)' },
    build: (l) => keptParts(2, () => [l.maxOpaquePartBytes, l.maxOpaquePartBytes]),
  },
  {
    limit: 'maxOpaqueParts',
    what: '41 drawings that each keep 250 small parts, 10,250 parts and the drawings (the limit is 10,000 parts kept as written)',
    cut: 'part(s) and element(s) kept as written that are over a limit',
    kept: [{ name: 'opaqueParts', limit: 'maxOpaqueParts' }],
    cost: { bytes: 8192, times: 4, unit: 'parts', basis: "8 KB for each (a kept part's entry, its hash and its relationships)" },
    build: (l) => keptParts(Math.floor(l.maxOpaqueParts / 250) + 1, () => new Array<number>(250).fill(0)),
  },
  {
    limit: 'maxObjects',
    what: 'one drawing of 20,001 shapes (the limit is 20,000 objects the editor draws and moves)',
    cut: 'drawing object(s) not modelled',
    kept: [{ name: 'objects', limit: 'maxObjects' }],
    cost: { bytes: 2048, times: 4, unit: 'objects', basis: '2 KB for each (an object of the result with its anchor and its places in the drawing, and the anchor in the text of the drawing)' },
    build: (l) =>
      workbook([drawingSheet(1)], [{ name: 'xl/drawings/drawing1.xml', data: drawingOf(() => items(l.maxObjects + 1, shapeAnchor)) }], [drawingType(1)]),
  },
  {
    limit: 'maxImages',
    what: 'one drawing of 2,001 pictures of one small image (the limit is 2,000 pictures drawn)',
    cut: 'picture(s) shown as a placeholder because of a limit',
    kept: [{ name: 'images', limit: 'maxImages' }],
    cost: { bytes: 2048, times: 4, unit: 'pictures', basis: '2 KB for each (an object of the result with its anchor)' },
    build: (l) => pictures(l.maxImages + 1, [png(10, 10)]),
  },
  {
    limit: 'maxImageBytes',
    what: 'a picture one byte over 8 MB (the limit is 8 MB for a picture drawn)',
    cut: 'picture(s) shown as a placeholder because of a limit',
    cost: { bytes: 2, times: 4, unit: 'bytes', basis: '2 bytes for each (a picture is held as bytes and as a data URL; a larger one is kept as written and not drawn)' },
    build: (l) => pictures(1, [png(10, 10, l.maxImageBytes + 1)]),
  },
  {
    limit: 'maxImageTotalBytes',
    what: 'five pictures of 6.5 MB each, over 32 MB together (the limit is 32 MB for the pictures drawn, 8 MB for one)',
    cut: 'picture(s) shown as a placeholder because of a limit',
    cost: { bytes: 2, times: 4, unit: 'bytes', basis: '2 bytes for each (a picture is held as bytes and as a data URL; one that does not fit is kept as written and not drawn)' },
    build: (l) => {
      // five pictures that fit one by one and share a total of a sixty-fourth over the limit (6.5 MiB each for 32 MiB)
      const each = Math.ceil((l.maxImageTotalBytes + l.maxImageTotalBytes / 64) / 5);
      return pictures(5, [10, 11, 12, 13, 14].map((w) => png(w, 10, each)));
    },
  },
  {
    limit: 'maxImagePixels',
    what: 'a picture of 5,000 x 5,001 pixels in a header and nothing else (25,005,000 pixels; the limit is 25,000,000 for a picture drawn)',
    cut: 'picture(s) shown as a placeholder because of a limit',
    cost: { bytes: 0, times: 4, unit: 'pixels', basis: 'nothing for a pixel (the size is read from the header and the picture is never decoded)' },
    build: (l) => {
      const width = Math.floor(Math.sqrt(l.maxImagePixels));
      return pictures(1, [png(width, Math.floor(l.maxImagePixels / width) + 1)]);
    },
  },
  {
    limit: 'maxImageTotalPixels',
    what: 'four pictures of 4,000 x 4,001 to 4,004 pixels, 64,040,000 together (the limit is 64,000,000 for the pictures drawn, 25,000,000 for one)',
    cut: 'picture(s) shown as a placeholder because of a limit',
    cost: { bytes: 0, times: 4, unit: 'pixels', basis: 'nothing for a pixel (the size is read from the header and the picture is never decoded)' },
    build: (l) => {
      // four pictures that each fit and are, together, a little over the total (4,000 x 4,001 and up, for 64 million pixels)
      const width = Math.floor(Math.sqrt(l.maxImageTotalPixels / 4));
      const height = Math.floor(l.maxImageTotalPixels / 4 / width) + 1;
      return pictures(4, [0, 1, 2, 3].map((i) => png(width, height + i)));
    },
  },
];

/** The spec of a limit, for the tests. */
export const budgetFor = (limit: string): BudgetSpec | undefined => BUDGETS.find((b) => b.limit === limit);
