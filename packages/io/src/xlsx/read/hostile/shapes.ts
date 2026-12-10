import JSZip from 'jszip';
import { MAIN_NS, REL_NS, relsXml } from '../test-support';

// ---------------------------------------------------------------------------
// The hostile packages found by review, as the smallest zips that make them: each is a few hundred KB to a few MB of file that asks
// a reader for gigabytes. `buildShape` makes the zip (in the test process, which has the heap for it); `probe.ts` imports it in a child
// process with a small heap limit, so "bounded memory" is a fact the process proves by surviving, not an estimate.
// ---------------------------------------------------------------------------

const rep = (n: number, f: (i: number) => string): string => {
  const parts: string[] = new Array(n);
  for (let i = 0; i < n; i++) parts[i] = f(i);
  return parts.join('');
};

const CT = '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/>';
/** A worksheet with one cell and `body` after its data (conditional formatting). */
const cfSheet = (body: string): string => `<worksheet ${MAIN_NS}><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>${body}</worksheet>`;
const sheet = (body: string) => `<worksheet ${MAIN_NS}><sheetData>${body}</sheetData></worksheet>`;
const workbook = (sheets: string, extra = '') => `<workbook ${MAIN_NS} ${REL_NS}><sheets>${sheets}</sheets>${extra}</workbook>`;

/** The parts of a one-sheet package, which a shape replaces. */
function basePackage(): Parts {
  return {
    '[Content_Types].xml': `${CT}</Types>`,
    '_rels/.rels': relsXml([['rId1', 'officeDocument', 'xl/workbook.xml']]),
    'xl/workbook.xml': workbook('<sheet name="S" sheetId="1" r:id="rId1"/>'),
    'xl/_rels/workbook.xml.rels': relsXml([['rId1', 'worksheet', 'worksheets/sheet1.xml']]),
    'xl/worksheets/sheet1.xml': sheet('<row r="1"><c r="A1"><v>1</v></c></row>'),
  };
}

const styles = (body: string) => ({ 'xl/styles.xml': `<styleSheet ${MAIN_NS}>${body}</styleSheet>` });
/** A package whose one sheet keeps a drawing part with this text. */
const keptDrawing = (text: string): Parts => ({
  'xl/worksheets/sheet1.xml': sheet('').replace('</worksheet>', '<drawing r:id="rId1"/></worksheet>').replace(MAIN_NS, `${MAIN_NS} ${REL_NS}`),
  'xl/worksheets/_rels/sheet1.xml.rels': relsXml([['rId1', 'drawing', '../drawings/drawing1.xml']]),
  'xl/drawings/drawing1.xml': text,
});
/** Entity declarations that nest: each is ten of the one before, so `&e8;` stands for 10^8 copies of `lol`. */
const nestedEntities = ['<!ENTITY e0 "lol">', ...Array.from({ length: 8 }, (_, i) => `<!ENTITY e${i + 1} "${`&e${i};`.repeat(10)}">`)].join('');
const strings = (body: string) => ({ 'xl/sharedStrings.xml': `<sst ${MAIN_NS}>${body}</sst>` });

/**
 * Entity-dense text of about `chars` characters: units of `&amp;&#NN;&lt;x` (14 characters, three references), the number varying
 * through 26 letters and a counter so that the part compresses by less than the ratio limit of 200:1 (a more regular one is refused
 * before it is read, which is the other defence).
 */
const entityText = (chars: number): string => rep(Math.ceil(chars / 14), (i) => `&amp;&#${65 + (i % 26)};&lt;${(i >> 5) % 10}`);

/** The parts of a package by name: text, or bytes where one part is shared by many names (it is made, and held, once). */
type Parts = Record<string, string | Uint8Array>;

const bytesOf = (text: string): Uint8Array => new TextEncoder().encode(text);

/** A package of `n` sheets, each the text `part(i)` (1-based), with the workbook and its relationships to match; `extra` adds the parts of each sheet (its relationships). */
function manySheets(n: number, part: (i: number) => string | Uint8Array, extra: (i: number) => Record<string, string> = () => ({})): Parts {
  const parts: Parts = {};
  const rels: Array<[string, string, string]> = [];
  for (let i = 1; i <= n; i++) {
    parts[`xl/worksheets/sheet${i}.xml`] = part(i);
    Object.assign(parts, extra(i));
    rels.push([`rId${i}`, 'worksheet', `worksheets/sheet${i}.xml`]);
  }
  return {
    ...parts,
    'xl/workbook.xml': workbook(rels.map(([id], i) => `<sheet name="S${i + 1}" sheetId="${i + 1}" r:id="${id}"/>`).join('')),
    'xl/_rels/workbook.xml.rels': relsXml(rels),
  };
}

/** A relationships part of `n` entries of `kind`, each to a part of its own. */
const relsOfKind = (n: number, kind: string): string => relsXml(Array.from({ length: n }, (_, i) => [`x${i}`, kind, `t${i}.xml`] as [string, string, string]));

/** A number format code of `chars` characters (`0\\$0\\$` repeated: every escape is a plain literal, so the whole code is scanned and copied when it is read). */
const longCode = (chars: number): string => '0\\$0\\$'.repeat(Math.ceil(chars / 6)).slice(0, chars);

/** A styles part with one number format of `chars` characters (id 164) and `xfs` cell formats that all use it. */
const longCodeStyles = (chars: number, xfs: number) =>
  styles(`<numFmts count="1"><numFmt numFmtId="164" formatCode="${longCode(chars).replace(/"/g, '&quot;')}"/></numFmts><cellXfs count="${xfs}">${'<xf numFmtId="164"/>'.repeat(xfs)}</cellXfs>`);

/** The cells A1.. of a column, each with its own style index (`xfs` of them). */
const styledCells = (n: number): string => rep(n, (i) => `<row r="${i + 1}"><c r="A${i + 1}" s="${i}"><v>${i}</v></c></row>`);

/**
 * `chars` characters of filler that compress about 25 to 1, as real text does and unlike a single repeated character (which the compression
 * ratio limit refuses): runs of `x` with a pseudo-random letter every 16th character (a fixed generator, so the file is the same every time).
 */
const CF_FOUR_STOPS = `<colorScale>${'<cfvo type="num" val="1"/>'.repeat(4)}${'<color rgb="FF000000"/>'.repeat(4)}</colorScale>`;

function filler(chars: number): string {
  let seed = 7;
  const blocks: string[] = new Array(Math.ceil(chars / 16));
  for (let i = 0; i < blocks.length; i++) {
    seed = (Math.imul(seed, 1103515245) + 12345) & 0x7fffffff;
    blocks[i] = `xxxxxxxxxxxxxxx${String.fromCharCode(97 + (seed % 26))}`;
  }
  return blocks.join('').slice(0, chars);
}

/** A part of filler as a comment (the scanner skips it), with one character past Latin-1 so that the decoded text takes two bytes a character. */
const comment = (chars: number): string => `<!--${filler(chars)}\u20ac-->`;

/**
 * `rows` rows of `perRow` empty cells, each `<c/>` or `<c />` by a fixed pseudo-random choice (so that the part compresses about 30 to 1,
 * as a real one does, and is not refused by the ratio limit). The rows and cells have no address: each follows the one before.
 */
function emptyCells(rows: number, perRow: number): string {
  let seed = 11;
  const items: string[] = new Array(rows);
  for (let r = 0; r < rows; r++) {
    let row = '<row>';
    for (let c = 0; c < perRow; c++) {
      seed = (Math.imul(seed, 1103515245) + 12345) & 0x7fffffff;
      row += (seed >> 16) & 1 ? '<c/>' : '<c />';
    }
    items[r] = `${row}</row>`;
  }
  return items.join('');
}

/** `rows` rows of 15 numbers each (columns A to O), so a sheet of `rows` x 15 cells has the shape of a real one, within the sheet's 1,048,576 rows. */
const numberRows = (rows: number): string => rep(rows, (r) => `<row r="${r + 1}">${rep(15, (c) => `<c r="${String.fromCharCode(65 + c)}${r + 1}"><v>${r * 15 + c}</v></c>`)}</row>`);

/** `n` attributes with names of their own (`a0000000="1"`): unique, so each is a property of the object the reader would build, and not a repeat of one (which a ratio limit refuses). */
const manyAttributes = (n: number, prefix = 'a'): string => rep(n, (i) => ` ${prefix}${i.toString().padStart(7, '0')}="1"`);

/** The relationships of sheet 1 to a comments part and a threaded comments part (the parts are the shape's). */
const commentRels = (...kinds: Array<[kind: string, target: string]>): Record<string, string> => ({
  'xl/worksheets/_rels/sheet1.xml.rels': relsXml(kinds.map(([kind, target], i) => [`c${i}`, kind, target] as [string, string, string])),
});
const notesPart = (comments: string): string => `<comments ${MAIN_NS}><authors><author>A</author></authors><commentList>${comments}</commentList></comments>`;
const threadedPart = (comments: string): string => `<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments">${comments}</ThreadedComments>`;

/** `n` distinct shared strings of 1,030 characters each (a number and 1,023 characters of filler), as the body of a shared strings part. */
const longDistinctStrings = (n: number): string => {
  const tail = filler(1_023);
  return rep(n, (i) => `<si><t>${i.toString().padStart(7, '0')}${tail}</t></si>`);
};

export const SHAPES = {
  // shared strings that the worker's string table carries (S20): 130,000 distinct strings of 1,030 characters (about 134 MB of XML in a package of about a megabyte), none of them used by a cell,
  // and the same strings each used by one cell of a sheet
  'sst-130k-long-unused': () => strings(longDistinctStrings(130_000)),
  'sst-130k-long-cells': () => ({
    ...strings(longDistinctStrings(130_000)),
    'xl/worksheets/sheet1.xml': sheet(rep(130_000, (i) => `<row r="${i + 1}"><c r="A${i + 1}" t="s"><v>${i}</v></c></row>`)),
  }),
  // hyperlinks and filters (S10): 100,000 links over 100 external relationships (65,530 kept), 300,000 values in one filter column (past the budget: the column is dropped), 16,384 filter columns
  'links-100k-100rels': () => ({
    'xl/worksheets/sheet1.xml': `<worksheet ${MAIN_NS} ${REL_NS}><sheetData>${rep(100_000, (i) => `<row r="${i + 1}"><c r="A${i + 1}"><v>${i}</v></c></row>`)}</sheetData><hyperlinks>${rep(100_000, (i) => `<hyperlink ref="A${i + 1}" r:id="x${i % 100}"/>`)}</hyperlinks></worksheet>`,
    'xl/worksheets/_rels/sheet1.xml.rels': relsOfKind(100, 'hyperlink').replace(/t(\d+)\.xml"/g, 'https://example.com/$1" TargetMode="External"'),
  }),
  'filter-300k-values': () => ({
    'xl/worksheets/sheet1.xml': `<worksheet ${MAIN_NS}><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><autoFilter ref="A1:A2"><filterColumn colId="0"><filters>${rep(300_000, (i) => `<filter val="v${i}"/>`)}</filters></filterColumn></autoFilter></worksheet>`,
  }),
  'filter-16384-columns': () => ({
    'xl/worksheets/sheet1.xml': `<worksheet ${MAIN_NS}><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><autoFilter ref="A1:XFD2">${rep(16_384, (i) => `<filterColumn colId="${i}"><filters><filter val="a${i}"/><filter val="b"/><filter val="c"/></filters></filterColumn>`)}</autoFilter></worksheet>`,
  }),
  // comments (S9): a hundred thousand notes, text of 64 MB in one note, 200,000 threaded comments in a chain and in loops, 1,000 sheets naming one part
  'comments-100k': () => ({
    ...commentRels(['comments', '../comments1.xml']),
    'xl/comments1.xml': notesPart(rep(100_000, (i) => `<comment ref="A${(i % 1_000_000) + 1}" authorId="0"><text><t>note ${i}</t></text></comment>`)),
  }),
  'comments-text-64mb': () => ({
    ...commentRels(['comments', '../comments1.xml']),
    'xl/comments1.xml': notesPart(`<comment ref="A1" authorId="0"><text><r><t>${filler(32_000_000)}</t></r><r><t>${filler(32_000_000)}</t></r></text></comment>`),
  }),
  'threaded-200k-loops': () => ({
    ...commentRels(['threadedComment', '../threadedComments/t1.xml']),
    'xl/threadedComments/t1.xml': threadedPart(rep(200_000, (i) => `<threadedComment ref="B${(i % 500) + 1}" id="{${i}}" personId="{p${i % 7}}" parentId="{${i % 2 === 0 ? i + 1 : i - 1}}"><text>t${i}</text></threadedComment>`)),
  }),
  'comments-1000-sheets-one-part': () => {
    const notes = bytesOf(notesPart(rep(1000, (i) => `<comment ref="A${i + 1}" authorId="0"><text><t>x</t></text></comment>`)));
    return {
      ...manySheets(1000, () => sheet('<row r="1"><c r="A1"><v>1</v></c></row>'), (i) => ({
        [`xl/worksheets/_rels/sheet${i}.xml.rels`]: relsXml([['c', 'comments', '../comments1.xml']]),
      })),
      'xl/comments1.xml': notes,
    };
  },
  // shared strings
  'si-5m-tiny': () => strings(rep(5_000_000, (i) => `<si><t>${i % 99_991}</t></si>`)),
  'si-2m': () => strings(rep(2_000_000, (i) => `<si><t>string ${i}</t></si>`)),
  'runs-400k': () => strings(`<si>${'<r><rPr><b/></rPr><t>x</t></r>'.repeat(400_000)}</si>`),
  // styles
  'border-1m': () => styles(`<borders>${rep(1_000_000, (i) => `<border><left style="thin"><color rgb="FF${(i % 0xffffff).toString(16).padStart(6, '0')}"/></left><right/><top/><bottom/><diagonal/></border>`)}</borders>`),
  'fill-1m': () => styles(`<fills>${rep(1_000_000, (i) => `<fill><patternFill patternType="solid"><fgColor rgb="FF${(i % 0xffffff).toString(16).padStart(6, '0')}"/></patternFill></fill>`)}</fills>`),
  'font-1m': () => styles(`<fonts>${rep(1_000_000, (i) => `<font><sz val="${i % 100}"/><name val="F${i}"/></font>`)}</fonts>`),
  'dxf-500k': () => styles(`<dxfs>${rep(500_000, (i) => `<dxf><font><b/><color rgb="FF${(i % 0xffffff).toString(16).padStart(6, '0')}"/></font><fill><patternFill><bgColor rgb="FF0000FF"/></patternFill></fill></dxf>`)}</dxfs>`),
  // theme, workbook, relationships, content types
  'theme-1m': () => ({ 'xl/theme/theme1.xml': `<a:theme xmlns:a="urn:a"><a:themeElements><a:clrScheme>${rep(1_000_000, (i) => `<a:accent${(i % 6) + 1}><a:srgbClr val="${(i % 0xffffff).toString(16).padStart(6, '0')}"/></a:accent${(i % 6) + 1}>`)}</a:clrScheme></a:themeElements></a:theme>` }),
  'sheet-rels-1m': () => ({ 'xl/_rels/workbook.xml.rels': relsXml([['rId1', 'worksheet', 'worksheets/sheet1.xml'], ...Array.from({ length: 1_000_000 }, (_, i) => [`x${i}`, 'worksheet', `worksheets/s${i}.xml`] as [string, string, string])]) }),
  'defined-names-1m': () => ({ 'xl/workbook.xml': workbook('<sheet name="S" sheetId="1" r:id="rId1"/>', `<definedNames>${rep(1_000_000, (i) => `<definedName name="n_${i}">S!$A$${(i % 1000) + 1}</definedName>`)}</definedNames>`) }),
  'content-types-1m': () => ({ '[Content_Types].xml': `${CT}${rep(1_000_000, (i) => `<Override PartName="/xl/p${i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>`)}</Types>` }),
  // entity-dense text, as one string (shared strings, which keep it) and as a cell value (which the reader decodes and drops)
  'entities-100mb': () => strings(`<si><t>${entityText(100_000_000)}</t></si>`),
  'entities-42mb': () => strings(`<si><t>${entityText(42_000_000)}</t></si>`),
  'entities-cell-100mb': () => ({ 'xl/worksheets/sheet1.xml': sheet(`<row r="1"><c r="A1" t="str"><v>${entityText(100_000_000)}</v></c></row>`) }),
  // rows: eight sheets of every row with a height and no cell
  'rows-8x1m': () => {
    const rows = rep(1_048_576, (i) => `<row r="${i + 1}" ht="${15 + (i % 3)}" customHeight="1"/>`);
    const parts: Record<string, string> = {};
    const rels: Array<[string, string, string]> = [];
    for (let s = 1; s <= 8; s++) {
      parts[`xl/worksheets/sheet${s}.xml`] = sheet(rows);
      rels.push([`rId${s}`, 'worksheet', `worksheets/sheet${s}.xml`]);
    }
    return {
      ...parts,
      'xl/workbook.xml': workbook(rels.map(([id], i) => `<sheet name="S${i + 1}" sheetId="${i + 1}" r:id="${id}"/>`).join('')),
      'xl/_rels/workbook.xml.rels': relsXml(rels),
    };
  },
  // names and values copied into warnings
  'name-10mb': () => ({ 'xl/workbook.xml': workbook(`<sheet name="${'N'.repeat(10_000_000)}" sheetId="1" r:id="rId9"/>`) }),
  'value-1m-digits': () => ({ 'xl/worksheets/sheet1.xml': sheet(`<row r="1"><c r="A1"><v>${'9'.repeat(1_000_000)}</v></c><c r="B1" t="d"><v>${'9'.repeat(1_000_000)}</v></c></row>`) }),
  // the formats of review round 5: a long code under every format (it was rescanned and copied for each distinct style index)
  'numfmt-1mib-2000xf': () => ({ ...longCodeStyles(1024 * 1024, 2000), 'xl/worksheets/sheet1.xml': sheet(styledCells(2000)) }),
  'numfmt-4mib-900xf': () => ({ ...longCodeStyles(4 * 1024 * 1024, 900), 'xl/worksheets/sheet1.xml': sheet(styledCells(900)) }),
  // strings the result keeps must not keep the part alive: a 13-character dimension of a 120 MB part, and 500 sheets of 1 MB (two bytes a character)
  'dimension-120mb': () => ({ 'xl/worksheets/sheet1.xml': `<worksheet ${MAIN_NS}><dimension ref="A1:XFD1048576"/><sheetData>${comment(120_000_000)}</sheetData></worksheet>` }),
  'sheets-500x1mb': () => {
    const part = bytesOf(`<worksheet ${MAIN_NS}><dimension ref="A1:XFD1048576"/><sheetData>${comment(1_000_000)}<row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>`);
    return manySheets(500, () => part);
  },
  // package-wide budgets: columns, extension lists, relationships, scanned elements, defined names
  'cols-300x16k': () => {
    const part = bytesOf(`<worksheet ${MAIN_NS}><cols>${rep(16_384, (c) => `<col min="${c + 1}" max="${c + 1}" width="10"/>`)}</cols><sheetData><row r="1"><c r="XFD1"><v>1</v></c></row></sheetData></worksheet>`);
    return manySheets(300, () => part);
  },
  'extlst-12x8mib': () => {
    const part = bytesOf(`<worksheet ${MAIN_NS}><sheetData/><extLst><ext uri="x">${filler(8 * 1024 * 1024 - 100)}</ext></extLst></worksheet>`);
    return manySheets(12, () => part);
  },
  'rels-4x400k-other': () => {
    const rels = relsOfKind(400_000, 'image');
    return manySheets(4, () => sheet(''), (i) => ({ [`xl/worksheets/_rels/sheet${i}.xml.rels`]: rels }));
  },
  'rels-3x400k-links': () => {
    const rels = relsOfKind(400_000, 'hyperlink');
    return manySheets(3, () => sheet(''), (i) => ({ [`xl/worksheets/_rels/sheet${i}.xml.rels`]: rels }));
  },
  // kept content (S15): relationships are followed from the elements a sheet keeps, and a file chooses how many and how deep
  'opaque-19k-parts': () => {
    const files: Record<string, string> = { 'xl/worksheets/sheet1.xml': sheet('').replace('</worksheet>', '<drawing r:id="rId1"/></worksheet>').replace(MAIN_NS, `${MAIN_NS} ${REL_NS}`), 'xl/drawings/drawing1.xml': '<d/>' };
    for (let i = 0; i < 19_000; i++) files[`xl/media/p${i}.xml`] = '<p/>';
    files['xl/drawings/_rels/drawing1.xml.rels'] = relsXml(Array.from({ length: 19_000 }, (_, i) => [`r${i}`, 'x', `../media/p${i}.xml`] as [string, string, string]));
    files['xl/worksheets/_rels/sheet1.xml.rels'] = relsXml([['rId1', 'drawing', '../drawings/drawing1.xml']]);
    return files;
  },
  'opaque-chain-5000': () => {
    const files: Record<string, string> = { 'xl/worksheets/sheet1.xml': sheet('').replace('</worksheet>', '<drawing r:id="rId1"/></worksheet>').replace(MAIN_NS, `${MAIN_NS} ${REL_NS}`), 'xl/worksheets/_rels/sheet1.xml.rels': relsXml([['rId1', 'drawing', '../chain/p0.xml']]) };
    for (let i = 0; i < 5000; i++) {
      files[`xl/chain/p${i}.xml`] = '<p/>';
      files[`xl/chain/_rels/p${i}.xml.rels`] = relsXml([['r', 'x', `p${i + 1}.xml`]]);
    }
    files['xl/chain/p5000.xml'] = '<p/>';
    return files;
  },
  'opaque-complete-graph-1500': () => {
    const files: Record<string, string> = { 'xl/worksheets/sheet1.xml': sheet('').replace('</worksheet>', '<drawing r:id="rId1"/></worksheet>').replace(MAIN_NS, `${MAIN_NS} ${REL_NS}`), 'xl/worksheets/_rels/sheet1.xml.rels': relsXml([['rId1', 'drawing', '../g/p0.xml']]) };
    const all = relsXml(Array.from({ length: 1500 }, (_, j) => [`r${j}`, 'x', `p${j}.xml`] as [string, string, string]));
    for (let i = 0; i < 1500; i++) {
      files[`xl/g/p${i}.xml`] = '<p/>';
      files[`xl/g/_rels/p${i}.xml.rels`] = all;
    }
    return files;
  },
  'opaque-1000-sheets-one-drawing': () => {
    const part = '<d/>';
    return manySheets(
      1000,
      () => sheet('').replace('</worksheet>', '<drawing r:id="rId1"/></worksheet>').replace(MAIN_NS, `${MAIN_NS} ${REL_NS}`),
      (i) => ({ [`xl/worksheets/_rels/sheet${i}.xml.rels`]: relsXml([['rId1', 'drawing', '../drawings/d.xml']]), 'xl/drawings/d.xml': part })
    );
  },
  // a kept drawing whose DOCTYPE nests entities (each one ten of the one before: `&e8;` stands for 10^8 copies of the text): it is left out, never written back
  'opaque-entity-bomb': () => keptDrawing(`<?xml version="1.0"?><!DOCTYPE d [${nestedEntities}]><d>&e8;</d>`),
  // the other forms a kept part may take markup that a reader downstream could act on: external and public DOCTYPEs, an external entity, a parameter entity, a processing instruction
  'opaque-doctype-system': () => keptDrawing('<?xml version="1.0"?><!DOCTYPE d SYSTEM "file:///etc/passwd"><d/>'),
  'opaque-doctype-public': () => keptDrawing('<?xml version="1.0"?><!DOCTYPE d PUBLIC "-//X//EN" "http://127.0.0.1:9/d.dtd"><d/>'),
  'opaque-entity-external': () => keptDrawing('<?xml version="1.0"?><!DOCTYPE d [<!ENTITY x SYSTEM "file:///etc/passwd">]><d>&x;</d>'),
  'opaque-entity-parameter': () => keptDrawing(`<?xml version="1.0"?><!DOCTYPE d [<!ENTITY % p "${nestedEntities.replace(/"/g, "'")}"> %p;]><d/>`),
  'opaque-processing-instruction': () => keptDrawing('<?xml version="1.0"?><?xml-stylesheet type="text/xsl" href="http://127.0.0.1:9/x.xsl"?><d/>'),
  // nesting and attributes past the bounds of the part scanner
  'opaque-deep-nesting': () => keptDrawing(`${'<a>'.repeat(100_000)}${'</a>'.repeat(100_000)}`),
  'opaque-many-attributes': () => keptDrawing(`<d${rep(100_000, (i) => ` a${i}="1"`)}/>`),
  'cells-4x1500k': () => {
    const part = bytesOf(sheet(numberRows(100_000)));
    return manySheets(4, () => part);
  },
  'empty-cells-4x5m': () => {
    const part = bytesOf(sheet(emptyCells(500_000, 10)));
    return manySheets(4, () => part);
  },
  // elements of unbounded width (review round 6): attributes past the cap, and one name or value of megabytes where a part is made of such elements
  'attrs-9m-cell': () => ({ 'xl/worksheets/sheet1.xml': sheet(`<row r="1"><c r="A1"${manyAttributes(9_000_000)}><v>1</v></c></row>`) }),
  'attrs-2m-styles': () => ({ 'xl/styles.xml': `<styleSheet ${MAIN_NS}><fonts count="1"><font${manyAttributes(2_000_000)}/></fonts></styleSheet>` }),
  'attrs-2m-workbook': () => ({ 'xl/workbook.xml': `<workbook ${MAIN_NS} ${REL_NS}${manyAttributes(2_000_000)}><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>` }),
  'xmlns-2m-cell': () => ({ 'xl/worksheets/sheet1.xml': sheet(`<row r="1"><c r="A1"${manyAttributes(2_000_000, 'xmlns:p')}><v>1</v></c></row>`) }),
  'tagname-20mb': () => ({ 'xl/worksheets/sheet1.xml': sheet(`<row r="1"><c r="A1"><v>1</v></c></row><${filler(20_000_000)}/>`) }),
  'attrname-20mb': () => ({ 'xl/worksheets/sheet1.xml': sheet(`<row r="1"><c r="A1" ${filler(20_000_000)}="1"><v>1</v></c></row>`) }),
  // 120,000 external hyperlinks, each with its relationship (the detector found each relationship by a search of the list: 11 s at 60,000)
  'links-120k-external': () => ({
    'xl/worksheets/sheet1.xml': `<worksheet ${MAIN_NS} ${REL_NS}><sheetData>${rep(120_000, (i) => `<row r="${i + 1}"><c r="A${i + 1}"><v>${i}</v></c></row>`)}</sheetData><hyperlinks>${rep(120_000, (i) => `<hyperlink ref="A${i + 1}" r:id="x${i}"/>`)}</hyperlinks></worksheet>`,
    'xl/worksheets/_rels/sheet1.xml.rels': relsOfKind(120_000, 'hyperlink').replace(/t(\d+)\.xml"/g, 'https://example.com/$1" TargetMode="External"'),
  }),
  // names the rules refuse: 150,000 repeats of one name, 100,000 that are not names, and a hundred with a definition of 100,000 characters
  'defined-names-hostile': () => ({
    'xl/workbook.xml': workbook(
      '<sheet name="S" sheetId="1" r:id="rId1"/>',
      `<definedNames>${rep(150_000, (i) => `<definedName name="${i % 2 === 0 ? 'Dup' : 'DUP'}">S!$A$1</definedName>`)}${rep(100_000, (i) => `<definedName name="bad name ${i}">1</definedName>`)}${rep(100, (i) => `<definedName name="huge_${i}">${'1+'.repeat(50_000)}1</definedName>`)}</definedNames>`
    ),
  }),
  'defined-names-150k': () => ({ 'xl/workbook.xml': workbook('<sheet name="S" sheetId="1" r:id="rId1"/>', `<definedNames>${rep(150_000, (i) => `<definedName name="n_${i}">S!$A$${(i % 1000) + 1}</definedName>`)}</definedNames>`) }),
  // (a colour scale of four stops: valid for the file format and not one the editor applies, so a rule with it is kept as written)
  // conditional formats (S17): a million rules, a million blocks, a million and a hundred thousand ranges in one `sqref`, 50 MB of rules kept as written, an extension nested a hundred thousand deep, a root that declares a thousand prefixes over a hundred thousand rules kept as written
  'cf-1m-rules': () => ({ 'xl/worksheets/sheet1.xml': cfSheet(`<conditionalFormatting sqref="A1:A10">${rep(1_000_000, (i) => `<cfRule type="duplicateValues" priority="${i + 1}"/>`)}</conditionalFormatting>`) }),
  'cf-1m-blocks': () => ({ 'xl/worksheets/sheet1.xml': cfSheet(rep(1_000_000, (i) => `<conditionalFormatting sqref="A${i + 1}"><cfRule type="duplicateValues" priority="${i + 1}"/></conditionalFormatting>`)) }),
  'cf-100k-range-sqref': () => ({ 'xl/worksheets/sheet1.xml': cfSheet(`<conditionalFormatting sqref="${rep(100_000, (i) => `A${i + 1} `)}"><cfRule type="duplicateValues" priority="1"/></conditionalFormatting>`) }),
  'cf-1m-range-sqref': () => ({ 'xl/worksheets/sheet1.xml': cfSheet(`<conditionalFormatting sqref="${rep(1_000_000, (i) => `B${i + 1} `)}"><cfRule type="duplicateValues" priority="1"/></conditionalFormatting>`) }),
  'cf-raw-50mb': () => ({
    'xl/worksheets/sheet1.xml': cfSheet(`<conditionalFormatting sqref="A1">${rep(3200, (i) => `<cfRule type="colorScale" priority="${i + 1}">${CF_FOUR_STOPS}<extLst><ext uri="u"><x>${filler(15_300)}</x></ext></extLst></cfRule>`)}</conditionalFormatting>`),
  }),
  'cf-deep-ext': () => ({
    'xl/worksheets/sheet1.xml': cfSheet(`<conditionalFormatting sqref="A1"><cfRule type="duplicateValues" priority="1"/><cfRule type="dataBar" priority="2"><extLst><ext uri="u">${'<a>'.repeat(100_000)}</ext></extLst></cfRule></conditionalFormatting>`).replace('</worksheet>', ''),
  }),
  'cf-1000-prefixes-100k-raw': () => ({
    'xl/worksheets/sheet1.xml': `<worksheet ${MAIN_NS}${rep(1000, (i) => ` xmlns:p${i}="urn:p${i}"`)}><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><conditionalFormatting sqref="A1">${rep(100_000, (i) => `<cfRule type="colorScale" priority="${i + 1}">${CF_FOUR_STOPS}<extLst><ext uri="u"><p${i % 1000}:a/></ext></extLst></cfRule>`)}</conditionalFormatting></worksheet>`,
  }),
  // data validations (S18): a million rules, a million and a hundred thousand ranges in one `sqref`, a million rules that are not valid, a rule whose formulas and messages are as long as can be, an extension list inside the list nested a hundred thousand deep
  'dv-1m-rules': () => ({ 'xl/worksheets/sheet1.xml': cfSheet(`<dataValidations count="1000000">${rep(1_000_000, (i) => `<dataValidation type="none" sqref="A${i + 1}"/>`)}</dataValidations>`) }),
  'dv-1m-invalid': () => ({ 'xl/worksheets/sheet1.xml': cfSheet(`<dataValidations count="1000000">${rep(1_000_000, (i) => `<dataValidation type="bogus" sqref="A${i + 1}"/>`)}</dataValidations>`) }),
  'dv-100k-range-sqref': () => ({ 'xl/worksheets/sheet1.xml': cfSheet(`<dataValidations count="1"><dataValidation type="none" sqref="${rep(100_000, (i) => `A${i + 1} `)}"/></dataValidations>`) }),
  'dv-1m-range-sqref': () => ({ 'xl/worksheets/sheet1.xml': cfSheet(`<dataValidations count="1"><dataValidation type="none" sqref="${rep(1_000_000, (i) => `B${i + 1} `)}"/></dataValidations>`) }),
  'dv-long-text': () => ({
    'xl/worksheets/sheet1.xml': cfSheet(`<dataValidations count="2000">${rep(2_000, (i) => `<dataValidation type="whole" errorTitle="${filler(5000)}" error="${filler(5000)}" promptTitle="${filler(5000)}" prompt="${filler(5000)}" sqref="A${i + 1}"><formula1>${filler(8000)}</formula1><formula2>${filler(8000)}</formula2></dataValidation>`)}</dataValidations>`),
  }),
  'dv-deep-ext': () => ({
    'xl/worksheets/sheet1.xml': cfSheet(`<dataValidations count="2"><dataValidation type="none" sqref="A1"/><extLst><ext uri="u">${'<a>'.repeat(100_000)}</ext></extLst></dataValidations>`),
  }),
  'dv-deep-formula': () => ({ 'xl/worksheets/sheet1.xml': cfSheet(`<dataValidations count="1"><dataValidation type="custom" sqref="A1"><formula1>${'<a>'.repeat(100_000)}</formula1></dataValidation></dataValidations>`) }),
} satisfies Record<string, () => Parts>;

export type ShapeName = keyof typeof SHAPES;

const LEVEL_1: ReadonlySet<ShapeName> = new Set<ShapeName>(['dimension-120mb', 'sheets-500x1mb', 'cols-300x16k', 'extlst-12x8mib', 'rels-4x400k-other', 'rels-3x400k-links', 'cells-4x1500k', 'empty-cells-4x5m', 'sst-130k-long-unused', 'sst-130k-long-cells']);

/** The package of a shape (compressed as a hostile file would be): the base package with the shape's parts in place of its own. */
export async function buildShape(name: ShapeName): Promise<Uint8Array> {
  const zip = new JSZip();
  for (const [file, text] of Object.entries({ ...basePackage(), ...SHAPES[name]() })) zip.file(file, text);
  // the big repetitive ones are deflated at level 1: the test spends its time on the reader, not on making the file
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE', compressionOptions: { level: LEVEL_1.has(name) ? 1 : 6 } });
}
