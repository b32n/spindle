import type JSZip from 'jszip';
import type { SpreadsheetCommentThread, SpreadsheetSheet } from '@b32nio/spindle-shared/export/xlsx';
import { columnLetters, MAX_COL, MAX_ROW } from './read/cell-ref';
import { MAX_COMMENT_CHARS, UNKNOWN_AUTHOR } from './read/comments';
import { NOT_XML, stripNotXml } from './xml';

// ---------------------------------------------------------------------------
// Notes (S9): the comment threads of a sheet written as legacy notes: `xl/comments<N>.xml` (author list, one `<comment>` per cell) and the
// VML drawing that gives each its box (`xl/drawings/vmlDrawing<N>.vml`), tied to the sheet by a `<legacyDrawing>` and two relationships.
// `<N>` is the sheet's number in the package. The writer takes whatever the editor holds (a peer or a hostile document can hold anything),
// so each value is checked again: a thread with no cell, no text or a comment that is not text is left out, text is cut at Excel's 32,767
// characters and stripped of what XML cannot hold, and at most `MAX_NOTES` notes are written over the file.
//
// A threaded comment cannot be written until the package writer does not depend on `exceljs` (S14): a thread is written as ONE note whose
// text holds every comment of it (`Author:` and the text, a blank line between), the author of the note is the root's, and the resolved
// state is not kept. Each such thread is counted and reported to the caller. Two threads on one cell (Excel has one note a cell) are joined
// into one note the same way, every comment of it naming its author, and each of the threads is counted as one that lost something.
// ---------------------------------------------------------------------------

/** Most notes written over a file (the import limit `maxComments` by default: a file written here opens whole). */
export const MAX_NOTES = 100_000;
/** Most distinct authors of one sheet's notes; the notes of the others are by the unknown author. */
const MAX_AUTHORS = 65_535;
const MAX_AUTHOR_CHARS = 255;
/** Shapes a VML shape id block holds: Excel numbers them `1024 * block + 1 ...`. */
const BLOCK = 1023;

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const R_NS = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';

const xmlText = (text: string): string => text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

/** One note ready to be written. */
interface Note {
  row: number;
  col: number;
  author: string;
  text: string;
}

/** What `notesOf` found in a sheet. */
export interface SheetNotes {
  notes: Note[];
  /** Threads written as a note with a reply in its text, marked resolved, or joined with another thread of the cell: what a note cannot keep. */
  flattened: number;
  /** Threads (or comments of them) left out because they cannot be written. */
  invalid: number;
}

const validCell = (row: unknown, col: unknown): boolean =>
  typeof row === 'number' && typeof col === 'number' && Number.isInteger(row) && Number.isInteger(col) && row >= 0 && row < MAX_ROW && col >= 0 && col < MAX_COL;

const clean = (value: unknown, max: number): string | undefined => {
  if (typeof value !== 'string') return undefined;
  const text = stripNotXml(value).replace(/\r\n?/g, '\n');
  if (text.length <= max) return text;
  const last = text.charCodeAt(max - 1);
  return text.slice(0, last >= 0xd800 && last <= 0xdbff ? max - 1 : max);
};

/** The notes a sheet's threads make, sorted by row then column (as Excel writes them); a cell's threads become one note. */
export function notesOf(threads: readonly SpreadsheetCommentThread[] | undefined): SheetNotes {
  const out: SheetNotes = { notes: [], flattened: 0, invalid: 0 };
  if (!Array.isArray(threads)) return out;
  const byCell = new Map<number, { row: number; col: number; threads: Array<Array<{ author: string; text: string }>>; flat: boolean[] }>();
  for (const thread of threads) {
    const row = (thread as Partial<SpreadsheetCommentThread> | null)?.row;
    const col = (thread as Partial<SpreadsheetCommentThread> | null)?.col;
    const comments = (thread as Partial<SpreadsheetCommentThread> | null)?.comments;
    if (!validCell(row, col) || !Array.isArray(comments)) {
      out.invalid++;
      continue;
    }
    const lines: Array<{ author: string; text: string }> = [];
    for (const comment of comments) {
      const text = clean((comment as { text?: unknown } | null)?.text, MAX_COMMENT_CHARS);
      const author = clean((comment as { author?: unknown } | null)?.author, MAX_AUTHOR_CHARS);
      if (text === undefined || author === undefined) out.invalid++;
      else lines.push({ author, text });
    }
    if (lines.length === 0) {
      out.invalid++;
      continue;
    }
    const flat = lines.length > 1 || thread.resolved === true || thread.kind === 'threaded';
    const key = (row as number) * MAX_COL + (col as number);
    const known = byCell.get(key);
    if (known === undefined) byCell.set(key, { row: row as number, col: col as number, threads: [lines], flat: [flat] });
    else {
      known.threads.push(lines);
      known.flat.push(flat);
    }
  }
  for (const [, cell] of [...byCell].sort((a, b) => a[0] - b[0])) {
    // a cell's threads become one note (Excel has one note a cell): every comment then names its author (the note's own author is the first's)
    // and every thread of it is counted as flattened, the first as well as those joined to it
    const joined = cell.threads.length > 1;
    out.flattened += cell.flat.filter((f) => f || joined).length;
    const label = (l: { author: string; text: string }): string => `${l.author === '' ? UNKNOWN_AUTHOR : l.author}:\n${l.text}`;
    const blocks = cell.threads.map((lines) => (lines.length === 1 && !joined ? lines[0].text : lines.map(label).join('\n\n')));
    out.notes.push({ row: cell.row, col: cell.col, author: cell.threads[0][0].author, text: clean(blocks.join('\n\n'), MAX_COMMENT_CHARS) as string });
  }
  return out;
}

/** The `comments` part for the notes. */
export function commentsXml(notes: readonly Note[]): string {
  const authors = new Map<string, number>();
  const list: string[] = [];
  const indexOf = (name: string): number => {
    const known = authors.get(name);
    if (known !== undefined) return known;
    // past the limit the author is the unknown one (which has the last place)
    if (list.length >= MAX_AUTHORS - 1 && name !== UNKNOWN_AUTHOR) return indexOf(UNKNOWN_AUTHOR);
    authors.set(name, list.length);
    list.push(name);
    return list.length - 1;
  };
  const body = notes
    .map((n) => `<comment ref="${columnLetters(n.col)}${n.row + 1}" authorId="${indexOf(n.author)}" shapeId="0"><text><t xml:space="preserve">${xmlText(n.text)}</t></text></comment>`)
    .join('');
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    `<comments xmlns="${MAIN}"><authors>${list.map((a) => `<author>${xmlText(a)}</author>`).join('')}</authors><commentList>${body}</commentList></comments>`
  );
}

/** Shape id blocks (`data` of `o:idmap`) are counted over the whole file: the first block of the next drawing. */
export class ShapeBlocks {
  private next = 1;

  take(shapes: number): number[] {
    const blocks: number[] = [];
    for (let left = Math.max(shapes, 1); left > 0; left -= BLOCK) blocks.push(this.next++);
    return blocks;
  }
}

/** The VML drawing for the notes: one hidden shape per note, with the anchor Excel gives a new one (over the cell's right, a few cells wide). */
export function vmlXml(notes: readonly Note[], blocks: readonly number[]): string {
  const shapes = notes
    .map((n, i) => {
      const id = blocks[Math.floor(i / BLOCK)] * 1024 + (i % BLOCK) + 1;
      const anchor = `${Math.min(n.col + 1, MAX_COL - 1)}, 15, ${Math.max(n.row - 1, 0)}, 10, ${Math.min(n.col + 3, MAX_COL - 1)}, 15, ${Math.min(n.row + 3, MAX_ROW - 1)}, 4`;
      return (
        `<v:shape id="_x0000_s${id}" type="#_x0000_t202" style="position:absolute;margin-left:80pt;margin-top:5pt;width:108pt;height:60pt;z-index:${i + 1};visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto">` +
        '<v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/>' +
        '<v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox>' +
        `<x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>${anchor}</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>${n.row}</x:Row><x:Column>${n.col}</x:Column></x:ClientData></v:shape>`
      );
    })
    .join('');
  return (
    '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">' +
    `<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="${blocks.join(',')}"/></o:shapelayout>` +
    '<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>' +
    shapes +
    '</xml>'
  );
}

/** True when any of the texts holds a character XML cannot hold (the notes are stripped of them: this is the check that nothing slipped through). */
export const refusesXml = (...texts: string[]): boolean => texts.some((t) => NOT_XML.test(t));

/** What `addNotes` reports: the threads written as notes that lost something, those left out, and notes past the file's limit. */
export interface NoteReport {
  written: number;
  flattened: number;
  invalid: number;
  overLimit: number;
  /** Notes the writer would not write because their parts could not be written safely (a part of that name already there, a character XML cannot hold). */
  refused: number;
}

/**
 * The notes of every sheet added to the package (`sheetPart` names the part exceljs wrote for each sheet, `threads` its threads, in sheet
 * order), with the content types and relationships that tie them to it. Sheets without a note are not touched.
 */
export async function addNotes(zip: JSZip, sheets: ReadonlyArray<{ part: string; sheet: SpreadsheetSheet }>): Promise<NoteReport> {
  const report: NoteReport = { written: 0, flattened: 0, invalid: 0, overLimit: 0, refused: 0 };
  const blocks = new ShapeBlocks();
  let written = 0;
  let needsVml = false;
  const overrides: string[] = [];
  for (const { part, sheet } of sheets) {
    const found = notesOf(sheet.threads);
    report.flattened += found.flattened;
    report.invalid += found.invalid;
    let notes = found.notes;
    if (written + notes.length > MAX_NOTES) {
      report.overLimit += written + notes.length - MAX_NOTES;
      notes = notes.slice(0, Math.max(MAX_NOTES - written, 0));
    }
    if (notes.length === 0) continue;
    const number = /sheet(\d+)\.xml$/.exec(part)?.[1];
    const commentsPart = `xl/comments${number}.xml`;
    const vmlPart = `xl/drawings/vmlDrawing${number}.vml`;
    const ids = blocks.take(notes.length);
    const comments = commentsXml(notes);
    const vml = vmlXml(notes, ids);
    // the guard: a part that is already there is not written over (a package never names a part twice), and nothing XML cannot hold is written
    if (number === undefined || zip.file(commentsPart) !== null || zip.file(vmlPart) !== null || refusesXml(comments, vml)) {
      report.refused += notes.length;
      continue;
    }
    written += notes.length;
    needsVml = true;
    zip.file(commentsPart, comments);
    zip.file(vmlPart, vml);
    overrides.push(`<Override PartName="/${commentsPart}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/>`);
    // the sheet: its relationships (exceljs wrote some for a hyperlink, perhaps) gain the two, and `<legacyDrawing>` goes where the schema has it
    const relsPart = part.replace(/([^/]+)$/, '_rels/$1.rels');
    const rels = zip.file(relsPart) === null ? `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>` : await (zip.file(relsPart) as JSZip.JSZipObject).async('string');
    zip.file(
      relsPart,
      rels.replace(
        '</Relationships>',
        `<Relationship Id="rIdNotesComments" Type="${REL_TYPE}/comments" Target="../comments${number}.xml"/><Relationship Id="rIdNotesVml" Type="${REL_TYPE}/vmlDrawing" Target="../drawings/vmlDrawing${number}.vml"/></Relationships>`
      )
    );
    let xml = await (zip.file(part) as JSZip.JSZipObject).async('string');
    if (!xml.includes('xmlns:r=')) xml = xml.replace(/<worksheet\b/, `<worksheet ${R_NS}`);
    const at = ['<tableParts', '<extLst', '</worksheet>'].map((marker) => xml.indexOf(marker)).filter((i) => i >= 0);
    const insert = Math.min(...at);
    zip.file(part, `${xml.slice(0, insert)}<legacyDrawing r:id="rIdNotesVml"/>${xml.slice(insert)}`);
  }
  report.written = written;
  if (overrides.length > 0 || needsVml) {
    const types = await (zip.file('[Content_Types].xml') as JSZip.JSZipObject).async('string');
    const vml = /Extension="vml"/i.test(types) ? '' : '<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>';
    zip.file('[Content_Types].xml', types.replace('</Types>', `${vml}${overrides.join('')}</Types>`));
  }
  return report;
}

/** The writer's warnings about what the notes could not keep. */
export function noteWarnings(report: NoteReport): string[] {
  const out: string[] = [];
  if (report.flattened > 0) out.push(`${report.flattened} comment thread(s) were saved as notes: replies are in the note's text, each with its author, a resolved thread is no longer marked, the dates of the comments are not written, and the threads of one cell are one note (threaded comments are not written yet).`);
  if (report.invalid > 0) out.push(`${report.invalid} comment(s) were left out of the file: no cell of the sheet, or no text.`);
  if (report.overLimit > 0) out.push(`${report.overLimit} note(s) were left out of the file (at most ${MAX_NOTES} are written).`);
  if (report.refused > 0) out.push(`${report.refused} note(s) were left out of the file: they could not be written safely.`);
  return out;
}

