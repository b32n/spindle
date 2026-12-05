import type { SpreadsheetCommentThread } from '@b32nio/spindle-shared/export/xlsx';
import { columnLetters, MAX_COL, MAX_ROW } from './read/cell-ref';
import { MAX_COMMENT_CHARS, UNKNOWN_AUTHOR } from './read/comments';
import { stripNotXml } from './xml';
import { guid, isGuid } from './write/guid';
import { PackageBuilder, REL_TYPE, Relationships, TYPE } from './write/package';
import { xmlAttr, xmlText } from './write/xml';

// ---------------------------------------------------------------------------
// Notes (S9): the comment threads of a sheet written as legacy notes: `xl/comments<N>.xml` (author list, one `<comment>` per cell) and the
// VML drawing that gives each its box (`xl/drawings/vmlDrawing<N>.vml`), tied to the sheet by a `<legacyDrawing>` and two relationships.
// `<N>` is the sheet's number in the package. The writer takes whatever the editor holds (a peer or a hostile document can hold anything),
// so each value is checked again: a thread with no cell, no text or a comment that is not text is left out, text is cut at Excel's 32,767
// characters and stripped of what XML cannot hold, and at most `MAX_NOTES` notes are written over the file.
//
// A thread with replies (or one marked resolved, or one the editor says is threaded) is written as a threaded comment (S14): the
// `threadedComments` part with a comment for each of the thread's comments (the first the root, the others replies to it, with their dates
// and the resolved state), the `persons` part, and the legacy note Excel keeps beside each for a program that does not know them (author
// `tc={id}`), which the reader takes for the same comment. Two threads on one cell (Excel has one note or thread a cell) are joined into one
// note whose text holds every comment of both, each naming its author, and each of the threads is counted as one that lost something.
// ---------------------------------------------------------------------------

/** Most notes written over a file (the import limit `maxComments` by default: a file written here opens whole). */
export const MAX_NOTES = 100_000;
/** Most distinct authors of one sheet's notes; the notes of the others are by the unknown author. */
const MAX_AUTHORS = 65_535;
const MAX_AUTHOR_CHARS = 255;
/** Shapes a VML shape id block holds: Excel numbers them `1024 * block + 1 ...`. */
const BLOCK = 1023;

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

/** One note ready to be written. */
interface Note {
  row: number;
  col: number;
  author: string;
  text: string;
}

/** One threaded comment ready to be written (the root of a thread, or a reply: `parentId` names the root). */
interface Threaded {
  id: string;
  row: number;
  col: number;
  parentId?: string;
  personId: string;
  date?: string;
  done: boolean;
  text: string;
}

/** One person of the `persons` part. */
export interface Person {
  id: string;
  name: string;
}

/** What `commentsOf` found in a sheet. */
export interface SheetComments {
  /** The legacy notes: the notes of the sheet, and one placeholder (author `tc={id}`) for each threaded comment, for a program that does not know them. */
  notes: Note[];
  /** The threaded comments, in thread order, each thread's root first. */
  threaded: Threaded[];
  /** Threads written as a note holding more than their own text: the threads of one cell (a cell has one note or one thread) joined into one note, and threads past the limit. */
  flattened: number;
  /** Threads (or comments of them) left out because they cannot be written. */
  invalid: number;
}

/** Most threads written as threaded comments (each has a placeholder note with an author of its own, and a comments part names at most `MAX_AUTHORS` authors). */
export const MAX_THREADED = 30_000;

const validCell = (row: unknown, col: unknown): boolean =>
  typeof row === 'number' && typeof col === 'number' && Number.isInteger(row) && Number.isInteger(col) && row >= 0 && row < MAX_ROW && col >= 0 && col < MAX_COL;

const clean = (value: unknown, max: number): string | undefined => {
  if (typeof value !== 'string') return undefined;
  const text = stripNotXml(value).replace(/\r\n?/g, '\n');
  if (text.length <= max) return text;
  const last = text.charCodeAt(max - 1);
  return text.slice(0, last >= 0xd800 && last <= 0xdbff ? max - 1 : max);
};

/** An ISO 8601 date, or date and time with an optional `Z` or offset: the only forms read (`Date.parse` takes any text, and reads some in the machine's own zone). */
const ISO_DATE = /^(\d{4})-(\d{2})-(\d{2})(?:T\d{2}:\d{2}(?::\d{2}(?:\.\d{1,9})?)?(Z|[+-]\d{2}:\d{2})?)?$/;

/**
 * The date of a comment as `dT` has it (UTC, no zone), `undefined` when it is not an ISO 8601 date or is a year outside 1 to 9999. A date and time with no zone
 * (what Excel writes in `dT`) is read as UTC, not in the machine's zone, so the same model gives the same bytes in every zone.
 */
const dateOf = (value: unknown): string | undefined => {
  if (typeof value !== 'string' || value.length > 40) return undefined;
  const iso = ISO_DATE.exec(value);
  if (iso === null) return undefined;
  // (`Date.parse` rolls 30 February over to 1 March: the day must be one of its month)
  const day = new Date(0);
  day.setUTCFullYear(Number(iso[1]), Number(iso[2]) - 1, Number(iso[3]));
  if (day.getUTCDate() !== Number(iso[3])) return undefined;
  const ms = Date.parse(iso[4] === undefined && value.includes('T') ? `${value}Z` : value);
  const year = new Date(ms).getUTCFullYear();
  return year >= 1 && year <= 9999 ? new Date(ms).toISOString().slice(0, 23) : undefined;
};

/** The text of the note that stands in for a threaded comment in a program that does not read them (what Excel writes). */
function placeholderText(lines: ReadonlyArray<{ author: string; text: string }>): string {
  // network-allow: the address is text in a note for old versions of Excel, never requested
  const head = '[Threaded comment]\n\nYour version of Excel allows you to read this threaded comment; however, any edits to it will get removed if the file is opened in a newer version of Excel. Learn more: https://go.microsoft.com/fwlink/?linkid=870924\n';
  return clean(lines.map((l, i) => `${i === 0 ? head + '\nComment:' : 'Reply:'}\n    ${l.text}`).join('\n'), MAX_COMMENT_CHARS) as string;
}

/**
 * The notes and threaded comments a sheet's threads make, sorted by row then column (as Excel writes them). A thread with replies, a
 * resolved one or one the editor says is threaded (`kind`) is written as a threaded comment (with its placeholder note); any other is a
 * note. A cell has one note or one thread, so the threads of one cell become one note whose text holds all of them, each comment naming
 * its author: those are counted as `flattened`. `person` gives the id of an author (a person of the file keeps the id it had).
 */
export function commentsOf(threads: readonly SpreadsheetCommentThread[] | undefined, sheetNumber: number, person: (author: string, authorId: string | undefined) => string): SheetComments {
  const out: SheetComments = { notes: [], threaded: [], flattened: 0, invalid: 0 };
  if (!Array.isArray(threads)) return out;
  interface Line {
    author: string;
    authorId: string | undefined;
    text: string;
    date: string | undefined;
  }
  const byCell = new Map<number, { row: number; col: number; threads: Array<{ lines: Line[]; threaded: boolean; done: boolean }> }>();
  for (const thread of threads) {
    const row = (thread as Partial<SpreadsheetCommentThread> | null)?.row;
    const col = (thread as Partial<SpreadsheetCommentThread> | null)?.col;
    const comments = (thread as Partial<SpreadsheetCommentThread> | null)?.comments;
    if (!validCell(row, col) || !Array.isArray(comments)) {
      out.invalid++;
      continue;
    }
    const lines: Line[] = [];
    for (const comment of comments) {
      const text = clean((comment as { text?: unknown } | null)?.text, MAX_COMMENT_CHARS);
      const author = clean((comment as { author?: unknown } | null)?.author, MAX_AUTHOR_CHARS);
      const authorId = (comment as { authorId?: unknown } | null)?.authorId;
      if (text === undefined || author === undefined) out.invalid++;
      else lines.push({ author, authorId: typeof authorId === 'string' ? authorId : undefined, text, date: dateOf((comment as { date?: unknown }).date) });
    }
    if (lines.length === 0) {
      out.invalid++;
      continue;
    }
    const threaded = lines.length > 1 || thread.resolved === true || thread.kind === 'threaded';
    const key = (row as number) * MAX_COL + (col as number);
    const known = byCell.get(key);
    const entry = { lines, threaded, done: thread.resolved === true };
    if (known === undefined) byCell.set(key, { row: row as number, col: col as number, threads: [entry] });
    else known.threads.push(entry);
  }
  let threadedCount = 0;
  for (const [, cell] of [...byCell].sort((a, b) => a[0] - b[0])) {
    const only = cell.threads.length === 1 ? cell.threads[0] : undefined;
    if (only !== undefined && only.threaded && threadedCount < MAX_THREADED) {
      const rootId = guid(`thread:${sheetNumber}:${cell.row}:${cell.col}`);
      only.lines.forEach((l, i) => {
        const comment: Threaded = { id: i === 0 ? rootId : guid(`thread:${sheetNumber}:${cell.row}:${cell.col}:${i}`), row: cell.row, col: cell.col, personId: person(l.author, l.authorId), done: only.done && i === 0, text: l.text };
        if (i > 0) comment.parentId = rootId;
        if (l.date !== undefined) comment.date = l.date;
        out.threaded.push(comment);
      });
      threadedCount++;
      out.notes.push({ row: cell.row, col: cell.col, author: `tc=${rootId}`, text: placeholderText(only.lines) });
      continue;
    }
    // a cell's threads become one note (Excel has one note a cell): every comment then names its author (the note's own author is the first's)
    const joined = cell.threads.length > 1;
    // (a thread that is one alone and not written as threaded is one with replies, or resolved, or marked threaded, past `MAX_THREADED`)
    const flat = joined || cell.threads[0].threaded;
    if (flat) out.flattened += cell.threads.length;
    const label = (l: Line): string => `${l.author === '' ? UNKNOWN_AUTHOR : l.author}:\n${l.text}`;
    const blocks = cell.threads.map((t) => (t.lines.length === 1 && !joined ? t.lines[0].text : t.lines.map(label).join('\n\n')));
    out.notes.push({ row: cell.row, col: cell.col, author: cell.threads[0].lines[0].author, text: clean(blocks.join('\n\n'), MAX_COMMENT_CHARS) as string });
  }
  out.notes.sort((a, b) => a.row - b.row || a.col - b.col);
  return out;
}

/** The persons a package's threaded comments name, by id, in the order first met (the ids are the file's own GUIDs where a comment has one). */
export class PersonTable {
  private readonly byId = new Map<string, string>();

  /** The id of an author: the person id the comment came with when it is a GUID, else one made from the name (the same name is the same person). */
  idOf(author: string, authorId: string | undefined): string {
    const id = isGuid(authorId) ? authorId.toUpperCase() : guid(`person:${author}`);
    if (!this.byId.has(id)) this.byId.set(id, author === '' ? UNKNOWN_AUTHOR : author);
    return id;
  }

  get size(): number {
    return this.byId.size;
  }

  list(): Person[] {
    return [...this.byId].map(([id, name]) => ({ id, name }));
  }
}

const TC_NS = 'http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments';

/** The `threadedComments` part. */
export function threadedXml(comments: readonly Threaded[]): string {
  const body = comments
    .map((c) => `<threadedComment ref="${columnLetters(c.col)}${c.row + 1}"${c.date === undefined ? '' : ` dT="${c.date}"`} personId="${c.personId}" id="${c.id}"${c.parentId === undefined ? '' : ` parentId="${c.parentId}"`} done="${c.done ? 1 : 0}"><text>${xmlText(c.text)}</text></threadedComment>`)
    .join('');
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<ThreadedComments xmlns="${TC_NS}" xmlns:x="${MAIN}">${body}</ThreadedComments>`;
}

/** The `persons` part. */
export function personsXml(persons: readonly Person[]): string {
  const body = persons.map((p) => `<person displayName="${xmlAttr(clean(p.name, MAX_AUTHOR_CHARS) as string)}" id="${p.id}" userId="${xmlAttr(clean(p.name, MAX_AUTHOR_CHARS) as string)}" providerId="None"/>`).join('');
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<personList xmlns="${TC_NS}" xmlns:x="${MAIN}">${body}</personList>`;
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

/** What `addComments` reports: the threads written as notes that lost something, those left out, and notes past the file's limit. */
export interface NoteReport {
  /** Notes and threaded comments (a thread counts once) written. */
  written: number;
  flattened: number;
  invalid: number;
  overLimit: number;
}

/** The parts a sheet's comments are written as, and the relationship that ties the VML drawing to the sheet. */
export interface SheetCommentParts {
  /** The id (in the sheet's relationships) of the VML drawing: `<legacyDrawing r:id>`. */
  legacyDrawing: string;
}

/**
 * Write the comments of one sheet into the package: the comments part with its notes, the VML drawing that gives each its box, and the
 * threaded comments part when there are threads, each with the relationship that names it from the sheet (`rels`). `sheetNumber` is the
 * sheet's number in the package. Returns what the sheet must name (`<legacyDrawing>`), or `undefined` when it has no comment to write.
 * `written` is how many notes the file holds so far (over the whole file: at most `MAX_NOTES`).
 */
export function addComments(pkg: PackageBuilder, rels: Relationships, sheetNumber: number, found: SheetComments, blocks: ShapeBlocks, written: number, report: NoteReport): SheetCommentParts | undefined {
  report.flattened += found.flattened;
  report.invalid += found.invalid;
  let { notes, threaded } = found;
  if (written + notes.length > MAX_NOTES) {
    report.overLimit += written + notes.length - MAX_NOTES;
    // (the placeholder notes that are cut take their threaded comments with them: a thread with no placeholder is not written)
    const room = Math.max(MAX_NOTES - written, 0);
    const keep = new Set(notes.slice(0, room).map((n) => n.author));
    notes = notes.slice(0, room);
    threaded = threaded.filter((t) => keep.has(`tc=${t.parentId ?? t.id}`));
  }
  if (notes.length === 0) return undefined;
  report.written += notes.length;
  const commentsPart = `xl/comments${sheetNumber}.xml`;
  const vmlPart = `xl/drawings/vmlDrawing${sheetNumber}.vml`;
  pkg.add(commentsPart, commentsXml(notes), TYPE.comments);
  pkg.add(vmlPart, vmlXml(notes, blocks.take(notes.length)));
  pkg.addDefault('vml', TYPE.vml);
  rels.add(`${REL_TYPE}/comments`, `../comments${sheetNumber}.xml`);
  const legacyDrawing = rels.add(`${REL_TYPE}/vmlDrawing`, `../drawings/vmlDrawing${sheetNumber}.vml`);
  if (threaded.length > 0) {
    const part = `xl/threadedComments/threadedComment${sheetNumber}.xml`;
    pkg.add(part, threadedXml(threaded), TYPE.threadedComments);
    rels.add('http://schemas.microsoft.com/office/2017/10/relationships/threadedComment', `../threadedComments/threadedComment${sheetNumber}.xml`);
  }
  return { legacyDrawing };
}

/** The writer's warnings about what the comments could not keep. */
export function noteWarnings(report: NoteReport): string[] {
  const out: string[] = [];
  if (report.flattened > 0) out.push(`${report.flattened} comment thread(s) were saved as notes: the threads of one cell are one note (a cell has one note or one thread in the file), the replies are in the note's text, each with its author, and the dates and the resolved state are not written.`);
  if (report.invalid > 0) out.push(`${report.invalid} comment(s) were left out of the file: no cell of the sheet, or no text.`);
  if (report.overLimit > 0) out.push(`${report.overLimit} note(s) were left out of the file (at most ${MAX_NOTES} are written).`);
  return out;
}
