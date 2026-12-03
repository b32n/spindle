import type { SpreadsheetComment, SpreadsheetCommentThread, XlsxSheetRef } from '@b32nio/spindle-shared/export/xlsx';
import { stripNotXml } from '../xml';
import { abbreviate, CappedWarnings, truncate } from './capped';
import { parseCellRef } from './cell-ref';
import { scanXml } from './sax';
import { decodeStringEscapes } from './shared-strings';
import type { XlsxPackage } from './package';
import type { ReadBudget } from './sheet';

// ---------------------------------------------------------------------------
// Comments (S9): the legacy notes of `comments*.xml` and the threaded comments of `threadedComments/*.xml` with their `persons`, read
// as events (never a tree) into one list of threads per sheet.
//
// - A note is anchored by the `ref` of its `<comment>` (ECMA-376 18.7.3: required, one cell). The VML drawing that gives it a box
//   (`x:Row`, `x:Column`) only places the box Excel draws, and is not read: the cell is what the file says it is.
// - A note's text is its `<t>`s, rich runs joined (their formatting is not kept; phonetic runs are not text); `_xHHHH_` escapes are decoded
//   and the characters XML cannot hold are dropped. The author is `authors[authorId]` (an index outside the list: unknown author).
// - A threaded comment is a root (no `parentId`) or a reply to another one. Replies join the thread of the root their chain ends at; a
//   `parentId` that names nothing, or a chain that loops, makes that comment a root of its own. `done` on the root marks the thread resolved.
//   The person of `personId` gives the display name (a person the file does not list: unknown author).
// - Excel keeps a placeholder note (author `tc={id}`) for each threaded comment, for old readers: it is the same comment, so it is left out
//   when the threaded comment of that id is there (a file with the note and no threaded part keeps the note).
//
// Hostile input: every count and length is bounded and drawn from the package's budget (`maxComments`, `maxCommentChars`; a comment
// is cut at Excel's 32,767 characters); ids are looked up in Maps; each part is read once, front to back, whichever sheets name it.
// ---------------------------------------------------------------------------

/** Excel's limit on the text of a comment. */
export const MAX_COMMENT_CHARS = 32_767;
/** Longest author name kept (Excel's own limit is 54 for a note, a display name is of the same order). */
const MAX_AUTHOR_CHARS = 255;
/** Most authors of a part read (a note names one by position); more is damage. */
const MAX_AUTHORS = 65_536;
/** Most persons read. */
const MAX_PERSONS = 65_536;
/** The author a comment has when the file names none that exists. */
export const UNKNOWN_AUTHOR = 'Unknown author';

/** A legacy note as read: where it is, who wrote it (position in the part's author list) and what it says. */
export interface Note {
  row: number;
  col: number;
  author: string;
  text: string;
}

/** A threaded comment as read. */
export interface Threaded {
  id: string;
  row: number;
  col: number;
  parentId?: string;
  personId: string;
  date?: string;
  done: boolean;
  text: string;
}

/** What reading a part cut: `lost` comments (budget or no usable anchor), `cut` texts, and a part that was not well-formed. */
export interface PartOutcome {
  lost: number;
  cut: number;
  damaged: boolean;
  /** Comments whose `ref` is not a cell of the sheet. */
  badRef: number;
}

/** Normal line ends: a note written on Windows has `\r\n`. */
const cleanText = (raw: string): string => stripNotXml(decodeStringEscapes(raw)).replace(/\r\n?/g, '\n');

/**
 * Take a finished comment's text through the budgets: `undefined` when the comment does not fit (counted lost), else the text, cut at
 * the limits (counted cut).
 */
function admit(raw: string, budget: ReadBudget, outcome: PartOutcome, over: boolean): string | undefined {
  if (budget.comments <= 0 || budget.commentChars <= 0) {
    outcome.lost++;
    return undefined;
  }
  let text = cleanText(raw);
  const cap = Math.min(MAX_COMMENT_CHARS, budget.commentChars);
  if (over || text.length > cap) {
    outcome.cut++;
    text = truncate(text, cap);
  }
  budget.comments--;
  budget.commentChars -= text.length;
  return text;
}

/** Collects the text of `<t>` elements of one comment, never holding more than the limits allow. */
class TextSink {
  value = '';
  over = false;
  room: number;

  constructor(budget: ReadBudget) {
    // (a little over the limit, so the cut is seen: an escape such as `_x0041_` is longer than its character)
    this.room = Math.min(MAX_COMMENT_CHARS, budget.commentChars) * 8 + 64;
  }

  add(chunk: string): void {
    if (this.over) return;
    if (this.value.length + chunk.length > this.room) {
      this.value += chunk.slice(0, this.room - this.value.length);
      this.over = true;
    } else this.value += chunk;
  }
}

/** The notes of a `comments*.xml` part, in file order. Comments are admitted through `budget`; what is cut is counted in `outcome`. */
export function readNotes(xml: string, budget: ReadBudget, outcome: PartOutcome): Note[] {
  const authors: string[] = [];
  const found: Array<{ row: number; col: number; author: number; text: string }> = [];
  let depth = 0;
  let inAuthor = false;
  let authorText = '';
  let comment: { row: number; col: number; author: number } | undefined;
  let sink: TextSink | undefined;
  // depths of the element the text is gathered from: a `<t>` directly in `<text>` or in an `<r>`, and never inside `<rPh>`
  let textDepth = 0;
  let phonetic = 0;
  let inT = false;
  const wellFormed = scanXml(xml, {
    open(name, attrs) {
      depth++;
      if (depth === 3 && name === 'author') {
        inAuthor = true;
        authorText = '';
      } else if (depth === 3 && name === 'comment') {
        const position = parseCellRef(attrs.ref ?? '');
        const index = /^\d{1,9}$/.test(attrs.authorId ?? '') ? Number(attrs.authorId) : -1;
        if (position === undefined) {
          outcome.badRef++;
          comment = undefined;
        } else {
          comment = { row: position.row, col: position.col, author: index };
          sink = new TextSink(budget);
        }
      } else if (comment !== undefined && depth === 4 && name === 'text') textDepth = 4;
      else if (textDepth > 0 && name === 'rPh') phonetic = depth;
      else if (textDepth > 0 && phonetic === 0 && name === 't' && (depth === 5 || depth === 6)) inT = true;
    },
    close(name) {
      if (depth === 3 && inAuthor && name === 'author') {
        inAuthor = false;
        if (authors.length < MAX_AUTHORS) authors.push(truncate(cleanText(authorText), MAX_AUTHOR_CHARS));
      } else if (depth === 3 && name === 'comment') {
        if (comment !== undefined && sink !== undefined) {
          const text = admit(sink.value, budget, outcome, sink.over);
          if (text !== undefined) found.push({ ...comment, text });
        }
        comment = undefined;
        sink = undefined;
        textDepth = 0;
      } else if (name === 'rPh' && depth === phonetic) phonetic = 0;
      else if (name === 't') inT = false;
      else if (depth === 4 && name === 'text') textDepth = 0;
      depth--;
    },
    text(chunk) {
      if (inAuthor) {
        if (authorText.length < MAX_AUTHOR_CHARS * 8) authorText += chunk;
      } else if (inT) sink?.add(chunk);
    },
  });
  if (!wellFormed) outcome.damaged = true;
  return found.map((n) => ({ row: n.row, col: n.col, author: authors[n.author] ?? UNKNOWN_AUTHOR, text: n.text }));
}

const DATE = /^(\d{4}-\d{2}-\d{2})T(\d{2}:\d{2}:\d{2})(?:\.(\d{1,9}))?(Z|[+-]\d{2}:\d{2})?$/;

/** An ISO-8601 date-time as the file writes it (`2024-05-01T10:15:00.00`, no zone: UTC) as a canonical UTC string, or `undefined` for anything else. */
export function readDate(text: string | undefined): string | undefined {
  if (text === undefined || text.length > 40) return undefined;
  const m = DATE.exec(text);
  if (m === null) return undefined;
  // a date the calendar does not have (`2024-02-30`, hour 24, second 60) is rolled over by the parser: refuse it by reading its parts back
  const naive = new Date(`${m[1]}T${m[2]}Z`);
  if (Number.isNaN(naive.getTime()) || naive.toISOString().slice(0, 19) !== `${m[1]}T${m[2]}`) return undefined;
  const ms = Date.parse(`${m[1]}T${m[2]}${m[3] === undefined ? '' : `.${m[3].slice(0, 3).padEnd(3, '0')}`}${m[4] ?? 'Z'}`);
  return Number.isNaN(ms) ? undefined : new Date(ms).toISOString();
}

const truthy = (v: string | undefined): boolean => v === '1' || v === 'true';

/** The threaded comments of a `threadedComments/*.xml` part, in file order. */
export function readThreaded(xml: string, budget: ReadBudget, outcome: PartOutcome): Threaded[] {
  const found: Threaded[] = [];
  let depth = 0;
  let current: Omit<Threaded, 'text'> | undefined;
  let sink: TextSink | undefined;
  let inText = false;
  const wellFormed = scanXml(xml, {
    open(name, attrs) {
      depth++;
      if (depth === 2 && name === 'threadedComment') {
        const position = parseCellRef(attrs.ref ?? '');
        if (position === undefined) {
          outcome.badRef++;
          current = undefined;
          return;
        }
        current = { id: attrs.id ?? '', row: position.row, col: position.col, personId: attrs.personId ?? '', done: truthy(attrs.done) };
        if (attrs.parentId !== undefined && attrs.parentId !== '') current.parentId = attrs.parentId;
        const date = readDate(attrs.dT);
        if (date !== undefined) current.date = date;
        sink = new TextSink(budget);
      } else if (depth === 3 && name === 'text' && current !== undefined) inText = true;
    },
    close(name) {
      if (depth === 2 && name === 'threadedComment') {
        if (current !== undefined && sink !== undefined) {
          const text = admit(sink.value, budget, outcome, sink.over);
          if (text !== undefined) found.push({ ...current, text });
        }
        current = undefined;
        sink = undefined;
      } else if (depth === 3 && name === 'text') inText = false;
      depth--;
    },
    text(chunk) {
      if (inText) sink?.add(chunk);
    },
  });
  if (!wellFormed) outcome.damaged = true;
  return found;
}

/** The persons of a `persons/person.xml` part: id to display name (the first of a repeated id). */
export function readPersons(xml: string): Map<string, string> {
  const persons = new Map<string, string>();
  let depth = 0;
  scanXml(xml, {
    open(name, attrs) {
      depth++;
      if (depth === 2 && name === 'person' && persons.size < MAX_PERSONS && attrs.id !== undefined && !persons.has(attrs.id)) {
        persons.set(attrs.id, truncate(cleanText(attrs.displayName ?? ''), MAX_AUTHOR_CHARS));
      }
    },
    close() {
      depth--;
    },
  });
  return persons;
}

/**
 * The threads of one sheet from its notes and threaded comments: notes (in file order) first, then the threads in the order of their
 * roots; replies follow their root in file order. Notes that are the placeholder of a threaded comment present are left out.
 */
export function buildThreads(notes: readonly Note[], threaded: readonly Threaded[], persons: ReadonlyMap<string, string>): { threads: SpreadsheetCommentThread[]; promoted: number; looped: number; placeholders: number } {
  const threads: SpreadsheetCommentThread[] = [];
  const placeholders = new Set<string>();
  for (const t of threaded) if (t.id !== '') placeholders.add(`tc=${t.id}`.toLowerCase());
  let skipped = 0;
  for (const note of notes) {
    if (placeholders.size > 0 && placeholders.has(note.author.toLowerCase())) {
      skipped++;
      continue;
    }
    threads.push({ row: note.row, col: note.col, kind: 'note', comments: [{ author: note.author, text: note.text }] });
  }
  // the first of a repeated id is the one replies name
  const byId = new Map<string, Threaded>();
  for (const t of threaded) if (t.id !== '' && !byId.has(t.id)) byId.set(t.id, t);
  // each comment's root: the end of its parent chain; a chain that loops, or names a comment that is not there, ends at the comment where it was met
  const rootOf = new Map<Threaded, Threaded>();
  // replies that name no comment of the file (or themselves): roots of their own; loops of replies: broken at the comment where the chain was met
  let promoted = 0;
  let looped = 0;
  for (const start of threaded) {
    if (rootOf.has(start)) continue;
    const path: Threaded[] = [];
    const onPath = new Set<Threaded>();
    let cur = start;
    let root: Threaded;
    for (;;) {
      const known = rootOf.get(cur);
      if (known !== undefined) {
        root = known;
        break;
      }
      if (onPath.has(cur)) {
        root = cur;
        looped++;
        break;
      }
      path.push(cur);
      onPath.add(cur);
      const parent = cur.parentId === undefined ? undefined : byId.get(cur.parentId);
      if (parent === undefined || parent === cur) {
        root = cur;
        if (cur.parentId !== undefined) promoted++;
        break;
      }
      cur = parent;
    }
    for (const p of path) rootOf.set(p, root);
    rootOf.set(root, root);
  }
  const groups = new Map<Threaded, SpreadsheetCommentThread>();
  for (const t of threaded) {
    const root = rootOf.get(t) as Threaded;
    const comment: SpreadsheetComment = { author: authorOf(t, persons), text: t.text };
    if (t.personId !== '') comment.authorId = t.personId;
    if (t.date !== undefined) comment.date = t.date;
    let thread = groups.get(root);
    if (thread === undefined) {
      thread = { row: root.row, col: root.col, kind: 'threaded', comments: [] };
      if (root.done) thread.resolved = true;
      groups.set(root, thread);
      threads.push(thread);
    }
    thread.comments.push(comment);
  }
  return { threads, promoted, looped, placeholders: skipped };
}

const authorOf = (t: Threaded, persons: ReadonlyMap<string, string>): string => {
  const name = persons.get(t.personId);
  return name === undefined || name === '' ? UNKNOWN_AUTHOR : name;
};

/**
 * Reads the comments of the sheets of a package: each part once (a part another sheet's relationships also name is not read a second
 * time), the persons part once and only when a threaded comment needs it. Cuts are counted in the package's `loss`.
 */
export class CommentReader {
  private readonly seen = new Set<string>();
  private persons: Map<string, string> | undefined;
  private readonly problems: CappedWarnings;

  constructor(
    private readonly pkg: XlsxPackage,
    private readonly budget: ReadBudget,
    private readonly personsPart: string | undefined,
    warn: (message: string) => void
  ) {
    this.problems = new CappedWarnings(warn, 'comment warnings');
  }

  private async personNames(): Promise<Map<string, string>> {
    if (this.persons === undefined) {
      const text = this.personsPart === undefined ? undefined : await this.pkg.text(this.personsPart);
      this.persons = text === undefined ? new Map() : readPersons(text);
    }
    return this.persons;
  }

  /** The threads of one worksheet (none when it has no comment parts). */
  async read(ref: XlsxSheetRef): Promise<SpreadsheetCommentThread[]> {
    const { comments, threadedComments } = ref.commentParts;
    const outcome: PartOutcome = { lost: 0, cut: 0, damaged: false, badRef: 0 };
    const label = abbreviate(ref.name);
    const fresh = (part: string): boolean => {
      if (this.seen.has(part)) {
        this.problems.add(`The comments part ${abbreviate(part)} is named by more than one sheet; it was read for the first only (not for "${label}").`);
        return false;
      }
      this.seen.add(part);
      return true;
    };
    let notes: Note[] = [];
    if (comments !== undefined && fresh(comments)) {
      const text = await this.pkg.text(comments);
      if (text !== undefined) notes = readNotes(text, this.budget, outcome);
    }
    const threaded: Threaded[] = [];
    for (const part of threadedComments) {
      if (!fresh(part)) continue;
      const text = await this.pkg.text(part);
      if (text !== undefined) threaded.push(...readThreaded(text, this.budget, outcome));
    }
    const { threads, promoted, looped } = buildThreads(notes, threaded, threaded.length > 0 ? await this.personNames() : new Map());
    if (outcome.lost > 0) {
      this.pkg.loss.add('comments', ref.name, outcome.lost);
      this.problems.add(`"${label}": ${outcome.lost} comment(s) were not imported (the import limits maxComments and maxCommentChars).`);
    }
    if (outcome.cut > 0) {
      this.pkg.loss.add('commentText', ref.name, outcome.cut);
      this.problems.add(`"${label}": ${outcome.cut} comment(s) were cut at ${MAX_COMMENT_CHARS} characters.`);
    }
    if (outcome.badRef > 0) this.problems.add(`"${label}": ${outcome.badRef} comment(s) name no cell of the sheet and were not imported.`);
    if (promoted > 0) this.problems.add(`"${label}": ${promoted} reply(ies) name a comment that is not in the file and are shown as comments of their own.`);
    if (looped > 0) this.problems.add(`"${label}": ${looped} loop(s) of replies (each names the next as its parent) were opened at one comment, which is the first of its thread.`);
    if (outcome.damaged) this.problems.add(`The comments of "${label}" are not well-formed XML; they were read as far as the damage.`);
    return threads;
  }

  close(): void {
    this.problems.close();
  }
}
