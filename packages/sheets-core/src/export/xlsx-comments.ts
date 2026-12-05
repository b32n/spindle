import type { Comment } from '@b32nio/spindle-shared';
import type { SpreadsheetCommentThread } from '@b32nio/spindle-shared/export/xlsx';
import type { SheetCommentThread } from '../comments';
import { generateId } from '../utils/id';

// Notes and threaded comments of a file (S9) and the editor's comment threads. A thread is anchored by stable row and column ids; the
// importer gives it a cell once the sheet exists (`WorkbookImpl.importThreads`), the exporter turns the ids back into positions.

/** The date a comment has when the file gives none (a legacy note has no date): the panel shows no time for it. */
export const UNKNOWN_DATE = new Date(0).toISOString();

/** The name shown for a comment whose file names no author (the reader's own `UNKNOWN_AUTHOR`). */
const UNKNOWN_AUTHOR_NAME = 'Unknown author';

/** The author id of a comment read from a file: its person id, else its name, never one of the editor's own user ids. */
export const fileAuthorId = (author: string, authorId: string | undefined): string => `xlsx:${authorId ?? author}`;

/** A thread of a file as the editor's thread (without its cell): fresh ids, the file's authors, dates and resolved state (a file does not say when or by whom: no `resolvedAt`, no `resolvedBy`). */
export function toEditorThread(thread: SpreadsheetCommentThread): Omit<SheetCommentThread, 'anchor'> {
  const comments: Comment[] = thread.comments.map((c) => ({
    id: generateId(),
    // (the author id follows the name shown: a file that names no author is read back, after a save, as `Unknown author`)
    authorId: fileAuthorId(c.author === '' ? UNKNOWN_AUTHOR_NAME : c.author, c.authorId),
    authorName: c.author === '' ? UNKNOWN_AUTHOR_NAME : c.author,
    body: c.text,
    createdAt: c.date ?? UNKNOWN_DATE,
  }));
  const createdAt = comments[0]?.createdAt ?? UNKNOWN_DATE;
  return {
    id: generateId(),
    status: thread.resolved === true ? 'resolved' : 'open',
    createdAt,
    comments,
  };
}

/** The person id of a comment read from a file (the `xlsx:` prefix of `fileAuthorId` taken off), or `undefined` for an author of the editor's own (the writer makes the person from the name). */
const personIdOf = (authorId: string): string | undefined => (authorId.startsWith('xlsx:') ? authorId.slice(5) : undefined);

/**
 * What the exporter takes of a thread: the cell (from the anchor's current indices) and each comment's author, person, date and text; anything
 * that is not a string is left to the writer to refuse. A thread with replies, a resolved one, or one whose comments have dates (a note has none) is
 * a threaded comment in the file; any other is a note.
 */
export function toFileThread(thread: SheetCommentThread, row: number, col: number): SpreadsheetCommentThread {
  const dated = thread.comments.some((c) => c.createdAt !== UNKNOWN_DATE);
  return {
    row,
    col,
    kind: thread.comments.length > 1 || thread.status === 'resolved' || dated ? 'threaded' : 'note',
    ...(thread.status === 'resolved' ? { resolved: true as const } : {}),
    comments: thread.comments.map((c) => {
      const person = typeof c.authorId === 'string' ? personIdOf(c.authorId) : undefined;
      return { author: c.authorName, text: c.body, ...(person === undefined ? {} : { authorId: person }), ...(c.createdAt === UNKNOWN_DATE ? {} : { date: c.createdAt }) };
    }),
  };
}
