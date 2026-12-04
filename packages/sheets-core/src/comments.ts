// Comment threads for a sheet.
//
// A thread is anchored to a single cell by its STABLE rowId/colId, so it stays
// attached to the right cell across row/column inserts, deletes and sorts. If
// the anchored row or column is itself deleted the thread is "orphaned" — it is
// kept (so nothing is silently lost) but no longer resolves to a cell.
//
// The store owns the in-memory thread map and notifies a single listener after
// every mutation, handing it a semantic CommentMutationEvent. WorkbookImpl
// wires that listener to mirror threads into the Y.Doc, emit a `commentChange`
// event for the UI, and emit a `commentEvent` the host app can hook for
// notifications.

import type { Comment, CommentThread } from '@b32nio/spindle-shared';
import { generateId } from './utils/id';

// Re-export the shared comment vocabulary so consumers of sheets-core get the
// full set of types without depending on @b32nio/spindle-shared directly.
export type { Comment, CommentThread, CommentStatus } from '@b32nio/spindle-shared';

/** Stable-ID pointer to the cell a thread is anchored to. */
export interface CellCommentAnchor {
  rowId: string;
  colId: string;
}

export type SheetCommentThread = CommentThread<CellCommentAnchor>;

/** Identity of whoever is creating a comment or resolving a thread. */
export interface CommentAuthor {
  id: string;
  name: string;
}

/**
 * A semantic description of a single comment mutation. Emitted for the local
 * user's own actions (not for threads arriving from collaborators).
 */
export type CommentMutationEvent =
  | { type: 'thread-created'; threadId: string; anchor: CellCommentAnchor; comment: Comment; mentions: string[] }
  | { type: 'reply-added'; threadId: string; anchor: CellCommentAnchor; comment: Comment; mentions: string[] }
  | { type: 'comment-edited'; threadId: string; anchor: CellCommentAnchor; commentId: string }
  | { type: 'comment-deleted'; threadId: string; anchor: CellCommentAnchor; commentId: string }
  | { type: 'thread-deleted'; threadId: string; anchor: CellCommentAnchor }
  | { type: 'thread-resolved'; threadId: string; anchor: CellCommentAnchor; by: CommentAuthor }
  | { type: 'thread-reopened'; threadId: string; anchor: CellCommentAnchor; by: CommentAuthor };

/** A CommentMutationEvent enriched with the sheet it occurred on. */
export type SheetCommentEvent = CommentMutationEvent & { sheetId: string };

function now(): string {
  return new Date().toISOString();
}

// What `WorkbookImpl.importThreads` takes in a shared workbook, all three counted over the room's threads: at most this many threads, at most
// this many comments in all and at most this many characters of comment text in all, and at most `MAX_SHARED_COMMENTS_PER_THREAD` comments in a
// thread. Every peer reloads the whole shared state on each change, so what an import can write to it is bounded: a thread of one note is
// about 340 to 390 bytes of encoded shared state (10,000 of them 3.4 to 3.9 MB for notes of 4 to 50 characters), and the limits together hold it to about 8.5 MB in the
// largest shape measured (10,000 threads of two comments of 200 characters; all measured with `Y.encodeStateAsUpdate` on `importThreads` with real ids). A workbook that is not shared takes
// everything the reader read. A file open writes no thread to the room (its sheets are not the room's, as for its cells): for it the limits
// cut only the opener's own copy, which the next change by another collaborator replaces with the shared state, and what they cut is counted in
// the import report. They do not bound what attaching collaboration to a workbook that holds threads writes, nor a user's own comments.

/** The most comment threads `importThreads` leaves in a shared workbook, counted with the room's own. */
export const MAX_SHARED_THREADS = 10_000;
/** The most comments in all (see `MAX_SHARED_THREADS`). */
export const MAX_SHARED_COMMENTS = 20_000;
/** The most characters of comment text in all (see `MAX_SHARED_THREADS`). */
export const MAX_SHARED_COMMENT_CHARS = 4_000_000;
/** The most comments one thread keeps (the first ones). */
export const MAX_SHARED_COMMENTS_PER_THREAD = 100;

/** What the shared state already holds, in the units of the limits above. */
export interface SharedHolding {
  threads: number;
  comments: number;
  chars: number;
}

/** What `takeWithinSharedLimits` took, and how much of the file it left out. */
export interface SharedTake<T> {
  taken: T[];
  /** Threads left out whole: the room was full of threads, comments or characters. */
  threadsLeftOut: number;
  /** Comments cut from the end of the threads that were taken (a thread keeps its first `MAX_SHARED_COMMENTS_PER_THREAD`). */
  commentsCut: number;
}

/** The holding of a set of threads (a peer's value is not trusted: a thread without a list of comments holds none). */
export function sharedHolding(threads: Iterable<{ comments?: unknown }>): SharedHolding {
  const held: SharedHolding = { threads: 0, comments: 0, chars: 0 };
  for (const t of threads) {
    held.threads++;
    if (!Array.isArray(t.comments)) continue;
    held.comments += t.comments.length;
    for (const c of t.comments as Array<{ body?: unknown }>) if (typeof c?.body === 'string') held.chars += c.body.length;
  }
  return held;
}

/**
 * The entries of a file a shared workbook that holds `held` can still take, in file order. A thread is kept whole or left out whole, except
 * that a thread of more than `MAX_SHARED_COMMENTS_PER_THREAD` comments keeps its first ones; a thread that does not fit the room left in
 * comments or characters is left out and a later, smaller one may still fit.
 */
export function takeWithinSharedLimits<E extends { thread: { comments: Comment[] } }>(entries: readonly E[], held: SharedHolding): SharedTake<E> {
  let { threads, comments, chars } = held;
  const taken: E[] = [];
  let threadsLeftOut = 0;
  let commentsCut = 0;
  for (const entry of entries) {
    const kept = entry.thread.comments.slice(0, MAX_SHARED_COMMENTS_PER_THREAD);
    const size = kept.reduce((n, c) => n + c.body.length, 0);
    if (threads >= MAX_SHARED_THREADS || comments + kept.length > MAX_SHARED_COMMENTS || chars + size > MAX_SHARED_COMMENT_CHARS) {
      threadsLeftOut++;
      continue;
    }
    threads++;
    comments += kept.length;
    chars += size;
    commentsCut += entry.thread.comments.length - kept.length;
    taken.push(kept.length === entry.thread.comments.length ? entry : { ...entry, thread: { ...entry.thread, comments: kept } });
  }
  return { taken, threadsLeftOut, commentsCut };
}

function cloneThread(t: SheetCommentThread): SheetCommentThread {
  return { ...t, anchor: { ...t.anchor }, comments: t.comments.map((c) => ({ ...c })) };
}

export class CommentStore {
  private threads: Map<string, SheetCommentThread> = new Map();
  private changeListener: ((event: CommentMutationEvent) => void) | undefined;

  /** @internal Wired by WorkbookImpl to mirror + emit on every mutation. */
  __setChangeListener(listener: ((event: CommentMutationEvent) => void) | undefined): void {
    this.changeListener = listener;
  }

  private notify(event: CommentMutationEvent): void {
    this.changeListener?.(event);
  }

  // --- Queries -------------------------------------------------------------

  /** All threads, in insertion order. */
  getThreads(): SheetCommentThread[] {
    return [...this.threads.values()];
  }

  getThread(threadId: string): SheetCommentThread | undefined {
    return this.threads.get(threadId);
  }

  getThreadsForCell(rowId: string, colId: string): SheetCommentThread[] {
    return this.getThreads().filter(
      (t) => t.anchor.rowId === rowId && t.anchor.colId === colId,
    );
  }

  /** True when the cell has at least one open (unresolved) thread. */
  hasOpenThread(rowId: string, colId: string): boolean {
    for (const t of this.threads.values()) {
      if (t.anchor.rowId === rowId && t.anchor.colId === colId && t.status === 'open') {
        return true;
      }
    }
    return false;
  }

  // --- Mutations -----------------------------------------------------------

  /** Create a new thread anchored to a cell, seeded with its root comment. */
  addThread(
    anchor: CellCommentAnchor,
    body: string,
    author: CommentAuthor,
    mentions: string[] = [],
  ): SheetCommentThread {
    const timestamp = now();
    const comment: Comment = {
      id: generateId(),
      authorId: author.id,
      authorName: author.name,
      body,
      createdAt: timestamp,
    };
    if (mentions.length > 0) comment.mentions = [...mentions];
    const thread: SheetCommentThread = {
      id: generateId(),
      anchor: { ...anchor },
      status: 'open',
      createdAt: timestamp,
      comments: [comment],
    };
    this.threads.set(thread.id, thread);
    this.notify({ type: 'thread-created', threadId: thread.id, anchor: thread.anchor, comment, mentions });
    return thread;
  }

  /** Append a reply to an existing thread. */
  addReply(
    threadId: string,
    body: string,
    author: CommentAuthor,
    mentions: string[] = [],
  ): Comment | undefined {
    const thread = this.threads.get(threadId);
    if (!thread) return undefined;
    const comment: Comment = {
      id: generateId(),
      authorId: author.id,
      authorName: author.name,
      body,
      createdAt: now(),
    };
    if (mentions.length > 0) comment.mentions = [...mentions];
    thread.comments.push(comment);
    this.notify({ type: 'reply-added', threadId, anchor: thread.anchor, comment, mentions });
    return comment;
  }

  /** Edit the body of a single comment. */
  editComment(threadId: string, commentId: string, body: string): void {
    const thread = this.threads.get(threadId);
    if (!thread) return;
    const comment = thread.comments.find((c) => c.id === commentId);
    if (!comment) return;
    comment.body = body;
    comment.editedAt = now();
    this.notify({ type: 'comment-edited', threadId, anchor: thread.anchor, commentId });
  }

  /** Remove a comment. Removing the last comment removes the whole thread. */
  deleteComment(threadId: string, commentId: string): void {
    const thread = this.threads.get(threadId);
    if (!thread) return;
    const idx = thread.comments.findIndex((c) => c.id === commentId);
    if (idx === -1) return;
    const anchor = thread.anchor;
    thread.comments.splice(idx, 1);
    if (thread.comments.length === 0) {
      this.threads.delete(threadId);
    }
    this.notify({ type: 'comment-deleted', threadId, anchor, commentId });
  }

  /** Remove a thread and all its comments. */
  deleteThread(threadId: string): void {
    const thread = this.threads.get(threadId);
    if (!thread) return;
    const anchor = thread.anchor;
    this.threads.delete(threadId);
    this.notify({ type: 'thread-deleted', threadId, anchor });
  }

  resolveThread(threadId: string, by: CommentAuthor): void {
    const thread = this.threads.get(threadId);
    if (!thread || thread.status === 'resolved') return;
    thread.status = 'resolved';
    thread.resolvedBy = by.id;
    thread.resolvedAt = now();
    this.notify({ type: 'thread-resolved', threadId, anchor: thread.anchor, by });
  }

  reopenThread(threadId: string, by: CommentAuthor): void {
    const thread = this.threads.get(threadId);
    if (!thread || thread.status === 'open') return;
    thread.status = 'open';
    delete thread.resolvedBy;
    delete thread.resolvedAt;
    this.notify({ type: 'thread-reopened', threadId, anchor: thread.anchor, by });
  }

  // --- Serialization -------------------------------------------------------

  /** Snapshot the threads as plain JSON (for getData / Y.Doc mirroring). */
  toJSON(): SheetCommentThread[] {
    return this.getThreads().map(cloneThread);
  }

  /** A copy of one thread (what the Y.Doc keeps, so a later edit of the store cannot change the shared value behind its back). */
  snapshotThread(threadId: string): SheetCommentThread | undefined {
    const thread = this.threads.get(threadId);
    return thread ? cloneThread(thread) : undefined;
  }

  /** Add threads read from a file, already anchored. Does NOT notify listeners (the workbook mirrors and announces them once). */
  addImported(threads: readonly SheetCommentThread[]): void {
    for (const t of threads) this.threads.set(t.id, t);
  }

  /** Replace all threads from serialized data. Does NOT notify listeners. */
  loadJSON(threads: SheetCommentThread[] | undefined): void {
    this.threads.clear();
    if (!threads) return;
    for (const t of threads) {
      this.threads.set(t.id, {
        ...t,
        anchor: { ...t.anchor },
        comments: t.comments.map((c) => ({ ...c })),
      });
    }
  }
}
