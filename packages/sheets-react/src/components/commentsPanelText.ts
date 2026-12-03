import type { SheetCommentThread } from '@b32nio/spindle-sheets-core';

// The words of the comments panel that a screen reader and the keyboard rely on, as plain functions (the panel's own markup is not
// mounted under Jest): the accessible names of its regions, threads and icon buttons, and the time a comment shows.

/** The date an imported note has when its file gives none (`UNKNOWN_DATE` of sheets-core): no time is shown for it. */
const UNKNOWN_DATE_MS = 0;

/** The time shown next to a comment: `''` for a date that is not one or that is the unknown date of a note, else the relative form. */
export function commentTime(iso: string, now: number = Date.now(), locale?: string): string {
  const at = new Date(iso).getTime();
  if (!Number.isFinite(at) || at === UNKNOWN_DATE_MS) return '';
  const s = Math.floor((now - at) / 1000);
  if (s < 45) return 'just now';
  const m = Math.floor(s / 60);
  if (m < 60) return `${m}m ago`;
  const h = Math.floor(m / 60);
  if (h < 24) return `${h}h ago`;
  const d = Math.floor(h / 24);
  if (d < 7) return `${d}d ago`;
  return new Date(at).toLocaleDateString(locale);
}

/** The accessible name of a thread: where it is, how many comments, whether it is resolved, and who started it. */
export function threadLabel(thread: SheetCommentThread, cellLabel: string | undefined): string {
  const count = thread.comments.length;
  const first = thread.comments[0]?.authorName;
  return [
    cellLabel ? `Comment thread on ${cellLabel}` : 'Comment thread',
    `${count} ${count === 1 ? 'comment' : 'comments'}`,
    ...(thread.status === 'resolved' ? ['resolved'] : []),
    ...(first ? [`started by ${first}`] : []),
  ].join(', ');
}

/** The accessible name of a button that acts on one comment (`Delete comment by Ann`). */
export const commentActionLabel = (action: string, authorName: string): string => `${action} comment by ${authorName || 'unknown author'}`;

/** Whether a key press closes the panel: Escape that nothing inside it used already (the @-mention list closes itself on Escape and says so by preventing the default). */
export const closesPanel = (e: { key: string; defaultPrevented: boolean }): boolean => e.key === 'Escape' && !e.defaultPrevented;

/** What an Escape pressed in the panel does: nothing (something inside used it), a warning that an unsent comment would be lost, or the close. */
export type EscapeAction = 'ignore' | 'warn' | 'close';

/** Escape closes the panel only when no composer holds an unsent comment; the first Escape over one says so (`warned`), the next closes. */
export function escapeAction(e: { key: string; defaultPrevented: boolean }, drafts: readonly string[], warned: boolean): EscapeAction {
  if (!closesPanel(e)) return 'ignore';
  return !warned && drafts.some((d) => d.trim() !== '') ? 'warn' : 'close';
}

/** The text of every composer (a `textarea`) under the panel. */
export const draftsOf = (root: { querySelectorAll(selector: string): ArrayLike<{ value: string }> }): string[] => Array.from(root.querySelectorAll('textarea'), (t) => t.value);

/** What the panel says after the first Escape over an unsent comment. */
export const DRAFT_WARNING = 'You have an unsent comment. Press Escape again to discard it and close, or send it first.';

/** Opening the panel (it comes after the grid in the tab order, and the grid keeps Tab for its cells) puts the keyboard in it, unless a composer took it already. */
export function focusPanelOnOpen(root: { contains(node: unknown): boolean; focus(): void } | null, active: unknown): void {
  if (root !== null && !root.contains(active)) root.focus();
}
