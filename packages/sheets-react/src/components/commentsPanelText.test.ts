import fs from 'node:fs';
import path from 'node:path';
import type { SheetCommentThread } from '@b32nio/spindle-sheets-core';
import { closesPanel, commentActionLabel, commentTime, DRAFT_WARNING, draftsOf, escapeAction, focusPanelOnOpen, threadLabel } from './commentsPanelText';

const NOW = Date.parse('2026-06-15T12:00:00.000Z');
const iso = (msAgo: number): string => new Date(NOW - msAgo).toISOString();

describe('commentTime', () => {
  it('shows the relative time, and the date after a week', () => {
    expect(commentTime(iso(10_000), NOW)).toBe('just now');
    expect(commentTime(iso(5 * 60_000), NOW)).toBe('5m ago');
    expect(commentTime(iso(3 * 3_600_000), NOW)).toBe('3h ago');
    expect(commentTime(iso(2 * 86_400_000), NOW)).toBe('2d ago');
    expect(commentTime(iso(30 * 86_400_000), NOW, 'en-US')).toBe('5/16/2026');
  });

  it('counts from now when no time is given', () => {
    expect(commentTime(new Date().toISOString())).toBe('just now');
  });

  it('closes the panel on an Escape nothing used, and on no other key', () => {
    expect(closesPanel({ key: 'Escape', defaultPrevented: false })).toBe(true);
    expect(closesPanel({ key: 'Escape', defaultPrevented: true })).toBe(false);
    expect(closesPanel({ key: 'Enter', defaultPrevented: false })).toBe(false);
  });

  it('warns at the first Escape over an unsent comment, closes at the next or when there is none, and leaves what something else used', () => {
    const esc = { key: 'Escape', defaultPrevented: false };
    expect(escapeAction(esc, ['', ' \n'], false)).toBe('close');
    expect(escapeAction(esc, [], false)).toBe('close');
    expect(escapeAction(esc, ['x'], false)).toBe('warn');
    expect(escapeAction(esc, ['', 'x'], true)).toBe('close');
    expect(escapeAction({ ...esc, defaultPrevented: true }, ['x'], false)).toBe('ignore');
    expect(escapeAction({ key: 'Tab', defaultPrevented: false }, ['x'], false)).toBe('ignore');
    expect(DRAFT_WARNING).toMatch(/Escape again/);
    expect(draftsOf({ querySelectorAll: () => [{ value: 'a' }, { value: '' }] })).toEqual(['a', '']);
  });

  it('shows nothing for a date that is not one, or the unknown date of a note that has none', () => {
    expect(commentTime(new Date(0).toISOString(), NOW)).toBe('');
    for (const bad of ['', 'not a date', '9999-99-99']) expect(commentTime(bad, NOW)).toBe('');
  });
});

const thread = (over: Partial<SheetCommentThread> = {}, authors: string[] = ['Ann']): SheetCommentThread => ({
  id: 't',
  anchor: { rowId: 'r', colId: 'c' },
  status: 'open',
  createdAt: new Date(NOW).toISOString(),
  comments: authors.map((a, i) => ({ id: `c${i}`, authorId: 'u', authorName: a, body: 'x', createdAt: new Date(NOW).toISOString() })),
  ...over,
});

describe('threadLabel and commentActionLabel', () => {
  it('names the cell, the number of comments, the state and who started it', () => {
    expect(threadLabel(thread(), 'B2')).toBe('Comment thread on B2, 1 comment, started by Ann');
    expect(threadLabel(thread({ status: 'resolved' }, ['Ann', 'Bob']), 'C3')).toBe('Comment thread on C3, 2 comments, resolved, started by Ann');
    expect(threadLabel(thread({}, []), undefined)).toBe('Comment thread, 0 comments');
    expect(threadLabel(thread({}, ['']), undefined)).toBe('Comment thread, 1 comment');
  });

  it('names the author a button acts on, the unknown one when there is no name', () => {
    expect(commentActionLabel('Delete', 'Ann')).toBe('Delete comment by Ann');
    expect(commentActionLabel('Delete', '')).toBe('Delete comment by unknown author');
  });
});

// CommentsPanel.tsx is not mounted under Jest: this reads the source and guards the attributes that make it usable without a mouse and by a
// screen reader (their words are the tested functions above); the keyboard path itself is e2e S-CMT-05.
describe('focusPanelOnOpen', () => {
  it('puts the keyboard in the panel unless it is in it already (a composer that took it), and does nothing without the panel', () => {
    const log: string[] = [];
    const root = { contains: (n: unknown) => n === 'inside', focus: () => log.push('focus') };
    focusPanelOnOpen(root, 'grid');
    focusPanelOnOpen(root, null);
    focusPanelOnOpen(root, 'inside');
    focusPanelOnOpen(null, 'grid');
    expect(log).toEqual(['focus', 'focus']);
  });
});

describe('comments panel wiring', () => {
  const panel = fs.readFileSync(path.join(__dirname, 'CommentsPanel.tsx'), 'utf8');
  const canvas = fs.readFileSync(path.join(__dirname, 'WorkbookCanvas.tsx'), 'utf8');

  it('is a labelled region, closes by the tested Escape rule, and its icon buttons have names', () => {
    expect(panel).toMatch(/role="complementary"\s+aria-label="Comments"/);
    expect(panel).toContain('onKeyDown={(e) => handleEscape(escapeAction(e, draftsOf(e.currentTarget), draftWarning), e)}');
    expect(panel).toContain('onInput={() => setDraftWarning(false)}');
    expect(panel).toContain('useEffect(() => focusPanelOnOpen(rootRef.current, document.activeElement), []);');
    expect(panel).toMatch(/ref=\{rootRef\}\s+tabIndex=\{-1\}\s+role="complementary"/);
    expect(panel).toMatch(/\{draftWarning && \(\s+<div role="status"/);
    for (const name of ['Close comments', 'Resolve thread', 'Reopen thread', 'Delete thread']) expect(panel).toContain(`aria-label="${name}"`);
    expect(panel).toContain("aria-label={commentActionLabel('Delete', comment.authorName)}");
    expect(panel).toContain('aria-label={placeholder}');
  });

  it('shows the delete button of a comment while it has the focus, and says which tab and filter is on', () => {
    expect(panel).toMatch(/onFocus=\{\(\) => setHovered\(true\)\}\s+onBlur=\{\(\) => setHovered\(false\)\}/);
    expect(panel).toContain('aria-pressed={active}');
    expect(panel).toContain('role="group"');
    expect(panel).toContain('role="article"');
    expect(panel).toContain('aria-label={threadLabel(thread, cellLabel)}');
    expect(panel).toContain('{commentTime(comment.createdAt)}');
  });

  it('gives the keyboard back to the grid when the panel closes', () => {
    expect(canvas).toContain('onClose={() => { setShowComments(false); focusGridCanvas(canvasGridRef.current); }}');
  });
});
