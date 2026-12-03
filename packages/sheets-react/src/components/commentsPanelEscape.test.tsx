import React from 'react';
import type { SheetCommentThread } from '@b32nio/spindle-sheets-core';
import { findAll, mockHooks, reset, settle, textOf, type MiniElement } from './miniReact';

// The comments panel mounted with the mini renderer (no DOM under node): Escape never throws away an unsent comment without saying so, and the
// delete button of a comment shows while it has the keyboard focus.

jest.mock('react', () => {
  const actual = jest.requireActual('react');
  // eslint-disable-next-line @typescript-eslint/no-require-imports
  const merged = { ...actual, ...require('./miniReact').mockHooks };
  return { __esModule: true, ...merged, default: merged };
});
jest.mock('lucide-react', () => ({ X: () => null, Check: () => null, RotateCcw: () => null, Trash2: () => null, MessageSquare: () => null }));
jest.mock('../context/WorkbookContext', () => ({ useWorkbook: () => ({ mentionableUsers: [] }) }));

const thread: SheetCommentThread = {
  id: 't1',
  anchor: { rowId: 'r', colId: 'c' },
  status: 'open',
  createdAt: '2024-01-01T00:00:00.000Z',
  comments: [{ id: 'c1', authorId: 'u', authorName: 'Ann', body: 'a note', createdAt: '2024-01-01T00:00:00.000Z' }],
};
const current = { thread };
const calls: string[] = [];
jest.mock('../hooks/useComments', () => ({
  useComments: () => ({
    threads: [current.thread],
    getThreadsForCell: () => [current.thread],
    cellLabelForThread: () => 'A1',
    addThreadAtCell: () => {},
    addReply: () => {},
    editComment: () => {},
    deleteComment: (t: string, c: string) => calls.push(`deleteComment ${t} ${c}`),
    deleteThread: (t: string) => calls.push(`deleteThread ${t}`),
    resolveThread: (t: string) => calls.push(`resolveThread ${t}`),
    reopenThread: (t: string) => calls.push(`reopenThread ${t}`),
  }),
}));

import { CommentsPanel } from './CommentsPanel';

void mockHooks;
const active: { current: unknown } = { current: 'grid' };
beforeAll(() => {
  (globalThis as unknown as { document: unknown }).document = { get activeElement() { return active.current; } };
});
afterEach(() => {
  reset();
  calls.length = 0;
});

const panelOf = (tree: unknown): MiniElement => findAll(tree, (el) => el.props.role === 'complementary')[0];

/** An Escape (or another key) on the panel; `drafts` are the texts of the composers the real DOM would hold. */
function press(tree: unknown, key: string, drafts: string[], defaultPrevented = false) {
  const prevented: boolean[] = [];
  const event = {
    key,
    defaultPrevented,
    preventDefault: () => prevented.push(true),
    currentTarget: { querySelectorAll: () => drafts.map((value) => ({ value })) },
  };
  (panelOf(tree).props.onKeyDown as (e: unknown) => void)(event);
  return prevented.length > 0;
}

describe('the comments panel actions that take their own button away', () => {
  it('act on their thread and comment (the keyboard is moved to the panel first, when the panel has a DOM node)', () => {
    const root = <CommentsPanel activeCell={{ row: 0, col: 0 }} onClose={() => {}} />;
    const tree = settle(root);
    const button = (label: string) => findAll(tree, (el) => el.props['aria-label'] === label)[0];
    (button('Resolve thread').props.onClick as () => void)();
    (button('Delete thread').props.onClick as () => void)();
    (button('Delete comment by Ann').props.onClick as () => void)();
    expect(calls).toEqual(['resolveThread t1', 'deleteThread t1', 'deleteComment t1 c1']);
  });
});

describe('the comments panel and a resolved thread', () => {
  it('reopens it from its own button', () => {
    thread.status = 'resolved';
    try {
      const tree = settle(<CommentsPanel activeCell={{ row: 0, col: 0 }} onClose={() => {}} />);
      expect(findAll(tree, (el) => el.props['aria-label'] === 'Resolve thread')).toHaveLength(0);
      (findAll(tree, (el) => el.props['aria-label'] === 'Reopen thread')[0].props.onClick as () => void)();
      expect(calls).toEqual(['reopenThread t1']);
    } finally {
      thread.status = 'open';
    }
  });
});

describe('the comments panel and an unsent comment', () => {
  const setup = () => {
    const closed: boolean[] = [];
    const root = <CommentsPanel activeCell={{ row: 0, col: 0 }} onClose={() => closed.push(true)} />;
    return { root, closed };
  };

  it('closes on Escape when no composer holds text (blank text is none)', () => {
    const { root, closed } = setup();
    const tree = settle(root);
    expect(press(tree, 'Escape', [])).toBe(false);
    expect(press(tree, 'Escape', ['', '   '])).toBe(false);
    expect(closed).toEqual([true, true]);
  });

  it('keeps the panel and the draft on the first Escape over an unsent comment and says so, closes on the second', () => {
    const { root, closed } = setup();
    let tree = settle(root);
    expect(findAll(tree, (el) => el.props.role === 'status')).toHaveLength(0);
    expect(press(tree, 'Escape', ['', 'half a thought'])).toBe(true);
    expect(closed).toEqual([]);
    tree = settle(root);
    expect(textOf(findAll(tree, (el) => el.props.role === 'status'))).toMatch(/unsent comment.*Escape again/);
    expect(press(tree, 'Escape', ['half a thought'])).toBe(false);
    expect(closed).toEqual([true]);
  });

  it('forgets the warning when the person types again, and warns once more at the next Escape', () => {
    const { root, closed } = setup();
    let tree = settle(root);
    press(tree, 'Escape', ['draft']);
    tree = settle(root);
    (panelOf(tree).props.onInput as () => void)();
    tree = settle(root);
    expect(findAll(tree, (el) => el.props.role === 'status')).toHaveLength(0);
    expect(press(tree, 'Escape', ['draft more'])).toBe(true);
    expect(closed).toEqual([]);
  });

  it('keeps the warning through other keys (Tab, Shift), so the next Escape closes; only typing takes it away', () => {
    const { root, closed } = setup();
    let tree = settle(root);
    press(tree, 'Escape', ['draft']);
    for (const key of ['Tab', 'Shift']) {
      tree = settle(root);
      expect(press(tree, key, ['draft'])).toBe(false);
    }
    tree = settle(root);
    expect(textOf(findAll(tree, (el) => el.props.role === 'status'))).toMatch(/unsent comment/);
    expect(press(tree, 'Escape', ['draft'])).toBe(false);
    expect(closed).toEqual([true]);
  });

  it('warns again at the Escape after typing (Escape, type, Escape)', () => {
    const { root, closed } = setup();
    let tree = settle(root);
    press(tree, 'Escape', ['draft']);
    tree = settle(root);
    (panelOf(tree).props.onInput as () => void)();
    tree = settle(root);
    press(tree, 'a', ['draft a']);
    tree = settle(root);
    expect(press(tree, 'Escape', ['draft a'])).toBe(true);
    expect(closed).toEqual([]);
  });

  it('leaves an Escape that something inside used (the @-mention list), and every other key, alone', () => {
    const { root, closed } = setup();
    const tree = settle(root);
    expect(press(tree, 'Escape', ['draft'], true)).toBe(false);
    expect(press(tree, 'a', ['draft'])).toBe(false);
    expect(closed).toEqual([]);
    expect(findAll(settle(root), (el) => el.props.role === 'status')).toHaveLength(0);
  });

  it('shows the delete button of a comment while it has the keyboard focus, and hides it when the focus leaves', () => {
    const { root } = setup();
    let tree = settle(root);
    const deleteButton = () => findAll(tree, (el) => el.props['aria-label'] === 'Delete comment by Ann')[0];
    expect((deleteButton().props.style as { opacity: number }).opacity).toBe(0);
    (deleteButton().props.onFocus as () => void)();
    tree = settle(root);
    expect((deleteButton().props.style as { opacity: number }).opacity).toBe(1);
    (deleteButton().props.onBlur as () => void)();
    tree = settle(root);
    expect((deleteButton().props.style as { opacity: number }).opacity).toBe(0);
  });
});

describe('the comments panel and a thread of many comments', () => {
  const long: SheetCommentThread = {
    ...thread,
    id: 'long',
    comments: Array.from({ length: 120 }, (_, i) => ({ id: `c${i}`, authorId: 'u', authorName: 'Ann', body: `comment ${i}`, createdAt: '2024-01-01T00:00:00.000Z' })),
  };

  it('draws a page of its comments with a button that adds a page at a time, until none is left out', () => {
    current.thread = long;
    try {
      const root = <CommentsPanel activeCell={{ row: 0, col: 0 }} onClose={() => {}} />;
      let tree = settle(root);
      const rows = () => findAll(tree, (el) => typeof el.props['aria-label'] === 'string' && (el.props['aria-label'] as string).startsWith('Delete comment by')).length;
      const more = () => findAll(tree, (el) => el.type === 'button' && /^Show \d+ more comment/.test(textOf(el)))[0];
      expect(rows()).toBe(50);
      expect(textOf(more())).toBe('Show 50 more comments (70 not shown)');
      (more().props.onClick as () => void)();
      tree = settle(root);
      expect(rows()).toBe(100);
      expect(textOf(more())).toBe('Show 20 more comments');
      (more().props.onClick as () => void)();
      tree = settle(root);
      expect(rows()).toBe(120);
      expect(more()).toBeUndefined();
    } finally {
      current.thread = thread;
    }
  });
});
