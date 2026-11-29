import React from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import type { SlidesCommentThread } from '@b32nio/spindle-slides-core';

let threads: SlidesCommentThread[] = [];
const orphans = new Set<string>();
const setActiveSlide = jest.fn();
const setSelection = jest.fn();
let elements: Record<string, boolean> = {};
let slides: Record<string, boolean> = {};

jest.mock('../hooks', () => ({
  useDeck: () => ({ getElement: (id: string) => elements[id], getSlide: (id: string) => slides[id], setActiveSlide, setSelection }),
  useSelection: () => ({ slideId: 's1', elementIds: [] }),
  useActiveSlideId: () => 's1',
  useSlideIds: () => ['s1', 's2'],
}));
jest.mock('../hooks/useComments', () => ({
  useComments: () => ({ threads, currentUser: { id: 'u', name: 'U' }, isOrphaned: (id: string) => orphans.has(id), addReply: jest.fn(), resolve: jest.fn(), reopen: jest.fn(), deleteThread: jest.fn(), addThread: jest.fn() }),
}));

import { CommentsPanel, commentsInOrder, formatCommentTime, showThread } from './CommentsPanel';

const c = (id: string, createdAt: string, extra: object = {}) => ({ id, authorId: 'a', authorName: 'Ann Lee', body: `body ${id}`, createdAt, ...extra });
const thread = (id: string, slideId: string, elementId: string, extra: Partial<SlidesCommentThread> = {}): SlidesCommentThread => ({
  id, anchor: { slideId, elementId }, status: 'open', createdAt: '2025-01-01T00:00:00Z', comments: [c(`${id}c`, '2025-01-01T10:00:00Z')], ...extra,
});

describe('formatCommentTime and commentsInOrder', () => {
  it('formats a time and leaves an unparseable one as written', () => {
    expect(formatCommentTime('2025-03-03T10:15:00Z')).toMatch(/2025/);
    expect(formatCommentTime('yesterday')).toBe('yesterday');
  });

  it('puts replies oldest first, keeping the given order for equal or unparseable times', () => {
    const t = thread('t', 's1', '', { comments: [c('b', '2025-01-02T00:00:00Z'), c('a', '2025-01-01T00:00:00Z'), c('c', '2025-01-02T00:00:00Z')] });
    expect(commentsInOrder(t).map((x) => x.id)).toEqual(['a', 'b', 'c']);
    const u = thread('u', 's1', '', { comments: [c('x', 'soon'), c('y', '2025-01-01T00:00:00Z')] });
    expect(commentsInOrder(u).map((x) => x.id)).toEqual(['x', 'y']);
  });

  it('is one consistent order with a mix of parseable and unparseable times: the unparseable stays in its slot', () => {
    const t = thread('t', 's1', '', { comments: [c('late', '2025-03-01T00:00:00Z'), c('odd', 'soon'), c('early', '2025-01-01T00:00:00Z'), c('mid', '2025-02-01T00:00:00Z')] });
    expect(commentsInOrder(t).map((x) => x.id)).toEqual(['early', 'odd', 'mid', 'late']);
    expect(t.comments.map((x) => x.id)).toEqual(['late', 'odd', 'early', 'mid']);
  });
});

describe('CommentsPanel', () => {
  beforeEach(() => {
    orphans.clear();
    elements = { e1: true };
    slides = { s1: true, s2: true };
  });

  it('groups threads by slide with slide-level comments first, shows author, time, initials, edited and resolved', () => {
    threads = [
      thread('el', 's2', 'e1'),
      thread('sl', 's2', '', { status: 'resolved', comments: [c('r1', '2025-01-01T10:00:00Z', { authorInitials: 'XY', editedAt: '2025-01-02T00:00:00Z' })] }),
      thread('first', 's1', 'e1'),
    ];
    const html = renderToStaticMarkup(<CommentsPanel onClose={() => undefined} />);
    expect(html.indexOf('Slide 1')).toBeLessThan(html.indexOf('Slide 2'));
    expect(html.indexOf('body r1')).toBeLessThan(html.indexOf('body elc'));
    expect(html).toContain('<time dateTime="2025-01-01T10:00:00Z"');
    expect(html).toContain('XY');
    expect(html).toContain('(edited)');
    expect(html).toContain('Resolved');
    expect(html).not.toContain('No longer attached');
  });

  it('lists orphaned threads, and threads on a slide the deck lacks, under "No longer attached"', () => {
    threads = [thread('gone', 's1', 'e9'), thread('away', 's9', '')];
    orphans.add('gone');
    const html = renderToStaticMarkup(<CommentsPanel onClose={() => undefined} />);
    expect(html).toContain('No longer attached');
    expect(html).toContain('body gonec');
    expect(html).toContain('body awayc');
    expect(html).not.toContain('Slide 1 comments');
  });

  it('shows the empty state', () => {
    threads = [];
    expect(renderToStaticMarkup(<CommentsPanel onClose={() => undefined} />)).toContain('No comments yet.');
  });
});

describe('showThread', () => {
  const deck = () => ({ getElement: (id: string) => (elements[id] ? ({} as never) : undefined), getSlide: (id: string) => (slides[id] ? ({} as never) : undefined), setActiveSlide, setSelection });
  beforeEach(() => {
    setActiveSlide.mockClear();
    setSelection.mockClear();
    elements = { e1: true };
    slides = { s1: true };
  });

  it('selects the element of an element thread', () => {
    showThread(deck(), thread('t', 's1', 'e1'));
    expect(setActiveSlide).toHaveBeenCalledWith('s1');
    expect(setSelection).toHaveBeenCalledWith({ slideId: 's1', elementIds: ['e1'] });
  });

  it('only opens the slide of a slide-level thread', () => {
    showThread(deck(), thread('t', 's1', ''));
    expect(setActiveSlide).toHaveBeenCalledWith('s1');
    expect(setSelection).not.toHaveBeenCalled();
  });

  it('does nothing for a thread whose element or slide is gone', () => {
    showThread(deck(), thread('t', 's1', 'e9'));
    showThread(deck(), thread('t', 's9', ''));
    expect(setActiveSlide).not.toHaveBeenCalled();
  });
});
