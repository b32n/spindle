import React from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import type { RichTextDoc } from '@b32nio/spindle-slides-core';
import { NotesView, PresenterNotes, hasNotesText } from './NotesView';

const doc: RichTextDoc = {
  type: 'doc',
  content: [
    { type: 'paragraph', content: [{ type: 'text', text: 'Plain ' }, { type: 'text', text: 'bold', marks: [{ type: 'bold' }] }, { type: 'text', text: 'both', marks: [{ type: 'italic' }, { type: 'underline' }] }] },
    { type: 'paragraph', attrs: { listType: 'bullet' }, content: [{ type: 'text', text: 'point' }] },
    { type: 'paragraph', attrs: { listType: 'number' }, content: [{ type: 'text', text: 'first' }] },
    { type: 'paragraph', attrs: { listType: 'number' }, content: [{ type: 'field', attrs: { kind: 'slidenum' }, content: [{ type: 'text', text: '7' }] }] },
    { type: 'paragraph' },
    { type: 'paragraph', attrs: { listType: 'number' }, content: [{ type: 'text', text: 'again' }] },
    { type: 'paragraph', content: [{ type: 'field', attrs: { kind: 'datetime' } }] },
  ],
};

describe('NotesView', () => {
  const html = renderToStaticMarkup(<NotesView doc={doc} />);

  it('draws bold, italic and underline runs', () => {
    expect(html).toContain('font-weight:700">bold');
    expect(html).toContain('font-style:italic;text-decoration:underline">both');
    expect(html).toContain('>Plain </span>');
  });

  it('draws bullets, restarts numbering after a plain paragraph and shows a field\'s cached text', () => {
    expect(html).toContain('•');
    expect(html).toMatch(/1\.<\/span>.*first/);
    expect(html).toMatch(/2\.<\/span>.*7/);
    expect(html).toMatch(/1\.<\/span>.*again/);
  });

  it('keeps runs of spaces in a paragraph', () => {
    expect(html).toContain('white-space:pre-wrap');
  });

  it('hasNotesText ignores empty and blank notes', () => {
    expect(hasNotesText(undefined)).toBe(false);
    expect(hasNotesText({ type: 'doc', content: [{ type: 'paragraph' }] })).toBe(false);
    expect(hasNotesText(doc)).toBe(true);
  });
});

describe('PresenterNotes', () => {
  it('draws the notes, or a muted line when there are none or only blanks', () => {
    const d: RichTextDoc = { type: 'doc', content: [{ type: 'paragraph', content: [{ type: 'text', text: 'say hi' }] }] };
    expect(renderToStaticMarkup(<PresenterNotes doc={d} />)).toContain('say hi');
    expect(renderToStaticMarkup(<PresenterNotes doc={undefined} />)).toContain('No notes for this slide.');
    expect(renderToStaticMarkup(<PresenterNotes doc={{ type: 'doc', content: [{ type: 'paragraph' }] }} />)).toContain('No notes for this slide.');
  });
});
