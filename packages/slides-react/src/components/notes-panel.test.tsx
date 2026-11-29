import React from 'react';
import { renderToStaticMarkup } from 'react-dom/server';

let notes: unknown;
jest.mock('../hooks', () => ({
  useDeck: () => ({ setSelection: jest.fn() }),
  useActiveSlideId: () => 's1',
  useSlide: () => ({ id: 's1', notes }),
}));
jest.mock('../context/DeckContext', () => ({ useDeckContext: () => ({ editing: { setEditingId: jest.fn() } }) }));

import { NotesPanel } from './NotesPanel';

describe('NotesPanel render', () => {
  it('shows the placeholder, a named region and the editor mount for a slide without notes (no format bar until focus)', () => {
    notes = undefined;
    const html = renderToStaticMarkup(<NotesPanel />);
    expect(html).toContain('Speaker notes');
    expect(html).toContain('aria-label="Notes text"');
    expect(html).toContain('data-notes-editor');
    expect(html).toContain('Add notes for the presenter');
    expect(html).not.toContain('Notes formatting');
  });

  it('hides the placeholder when the slide has notes', () => {
    notes = { type: 'doc', content: [{ type: 'paragraph', content: [{ type: 'text', text: 'hello' }] }] };
    expect(renderToStaticMarkup(<NotesPanel />)).not.toContain('Add notes for the presenter');
  });

  it('keeps the pane the height of the old plain-text one (16px header row, 60px editor) so the slide stage keeps its size (V-SLIDES-02)', () => {
    notes = undefined;
    const html = renderToStaticMarkup(<NotesPanel />);
    expect(html).toContain('height:16px;margin-bottom:4px');
    expect(html).toContain('min-height:60px');
  });
});
