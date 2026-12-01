import React from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { DocumentImpl } from '@b32nio/spindle-docs-core';
import { DocumentProvider } from '../context/DocumentContext';
import { DocumentEditor } from './DocumentEditor';

function render(props: Partial<React.ComponentProps<typeof DocumentEditor>>): string {
  return renderToStaticMarkup(<DocumentProvider document={new DocumentImpl('d', 'T')}>
      <DocumentEditor {...props} />
    </DocumentProvider>);
}

describe('DocumentEditor toolbar wiring', () => {
  beforeAll(() => {
    jest.spyOn(console, 'error').mockImplementation(() => {});
  });
  afterAll(() => {
    jest.restoreAllMocks();
  });

  it('shows the whole toolbar when the editor can be edited', () => {
    const html = render({});
    expect(html).toContain('class="docs-toolbar"');
    expect(html).not.toContain('data-testid="review-toolbar"');
    expect(html).toContain('Review changes');
    expect(html).toContain('Undo');
  });

  it('shows only the Review button in a read-only editor', () => {
    for (const props of [{ readOnly: true }, { mode: 'viewing' as const }]) {
      const html = render(props);
      expect(html).toContain('data-testid="review-toolbar"');
      expect(html).toContain('Review changes');
      expect(html).not.toContain('Undo');
      expect(html).not.toContain('Page setup');
      expect(html).not.toContain('Comment');
    }
  });

  it('shows no toolbar when the host hides it', () => {
    const html = render({ readOnly: true, showToolbar: false });
    expect(html).not.toContain('docs-toolbar');
    expect(html).not.toContain('Review changes');
  });
});
