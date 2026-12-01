import React from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { DocumentImpl } from '@b32nio/spindle-docs-core';
import { DocumentProvider } from '../context/DocumentContext';
import { Toolbar, ReviewToolbar, type ToolbarProps } from './Toolbar';

function render(props: ToolbarProps): string {
  return renderToStaticMarkup(
    <DocumentProvider document={new DocumentImpl('d', 'T')}>
      <Toolbar {...props} />
    </DocumentProvider>
  );
}

describe('docs Toolbar file actions', () => {
  // ResponsiveToolbar uses useLayoutEffect, which React warns about under
  // server rendering; static markup is all these tests need.
  beforeAll(() => {
    jest.spyOn(console, 'error').mockImplementation(() => {});
  });
  afterAll(() => {
    jest.restoreAllMocks();
  });

  it('shows no file controls by default', () => {
    const html = render({});
    expect(html).not.toContain('docs-open-file-input');
    expect(html).not.toContain('Download');
    expect(html).not.toContain('Open file');
  });

  it('shows Open with a local .docx file input when onOpenFile is given', () => {
    const html = render({ onOpenFile: () => {} });
    expect(html).toContain('Open file');
    expect(html).toContain('type="file"');
    expect(html).toContain('accept=".docx"');
  });

  it('shows a direct Download button when only one format is available', () => {
    const html = render({ onDownload: () => {} });
    expect(html).toContain('Download as Microsoft Word (.docx)');
    expect(html).not.toContain('type="file"');
  });
});

describe('docs Toolbar section break control', () => {
  beforeAll(() => {
    jest.spyOn(console, 'error').mockImplementation(() => {});
  });
  afterAll(() => {
    jest.restoreAllMocks();
  });

  it('is hidden unless a handler is given', () => {
    expect(render({})).not.toContain('Section break');
  });

  it('is shown when onInsertSectionBreak is given', () => {
    expect(render({ onInsertSectionBreak: () => {} })).toContain('Section break');
  });
});

describe('docs Toolbar footnote control', () => {
  beforeAll(() => {
    jest.spyOn(console, 'error').mockImplementation(() => {});
  });
  afterAll(() => {
    jest.restoreAllMocks();
  });

  it('is hidden unless a handler is given', () => {
    expect(render({})).not.toContain('Footnote');
  });

  it('is shown when onInsertNote is given', () => {
    expect(render({ onInsertNote: () => {} })).toContain('Footnote');
  });
});

describe('docs Toolbar table of contents control', () => {
  beforeAll(() => {
    jest.spyOn(console, 'error').mockImplementation(() => {});
  });
  afterAll(() => {
    jest.restoreAllMocks();
  });

  it('is hidden unless a handler is given', () => {
    expect(render({})).not.toContain('Table of contents');
  });

  it('is shown when onTableOfContents is given', () => {
    expect(render({ onTableOfContents: () => {} })).toContain('Table of contents');
  });
});

describe('docs Toolbar review control', () => {
  beforeAll(() => {
    jest.spyOn(console, 'error').mockImplementation(() => {});
  });
  afterAll(() => {
    jest.restoreAllMocks();
  });

  it('is hidden unless a handler is given', () => {
    expect(render({})).not.toContain('Review changes');
  });

  it('is shown when onToggleReview is given', () => {
    expect(render({ onToggleReview: () => {} })).toContain('Review changes');
  });

  it('is drawn as pressed while the panel is open', () => {
    const closed = render({ onToggleReview: () => {}, reviewOpen: false });
    const open = render({ onToggleReview: () => {}, reviewOpen: true });
    const pressed = 'inset 0 1px 2px rgba(99, 102, 241, 0.15)';
    const count = (html: string) => html.split(pressed).length - 1;
    expect(count(open)).toBe(count(closed) + 1);
  });
});

describe('docs ReviewToolbar (read-only editor)', () => {
  beforeAll(() => {
    jest.spyOn(console, 'error').mockImplementation(() => {});
  });
  afterAll(() => {
    jest.restoreAllMocks();
  });

  it('offers the Review button and nothing else', () => {
    const html = renderToStaticMarkup(<ReviewToolbar onToggleReview={() => {}} />);
    expect(html).toContain('data-testid="review-toolbar"');
    expect(html).toContain('Review changes');
    expect((html.match(/<button/g) ?? []).length).toBe(1);
    for (const other of ['Undo', 'Redo', 'Comment', 'Page setup', 'Download', 'Open file', 'Zoom', 'Bold']) expect(html).not.toContain(other);
  });

  it('is drawn as pressed while the panel is open', () => {
    const pressed = 'inset 0 1px 2px rgba(99, 102, 241, 0.15)';
    const count = (open: boolean) => renderToStaticMarkup(<ReviewToolbar onToggleReview={() => {}} reviewOpen={open} />).split(pressed).length - 1;
    expect(count(true)).toBe(count(false) + 1);
  });
});
