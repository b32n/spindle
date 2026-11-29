// NotesView — a read-only drawing of a notes document for the presenter panel: paragraphs with bold, italic and
// underline runs and bulleted or numbered lists (the formatting the notes editor edits; other attributes are kept in the
// model but drawn plain here). Field runs show their cached text.

import React from 'react';
import { listKind } from './notes-edit';
import { richTextToPlainText, type RichTextDoc, type RichTextInline, type RichTextText } from '@b32nio/spindle-slides-core';

function runs(inline: RichTextInline[] | undefined): RichTextText[] {
  return (inline ?? []).flatMap((i) => (i.type === 'text' ? [i] : (i.content ?? [])));
}

/** True when the notes hold any visible text. */
export const hasNotesText = (doc: RichTextDoc | undefined): boolean => !!doc && richTextToPlainText(doc).trim() !== '';

/** The list marker of each paragraph: a bullet, its number in the run of numbered paragraphs it belongs to, or none. */
export function listMarkers(doc: RichTextDoc): Array<string | undefined> {
  let number = 0;
  return doc.content.map((p) => {
    const list = listKind(p.attrs);
    number = list === 'number' ? number + 1 : 0;
    return list === 'bullet' ? '•' : list === 'number' ? `${number}.` : undefined;
  });
}

/** The presenter panel's notes: the drawn notes, or a muted line when the slide has none. */
export function PresenterNotes({ doc }: { doc: RichTextDoc | undefined }): React.ReactElement {
  return doc && hasNotesText(doc) ? <NotesView doc={doc} /> : <span style={{ color: 'rgba(255,255,255,0.4)' }}>No notes for this slide.</span>;
}

export function NotesView({ doc }: { doc: RichTextDoc }): React.ReactElement {
  const markers = listMarkers(doc);
  return (
    <>
      {doc.content.map((p, i) => {
        const marker = markers[i];
        return (
          <div key={i} style={{ display: 'flex', gap: 8, minHeight: '1.5em', paddingLeft: marker ? 4 : 0 }}>
            {marker && <span aria-hidden="true" style={{ flex: 'none' }}>{marker}</span>}
            <div style={{ flex: 1, minWidth: 0, whiteSpace: 'pre-wrap' }}>
              {runs(p.content).map((r, j) => {
                const has = (t: string) => r.marks?.some((m) => m.type === t);
                return (
                  <span key={j} style={{ fontWeight: has('bold') ? 700 : undefined, fontStyle: has('italic') ? 'italic' : undefined, textDecoration: has('underline') ? 'underline' : undefined }}>
                    {r.text}
                  </span>
                );
              })}
            </div>
          </div>
        );
      })}
    </>
  );
}
