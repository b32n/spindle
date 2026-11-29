// NotesFormatBar — the format buttons over the speaker notes. They act on the notes view through a ref and swallow mousedown
// so the notes keep focus and their selection. A click with no pointer (`detail` 0: a screen reader or the keyboard) acts too.

import React from 'react';
import type { EditorView } from 'prosemirror-view';
import { Bold, Italic, Underline, List, ListOrdered } from 'lucide-react';
import { runOnView, toggleList, toggleNotesMark } from './notes-edit';

export function NotesFormatBar({ viewRef }: { viewRef: { current: EditorView | null } }): React.ReactElement {
  const btn = (label: string, icon: React.ReactElement, fn: (view: EditorView) => void) => (
    <button type="button" aria-label={label} title={label} onMouseDown={(e) => runOnView(viewRef, fn, e)} onClick={(e) => { if (e.detail === 0) runOnView(viewRef, fn, e); }} style={formatBtn}>
      {icon}
    </button>
  );
  return (
    <div role="toolbar" aria-label="Notes formatting" style={{ marginLeft: 'auto', display: 'flex', gap: 2 }}>
      {btn('Bold notes text', <Bold size={13} />, (v) => toggleNotesMark(v, 'bold'))}
      {btn('Italic notes text', <Italic size={13} />, (v) => toggleNotesMark(v, 'italic'))}
      {btn('Underline notes text', <Underline size={13} />, (v) => toggleNotesMark(v, 'underline'))}
      {btn('Bulleted notes list', <List size={13} />, (v) => toggleList(v, 'bullet'))}
      {btn('Numbered notes list', <ListOrdered size={13} />, (v) => toggleList(v, 'number'))}
    </div>
  );
}

const formatBtn: React.CSSProperties = { display: 'inline-flex', alignItems: 'center', justifyContent: 'center', width: 22, height: 22, border: '1px solid #d5d9e0', borderRadius: 4, background: '#fff', color: '#3e4c59', cursor: 'pointer', padding: 0 };
