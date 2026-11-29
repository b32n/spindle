// NotesPanel — speaker notes for the active slide, edited as rich text (bold, italic, underline, bulleted and numbered
// paragraphs; the model keeps every run and paragraph attribute of an imported notes page, this pane edits the ones
// below). A small ProseMirror view on the shared slides schema: edits commit to `Slide.notes` after a short pause, on
// blur and on slide switch, as one engine history entry, and the field already syncs in collaboration rooms (the whole
// notes document, last writer wins), so there is no extra collaboration key. The format buttons show while the notes
// have focus and keep it (mousedown does not move focus).

import React, { useEffect, useRef, useState } from 'react';
import { EditorState } from 'prosemirror-state';
import { EditorView } from 'prosemirror-view';
import { keymap } from 'prosemirror-keymap';
import { baseKeymap, splitBlockAs, toggleMark } from 'prosemirror-commands';
import { history, undo, redo } from 'prosemirror-history';
import { Bold, Italic, Underline, List, ListOrdered } from 'lucide-react';
import { slidesSchema, emptyRichText, type RichTextDoc } from '@b32nio/spindle-slides-core';
import { useDeck, useActiveSlideId, useSlide } from '../hooks';
import { useDeckContext } from '../context/DeckContext';
import { ensureEditorStyles } from './RichTextEditor';
import { isEmptyDoc, needsCommit, toggleList } from './notes-edit';

const COMMIT_DELAY_MS = 500;
const PLACEHOLDER = 'Add notes for the presenter…';

export function NotesPanel(): React.ReactElement {
  const deck = useDeck();
  const { editing } = useDeckContext();
  const slideId = useActiveSlideId();
  const slide = useSlide(slideId);
  const mountRef = useRef<HTMLDivElement>(null);
  const viewRef = useRef<EditorView | null>(null);
  const [focused, setFocused] = useState(false);
  const [empty, setEmpty] = useState(!slide?.notes || isEmptyDoc(slide.notes));

  // Interacting with notes is "outside" the canvas — clear the element selection
  // and leave any text edit.
  const deselect = () => {
    editing.setEditingId(null);
    deck.setSelection({ slideId, elementIds: [] });
  };

  useEffect(() => {
    ensureEditorStyles();
    const mount = mountRef.current;
    if (!mount) return;
    const stored = (): RichTextDoc | undefined => deck.getSlide(slideId)?.notes;
    const marks = slidesSchema.marks;
    const keepList = splitBlockAs((node) => ({ type: node.type, attrs: node.attrs }));
    let timer: ReturnType<typeof setTimeout> | undefined;

    const commit = () => {
      clearTimeout(timer);
      timer = undefined;
      const doc = view.state.doc.toJSON() as RichTextDoc;
      if (needsCommit(stored(), doc)) deck.setSlideNotes(slideId, doc);
    };
    const state = EditorState.create({
      doc: slidesSchema.nodeFromJSON(stored() ?? emptyRichText()),
      plugins: [
        history(),
        keymap({
          'Mod-b': toggleMark(marks.bold),
          'Mod-i': toggleMark(marks.italic),
          'Mod-u': toggleMark(marks.underline),
          Enter: keepList,
          'Mod-z': undo,
          'Mod-y': redo,
          'Shift-Mod-z': redo,
        }),
        keymap(baseKeymap),
      ],
    });
    const view: EditorView = new EditorView(mount, {
      state,
      attributes: { role: 'textbox', 'aria-multiline': 'true', 'aria-label': PLACEHOLDER },
      dispatchTransaction(tr) {
        view.updateState(view.state.apply(tr));
        setEmpty(isEmptyDoc(view.state.doc.toJSON() as RichTextDoc));
        if (tr.docChanged) {
          clearTimeout(timer);
          timer = setTimeout(commit, COMMIT_DELAY_MS);
        }
      },
      handleDOMEvents: {
        focus: () => (setFocused(true), false),
        blur: () => (setFocused(false), commit(), false),
      },
    });
    viewRef.current = view;
    setEmpty(isEmptyDoc(view.state.doc.toJSON() as RichTextDoc));

    // A change that did not come from this view (remote edit, engine undo) replaces the text, unless it is being typed in.
    const sync = () => {
      if (view.hasFocus()) return;
      const next = stored() ?? emptyRichText();
      if (needsCommit(next, view.state.doc.toJSON() as RichTextDoc)) {
        view.updateState(EditorState.create({ doc: slidesSchema.nodeFromJSON(next), plugins: view.state.plugins }));
        setEmpty(isEmptyDoc(next));
      }
    };
    const offs = [deck.on('slideChange', sync), deck.on('deckChange', sync)];

    return () => {
      offs.forEach((o) => o());
      commit();
      viewRef.current = null;
      view.destroy();
    };
  }, [deck, slideId]);

  const run = (fn: (view: EditorView) => void) => (e: React.MouseEvent) => {
    e.preventDefault(); // keep focus (and the selection) in the notes
    if (viewRef.current) fn(viewRef.current);
  };
  const mark = (name: 'bold' | 'italic' | 'underline') => (view: EditorView) => {
    toggleMark(slidesSchema.marks[name])(view.state, view.dispatch);
    view.focus();
  };
  const btn = (label: string, icon: React.ReactElement, fn: (view: EditorView) => void) => (
    <button type="button" aria-label={label} title={label} onMouseDown={run(fn)} style={formatBtn}>
      {icon}
    </button>
  );

  return (
    <div onPointerDown={deselect} style={{ flex: 'none', background: 'rgba(255,255,255,0.7)', backdropFilter: 'blur(20px) saturate(180%)', WebkitBackdropFilter: 'blur(20px) saturate(180%)', border: '1px solid rgba(0,0,0,0.05)', borderRadius: 14, boxShadow: '0 1px 3px rgba(0,0,0,0.04), 0 8px 24px -8px rgba(0,0,0,0.10)', padding: '10px 16px' }}>
      <div style={{ display: 'flex', alignItems: 'center', height: 22, marginBottom: 4 }}>
        <div style={{ fontSize: 11, textTransform: 'uppercase', letterSpacing: 0.5, color: '#8a93a2' }}>Speaker notes</div>
        {focused && (
          <div role="toolbar" aria-label="Notes formatting" style={{ marginLeft: 'auto', display: 'flex', gap: 2 }}>
            {btn('Bold notes text', <Bold size={13} />, mark('bold'))}
            {btn('Italic notes text', <Italic size={13} />, mark('italic'))}
            {btn('Underline notes text', <Underline size={13} />, mark('underline'))}
            {btn('Bulleted notes list', <List size={13} />, (v) => toggleList(v, 'bullet'))}
            {btn('Numbered notes list', <ListOrdered size={13} />, (v) => toggleList(v, 'number'))}
          </div>
        )}
      </div>
      <div role="region" aria-label="Notes text">
        <div
          ref={mountRef}
          className="spindle-pm-editor"
          data-notes-editor=""
          style={{ minHeight: 60, maxHeight: 200, overflowY: 'auto', resize: 'vertical', border: '1px solid #e2e4e8', borderRadius: 6, padding: 8, fontSize: 13, color: '#2b3440', boxSizing: 'border-box', cursor: 'text', position: 'relative' }}
        >
          {empty && (
            <span aria-hidden="true" style={{ position: 'absolute', top: 8, left: 8, color: '#4b5563', pointerEvents: 'none' }}>{PLACEHOLDER}</span>
          )}
        </div>
      </div>
    </div>
  );
}

const formatBtn: React.CSSProperties = { display: 'inline-flex', alignItems: 'center', justifyContent: 'center', width: 22, height: 22, border: '1px solid #d5d9e0', borderRadius: 4, background: '#fff', color: '#3e4c59', cursor: 'pointer', padding: 0 };
