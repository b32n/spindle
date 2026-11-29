// Pure helpers of the notes editor (NotesPanel): list toggling and the decision to commit.

import { EditorState, type Transaction } from 'prosemirror-state';
import { keymap } from 'prosemirror-keymap';
import { baseKeymap, splitBlockAs, toggleMark } from 'prosemirror-commands';
import { history, undo, redo } from 'prosemirror-history';
import { slidesSchema, emptyRichText, type ParagraphAttrs, type RichTextDoc } from '@b32nio/spindle-slides-core';

export type ListType = 'bullet' | 'number';

/** The part of an EditorView the list toggle needs. */
export interface ListView {
  state: EditorState;
  dispatch(tr: Transaction): void;
  focus?(): void;
}

/** The list a paragraph is in: an imported PPTX `bullet` (which wins over `listType`, as in the renderers) or the editor's `listType`. */
export function listKind(attrs: ParagraphAttrs | undefined): ListType | 'none' {
  const b = attrs?.bullet;
  if (b && typeof b === 'object') return b.kind === 'char' ? 'bullet' : b.kind === 'auto' ? 'number' : 'none';
  return attrs?.listType === 'bullet' || attrs?.listType === 'number' ? attrs.listType : 'none';
}

/** Toggle a list type over the selected paragraphs: off when they all have it, else on for all. */
export function toggleList(view: ListView, type: ListType): void {
  const { from, to } = view.state.selection;
  const spots: number[] = [];
  view.state.doc.nodesBetween(from, to, (node, pos) => {
    if (node.type.name === 'paragraph') spots.push(pos);
  });
  const all = spots.every((pos) => listKind(view.state.doc.nodeAt(pos)?.attrs as ParagraphAttrs) === type);
  const tr = view.state.tr;
  for (const pos of spots) {
    // a paragraph already in the wanted list keeps it (an imported custom glyph included)
    if (!all && listKind(view.state.doc.nodeAt(pos)?.attrs as ParagraphAttrs) === type) continue;
    // an imported bullet is replaced by the plain list, and its hanging indent goes when the list does
    const attrs = { ...view.state.doc.nodeAt(pos)!.attrs, listType: all ? 'none' : type, bullet: null };
    tr.setNodeMarkup(pos, undefined, all ? { ...attrs, marginLeft: null, firstLineIndent: null } : attrs);
  }
  view.dispatch(tr);
  view.focus?.();
}

/** Toggle a character mark over the selection and keep focus in the notes. */
export function toggleNotesMark(view: ListView, name: 'bold' | 'italic' | 'underline'): void {
  toggleMark(slidesSchema.marks[name])(view.state, view.dispatch);
  view.focus?.();
}

/** Run a format-bar action on the notes view when there is one; a button press must not take focus from the notes. */
export function runOnView<V>(viewOf: { current: V | null }, fn: (view: V) => void, e: { preventDefault(): void }): void {
  e.preventDefault();
  if (viewOf.current) fn(viewOf.current);
}

/** True when no paragraph holds any inline content. */
export const isEmptyDoc = (doc: RichTextDoc): boolean => doc.content.every((p) => !p.content || p.content.length === 0);

/** A doc as ProseMirror serialises it: every paragraph attribute present with its default, so stored and editor docs compare. */
export const normalizeDoc = (doc: RichTextDoc): RichTextDoc => slidesSchema.nodeFromJSON(doc).toJSON() as RichTextDoc;

/** Whether `doc` (the editor's) differs from what the slide stores (nothing stored counts as empty notes). */
export function needsCommit(stored: RichTextDoc | undefined, doc: RichTextDoc): boolean {
  return stored ? JSON.stringify(normalizeDoc(stored)) !== JSON.stringify(normalizeDoc(doc)) : !isEmptyDoc(doc);
}

/** The text to load into an unfocused editor when the slide's notes changed under it, or null when they match. */
export function externalNotes(stored: RichTextDoc | undefined, doc: RichTextDoc): RichTextDoc | null {
  const next = stored ?? emptyRichText();
  return needsCommit(next, doc) ? next : null;
}

export interface NotesCommitter {
  /** Save now if the text differs from the slide's notes, and drop any pending save. */
  commit(): void;
  /** (Re)start the pause after which the text is saved. */
  schedule(): void;
}

/** Debounced saving of the editor's text: `save` only runs when the text really differs from `getStored()`. */
export function createNotesCommitter(opts: {
  getStored: () => RichTextDoc | undefined;
  getDoc: () => RichTextDoc;
  save: (doc: RichTextDoc) => void;
  delayMs: number;
}): NotesCommitter {
  let timer: ReturnType<typeof setTimeout> | undefined;
  const commit = () => {
    clearTimeout(timer);
    timer = undefined;
    const doc = opts.getDoc();
    if (needsCommit(opts.getStored(), doc)) opts.save(doc);
  };
  return {
    commit,
    schedule() {
      clearTimeout(timer);
      timer = setTimeout(commit, opts.delayMs);
    },
  };
}

/** The editor state of the notes pane: history and the key bindings (marks, Mod-Shift-7 numbered and Mod-Shift-8 bulleted lists, Enter keeping the list). */
export function createNotesState(doc: RichTextDoc): EditorState {
  const marks = slidesSchema.marks;
  const keepList = splitBlockAs((node) => ({ type: node.type, attrs: node.attrs }));
  const list = (type: ListType) => (state: EditorState, dispatch?: (tr: Transaction) => void): boolean => {
    if (dispatch) toggleList({ state, dispatch }, type);
    return true;
  };
  return EditorState.create({
    doc: slidesSchema.nodeFromJSON(doc),
    plugins: [
      history(),
      keymap({
        'Mod-b': toggleMark(marks.bold),
        'Mod-i': toggleMark(marks.italic),
        'Mod-u': toggleMark(marks.underline),
        'Mod-Shift-7': list('number'),
        'Mod-Shift-8': list('bullet'),
        Enter: keepList,
        'Mod-z': undo,
        'Mod-y': redo,
        'Shift-Mod-z': redo,
      }),
      keymap(baseKeymap),
    ],
  });
}

/** The part of an EditorView the transaction and sync handlers need. */
export interface NotesView {
  state: EditorState;
  updateState(state: EditorState): void;
  hasFocus(): boolean;
}

/** Apply a transaction to the view, refresh the placeholder flag, and schedule a save when the text changed. */
export function applyNotesTransaction(view: NotesView, tr: Transaction, setEmpty: (empty: boolean) => void, schedule: () => void): void {
  view.updateState(view.state.apply(tr));
  setEmpty(isEmptyDoc(view.state.doc.toJSON() as RichTextDoc));
  if (tr.docChanged) schedule();
}

/** Load the slide's notes into an unfocused view when they changed under it (remote edit, engine undo); never while it is typed in. */
export function syncNotes(view: NotesView, stored: RichTextDoc | undefined, setEmpty: (empty: boolean) => void): void {
  if (view.hasFocus()) return;
  const next = externalNotes(stored, view.state.doc.toJSON() as RichTextDoc);
  if (!next) return;
  view.updateState(EditorState.create({ doc: slidesSchema.nodeFromJSON(next), plugins: view.state.plugins }));
  setEmpty(isEmptyDoc(next));
}
