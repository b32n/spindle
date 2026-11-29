// Pure helpers of the notes editor (NotesPanel): list toggling and the decision to commit.

import type { EditorState, Transaction } from 'prosemirror-state';
import { slidesSchema, emptyRichText, type ParagraphAttrs, type RichTextDoc } from '@b32nio/spindle-slides-core';

export type ListType = 'bullet' | 'number';

/** The part of an EditorView the list toggle needs. */
export interface ListView {
  state: EditorState;
  dispatch(tr: Transaction): void;
  focus(): void;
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
  view.focus();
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
