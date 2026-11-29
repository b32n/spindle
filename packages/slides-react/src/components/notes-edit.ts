// Pure helpers of the notes editor (NotesPanel): list toggling and the decision to commit.

import type { EditorState, Transaction } from 'prosemirror-state';
import type { ParagraphAttrs, RichTextDoc } from '@b32nio/spindle-slides-core';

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
    // an imported bullet is replaced by the plain list, and its hanging indent goes when the list does
    const attrs = { ...view.state.doc.nodeAt(pos)!.attrs, listType: all ? 'none' : type, bullet: null };
    tr.setNodeMarkup(pos, undefined, all ? { ...attrs, marginLeft: null, firstLineIndent: null } : attrs);
  }
  view.dispatch(tr);
  view.focus();
}

/** True when no paragraph holds any inline content. */
export const isEmptyDoc = (doc: RichTextDoc): boolean => doc.content.every((p) => !p.content || p.content.length === 0);

/** Whether `doc` differs from what the slide stores (nothing stored counts as empty notes). */
export function needsCommit(stored: RichTextDoc | undefined, doc: RichTextDoc): boolean {
  return stored ? JSON.stringify(stored) !== JSON.stringify(doc) : !isEmptyDoc(doc);
}
