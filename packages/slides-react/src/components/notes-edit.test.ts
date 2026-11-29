import { EditorState, TextSelection } from 'prosemirror-state';
import { slidesSchema, emptyRichText, type RichTextDoc } from '@b32nio/spindle-slides-core';
import { isEmptyDoc, listKind, needsCommit, toggleList } from './notes-edit';

const doc = (...paras: Array<{ text?: string; listType?: string }>): RichTextDoc => ({
  type: 'doc',
  content: paras.map((p) => ({
    type: 'paragraph' as const,
    ...(p.listType ? { attrs: { listType: p.listType as 'bullet' } } : {}),
    ...(p.text ? { content: [{ type: 'text' as const, text: p.text }] } : {}),
  })),
});

function makeView(d: RichTextDoc, from = 1, to?: number) {
  let state = EditorState.create({ doc: slidesSchema.nodeFromJSON(d) });
  state = state.apply(state.tr.setSelection(TextSelection.create(state.doc, from, to ?? from)));
  const view = {
    get state() {
      return state;
    },
    dispatch: jest.fn((tr) => {
      state = state.apply(tr);
    }),
    focus: jest.fn(),
  };
  return view;
}
const lists = (v: { state: EditorState }) => (v.state.doc.toJSON() as RichTextDoc).content.map((p) => p.attrs?.listType ?? 'none');

describe('notes editor helpers', () => {
  it('isEmptyDoc is true for empty paragraphs only', () => {
    expect(isEmptyDoc(emptyRichText())).toBe(true);
    expect(isEmptyDoc({ type: 'doc', content: [{ type: 'paragraph', content: [] }] })).toBe(true);
    expect(isEmptyDoc(doc({ text: 'a' }))).toBe(false);
  });

  it('needsCommit compares with the stored notes, none stored meaning empty', () => {
    expect(needsCommit(undefined, emptyRichText())).toBe(false);
    expect(needsCommit(undefined, doc({ text: 'a' }))).toBe(true);
    expect(needsCommit(doc({ text: 'a' }), doc({ text: 'a' }))).toBe(false);
    expect(needsCommit(doc({ text: 'a' }), emptyRichText())).toBe(true);
  });

  it('toggleList turns the selected paragraphs into a list and back off', () => {
    const v = makeView(doc({ text: 'one' }, { text: 'two' }, { text: 'three' }), 2, 8);
    toggleList(v, 'bullet');
    expect(lists(v)).toEqual(['bullet', 'bullet', 'none']);
    expect(v.focus).toHaveBeenCalled();
    toggleList(v, 'bullet');
    expect(lists(v)).toEqual(['none', 'none', 'none']);
  });

  it('toggleList switches a bulleted paragraph to numbered, and numbers a mixed selection', () => {
    const v = makeView(doc({ text: 'one', listType: 'bullet' }, { text: 'two' }), 2, 8);
    toggleList(v, 'number');
    expect(lists(v)).toEqual(['number', 'number']);
    const w = makeView(doc({ text: 'one', listType: 'number' }, { text: 'two' }), 2, 8);
    toggleList(w, 'number');
    expect(lists(w)).toEqual(['number', 'number']);
  });

  it('listKind reads an imported bullet before listType', () => {
    expect(listKind(undefined)).toBe('none');
    expect(listKind({ listType: 'number' })).toBe('number');
    expect(listKind({ listType: 'none' })).toBe('none');
    expect(listKind({ listType: 'number', bullet: { kind: 'char', char: '•' } })).toBe('bullet');
    expect(listKind({ bullet: { kind: 'auto' } })).toBe('number');
    expect(listKind({ listType: 'bullet', bullet: { kind: 'none' } })).toBe('none');
  });

  it('toggleList replaces an imported bullet and removes its hanging indent with the list', () => {
    const imported = {
      type: 'doc' as const,
      content: [{ type: 'paragraph' as const, attrs: { bullet: { kind: 'char' as const, char: '•' }, marginLeft: 28, firstLineIndent: -28 }, content: [{ type: 'text' as const, text: 'one' }] }],
    };
    const v = makeView(imported, 2);
    toggleList(v, 'bullet');
    expect(v.state.doc.toJSON().content[0].attrs).toMatchObject({ listType: 'none', bullet: null, marginLeft: null, firstLineIndent: null });
    const w = makeView(imported, 2);
    toggleList(w, 'number');
    expect(w.state.doc.toJSON().content[0].attrs).toMatchObject({ listType: 'number', bullet: null, marginLeft: 28 });
  });
});
