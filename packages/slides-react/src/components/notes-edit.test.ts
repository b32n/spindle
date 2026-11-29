import { EditorState, TextSelection, type Transaction } from 'prosemirror-state';
import { slidesSchema, emptyRichText, richTextFromPlainText as richText, type RichTextDoc } from '@b32nio/spindle-slides-core';
import { applyNotesTransaction, createNotesCommitter, createNotesState, externalNotes, syncNotes, isEmptyDoc, listKind, needsCommit, normalizeDoc, toggleList, toggleNotesMark, runOnView } from './notes-edit';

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

  it('toggleList keeps an imported glyph on a paragraph already in the wanted list', () => {
    const dash = { kind: 'char' as const, char: '–' };
    const imported = {
      type: 'doc' as const,
      content: [
        { type: 'paragraph' as const, attrs: { bullet: dash }, content: [{ type: 'text' as const, text: 'one' }] },
        { type: 'paragraph' as const, content: [{ type: 'text' as const, text: 'two' }] },
      ],
    };
    const v = makeView(imported, 2, 8);
    toggleList(v, 'bullet');
    const [a, b] = v.state.doc.toJSON().content;
    expect(a.attrs.bullet).toEqual(dash);
    expect(b.attrs).toMatchObject({ listType: 'bullet', bullet: null });
  });

  it('a stored doc without attributes is not a change against the editor doc (no commit on a visit)', () => {
    const stored = richText('hello\nworld');
    const pm = slidesSchema.nodeFromJSON(stored).toJSON() as RichTextDoc;
    expect(JSON.stringify(stored)).not.toBe(JSON.stringify(pm));
    expect(normalizeDoc(stored)).toEqual(pm);
    expect(needsCommit(stored, pm)).toBe(false);
    expect(externalNotes(stored, pm)).toBeNull();
    expect(needsCommit(stored, normalizeDoc(richText('hello\nthere')))).toBe(true);
  });

  it('externalNotes returns the stored text (or empty notes) only when the editor differs', () => {
    expect(externalNotes(undefined, emptyRichText())).toBeNull();
    expect(externalNotes(undefined, doc({ text: 'typed' }))).toEqual(emptyRichText());
    const stored = doc({ text: 'new' });
    expect(externalNotes(stored, doc({ text: 'old' }))).toBe(stored);
  });
});

describe('createNotesCommitter', () => {
  beforeEach(() => jest.useFakeTimers());
  afterEach(() => jest.useRealTimers());
  const make = (stored: RichTextDoc | undefined, current: RichTextDoc) => {
    const save = jest.fn();
    const c = createNotesCommitter({ getStored: () => stored, getDoc: () => current, save, delayMs: 500 });
    return { c, save };
  };

  it('saves once after the pause, restarting it on each schedule', () => {
    const { c, save } = make(undefined, doc({ text: 'a' }));
    c.schedule();
    jest.advanceTimersByTime(400);
    c.schedule();
    jest.advanceTimersByTime(400);
    expect(save).not.toHaveBeenCalled();
    jest.advanceTimersByTime(100);
    expect(save).toHaveBeenCalledTimes(1);
    expect(save).toHaveBeenCalledWith(doc({ text: 'a' }));
  });

  it('commit saves now and cancels the pending save', () => {
    const { c, save } = make(undefined, doc({ text: 'a' }));
    c.schedule();
    c.commit();
    jest.advanceTimersByTime(1000);
    expect(save).toHaveBeenCalledTimes(1);
  });

  it('does not save when the text equals the stored notes, however they are serialised', () => {
    const stored = richText('hello\nworld');
    const { c, save } = make(stored, slidesSchema.nodeFromJSON(stored).toJSON() as RichTextDoc);
    c.commit();
    c.schedule();
    jest.advanceTimersByTime(1000);
    expect(save).not.toHaveBeenCalled();
  });
});

describe('createNotesState and its key bindings', () => {
  type KeyHandler = (view: unknown, event: unknown) => boolean;
  const press = (state: EditorState, key: string, shiftKey: boolean, ctrlKey: boolean, dispatch?: (tr: Transaction) => void): boolean => {
    const event = { key, ctrlKey, metaKey: false, altKey: false, shiftKey, preventDefault() {} };
    return state.plugins.some((p) => (p.props.handleKeyDown as KeyHandler | undefined)?.({ state, dispatch }, event));
  };
  const run = (state: EditorState, key: string, shiftKey = false): EditorState => {
    let next = state;
    expect(press(state, key, shiftKey, key !== 'Enter', (tr) => { next = next.apply(tr); })).toBe(true);
    return next;
  };

  it('loads the doc with history and keymap plugins', () => {
    const s = createNotesState(doc({ text: 'hi' }));
    expect(s.doc.textContent).toBe('hi');
    expect(s.plugins.length).toBeGreaterThanOrEqual(3);
  });

  it('Mod-Shift-8 bullets and Mod-Shift-7 numbers the paragraph, and the key is handled without a dispatch', () => {
    let s = createNotesState(doc({ text: 'hi' }));
    s = s.apply(s.tr.setSelection(TextSelection.create(s.doc, 1)));
    s = run(s, '8', true);
    expect(lists({ state: s })).toEqual(['bullet']);
    s = run(s, '7', true);
    expect(lists({ state: s })).toEqual(['number']);
    const handled = press(s, '8', true, true);
    expect(handled).toBe(true);
    expect(lists({ state: s })).toEqual(['number']);
  });

  it('Enter inside a list item starts another item of the same list', () => {
    let s = createNotesState(doc({ text: 'ab', listType: 'bullet' }));
    s = s.apply(s.tr.setSelection(TextSelection.create(s.doc, 2)));
    s = run(s, 'Enter');
    expect(lists({ state: s })).toEqual(['bullet', 'bullet']);
  });
});

describe('applyNotesTransaction and syncNotes', () => {
  const viewOf = (d: RichTextDoc, focused = false) => {
    let state = createNotesState(d);
    return {
      get state() { return state; },
      updateState: jest.fn((s: EditorState) => { state = s; }),
      hasFocus: () => focused,
    };
  };

  it('applies the transaction, refreshes the placeholder flag and schedules a save only when the text changed', () => {
    const v = viewOf(emptyRichText());
    const setEmpty = jest.fn();
    const schedule = jest.fn();
    applyNotesTransaction(v, v.state.tr.insertText('x', 1), setEmpty, schedule);
    expect(setEmpty).toHaveBeenLastCalledWith(false);
    expect(schedule).toHaveBeenCalledTimes(1);
    applyNotesTransaction(v, v.state.tr.setSelection(TextSelection.create(v.state.doc, 1)), setEmpty, schedule);
    expect(schedule).toHaveBeenCalledTimes(1);
  });

  it('syncNotes loads changed stored notes into an unfocused view, keeping its plugins', () => {
    const v = viewOf(emptyRichText());
    const setEmpty = jest.fn();
    syncNotes(v, doc({ text: 'remote' }), setEmpty);
    expect(v.state.doc.textContent).toBe('remote');
    expect(v.state.plugins.length).toBeGreaterThanOrEqual(3);
    expect(setEmpty).toHaveBeenCalledWith(false);
    syncNotes(v, undefined, setEmpty);
    expect(v.state.doc.textContent).toBe('');
    expect(setEmpty).toHaveBeenLastCalledWith(true);
  });

  it('syncNotes leaves a matching or focused view alone', () => {
    const v = viewOf(doc({ text: 'same' }));
    syncNotes(v, doc({ text: 'same' }), jest.fn());
    expect(v.updateState).not.toHaveBeenCalled();
    const f = viewOf(emptyRichText(), true);
    syncNotes(f, doc({ text: 'typed elsewhere' }), jest.fn());
    expect(f.updateState).not.toHaveBeenCalled();
  });
});

describe('toggleNotesMark and runOnView', () => {
  it('toggles a mark over the selection and focuses the view', () => {
    let state = createNotesState({ type: 'doc', content: [{ type: 'paragraph', content: [{ type: 'text', text: 'hello' }] }] });
    state = state.apply(state.tr.setSelection(TextSelection.create(state.doc, 1, 6)));
    const view = { state, dispatch: (tr: Transaction) => { view.state = view.state.apply(tr); }, focus: jest.fn() };
    toggleNotesMark(view, 'bold');
    expect(view.state.doc.toJSON().content[0].content[0].marks).toEqual([{ type: 'bold' }]);
    expect(view.focus).toHaveBeenCalledTimes(1);
    toggleNotesMark(view, 'bold');
    expect(view.state.doc.toJSON().content[0].content[0].marks).toBeUndefined();
  });

  it('runs the action only when a view is mounted, and always keeps focus where it is', () => {
    const fn = jest.fn();
    const e = { preventDefault: jest.fn() };
    runOnView({ current: null }, fn, e);
    expect(fn).not.toHaveBeenCalled();
    runOnView({ current: 'v' }, fn, e);
    expect(fn).toHaveBeenCalledWith('v');
    expect(e.preventDefault).toHaveBeenCalledTimes(2);
  });
});
