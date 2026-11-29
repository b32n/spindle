// The NotesPanel mount effect, driven without a DOM: React's hooks are replaced by recorders and the ProseMirror view by a fake.
import React from 'react';

const effects: Array<() => void | (() => void)> = [];
let mountEl: unknown;
let focusedState = false;
let emptyState = false;
const setFocused = jest.fn();
const setEmpty = jest.fn();
let refCalls = 0;
let stateCalls = 0;
jest.mock('react', () => ({
  ...jest.requireActual('react'),
  useEffect: (fn: () => void | (() => void)) => { effects.push(fn); },
  // call order in NotesPanel: mountRef then viewRef; focused then empty
  useRef: () => ({ current: refCalls++ % 2 === 0 ? mountEl : null }),
  useState: () => (stateCalls++ % 2 === 0 ? [focusedState, setFocused] : [emptyState, setEmpty]),
}));

const setSelection = jest.fn();
const setEditingId = jest.fn();
const setSlideNotes = jest.fn();
const handlers: Record<string, Array<() => void>> = {};
const offs = [jest.fn(), jest.fn()];
let stored: unknown;
const deck = {
  setSelection,
  setSlideNotes,
  getSlide: () => ({ notes: stored }),
  on: (ev: string, fn: () => void) => { (handlers[ev] ||= []).push(fn); return offs[Object.keys(handlers).length - 1]; },
};
jest.mock('../hooks', () => ({ useDeck: () => deck, useActiveSlideId: () => 's1', useSlide: () => ({ id: 's1', notes: stored }) }));
jest.mock('../context/DeckContext', () => ({ useDeckContext: () => ({ editing: { setEditingId } }) }));
jest.mock('./RichTextEditor', () => ({ ensureEditorStyles: jest.fn() }));

const destroy = jest.fn();
let viewOpts: { dispatchTransaction(tr: unknown): void; handleDOMEvents: { focus(): boolean; blur(): boolean } };
const viewState = { doc: { toJSON: () => ({ type: 'doc', content: [{ type: 'paragraph' }] }) } };
jest.mock('prosemirror-view', () => ({
  EditorView: jest.fn().mockImplementation(function (this: Record<string, unknown>, _m: unknown, o: typeof viewOpts) {
    viewOpts = o;
    this.state = viewState;
    this.destroy = destroy;
  }),
}));
const applyNotesTransaction = jest.fn();
const syncNotes = jest.fn();
jest.mock('./notes-edit', () => ({
  ...jest.requireActual('./notes-edit'),
  applyNotesTransaction: (...a: unknown[]) => applyNotesTransaction(...a),
  syncNotes: (...a: unknown[]) => syncNotes(...a),
}));

import { NotesPanel } from './NotesPanel';

const run = () => { effects.length = 0; stateCalls = 0; refCalls = 0; const out = NotesPanel() as React.ReactElement<{ children: unknown; onPointerDown(): void }>; const cleanup = effects[0](); return { out, cleanup }; };

beforeEach(() => {
  jest.clearAllMocks();
  for (const k of Object.keys(handlers)) delete handlers[k];
  mountEl = {};
  stored = undefined;
  focusedState = false;
  emptyState = false;
});

describe('NotesPanel mount effect', () => {
  it('does nothing when the mount node is missing', () => {
    mountEl = null;
    expect(run().cleanup).toBeUndefined();
  });

  it('creates the view, wires focus/blur/transactions, syncs on deck events and tears down', () => {
    stored = { type: 'doc', content: [{ type: 'paragraph', content: [{ type: 'text', text: 'hi' }] }] };
    const { cleanup } = run();
    expect(setEmpty).toHaveBeenCalledWith(true);
    viewOpts.dispatchTransaction('tr');
    expect(applyNotesTransaction).toHaveBeenCalledWith(expect.anything(), 'tr', setEmpty, expect.any(Function));
    expect(viewOpts.handleDOMEvents.focus()).toBe(false);
    expect(setFocused).toHaveBeenCalledWith(true);
    expect(viewOpts.handleDOMEvents.blur()).toBe(false);
    expect(setFocused).toHaveBeenCalledWith(false);
    handlers.slideChange[0]();
    handlers.deckChange[0]();
    expect(syncNotes).toHaveBeenCalledTimes(2);
    setFocused.mockClear();
    (cleanup as () => void)();
    expect(setFocused).toHaveBeenCalledWith(false);
    expect(offs[0]).toHaveBeenCalled();
    expect(offs[1]).toHaveBeenCalled();
    expect(destroy).toHaveBeenCalled();
  });

  it('starts from an empty document when the slide has no stored notes and saves an edit through the deck', () => {
    run();
    // blur commits the (unchanged) empty doc: nothing is saved for a mere visit
    viewOpts.handleDOMEvents.blur();
    expect(setSlideNotes).not.toHaveBeenCalled();
    // the committer saves a real change
    viewState.doc.toJSON = () => ({ type: 'doc', content: [{ type: 'paragraph', content: [{ type: 'text', text: 'x' }] }] });
    viewOpts.handleDOMEvents.blur();
    expect(setSlideNotes).toHaveBeenCalledWith('s1', expect.objectContaining({ type: 'doc' }));
    viewState.doc.toJSON = () => ({ type: 'doc', content: [{ type: 'paragraph' }] });
  });

  it('pointer-down on the pane clears the selection and the text edit; the format bar shows only while focused', () => {
    focusedState = true;
    emptyState = true;
    const { out } = run();
    expect(JSON.stringify(out.props.children)).toContain('viewRef');
    out.props.onPointerDown();
    expect(setEditingId).toHaveBeenCalledWith(null);
    expect(setSelection).toHaveBeenCalledWith({ slideId: 's1', elementIds: [] });
  });
});
