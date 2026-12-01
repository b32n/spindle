// Pasting tracked text, typing inside a deleted run and line breaks inside tracked text.

import { EditorState, TextSelection } from 'prosemirror-state';
import { Fragment, Slice } from 'prosemirror-model';
import { docsSchema } from './prosemirror/schema';
import { createPlugins } from './prosemirror/plugins';
import { getPmPlainText } from './prosemirror/sync';
import { finalClipboardText, freshRevisionIds, insertTrackedLineBreak, newRevisionId, pasteOutsideDeletion, typeOutsideDeletion } from './prosemirror/revision-edit';
import { collectRevisions } from './revisions';

const { insertion, deletion } = docsSchema.marks;
const ADA = { revisionId: '1', author: 'Ada', date: '2024-01-01T00:00:00Z' };
const BO = { revisionId: '2', author: 'Bo', date: null };

const counter = () => { let n = 0; return () => `f${++n}`; };
const text = (s: string, ...marks: ReturnType<typeof insertion.create>[]) => docsSchema.text(s, marks);
const paragraph = (...children: ReturnType<typeof text>[]) => docsSchema.nodes.paragraph.create(null, children);
const docOf = (...children: ReturnType<typeof text>[]) => docsSchema.node('doc', null, [paragraph(...children)]);
const stateOf = (doc = docOf(text('keep '), text('gone away', deletion.create(BO)), text(' new', insertion.create(ADA)))) =>
  EditorState.create({ doc, plugins: createPlugins(docsSchema) });

const markIds = (doc: ReturnType<typeof docOf>, kind: 'insertion' | 'deletion') => {
  const out: string[] = [];
  doc.descendants((n) => {
    for (const m of n.marks) if (m.type.name === kind) out.push(String(m.attrs.revisionId));
  });
  return out;
};

describe('pasting tracked HTML', () => {
  // The text style rule matches every `span`; a rule of the same priority listed after it never sees the pasted change
  // (the marks of copied tracked text were lost in the browser before the rules had a priority of their own).
  const rulesOf = (name: string) => docsSchema.marks[name].spec.parseDOM ?? [];
  const textStyleRule = rulesOf('textStyle').find((rule) => rule.tag === 'span')!;

  it.each(['insertion', 'deletion', 'formatChange'])('parses a %s span before the plain span rule of the text style', (name) => {
    expect(textStyleRule).toBeDefined();
    const [rule] = rulesOf(name);
    expect(rule.priority ?? 50).toBeGreaterThan(textStyleRule.priority ?? 50);
  });
});

describe('freshRevisionIds', () => {
  const sliceOf = (...children: ReturnType<typeof text>[]) => new Slice(Fragment.from(paragraph(...children)), 1, 1);

  it('gives each distinct change a new id, keeps runs of one change together, and keeps author and date', () => {
    const slice = sliceOf(text('a', insertion.create(ADA)), text('b', insertion.create(ADA), docsSchema.marks.bold.create()), text('c', insertion.create({ ...ADA, revisionId: '5' })), text('d', deletion.create(BO)));
    let n = 0;
    const out = freshRevisionIds(slice, () => `f${++n}`);
    const kids: ReturnType<typeof text>[] = [];
    out.content.firstChild!.forEach((c) => kids.push(c as never));
    const ids = kids.map((c) => c.marks.find((m) => m.type.name === 'insertion' || m.type.name === 'deletion')!.attrs);
    expect(ids.map((a) => a.revisionId)).toEqual(['f1', 'f1', 'f2', 'f3']);
    expect(ids[0]).toMatchObject({ author: 'Ada', date: '2024-01-01T00:00:00Z' });
    expect(ids[3]).toMatchObject({ author: 'Bo', date: null });
    // Other marks stay, the source slice is untouched, the open depth is kept.
    expect(kids[1].marks.map((m) => m.type.name).sort()).toEqual(['bold', 'insertion']);
    expect(slice.content.firstChild!.firstChild!.marks[0].attrs.revisionId).toBe('1');
    expect(out.openStart).toBe(1);
  });

  it('treats an insertion and a deletion that share an id as two changes, and leaves plain text alone', () => {
    const plain = text('plain');
    const slice = sliceOf(plain, text('x', insertion.create({ ...ADA, revisionId: '9' })), text('y', deletion.create({ ...BO, revisionId: '9' })));
    const out = freshRevisionIds(slice);
    expect(out.content.firstChild!.firstChild).toBe(plain);
    const [i, d] = [1, 2].map((k) => out.content.firstChild!.child(k).marks[0].attrs.revisionId);
    expect(i).not.toBe(d);
    expect(i).not.toBe('9');
  });

  it('reaches tracked text nested in lists and tables', () => {
    const li = docsSchema.nodes.list_item.create(null, paragraph(text('n', insertion.create(ADA))));
    const list = docsSchema.nodes.bullet_list.create(null, li);
    const out = freshRevisionIds(new Slice(Fragment.from(list), 0, 0), () => 'fresh');
    expect(markIds(docsSchema.node('doc', null, [out.content.firstChild!]) as never, 'insertion')).toEqual(['fresh']);
  });

  it('gives a pasted move one new name for both ends, and a pasted formatting change an id of its own', () => {
    const sliceMove = sliceOf(
      text('x', deletion.create({ ...BO, moveId: 'mv' })),
      text('y', insertion.create({ ...ADA, revisionId: '7', moveId: 'mv' })),
      text('z', insertion.create({ ...ADA, revisionId: '8', moveId: 'other' })),
      text('w', docsSchema.marks.formatChange.create({ revisionId: '4', author: 'Di', previous: { bold: true } }))
    );
    let n = 0;
    const out = freshRevisionIds(sliceMove, () => `f${++n}`);
    const kids: ReturnType<typeof text>[] = [];
    out.content.firstChild!.forEach((c) => kids.push(c as never));
    const attrs = kids.map((c) => c.marks[0].attrs);
    expect(attrs[0].moveId).toBe(attrs[1].moveId);
    expect(attrs[0].moveId).not.toBe('mv');
    expect(attrs[2].moveId).not.toBe(attrs[0].moveId);
    expect(attrs.slice(0, 3).map((a) => a.revisionId)).toHaveLength(3);
    expect(new Set(attrs.map((a) => a.revisionId)).size).toBe(4);
    expect(attrs[3]).toMatchObject({ author: 'Di', previous: { bold: true } });
    expect(attrs[3].revisionId).not.toBe('4');
    // No move name on a change that had none.
    expect(freshRevisionIds(sliceOf(text('p', insertion.create(ADA)))).content.firstChild!.firstChild!.marks[0].attrs.moveId).toBeNull();
  });

  it('renews the change records of paragraphs and table rows, sharing the new id with text of the same change and kind', () => {
    const rec = (id: string) => ({ id, author: 'Ada' });
    const marked = docsSchema.nodes.paragraph.create(
      { revisionInsertion: rec('7'), revisionDeletion: rec('8'), revisionFormat: rec('9') },
      [text('x', insertion.create({ ...ADA, revisionId: '7' }))]
    );
    const plain = docsSchema.nodes.paragraph.create(null, [text('y')]);
    const row = docsSchema.nodes.table_row.create({ revisionDeletion: rec('8') }, [docsSchema.nodes.table_cell.create(null, [plain])]);
    let n = 0;
    const out = freshRevisionIds(new Slice(Fragment.from([marked, plain, docsSchema.nodes.table.create(null, row)]), 0, 0), () => `f${++n}`);
    const [m, pl, tbl] = [out.content.child(0), out.content.child(1), out.content.child(2)];
    expect(m.attrs.revisionInsertion).toEqual({ id: 'f1', author: 'Ada' });
    expect(m.firstChild!.marks[0].attrs.revisionId).toBe('f1');
    expect(m.attrs.revisionDeletion.id).not.toBe('8');
    expect(m.attrs.revisionFormat.id).not.toBe('9');
    expect(pl.attrs.revisionInsertion).toBeNull();
    // The same source deletion on the paragraph and on the row is one change: one new id.
    expect(tbl.firstChild!.attrs.revisionDeletion.id).toBe(m.attrs.revisionDeletion.id);
    expect(marked.attrs.revisionInsertion.id).toBe('7');
  });

  it('renews a move name when only one end of the move is in the slice', () => {
    const out = freshRevisionIds(sliceOf(text('x', deletion.create({ ...BO, moveId: 'mv' }))), () => 'f1');
    const attrs = out.content.firstChild!.firstChild!.marks[0].attrs;
    expect(attrs.moveId).toBe('f1');
    expect(attrs.revisionId).toBe('f1');
  });

  it('renews a record on a paragraph whose id is a number (as another client can write it)', () => {
    const para = docsSchema.nodes.paragraph.create({ revisionInsertion: { id: 7, author: 'Ada' } }, [text('x')]);
    const out = freshRevisionIds(new Slice(Fragment.from(para), 0, 0), () => 'f1');
    expect(out.content.firstChild!.attrs.revisionInsertion).toEqual({ id: 'f1', author: 'Ada' });
    expect(para.attrs.revisionInsertion.id).toBe(7);
  });

  it('a deletion made on top of an insertion follows that insertion\'s new id when both are in the slice, and loses the link when not', () => {
    const deleted = { id: '8', author: 'Bo', onInsertion: '7' };
    const both = freshRevisionIds(new Slice(Fragment.from([
      docsSchema.nodes.paragraph.create({ revisionInsertion: { id: '7', author: 'Ada' } }, [text('x')]),
      docsSchema.nodes.paragraph.create({ revisionInsertion: { id: '7', author: 'Ada' }, revisionDeletion: deleted }, [docsSchema.text('y', [docsSchema.marks.insertion.create({ revisionId: '7', author: 'Ada' })])]),
    ]), 0, 0), counter());
    const [one, two] = [both.content.child(0), both.content.child(1)];
    expect(two.attrs.revisionDeletion.onInsertion).toBe(one.attrs.revisionInsertion.id);
    expect(two.attrs.revisionDeletion.id).not.toBe('8');
    const alone = freshRevisionIds(new Slice(Fragment.from(docsSchema.nodes.paragraph.create({ revisionDeletion: deleted }, [text('x')])), 0, 0), counter());
    expect(alone.content.firstChild!.attrs.revisionDeletion).toEqual({ id: 'f1', author: 'Bo' });
    expect(deleted.onInsertion).toBe('7');
  });

  it('makes ids that differ from call to call', () => {
    expect(newRevisionId()).not.toBe(newRevisionId());
  });

  it('gives pasted tracked text change ids of its own (distinct from the copied change)', () => {
    const state = stateOf(docOf(text('A '), text('kept', insertion.create(ADA)), text(' B ')));
    // Copy the inserted run, paste it at the end through the plugin's transformPasted.
    const run = state.doc.slice(3, 7);
    const plugin = state.plugins.find((p) => p.props.transformPasted)!;
    const pasted = plugin.props.transformPasted!.call(plugin, run, undefined as never, false);
    const end = state.doc.content.size - 1;
    const next = state.apply(state.tr.replaceRange(end, end, pasted));
    const ids = markIds(next.doc, 'insertion');
    expect(ids).toHaveLength(2);
    expect(new Set(ids).size).toBe(2);
    const changes = collectRevisions(next.doc);
    expect(changes.map((c) => c.id).sort()).toEqual([...ids].sort());
    expect(changes.every((c) => c.author === 'Ada')).toBe(true);
  });
});

describe('typing inside a deletion', () => {
  const at = (state: EditorState, pos: number) => state.apply(state.tr.setSelection(TextSelection.create(state.doc, pos)));

  it('is live text: the text typed in the middle of a deletion does not carry it', () => {
    const state = at(stateOf(), 1 + 5 + 3); // "gon|e away"
    const tr = typeOutsideDeletion(state, state.selection.from, state.selection.to, 'XY')!;
    expect(tr).not.toBeNull();
    const next = state.apply(tr);
    const kids: { text: string; marks: string[] }[] = [];
    next.doc.firstChild!.forEach((c) => kids.push({ text: c.text!, marks: c.marks.map((m) => m.type.name) }));
    expect(kids).toEqual([
      { text: 'keep ', marks: [] },
      { text: 'gon', marks: ['deletion'] },
      { text: 'XY', marks: [] },
      { text: 'e away', marks: ['deletion'] },
      { text: ' new', marks: ['insertion'] },
    ]);
    // The next typed character does not pick the deletion up again.
    expect(next.storedMarks?.some((m) => m.type.name === 'deletion') ?? false).toBe(false);
  });

  it('is tagged as ordinary input, like the default text input', () => {
    const state = at(stateOf(), 1 + 5 + 3);
    const tr = typeOutsideDeletion(state, state.selection.from, state.selection.to, 'Q')!;
    expect(tr.getMeta('uiEvent')).toBe('input');
  });

  it('replaces a selection inside a deletion with live text', () => {
    const state = stateOf();
    const next = state.apply(typeOutsideDeletion(state, 7, 9, 'Z')!);
    expect(markIds(next.doc, 'deletion')).toHaveLength(2);
    expect(next.doc.textBetween(0, next.doc.content.size, '|', '|')).toContain('Z');
  });

  it('leaves the edges and plain text to the default insertion', () => {
    const state = stateOf();
    expect(typeOutsideDeletion(state, 1, 1, 'x')).toBeNull();
    expect(typeOutsideDeletion(state, 6, 6, 'x')).toBeNull(); // before the deletion
    expect(typeOutsideDeletion(state, 15, 15, 'x')).toBeNull(); // after the deletion, before the insertion
  });

  it('follows the stored marks over the marks around the caret', () => {
    const state = stateOf();
    // Stored marks carrying a deletion at a plain spot: the text is still live, and the stored marks lose the deletion.
    const stored = state.apply(state.tr.setSelection(TextSelection.create(state.doc, 3)).setStoredMarks([deletion.create(BO), docsSchema.marks.bold.create()]));
    const tr = typeOutsideDeletion(stored, 3, 3, 'q')!;
    expect(tr).not.toBeNull();
    const next = stored.apply(tr);
    expect(next.doc.nodeAt(3)!.marks.map((m) => m.type.name)).not.toContain('deletion');
    expect(next.storedMarks!.map((m) => m.type.name)).toEqual(['bold']);
    // Stored marks without it inside a deletion: nothing to do, the default insertion is already live text.
    const plain = state.apply(state.tr.setSelection(TextSelection.create(state.doc, 9)).setStoredMarks([]));
    expect(typeOutsideDeletion(plain, 9, 9, 'q')).toBeNull();
  });

  it('pastes plain text inside a deletion as live text, and leaves other spots alone', () => {
    const state = at(stateOf(), 1 + 5 + 3);
    const plain = new Slice(Fragment.from(text('PQ', deletion.create(BO))), 0, 0); // what the clipboard parser makes of plain text: the marks around the caret
    const next = state.apply(pasteOutsideDeletion(state, plain)!);
    const kids: { text: string; marks: string[] }[] = [];
    next.doc.firstChild!.forEach((c) => kids.push({ text: c.text!, marks: c.marks.map((m) => m.type.name) }));
    expect(kids.slice(0, 4)).toEqual([
      { text: 'keep ', marks: [] },
      { text: 'gon', marks: ['deletion'] },
      { text: 'PQ', marks: [] },
      { text: 'e away', marks: ['deletion'] },
    ]);
    expect(next.storedMarks?.some((m) => m.type.name === 'deletion') ?? false).toBe(false);
    const outside = at(stateOf(), 1);
    expect(pasteOutsideDeletion(outside, plain)).toBeNull();
  });

  it('is installed as a paste handler that leaves clipboard HTML alone', () => {
    const state = at(stateOf(), 9);
    const plugin = state.plugins.find((p) => p.props.handlePaste)!;
    let dispatched = 0;
    const view = { state, dispatch: () => dispatched++ } as never;
    const slice = new Slice(Fragment.from(text('PQ')), 0, 0);
    const clip = (html: string) => ({ clipboardData: { getData: (type: string) => (type === 'text/html' ? html : '') } }) as unknown as ClipboardEvent;
    expect(plugin.props.handlePaste!.call(plugin, view, clip('<b>x</b>'), slice)).toBe(false);
    expect(plugin.props.handlePaste!.call(plugin, view, clip(''), slice)).toBe(true);
    expect(dispatched).toBe(1);
  });

  it('keeps text typed inside an insertion as part of it', () => {
    const state = stateOf();
    expect(typeOutsideDeletion(state, 17, 17, 'x')).toBeNull();
    const typed = state.apply(state.tr.insertText('x', 17));
    expect(typed.doc.nodeAt(17)!.marks.map((m) => m.type.name)).toContain('insertion');
  });

  it('is installed in the editor plugins (handleTextInput)', () => {
    const state = at(stateOf(), 9);
    const plugin = state.plugins.find((p) => p.props.transformPasted)!;
    let dispatched: ReturnType<typeof state.tr.setMeta> | undefined;
    const view = { state, dispatch: (tr: typeof dispatched) => (dispatched = tr) } as never;
    expect(plugin.props.handleTextInput!.call(plugin, view, 9, 9, 'q', () => ({}) as never)).toBe(true);
    expect(dispatched).toBeDefined();
    const plain = at(stateOf(docOf(text('plain'))), 2);
    const view2 = { state: plain, dispatch: () => undefined } as never;
    expect(plugin.props.handleTextInput!.call(plugin, view2, 2, 2, 'q', () => ({}) as never)).toBe(false);
  });
});

describe('a line break typed inside tracked text', () => {
  const at = (state: EditorState, pos: number) => state.apply(state.tr.setSelection(TextSelection.create(state.doc, pos)));

  it('is a newline in the tracked text, not a hard_break node', () => {
    const state = at(stateOf(docOf(text('ab', insertion.create(ADA)))), 2);
    let tr;
    expect(insertTrackedLineBreak(state, (t) => (tr = t))).toBe(true);
    const next = state.apply(tr!);
    expect(next.doc.textContent).toBe('a\nb');
    let hardBreaks = 0;
    next.doc.descendants((n) => {
      if (n.type.name === 'hard_break') hardBreaks++;
    });
    expect(hardBreaks).toBe(0);
    expect(markIds(next.doc as never, 'insertion')).toEqual(['1']); // one text node: the break is inside the run
  });

  it('is also a newline in text that only has a formatting change (marks sync on text only)', () => {
    const change = docsSchema.marks.formatChange.create({ revisionId: '3', author: 'Cy', previous: { bold: true } });
    const state = at(stateOf(docOf(docsSchema.text('ab', [change]))), 2);
    let tr;
    expect(insertTrackedLineBreak(state, (t) => (tr = t))).toBe(true);
    const next = state.apply(tr!);
    expect(next.doc.textContent).toBe('a\nb');
    expect(next.doc.firstChild!.childCount).toBe(1);
  });

  it('inside a deletion the break is live; elsewhere the command passes', () => {
    const state = at(stateOf(), 9);
    let tr;
    expect(insertTrackedLineBreak(state, (t) => (tr = t))).toBe(true);
    const next = state.apply(tr!);
    let live = true;
    next.doc.descendants((n) => {
      if (n.isText && n.text!.includes('\n') && n.marks.length) live = false;
    });
    expect(live).toBe(true);
    expect(insertTrackedLineBreak(at(stateOf(docOf(text('plain'))), 2))).toBe(false);
    // A selection is replaced by the default break, not by this command.
    const tracked = stateOf(docOf(text('ab', insertion.create(ADA))));
    expect(insertTrackedLineBreak(tracked.apply(tracked.tr.setSelection(TextSelection.create(tracked.doc, 1, 2))))).toBe(false);
  });
});

describe('input the browser reports as a DOM change (IME composition) inside a deletion', () => {
  const composed = (state: EditorState, from: number, to: number, content: string, ...meta: [string, unknown][]) => {
    const tr = state.tr.replaceWith(from, to, text(content, deletion.create(BO))); // parsed from the deleted span
    meta.forEach(([k, v]) => tr.setMeta(k, v));
    return state.apply(tr);
  };
  const runs = (state: EditorState) => {
    const out: { text: string; marks: string[] }[] = [];
    state.doc.firstChild!.forEach((c) => out.push({ text: c.text!, marks: c.marks.map((m) => m.type.name) }));
    return out;
  };

  it('is live text: composed text takes no deletion, also beside the deletion and over earlier composed text', () => {
    const state = stateOf();
    // First update of a composition, strictly inside "gone away" (positions 6 to 15).
    const first = composed(state, 9, 9, 'ni', ['composition', 1]);
    expect(runs(first).slice(0, 4)).toEqual([
      { text: 'keep ', marks: [] },
      { text: 'gon', marks: ['deletion'] },
      { text: 'ni', marks: [] },
      { text: 'e away', marks: ['deletion'] },
    ]);
    // The next update replaces the composed text and is parsed from the deleted span again.
    const second = composed(first, 9, 11, '你', ['composition', 1]);
    expect(runs(second)[2]).toEqual({ text: '你', marks: [] });
    // Composition at the edge of the deletion.
    const edge = composed(state, 15, 15, 'x', ['composition', 2]);
    expect(runs(edge).find((r) => r.text === 'x')!.marks).toEqual([]);
    // The text typed through uiEvent input (spell-check replacement, Android) is covered too.
    const typed = composed(state, 9, 9, 'z', ['uiEvent', 'input']);
    expect(runs(typed)[2]).toEqual({ text: 'z', marks: [] });
  });

  it('leaves pastes, undo, collaboration and other changes with the marks they bring', () => {
    const state = stateOf();
    for (const meta of [[['paste', true]], [['history$', {}]], [['addToHistory', false]], []] as [string, unknown][][]) {
      const next = composed(state, 9, 9, 'kept', ...meta);
      expect(runs(next).find((r) => r.text.includes('kept'))!.marks).toEqual(['deletion']);
    }
    // Text without the mark, and a change that is not a replacement, are untouched.
    const plain = state.apply(state.tr.insertText('abc', 3).setMeta('composition', 3));
    expect(plain.doc.textBetween(0, plain.doc.content.size)).toContain('abc');
    const format = state.apply(state.tr.addMark(1, 4, docsSchema.marks.bold.create()).setMeta('composition', 4));
    expect(format.doc.nodeAt(1)!.marks.map((m) => m.type.name)).toEqual(['bold']);
  });

  it('is part of the same history event as the input (appended transaction)', () => {
    const state = stateOf();
    const res = state.applyTransaction(state.tr.replaceWith(9, 9, text('ni', deletion.create(BO))).setMeta('composition', 1));
    expect(res.transactions).toHaveLength(2);
    expect(res.transactions[1].getMeta('appendedTransaction')).toBe(res.transactions[0]);
  });
});

describe('the final text of a selection', () => {
  it('leaves deleted text out of the plain text put on the clipboard, and keeps other text', () => {
    const doc = docsSchema.node('doc', null, [paragraph(text('20'), text('24', deletion.create(BO)), text('25', insertion.create(ADA))), paragraph(text('next'))]);
    const slice = doc.slice(0, doc.content.size);
    expect(finalClipboardText(slice)).toBe('2025\n\nnext');
    expect(finalClipboardText(slice, ' ')).toBe('2025 next');
  });

  it('is installed as the clipboard text serializer, and the plain-text helpers skip deleted text', () => {
    const state = stateOf();
    const plugin = state.plugins.find((p) => p.props.clipboardTextSerializer)!;
    const slice = state.doc.slice(0, state.doc.content.size);
    expect((plugin.props.clipboardTextSerializer as (s: Slice) => string)(slice)).toBe('keep  new');
    expect(getPmPlainText(state.doc)).toBe('keep  new');
    expect(getPmPlainText(state.doc, true)).toBe('keep gone away new');
  });
});
