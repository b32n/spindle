import { WorkbookImpl } from '@b32nio/spindle-sheets-core';
import { MAX_NAME_ROWS, emptyForm, focusGridCanvas, formOf, nameBoxLabel, nameRows, referenceForSelection, removeName, rowMatches, saveName, selectionReference, visibleRows } from './nameManager';

function book() {
  const wb = new WorkbookImpl('b', 'B');
  const s1 = wb.activeSheetId;
  const s2 = wb.addSheet('My Data').id;
  return { wb, s1, s2 };
}
const block = (r1: number, c1: number, r2 = r1, c2 = c1) => ({ startRow: r1, startCol: c1, endRow: r2, endCol: c2 });

describe('nameRows', () => {
  it('lists every name but the hidden ones, with the scope label, the text, the comment and whether it is calculated', () => {
    const { wb, s1, s2 } = book();
    wb.addDefinedName({ name: 'Total', refersTo: 'Sheet1!$A$1', comment: 'sum' });
    wb.addDefinedName({ name: 'Quiet', refersTo: '1', hidden: true });
    wb.addDefinedName({ name: 'Local', refersTo: "'My Data'!$B$2", scope: s2 });
    wb.setPrintArea(s1, 'Sheet1!$A$1:$B$2');
    wb.setData({ ...wb.getData(), names: [...(wb.getData().names ?? []), { name: 'Odd', refersTo: 'SUM(T[c])' }] });
    const rows = nameRows(wb);
    expect(rows.map((r) => [r.name, r.scopeLabel, r.refersTo, r.comment, r.evaluable, r.builtin])).toEqual([
      ['Odd', 'Workbook', 'SUM(T[c])', undefined, false, false],
      ['Total', 'Workbook', 'Sheet1!$A$1', 'sum', true, false],
      ['_xlnm.Print_Area', 'Sheet1', 'Sheet1!$A$1:$B$2', undefined, true, true],
      ['Local', 'My Data', "'My Data'!$B$2", undefined, true, false],
    ]);
    expect(new Set(rows.map((r) => r.key)).size).toBe(4);
    expect(rows[3].scopeId).toBe(s2);
    expect(rows[0].scopeId).toBeUndefined();
    // a scope that is no sheet (cannot happen through the model) still gets a label
    expect(nameRows(new WorkbookImpl('c', 'C'))).toEqual([]);
  });
});

describe('forms', () => {
  it('a new name starts on the workbook with the reference given; a row gives the form of its name', () => {
    expect(emptyForm()).toEqual({ name: '', scope: '', refersTo: '', comment: '' });
    expect(emptyForm('Sheet1!$A$1')).toEqual({ name: '', scope: '', refersTo: 'Sheet1!$A$1', comment: '' });
    const { wb, s2 } = book();
    wb.addDefinedName({ name: 'Local', refersTo: "'My Data'!$B$2", scope: s2, comment: 'c' });
    wb.addDefinedName({ name: 'Plain', refersTo: '1' });
    const [local, plain] = [nameRows(wb)[1], nameRows(wb)[0]];
    expect(formOf(local)).toEqual({ name: 'Local', scope: s2, refersTo: "'My Data'!$B$2", comment: 'c' });
    expect(formOf(plain)).toEqual({ name: 'Plain', scope: '', refersTo: '1', comment: '' });
  });
});

describe('saveName and removeName', () => {
  it('adds a name (in a scope, with a comment), edits one (name, definition, comment), keeps the name of a built-in, and deletes', () => {
    const { wb, s1, s2 } = book();
    expect(saveName(wb, { kind: 'add' }, { name: 'Total', scope: '', refersTo: 'Sheet1!$A$1', comment: '' })).toEqual({ ok: true, name: 'Total' });
    expect(saveName(wb, { kind: 'add' }, { name: 'Local', scope: s2, refersTo: '2', comment: 'note' })).toEqual({ ok: true, name: 'Local' });
    expect(wb.getDefinedName('Local', s2)?.comment).toBe('note');
    const row = nameRows(wb).find((r) => r.name === 'Total')!;
    expect(saveName(wb, { kind: 'edit', row }, { name: 'Sum_', scope: '', refersTo: 'Sheet1!$A$2', comment: 'edited' })).toEqual({ ok: true, name: 'Sum_' });
    expect(wb.getDefinedName('Sum_')).toMatchObject({ refersTo: 'Sheet1!$A$2', comment: 'edited' });
    expect(saveName(wb, { kind: 'edit', row: nameRows(wb).find((r) => r.name === 'Sum_')! }, { name: 'Sum_', scope: '', refersTo: 'Sheet1!$A$2', comment: '' })).toMatchObject({ ok: true });
    expect(wb.getDefinedName('Sum_')?.comment).toBeUndefined();
    wb.setPrintArea(s1, 'Sheet1!$A$1:$B$2');
    const print = nameRows(wb).find((r) => r.builtin)!;
    expect(saveName(wb, { kind: 'edit', row: print }, { name: 'Renamed', scope: s1, refersTo: 'Sheet1!$A$1:$C$3', comment: '' })).toEqual({ ok: true, name: '_xlnm.Print_Area' });
    expect(wb.getPrintArea(s1)).toBe('Sheet1!$A$1:$C$3');
    removeName(wb, nameRows(wb).find((r) => r.name === 'Local')!);
    expect(wb.getDefinedName('Local', s2)).toBeUndefined();
  });

  it('a refused save is a sentence and the field it is about, and changes nothing', () => {
    const { wb } = book();
    wb.addDefinedName({ name: 'One', refersTo: '1' });
    const add = (name: string, refersTo: string, scope = '') => saveName(wb, { kind: 'add' }, { name, scope, refersTo, comment: '' });
    expect(add('A1', '1')).toMatchObject({ ok: false, field: 'name', error: expect.stringMatching(/cell reference/) });
    expect(add('one', '1')).toMatchObject({ ok: false, field: 'name', error: expect.stringMatching(/already exists/) });
    expect(add('Two', '1+')).toMatchObject({ ok: false, field: 'refersTo' });
    expect(add('Two', '1', 'no-such-sheet')).toMatchObject({ ok: false, field: 'scope' });
    expect(saveName(wb, { kind: 'edit', row: { ...nameRows(wb)[0], name: 'Gone' } }, { name: 'Gone', scope: '', refersTo: '1', comment: '' })).toMatchObject({ ok: false, field: 'name' });
    expect(wb.getDefinedNames().map((n) => n.name)).toEqual(['One']);
  });

  it('an error that is not a name error is not hidden', () => {
    const { wb } = book();
    const broken = Object.assign(Object.create(wb), { addDefinedName: () => { throw new TypeError('boom'); } });
    expect(() => saveName(broken, { kind: 'add' }, emptyForm('1'))).toThrow('boom');
  });
});

describe('references', () => {
  it('selectionReference: a cell, a range in any direction, the sheet quoted when it needs it, nothing without a block', () => {
    const { wb, s2 } = book();
    expect(selectionReference(wb, block(0, 0))).toBe('Sheet1!$A$1');
    expect(selectionReference(wb, block(4, 2, 1, 0))).toBe('Sheet1!$A$2:$C$5');
    expect(selectionReference(wb, block(0, 0, 1, 1), s2)).toBe("'My Data'!$A$1:$B$2");
    expect(selectionReference(wb, null)).toBeUndefined();
    expect(selectionReference(wb, undefined)).toBeUndefined();
  });

  it('referenceForSelection: the first block, else the active cell', () => {
    const { wb } = book();
    expect(referenceForSelection(wb, { ranges: [block(0, 0, 2, 1)], activeCell: { row: 5, col: 5 } })).toBe('Sheet1!$A$1:$B$3');
    expect(referenceForSelection(wb, { ranges: [], activeCell: { row: 5, col: 5 } })).toBe('Sheet1!$F$6');
  });

  it('nameBoxLabel: the name of exactly the selected block, else the fallback', () => {
    const { wb } = book();
    wb.addDefinedName({ name: 'Block', refersTo: 'Sheet1!$A$1:$B$2' });
    expect(nameBoxLabel(wb, block(0, 0, 1, 1), 'A1:B2')).toBe('Block');
    expect(nameBoxLabel(wb, block(0, 0), 'A1')).toBe('A1');
    expect(nameBoxLabel(wb, null, '')).toBe('');
  });
});

describe('a name kept as text', () => {
  it('can be renamed and commented without its definition being read again, and a changed definition is checked like any other', () => {
    const { wb, s1 } = book();
    wb.setData({ ...wb.getData(), names: [{ name: 'Rel', refersTo: 'Sheet1!A1' }, { name: 'Odd', refersTo: 'SUM(T[c])' }] });
    const rel = nameRows(wb).find((r) => r.name === 'Rel')!;
    expect(rel.evaluable).toBe(false);
    expect(saveName(wb, { kind: 'edit', row: rel }, { name: 'Moved', scope: '', refersTo: 'Sheet1!A1', comment: 'kept' })).toEqual({ ok: true, name: 'Moved' });
    expect(wb.getDefinedName('Moved')).toMatchObject({ refersTo: 'Sheet1!A1', comment: 'kept', evaluable: false });
    // a new definition that is relative says why it is refused, and an absolute one makes the name a calculated one
    const again = nameRows(wb).find((r) => r.name === 'Moved')!;
    expect(saveName(wb, { kind: 'edit', row: again }, { name: 'Moved', scope: '', refersTo: 'Sheet1!B2', comment: '' })).toMatchObject({ ok: false, field: 'refersTo', error: expect.stringContaining('relative reference') });
    expect(saveName(wb, { kind: 'edit', row: again }, { name: 'Moved', scope: '', refersTo: 'Sheet1!$B$2', comment: '' })).toEqual({ ok: true, name: 'Moved' });
    expect(wb.getDefinedName('Moved')).toMatchObject({ refersTo: 'Sheet1!$B$2', evaluable: true });
    expect(s1).toBeDefined();
  });
});

describe('the rows shown', () => {
  const rows = (n: number) => Array.from({ length: n }, (_, i) => ({ key: `k${i}`, name: `Name_${i}`, scopeLabel: i % 2 ? 'Workbook' : 'Data', refersTo: `Sheet1!$A$${i + 1}`, comment: i === 3 ? 'The Rate' : undefined, evaluable: true, builtin: false }));

  it('rowMatches: every word of the filter, any case, in the name, definition, comment or scope; no words match all', () => {
    const [a, b, c, d] = rows(4);
    expect(rowMatches(a, '')).toBe(true);
    expect(rowMatches(a, '   ')).toBe(true);
    expect(rowMatches(b, 'name_1')).toBe(true);
    expect(rowMatches(b, 'NAME_2')).toBe(false);
    expect(rowMatches(c, '$a$3 data')).toBe(true);
    expect(rowMatches(c, 'workbook')).toBe(false);
    expect(rowMatches(d, 'rate')).toBe(true);
    expect(rowMatches(d, 'rate nothing')).toBe(false);
  });

  it('visibleRows: the first `limit` matches and the count of all of them; at most MAX_NAME_ROWS by default', () => {
    const all = rows(1000);
    const shown = visibleRows(all, '');
    expect(shown.rows).toHaveLength(MAX_NAME_ROWS);
    expect(shown.total).toBe(1000);
    expect(shown.rows[0]).toBe(all[0]);
    expect(visibleRows(all, 'name_99', 5)).toMatchObject({ total: 11, rows: [{ name: 'Name_99' }, { name: 'Name_990' }, { name: 'Name_991' }, { name: 'Name_992' }, { name: 'Name_993' }] });
    expect(visibleRows(all, 'zzz')).toEqual({ rows: [], total: 0 });
    expect(visibleRows([], '')).toEqual({ rows: [], total: 0 });
  });
});

describe('focusGridCanvas', () => {
  it('focuses the canvas below the root without scrolling, and does nothing without a root or a canvas', () => {
    const calls: unknown[] = [];
    const canvas = { focus: (o: unknown) => calls.push(o) };
    focusGridCanvas({ querySelector: (sel: string) => (sel === 'canvas' ? canvas : null) } as unknown as ParentNode);
    expect(calls).toEqual([{ preventScroll: true }]);
    focusGridCanvas({ querySelector: () => null } as unknown as ParentNode);
    focusGridCanvas(null);
    expect(calls).toHaveLength(1);
  });
});
