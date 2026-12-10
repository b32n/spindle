import { cfFormulasOf, type CfRule } from './conditional-format';
import { renderStableAst, type StableFormulaNode } from './formula-parser/stable-ast';
import type { SheetImpl } from './sheet';
import { everyKind, formula, region } from './test-support/cf-fixtures';
import { WorkbookImpl } from './workbook';

// Conditional format rules are places on the sheet: their ranges are stable ids resolved when read (an insert, a delete, an undo, a sort move them with their cells), and the trees of their formulas follow the
// lines and sheets they name as the formulas of cells do.

function workbook(): { wb: WorkbookImpl; sheet: SheetImpl } {
  const wb = new WorkbookImpl('wb', 'WB');
  return { wb, sheet: wb.getSheet() as SheetImpl };
}
const edit = (wb: WorkbookImpl, run: () => void): void => {
  wb.recordHistory();
  run();
};
const places = (sheet: SheetImpl): number[][][] => sheet.getConditionalFormats().map((r) => r.ranges.map((x) => [x.startRow, x.startCol, x.endRow, x.endCol]));
const text = (wb: WorkbookImpl, sheet: SheetImpl, rule: CfRule, i = 0): string => {
  const ast = cfFormulasOf(rule)[i].ast as StableFormulaNode;
  return renderStableAst(ast, wb._sheetResolver(), sheet);
};
/** The formula text of the first rule of the sheet, now. */
const firstText = (wb: WorkbookImpl, sheet: SheetImpl, i = 0): string => text(wb, sheet, sheet.getCfRules()[0], i);

describe('the rules of a sheet', () => {
  it('are set whole by the workbook, rebuilt (what is not a rule is left out), and cleared by an empty list', () => {
    const { wb, sheet } = workbook();
    const seen: unknown[] = [];
    wb.on('workbookChange', (e: unknown) => seen.push(e));
    const rules = everyKind(wb, sheet);
    expect(wb.setConditionalFormats(sheet.id, [...rules, { junk: true } as unknown as CfRule])).toBe(rules.length);
    expect(sheet.getCfRules()).toEqual(rules);
    expect(sheet.getCfRules()).not.toBe(rules);
    expect(seen).toContainEqual({ type: 'workbookChange', payload: { action: 'conditionalFormats', sheetId: sheet.id } });
    expect(wb.getData().sheets[0].config.cfRules).toEqual(rules);
    expect(wb.setConditionalFormats(sheet.id, [])).toBe(0);
    expect(sheet.getCfRules()).toEqual([]);
    expect(wb.getData().sheets[0].config.cfRules).toBeUndefined();
    expect(wb.setConditionalFormats('no-such-sheet', rules)).toBe(0);
    expect(wb.setConditionalFormats(sheet.id, undefined)).toBe(0);
  });

  it('are not an edit of the document: no history step, and an undo of an edit made after keeps them', () => {
    const { wb, sheet } = workbook();
    wb.setCellValue(undefined, 0, 0, 1);
    const undoable = wb.canUndo();
    wb.setConditionalFormats(sheet.id, everyKind(wb, sheet).slice(0, 2));
    expect(wb.canUndo()).toBe(undoable);
    edit(wb, () => sheet.insertRows(5, 1));
    expect(wb.undo()).toBe(true);
    // (the sheet the undo made is a new one: the rules are in the snapshot of the edit, which was taken after they were set)
    expect((wb.getSheet() as SheetImpl).getCfRules()).toHaveLength(2);
    expect(wb.getCell(undefined, 0, 0)?.value).toBe(1);
  });

  it('are given where they are now once, and again only when the lines, the heirs or the rules changed (the version says so)', () => {
    const { wb, sheet } = workbook();
    expect(sheet.getConditionalFormats()).toEqual([]);
    const version0 = sheet.getCfVersion();
    sheet.setConditionalFormats(everyKind(wb, sheet).slice(0, 3));
    const first = sheet.getConditionalFormats();
    expect(first).toHaveLength(3);
    expect(sheet.getConditionalFormats()).toBe(first);
    expect(sheet.getCfVersion()).not.toBe(version0);
    // a cell edit is neither
    const version1 = sheet.getCfVersion();
    wb.setCellValue(undefined, 3, 3, 'x');
    expect(sheet.getCfVersion()).toBe(version1);
    expect(sheet.getConditionalFormats()).toBe(first);
    // (nor is the look of the sheet: a width, a height, a freeze; what a rule's ranges are read from is the order of the lines)
    sheet.setColWidth(2, 140);
    sheet.setRowHeight(2, 40);
    expect(sheet.getCfVersion()).toBe(version1);
    expect(sheet.getConditionalFormats()).toBe(first);
    edit(wb, () => sheet.insertRows(0, 1));
    expect(sheet.getCfVersion()).not.toBe(version1);
    expect(sheet.getConditionalFormats()).not.toBe(first);
    expect(sheet.getConditionalFormats()).toHaveLength(3);
    const again = sheet.getConditionalFormats();
    const version2 = sheet.getCfVersion();
    edit(wb, () => sheet.deleteCols(5, 1));
    expect(sheet.getCfVersion()).not.toBe(version2);
    const version3 = sheet.getCfVersion();
    edit(wb, () => sheet.insertCols(5, 1));
    expect(sheet.getCfVersion()).not.toBe(version3);
    edit(wb, () => sheet.deleteRows(9, 1));
    expect(sheet.getCfVersion()).not.toBe(version3);
    const rules = sheet.getCfRules();
    sheet.setConditionalFormats(rules.slice(1));
    expect(sheet.getConditionalFormats()).not.toBe(again);
  });
});

describe('where the ranges are after an edit of the lines', () => {
  function set(): { wb: WorkbookImpl; sheet: SheetImpl } {
    const { wb, sheet } = workbook();
    // A3:B6 (rows 2 to 5, columns 0 and 1) and D1 (row 0, column 3)
    const rule = everyKind(wb, sheet, [region(sheet, 2, 0, 5, 1), region(sheet, 0, 3, 0, 3)])[4];
    sheet.setConditionalFormats([rule]);
    return { wb, sheet };
  }

  it('an insert before moves them, an insert inside makes them longer, an insert after leaves them', () => {
    const { wb, sheet } = set();
    expect(places(sheet)).toEqual([[[2, 0, 5, 1], [0, 3, 0, 3]]]);
    edit(wb, () => sheet.insertRows(0, 2));
    expect(places(sheet)).toEqual([[[4, 0, 7, 1], [2, 3, 2, 3]]]);
    edit(wb, () => sheet.insertRows(6, 1));
    expect(places(sheet)).toEqual([[[4, 0, 8, 1], [2, 3, 2, 3]]]);
    edit(wb, () => sheet.insertRows(20, 5));
    expect(places(sheet)).toEqual([[[4, 0, 8, 1], [2, 3, 2, 3]]]);
    edit(wb, () => sheet.insertCols(1, 1));
    expect(places(sheet)).toEqual([[[4, 0, 8, 2], [2, 4, 2, 4]]]);
    // an insert at the first row of a range moves it (the row that was there is below the new ones), one past its last row leaves it
    edit(wb, () => sheet.insertRows(4, 1));
    expect(places(sheet)[0][0]).toEqual([5, 0, 9, 2]);
    edit(wb, () => sheet.insertRows(10, 1));
    expect(places(sheet)[0][0]).toEqual([5, 0, 9, 2]);
  });

  it('a delete before moves them back, a delete inside makes them shorter, a delete of an edge moves the edge to what is next to it', () => {
    const { wb, sheet } = set();
    edit(wb, () => sheet.deleteRows(2, 1));
    // the first row of A3:B6 was deleted: it starts at what was the row after it, which is now row 3 (index 2)
    expect(places(sheet)).toEqual([[[2, 0, 4, 1], [0, 3, 0, 3]]]);
    edit(wb, () => sheet.deleteRows(4, 1));
    expect(places(sheet)[0][0]).toEqual([2, 0, 3, 1]);
    edit(wb, () => sheet.deleteRows(0, 1));
    expect(places(sheet)).toEqual([[[1, 0, 2, 1]]]);
    edit(wb, () => sheet.deleteCols(0, 1));
    expect(places(sheet)).toEqual([[[1, 0, 2, 0]]]);
  });

  it('a delete of every row of a range takes the range (the rule has none of it left), and an undo brings it back, a redo takes it again', () => {
    const { wb, sheet } = set();
    edit(wb, () => sheet.deleteRows(2, 4));
    expect(places(sheet)).toEqual([[[0, 3, 0, 3]]]);
    edit(wb, () => sheet.deleteRows(0, 1));
    // (nothing is left of the rule: it is not given)
    expect(sheet.getConditionalFormats()).toEqual([]);
    expect(sheet.getCfRules()).toHaveLength(1);
    expect(wb.undo()).toBe(true);
    expect(places(wb.getSheet() as SheetImpl)).toEqual([[[0, 3, 0, 3]]]);
    expect(wb.undo()).toBe(true);
    expect(places(wb.getSheet() as SheetImpl)).toEqual([[[2, 0, 5, 1], [0, 3, 0, 3]]]);
    expect(wb.redo()).toBe(true);
    expect(places(wb.getSheet() as SheetImpl)).toEqual([[[0, 3, 0, 3]]]);
  });

  it('an insert between the lines of an edge that was deleted and what is next to it keeps the edge with the line it moved to', () => {
    const { wb, sheet } = set();
    edit(wb, () => sheet.deleteRows(2, 1));
    edit(wb, () => sheet.insertRows(2, 3));
    // the edge that was row 3 is now the row that was after it, below the three new rows
    expect(places(sheet)[0][0]).toEqual([5, 0, 7, 1]);
    edit(wb, () => sheet.deleteRows(7, 1));
    // the last row of the range was deleted: it ends at the row before it
    expect(places(sheet)[0][0]).toEqual([5, 0, 6, 1]);
  });

  it('a sort keeps a rule where it is: the ids at its corners are the ids now at those places', () => {
    const { wb, sheet } = workbook();
    [3, 1, 2, 5, 4].forEach((v, i) => wb.setCellValue(undefined, i, 0, v));
    sheet.setConditionalFormats([everyKind(wb, sheet, [region(sheet, 1, 0, 3, 0)])[4]]);
    expect(places(sheet)).toEqual([[[[1, 0, 3, 0]][0]]]);
    wb.recordHistory();
    wb.setSortOrder([{ column: 0, direction: 'asc' }]);
    wb.sortSheet();
    // (the first row is the header: the rows under it are sorted)
    expect([0, 1, 2, 3, 4].map((i) => wb.getCell(undefined, i, 0)?.value)).toEqual([3, 1, 2, 4, 5]);
    expect(places(sheet)).toEqual([[[[1, 0, 3, 0]][0]]]);
    // (a sort that moves none of the ids at the corners leaves the list as it was)
    const rules = sheet.getCfRules();
    wb.sortSheet();
    expect(sheet.getCfRules()).toBe(rules);
  });
});

describe('the formulas of a rule follow the lines and the sheets they name', () => {
  it('a reference moves with its cell on an insert, and its text is written for where the first range starts now', () => {
    const { wb, sheet } = workbook();
    const rule = everyKind(wb, sheet, [region(sheet, 1, 0, 9, 0)])[1] as CfRule;
    sheet.setConditionalFormats([rule]);
    expect(rule.kind === 'cellIs' && rule.formulas.map((f) => f.text)).toEqual(['B1', '$B$2+1']);
    expect([firstText(wb, sheet, 0), firstText(wb, sheet, 1)]).toEqual(['=B1', '=$B$2+1']);
    edit(wb, () => sheet.insertRows(0, 2));
    expect([firstText(wb, sheet, 0), firstText(wb, sheet, 1)]).toEqual(['=B3', '=$B$4+1']);
    edit(wb, () => sheet.insertCols(0, 1));
    expect(firstText(wb, sheet, 0)).toBe('=C3');
  });

  it('a range in a formula shrinks when rows inside it are deleted, and a delete of all of them leaves #REF!, on the sheet of the rule and on others', () => {
    const { wb, sheet } = workbook();
    const other = wb.addSheet('Other') as SheetImpl;
    const here = everyKind(wb, sheet, [region(sheet, 0, 0, 9, 0)])[2];
    const there = everyKind(wb, other, [region(other, 0, 0, 9, 0)])[2];
    sheet.setConditionalFormats([{ ...here, formula: formula(wb, sheet, 'SUM(B2:B6)>Other!C1') } as CfRule]);
    other.setConditionalFormats([{ ...there, formula: formula(wb, other, 'SUM(Sheet1!B2:B6)+SUM(B2:B6)') } as CfRule]);
    expect(firstText(wb, sheet)).toBe('=SUM(B2:B6)>Other!C1');
    edit(wb, () => sheet.deleteRows(3, 2));
    expect(firstText(wb, sheet)).toBe('=SUM(B2:B4)>Other!C1');
    // the rule of the other sheet names this sheet's rows with its own ids, and its own range (the same numbers on its own lines) is not touched
    expect(text(wb, other, other.getCfRules()[0])).toBe('=SUM(Sheet1!B2:B4)+SUM(B2:B6)');
    edit(wb, () => sheet.deleteRows(1, 3));
    expect(firstText(wb, sheet)).toBe('=SUM(#REF!)>Other!C1');
    expect(text(wb, other, other.getCfRules()[0])).toBe('=SUM(#REF!)+SUM(B2:B6)');
    edit(wb, () => other.deleteRows(1, 5));
    expect(text(wb, other, other.getCfRules()[0])).toBe('=SUM(#REF!)+SUM(#REF!)');
  });

  it('a rename of a sheet is followed by the formulas that name it, and a delete of a sheet shrinks a 3D span that ends at it', () => {
    const { wb, sheet } = workbook();
    wb.addSheet('Two');
    wb.addSheet('Three');
    const base = everyKind(wb, sheet, [region(sheet, 0, 0, 9, 0)])[2];
    sheet.setConditionalFormats([{ ...base, formula: formula(wb, sheet, 'SUM(Two:Three!A1)+Two!B2') } as CfRule]);
    expect(firstText(wb, sheet)).toBe('=SUM(Two:Three!A1)+Two!B2');
    wb.renameSheet(wb.getSheetIdByName('Two') as string, 'Deux');
    expect(firstText(wb, sheet)).toBe('=SUM(Deux:Three!A1)+Deux!B2');
    // the first sheet of the span is deleted: the span starts at the sheet after it
    const unchanged = sheet.getCfRules()[0];
    wb.deleteSheet(wb.getSheetIdByName('Deux') as string);
    expect(sheet.getCfRules()[0]).not.toBe(unchanged);
    expect(firstText(wb, sheet)).toContain('SUM(Three');
    // (a rule that names no sheet that changed is the same object)
    wb.renameSheet(wb.getSheetIdByName('Three') as string, 'Trois');
    expect(firstText(wb, sheet)).toContain('Trois');
    const kept = sheet.getCfRules()[0];
    wb.addSheet('Unrelated');
    wb.renameSheet(wb.getSheetIdByName('Unrelated') as string, 'Other');
    expect(sheet.getCfRules()[0]).toBe(kept);
  });

  it('the rules of a sheet go with it when the sheet is deleted', () => {
    const { wb, sheet } = workbook();
    const two = wb.addSheet('Two') as SheetImpl;
    two.setConditionalFormats(everyKind(wb, two).slice(0, 2));
    sheet.setConditionalFormats(everyKind(wb, sheet).slice(0, 1));
    wb.deleteSheet(two.id);
    expect(wb.getData().sheets.map((s) => s.config.cfRules?.length)).toEqual([1]);
  });

  it('a text-only formula is left as it is by every edit (it has no tree to follow)', () => {
    const { wb, sheet } = workbook();
    const base = everyKind(wb, sheet)[2];
    const rule = { ...base, formula: { text: 'FOO(A1' } } as CfRule;
    sheet.setConditionalFormats([rule]);
    const kept = sheet.getCfRules()[0];
    edit(wb, () => sheet.deleteRows(0, 2));
    wb.renameSheet(wb.getSheet().id, 'Renamed');
    expect(sheet.getCfRules()[0]).toBe(kept);
    expect(cfFormulasOf(kept)[0]).toEqual({ text: 'FOO(A1' });
  });
});

describe('a rule follows random edits of the lines, as the numbers of its corners do (a property, deterministic seeds)', () => {
  // a small generator, so the same operations are made on every run
  const lcg = (seed: number): (() => number) => {
    let x = seed;
    return () => {
      x = (Math.imul(x, 1_664_525) + 1_013_904_223) >>> 0;
      return x / 0x1_0000_0000;
    };
  };
  interface Box {
    r1: number;
    c1: number;
    r2: number;
    c2: number;
  }
  type Model = Box[][];

  /** A corner after `count` lines from `at` were deleted: a corner in them is the first line after them (a start) or the last one before them (an end). */
  const deleted = (v: number, at: number, count: number, isEnd: boolean): number => (v < at ? v : v >= at + count ? v - count : isEnd ? at - 1 : at);
  const inserted = (v: number, at: number, count: number): number => (v >= at ? v + count : v);
  const apply = (model: Model, op: { kind: string; at: number; count: number }): Model =>
    model.map((rule) =>
      rule.map((b) => {
        const rows = op.kind === 'insertRows' || op.kind === 'deleteRows';
        const [lo, hi] = rows ? [b.r1, b.r2] : [b.c1, b.c2];
        const [nlo, nhi] = op.kind.startsWith('insert') ? [inserted(lo, op.at, op.count), inserted(hi, op.at, op.count)] : [deleted(lo, op.at, op.count, false), deleted(hi, op.at, op.count, true)];
        return rows ? { ...b, r1: nlo, r2: nhi } : { ...b, c1: nlo, c2: nhi };
      })
    );
  const alive = (model: Model): number[][][] => model.map((rule) => rule.filter((b) => b.r2 >= b.r1 && b.c2 >= b.c1).map((b) => [b.r1, b.c1, b.r2, b.c2])).filter((rule) => rule.length > 0);

  const setup = (rnd: () => number): { wb: WorkbookImpl; model: Model; int: (n: number) => number } => {
    const int = (n: number): number => Math.floor(rnd() * n);
    const { wb, sheet } = workbook();
    const model: Model = Array.from({ length: 1 + int(3) }, () =>
      Array.from({ length: 1 + int(2) }, () => {
        const r1 = int(14);
        const c1 = int(6);
        return { r1, c1, r2: r1 + int(6), c2: c1 + int(4) };
      })
    );
    const base = everyKind(wb, sheet)[4];
    sheet.setConditionalFormats(model.map((boxes, i) => ({ ...base, id: `p${i}`, ranges: boxes.map((b) => region(sheet, b.r1, b.c1, b.r2, b.c2)) })));
    return { wb, model, int };
  };

  // Inserts, one delete, and inserts again (and undo and redo all through; after an undo of the delete another one may follow): where the corner of a range that a delete took away goes is the first of the lines that
  // were next to it that stays (`kept-heirs.ts`), which is the line at its place as long as no later delete takes those lines too, so the numbers of the corners are a model of it, exactly, for such sequences.
  it.each(Array.from({ length: 60 }, (_, i) => i + 1))('seed %i: after every insert, the one delete, undo and redo, the ranges are where the numbers say', (seed) => {
    const rnd = lcg(seed * 104_729);
    const { wb, model: first, int } = setup(rnd);
    let model = first;
    const past: Array<{ model: Model; deletes: boolean }> = [];
    const future: Array<{ model: Model; deletes: boolean }> = [];
    let deletes: boolean = false;
    for (let step = 0; step < 14; step++) {
      const pick = int(10);
      if (pick === 8 && past.length > 0) {
        expect(wb.undo()).toBe(true);
        future.push({ model, deletes });
        ({ model, deletes } = past.pop() as { model: Model; deletes: boolean });
      } else if (pick === 9 && future.length > 0) {
        expect(wb.redo()).toBe(true);
        past.push({ model, deletes });
        ({ model, deletes } = future.pop() as { model: Model; deletes: boolean });
      } else {
        const del: boolean = !deletes && int(3) === 0;
        const op = { kind: del ? ['deleteRows', 'deleteCols'][pick % 2] : ['insertRows', 'insertCols'][pick % 2], at: int(20), count: 1 + int(4) };
        wb.recordHistory();
        (wb.getSheet() as SheetImpl)[op.kind as 'insertRows'](op.at, op.count);
        past.push({ model, deletes });
        future.length = 0;
        model = apply(model, op);
        deletes = deletes || del;
      }
      expect(places(wb.getSheet() as SheetImpl)).toEqual(alive(model));
    }
  });

  // Any order of inserts, deletes, undos and redos: what the history holds is exact (an undo gives back the ranges the sheet had before, a redo the ranges it had after), and a range with no corner that was ever
  // deleted is where the numbers say.
  it.each(Array.from({ length: 60 }, (_, i) => i + 1))('seed %i: in any order of edits, undo and redo give back the ranges the sheet had', (seed) => {
    const rnd = lcg(seed * 7_919);
    const { wb, int } = setup(rnd);
    const states: number[][][][] = [places(wb.getSheet() as SheetImpl)];
    let at = 0;
    for (let step = 0; step < 16; step++) {
      const pick = int(10);
      if (pick === 8 && at > 0) {
        expect(wb.undo()).toBe(true);
        at--;
      } else if (pick === 9 && at < states.length - 1) {
        expect(wb.redo()).toBe(true);
        at++;
      } else {
        wb.recordHistory();
        (wb.getSheet() as SheetImpl)[['insertRows', 'deleteRows', 'insertCols', 'deleteCols'][pick % 4] as 'insertRows'](int(20), 1 + int(4));
        states.length = at + 1;
        states.push(places(wb.getSheet() as SheetImpl));
        at++;
      }
      expect(places(wb.getSheet() as SheetImpl)).toEqual(states[at]);
    }
  });

  it('an insert between the lines next to a deleted corner, then a delete of the first of them: the corner is on the next of those lines that stays (the heirs are the lines that were next to it when it was deleted)', () => {
    const { wb, sheet } = workbook();
    sheet.setConditionalFormats([everyKind(wb, sheet, [region(sheet, 2, 0, 9, 0)])[4]]);
    edit(wb, () => sheet.deleteRows(2, 1));
    // the corner is now on the row that came after it (index 2); a row is inserted after that row, and then that row is deleted
    expect(places(sheet)[0][0]).toEqual([2, 0, 8, 0]);
    edit(wb, () => sheet.insertRows(3, 1));
    edit(wb, () => sheet.deleteRows(2, 1));
    // (the row that was inserted is no heir: the corner is on the row after it)
    expect(places(wb.getSheet() as SheetImpl)[0][0]).toEqual([3, 0, 8, 0]);
  });
});
