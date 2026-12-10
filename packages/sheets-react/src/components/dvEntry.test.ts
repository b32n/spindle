import { WorkbookImpl } from '@b32nio/spindle-sheets-core';
import type { DvRule, SheetImpl } from '@b32nio/spindle-sheets-core';
import { MAX_NOTICE_CHARS, dvChoices, dvOutcome, dvToldOf, judgePasted, judgeTyped, pasteCellsOf, pasteTextRows, timeCellOf, writePicked, type DvStyle } from './dvEntry';

function book(rules: Array<Partial<DvRule> & { type: DvRule['type'] }>, rows = 50): { wb: WorkbookImpl; sheet: SheetImpl } {
  const wb = new WorkbookImpl('b', 'B');
  const sheet = wb.getSheet() as SheetImpl;
  const [r1, r2, c] = [sheet.ensureRowId(0), sheet.ensureRowId(rows - 1), sheet.ensureColId(0)];
  wb.setDataValidations(
    sheet.id,
    rules.map((r, i) => ({ id: `v0000${i + 1}`, ranges: [{ startRowId: r1, startColId: c, endRowId: r2, endColId: c }], anchor: { rowId: r1, colId: c }, ...r }) as DvRule)
  );
  return { wb, sheet };
}
const whole = (extra: Partial<DvRule> = {}): Partial<DvRule> & { type: 'whole' } => ({ type: 'whole', operator: 'between', formula1: { text: '1', ast: { type: 'number', value: 1 } }, formula2: { text: '9', ast: { type: 'number', value: 9 } }, showErrorMessage: true, ...extra });

describe('the buttons of the question', () => {
  it.each([
    ['stop', ['retry', 'cancel']],
    ['warning', ['no', 'yes', 'cancel']],
    ['information', ['ok', 'cancel']],
  ] as Array<[DvStyle, string[]]>)('%s asks %j, the first being the safe one', (style, ids) => {
    expect(dvChoices(style).map((b) => b.id)).toEqual(ids);
    expect(dvChoices(style).every((b) => b.label.length > 0)).toBe(true);
  });

  it.each([
    ['yes', 'commit'],
    ['ok', 'commit'],
    ['no', 'keepEditing'],
    ['retry', 'keepEditing'],
    ['cancel', 'discard'],
  ] as const)('%s is %s', (choice, outcome) => {
    expect(dvOutcome(choice)).toBe(outcome);
  });
});

describe('what is told of rules that were not checked', () => {
  it('names a rule that is too large, or too many cells, and nothing for neither', () => {
    expect(dvToldOf({ tooExpensive: 1, overBudget: 0 })).toMatch(/too large/);
    expect(dvToldOf({ tooExpensive: 0, overBudget: 3 })).toMatch(/too many/);
    expect(dvToldOf({ tooExpensive: 1, overBudget: 3 })).toMatch(/too large/);
    expect(dvToldOf({ tooExpensive: 0, overBudget: 0 })).toBeUndefined();
    expect(MAX_NOTICE_CHARS).toBeGreaterThan(200);
  });
});

describe('a typed entry', () => {
  it('is written when no rule covers the cell or the rule allows it, and the editor asks, with the rule’s words and style, when it does not', () => {
    const { wb } = book([whole({ errorStyle: 'warning', errorTitle: 'Careful', error: 'Between 1 and 9.' })]);
    expect(judgeTyped(wb, undefined, 0, 0, '5')).toEqual({ action: 'write' });
    expect(judgeTyped(wb, undefined, 0, 0, '55')).toEqual({ action: 'ask', ask: { style: 'warning', title: 'Careful', message: 'Between 1 and 9.' } });
    expect(judgeTyped(wb, undefined, 0, 5, '55')).toEqual({ action: 'write' });
    expect(judgeTyped(new WorkbookImpl('n', 'N'), undefined, 0, 0, 'x')).toEqual({ action: 'write' });
  });

  it('is written without a question when the file does not show the error, and a cleared cell and a formula are never asked about', () => {
    const { wb } = book([whole({ showErrorMessage: undefined })]);
    expect(judgeTyped(wb, undefined, 0, 0, '55')).toEqual({ action: 'write' });
    const shown = book([whole()]).wb;
    expect(judgeTyped(shown, undefined, 0, 0, '')).toEqual({ action: 'write' });
    expect(judgeTyped(shown, undefined, 0, 0, '=99')).toEqual({ action: 'write' });
  });

  it('is written and tells when the rule is too large to check', () => {
    const { wb } = book([{ type: 'custom', formula1: { text: 'x', ast: { type: 'function', functionName: 'SUM', args: [{ type: 'function', functionName: 'SEQUENCE', args: [{ type: 'number', value: 2_000_000 }] }] } as never }, showErrorMessage: true }]);
    const decision = judgeTyped(wb, undefined, 0, 0, 'q');
    expect(decision).toMatchObject({ action: 'write' });
    expect((decision as { told?: string }).told).toMatch(/too large/);
  });

  it('is not judged again when it is what the cell already holds (an edit that changed nothing, a formula bar that lost the focus)', () => {
    const { wb } = book([whole()]);
    wb.setCellValue(undefined, 0, 0, 55);
    expect(judgeTyped(wb, undefined, 0, 0, '55')).toEqual({ action: 'write' });
    expect(judgeTyped(wb, undefined, 0, 0, '56')).toMatchObject({ action: 'ask' });
    wb.setCellValue(undefined, 1, 0, 'x');
    expect(judgeTyped(wb, undefined, 1, 0, 'x')).toEqual({ action: 'write' });
    wb.setFormula(undefined, 2, 0, '=55');
    expect(judgeTyped(wb, undefined, 2, 0, '55')).toMatchObject({ action: 'ask' });
  });

  it('is written when the workbook cannot be judged (a sheet that is not there is the active one, and nothing throws)', () => {
    const { wb } = book([whole()]);
    expect(judgeTyped(wb, 'no-such-sheet', 0, 0, '55')).toEqual({ action: 'write' });
  });
});

describe('a paste of text', () => {
  const cells = (values: string[]): Array<{ row: number; col: number; raw: string }> => values.map((raw, row) => ({ row, col: 0, raw }));

  it('writes the cells a stop rule allows, leaves out the others and says how many and why', () => {
    const { wb } = book([whole({ error: 'Use 1 to 9.' })]);
    const out = judgePasted(wb, undefined, cells(['1', '10', '5', 'x', '9']));
    expect(out.allowed.map((c) => c.raw)).toEqual(['1', '5', '9']);
    expect(out).toMatchObject({ rejected: 2, asked: 0 });
    expect(out.notice).toBe('2 values were not pasted because they do not match the data validation of the cells (Use 1 to 9.).');
    expect(judgePasted(wb, undefined, cells(['1', '10'])).notice).toMatch(/^1 value was not pasted because it does not match/);
  });

  it('writes the cells a warning or information rule would ask about, and counts them (a paste cannot ask for each one)', () => {
    const { wb } = book([whole({ errorStyle: 'information' })]);
    const out = judgePasted(wb, undefined, cells(['1', '10', '11']));
    expect(out.allowed).toHaveLength(3);
    expect(out).toMatchObject({ rejected: 0, asked: 2 });
    expect(out.notice).toBe('2 pasted values do not match the data validation of the cells (a paste does not ask about each one).');
    expect(judgePasted(wb, undefined, cells(['1', '10'])).notice).toBe('1 pasted value does not match the data validation of the cells (a paste does not ask about each one).');
  });

  it('says nothing when everything fits, and writes everything when no rule covers the cells', () => {
    const { wb } = book([whole()]);
    expect(judgePasted(wb, undefined, cells(['1', '2']))).toEqual({ allowed: cells(['1', '2']), rejected: 0, asked: 0, notice: undefined });
    expect(judgePasted(wb, undefined, [{ row: 0, col: 4, raw: 'zzz' }]).allowed).toHaveLength(1);
    expect(judgePasted(wb, undefined, [])).toEqual({ allowed: [], rejected: 0, asked: 0, notice: undefined });
  });

  it('tells when the operation was too big to judge every cell, and keeps what it could not judge', () => {
    const { wb } = book([{ type: 'custom', formula1: { text: 'x', ast: { type: 'function', functionName: 'SUM', args: [{ type: 'function', functionName: 'SEQUENCE', args: [{ type: 'number', value: 2_000_000 }] }] } as never }, showErrorMessage: true }]);
    const out = judgePasted(wb, undefined, cells(['a', 'b']));
    expect(out.allowed).toHaveLength(2);
    expect(out.notice).toMatch(/too large/);
  });

  it('writes every cell when the workbook cannot be judged', () => {
    const { wb } = book([whole()]);
    const broken = Object.assign(Object.create(wb), { getDvChecker: () => { throw new Error('x'); } }) as WorkbookImpl;
    expect(judgePasted(broken, undefined, cells(['99', '98'])).allowed).toHaveLength(2);
    expect(judgeTyped(broken, undefined, 0, 0, '99')).toEqual({ action: 'write' });
  });
});

describe('a value chosen from a list', () => {
  it('is entered as a typed entry, except that text starting with = is the text and never a formula', () => {
    const { wb } = book([]);
    const applied: Array<[number, number, string]> = [];
    const apply = (row: number, col: number, raw: string): void => void applied.push([row, col, raw]);
    writePicked(wb, apply, { row: 0, col: 0 }, 'Apple');
    writePicked(wb, apply, { row: 1, col: 0 }, '5');
    writePicked(wb, apply, { row: 2, col: 0 }, '=1+1');
    writePicked(wb, apply, { row: 3, col: 0 }, ' =1+1');
    expect(applied).toEqual([[0, 0, 'Apple'], [1, 0, '5'], [3, 0, ' =1+1']]);
    expect(wb.getCell(undefined, 2, 0)?.value).toBe('=1+1');
    expect(wb.getCell(undefined, 2, 0)?.formula).toBeUndefined();
  });
});

describe('a typed time', () => {
  it('makes a cell with the day fraction and the pattern of what was typed', () => {
    expect(timeCellOf(undefined, undefined, '9:00')).toEqual({ value: 0.375, formula: undefined, formulaAst: undefined, formatId: undefined, format: { type: 'time', timeFormat: 'HH:mm' } });
    expect(timeCellOf(undefined, undefined, '10:00 PM')?.format).toEqual({ type: 'time', timeFormat: 'h:mm AM/PM' });
    expect(timeCellOf(undefined, undefined, '10:00:30')?.value).toBe(36_030 / 86_400);
  });

  it('keeps the other content of the cell and the format of a cell that shows a time already, and drops its formula', () => {
    const held = { value: 'x', formula: '=1', formatId: 'f1', bold: true } as never;
    const keep = timeCellOf(held, { type: 'datetime', dateFormat: 'MM/DD/YYYY', timeFormat: 'HH:mm:ss' }, '17:00');
    expect(keep).toMatchObject({ value: 17 / 24, formula: undefined, formatId: 'f1', bold: true });
    expect(keep).not.toHaveProperty('format');
    expect(timeCellOf(held, { type: 'time', timeFormat: 'HH:mm:ss' }, '9:00')).not.toHaveProperty('format');
  });

  it('replaces the format of a cell that shows no time (and its pooled id, which would be kept over it)', () => {
    const held = { value: 1, formatId: 'f1' } as never;
    expect(timeCellOf(held, { type: 'number' }, '9:00')).toMatchObject({ formatId: undefined, format: { type: 'time', timeFormat: 'HH:mm' } });
  });

  it('is nothing for text that is not a time', () => {
    expect(timeCellOf(undefined, undefined, '25:00')).toBeNull();
    expect(timeCellOf(undefined, undefined, 'ten')).toBeNull();
  });
});

describe('the cells a paste of text covers', () => {
  const bounds = { rowCount: 3, colCount: 3 };
  it('are the cells of the table from the target, in rows, and the table may have rows of different lengths', () => {
    expect(pasteCellsOf([['a', 'b'], ['c']], { row: 1, col: 1 }, bounds)).toEqual([
      { row: 1, col: 1, raw: 'a' },
      { row: 1, col: 2, raw: 'b' },
      { row: 2, col: 1, raw: 'c' },
    ]);
  });

  it('leave out what is below or right of the sheet, and what is above or left of it', () => {
    expect(pasteCellsOf([['a', 'b'], ['c', 'd']], { row: 2, col: 2 }, bounds)).toEqual([{ row: 2, col: 2, raw: 'a' }]);
    expect(pasteCellsOf([['a', 'b'], ['c', 'd']], { row: -1, col: -1 }, bounds)).toEqual([{ row: 0, col: 0, raw: 'd' }]);
    expect(pasteCellsOf([], { row: 0, col: 0 }, bounds)).toEqual([]);
  });
});

describe('a paste of text', () => {
  const bounds = { rowCount: 50, colCount: 5 };
  it('writes an empty text as a cleared cell, = as a formula, a number as a number and the rest as text, and tells nothing when there is no rule', () => {
    const { wb } = book([]);
    wb.setCellValue(undefined, 0, 0, 'old');
    const told = pasteTextRows(wb, [['', '=1+1', '7', ' ', 'x', '1e999']], { row: 0, col: 0 }, bounds);
    expect(told).toBeUndefined();
    expect(wb.getCell(undefined, 0, 0)?.value ?? null).toBeNull();
    expect(wb.getCell(undefined, 0, 1)?.formula).toBe('=1+1');
    expect(wb.getCell(undefined, 0, 2)?.value).toBe(7);
    expect(wb.getCell(undefined, 0, 3)?.value).toBe(' ');
    expect(wb.getCell(undefined, 0, 4)?.value).toBe('x');
  });

  it('writes only what the validation allows, in one batch, and tells what it left out; an infinite number stays text', () => {
    const { wb } = book([whole()]);
    const told = pasteTextRows(wb, [['5'], ['99'], ['abc'], ['3']], { row: 0, col: 0 }, bounds);
    expect(told).toMatch(/2 values were not pasted/);
    expect(wb.getCell(undefined, 0, 0)?.value).toBe(5);
    expect(wb.getCell(undefined, 1, 0)).toBeUndefined();
    expect(wb.getCell(undefined, 2, 0)).toBeUndefined();
    expect(wb.getCell(undefined, 3, 0)?.value).toBe(3);
    const { wb: plain } = book([]);
    pasteTextRows(plain, [['1e999']], { row: 0, col: 0 }, bounds);
    expect(plain.getCell(undefined, 0, 0)?.value).toBe('1e999');
  });
});

describe('a text length rule on a typed time', () => {
  const length = (operator: 'equal' | 'lessThan', n: number): Partial<DvRule> & { type: 'textLength' } => ({ type: 'textLength', operator, formula1: { text: String(n), ast: { type: 'number', value: n } }, showErrorMessage: true });

  it('counts the characters of the number the cell will hold (0.4166666666666667, 18), as it does for a typed date, not the five of the text', () => {
    expect(String(timeCellOf(undefined, undefined, '10:00')?.value)).toBe('0.4166666666666667');
    expect(judgeTyped(book([length('equal', 18)]).wb, undefined, 0, 0, '10:00')).toEqual({ action: 'write' });
    expect(judgeTyped(book([length('equal', 5)]).wb, undefined, 0, 0, '10:00').action).toBe('ask');
    // (a text that is not a time counts its own characters)
    expect(judgeTyped(book([length('equal', 5)]).wb, undefined, 0, 0, 'abcde')).toEqual({ action: 'write' });
  });
});
