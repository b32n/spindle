import { timeEntryOf, type Cell, type CellFormat, type WorkbookImpl } from '@b32nio/spindle-sheets-core';

// What an entry into a cell with a data validation does in the editor (S18), as data: whether it is written, or the editor asks first (and what it asks), which buttons the question has and what each does, what a paste of
// text may write, and what is told when a rule was not checked. No DOM here (`DataValidationAlert.tsx` and the notice are the elements). Every call is safe: the checker never throws, and a workbook that has none gives `write`.
//
// What is judged: a typed entry (the cell editor, the formula bar), and the text of a paste from outside the grid (a table of cells). What is not, and is the same in Excel as far as is known (UNVERIFIED, no Excel was
// available): a fill by dragging the handle, a paste of cells copied inside the grid (they bring their content as it was), a cleared cell, a formula, an undo.

export type DvStyle = 'stop' | 'warning' | 'information';

/** What the editor asks: the style of the rule (its buttons), a title and a message, as text. */
export interface DvAsk {
  style: DvStyle;
  title: string;
  message: string;
}

export type DvDecision = { action: 'write'; told?: string } | { action: 'ask'; ask: DvAsk };

export type DvChoice = 'retry' | 'cancel' | 'yes' | 'no' | 'ok';

/** What a choice does to the entry: it is written, the editor stays on it to be changed, or it is given up. */
export type DvOutcome = 'commit' | 'keepEditing' | 'discard';

/** The buttons of the question of a style, in the order they are shown (the first has the focus): `stop` Retry and Cancel; `warning` Yes, No and Cancel; `information` OK and Cancel. */
export function dvChoices(style: DvStyle): Array<{ id: DvChoice; label: string }> {
  if (style === 'warning') return [{ id: 'no', label: 'No' }, { id: 'yes', label: 'Yes' }, { id: 'cancel', label: 'Cancel' }];
  if (style === 'information') return [{ id: 'ok', label: 'OK' }, { id: 'cancel', label: 'Cancel' }];
  return [{ id: 'retry', label: 'Retry' }, { id: 'cancel', label: 'Cancel' }];
}

/** What a choice of the question does. Escape is Cancel. */
export function dvOutcome(choice: DvChoice): DvOutcome {
  if (choice === 'yes' || choice === 'ok') return 'commit';
  if (choice === 'cancel') return 'discard';
  return 'keepEditing';
}

/** What is told of the rules that were not checked, as one text (`undefined` for nothing): a rule too big to run, or an operation with more cells than it has room to check. */
export function dvToldOf(status: { tooExpensive: number; overBudget: number }): string | undefined {
  if (status.tooExpensive > 0) return 'A data validation rule on this sheet is too large to check, so what was entered is not checked against it.';
  if (status.overBudget > 0) return 'There were too many cells or rules to check them all against the data validation of this sheet, so some entries were not checked.';
  return undefined;
}

/** Judge what is typed into a cell (`raw`: the text as typed): written as it is, or the editor asks. What the cell already holds is not judged again. Never throws. */
export function judgeTyped(workbook: WorkbookImpl, sheetId: string | undefined, row: number, col: number, raw: string): DvDecision {
  try {
    // (what is entered is what the cell holds: an edit that changed nothing, or a formula bar that lost the focus, is not judged again)
    const held = workbook.getCell(sheetId, row, col);
    if (held !== undefined && held.formula === undefined && held.value !== null && held.value !== undefined && String(held.value) === raw) return { action: 'write' };
    const checker = workbook.getDvChecker(sheetId);
    checker.begin();
    const verdict = checker.check(row, col, raw);
    if (!verdict.ok) return { action: 'ask', ask: { style: verdict.style, title: verdict.title, message: verdict.message } };
    const told = dvToldOf(checker.status);
    return told === undefined ? { action: 'write' } : { action: 'write', told };
  } catch {
    return { action: 'write' };
  }
}

/** What a paste of text may write: the cells whose entry is allowed (the others are not written), how many were left out, how many a warning or information rule would have asked about (written), and the text to tell. */
export interface PasteJudged<T> {
  allowed: T[];
  rejected: number;
  asked: number;
  notice: string | undefined;
}

/**
 * Judge the cells of a paste of text from outside the grid: an entry a `stop` rule rejects is not written; one that a `warning` or `information` rule would ask about is written (a paste cannot ask a question for each
 * of its cells) and counted; the rest are written. One operation of the checker for all the cells (its budgets are for the paste). Never throws: a workbook that cannot be judged writes every cell.
 */
export function judgePasted<T extends { row: number; col: number; raw: string }>(workbook: WorkbookImpl, sheetId: string | undefined, cells: readonly T[]): PasteJudged<T> {
  try {
    const checker = workbook.getDvChecker(sheetId);
    checker.begin();
    const allowed: T[] = [];
    let rejected = 0;
    let asked = 0;
    let first: string | undefined;
    for (const cell of cells) {
      const verdict = checker.check(cell.row, cell.col, cell.raw);
      if (verdict.ok) allowed.push(cell);
      else if (verdict.style === 'stop') {
        rejected++;
        first ??= verdict.message;
      } else {
        asked++;
        allowed.push(cell);
      }
    }
    const parts: string[] = [];
    if (rejected > 0) parts.push(`${rejected} ${rejected === 1 ? 'value was' : 'values were'} not pasted because ${rejected === 1 ? 'it does' : 'they do'} not match the data validation of the cells (${first as string})`);
    if (asked > 0) parts.push(`${asked} pasted ${asked === 1 ? 'value does' : 'values do'} not match the data validation of the cells (a paste does not ask about each one)`);
    const told = dvToldOf(checker.status);
    if (told !== undefined) parts.push(told);
    return { allowed, rejected, asked, notice: parts.length === 0 ? undefined : `${parts.join('. ')}.` };
  } catch {
    return { allowed: [...cells], rejected: 0, asked: 0, notice: undefined };
  }
}

/** The longest notice shown (characters): the message of a rule is the file's, and bounded, but the notice has more in it. */
export const MAX_NOTICE_CHARS = 600;

/**
 * Write a value chosen from a list into a cell. It is what the list holds, which a file wrote: it is entered as a typed entry is (a number is a number, a date is its serial), except that text that starts with `=` is
 * the text, never a formula (a list from a file must not make a cell calculate what the file chose).
 */
export function writePicked(workbook: Pick<WorkbookImpl, 'setCellValue'>, apply: (row: number, col: number, raw: string) => void, cell: { row: number; col: number }, text: string): void {
  if (text.startsWith('=')) workbook.setCellValue(undefined, cell.row, cell.col, text);
  else apply(cell.row, cell.col, text);
}

/**
 * The cell a typed time makes (`9:00`, `10:00 PM`, `10:00:30`): the day fraction as the value, as a typed date is its serial, with the pattern of what was typed unless the cell already shows a time (`shown`: its format); `null`
 * when the text is not a time. The format is given as `format` for the workbook to pool, as a typed date's is.
 */
export function timeCellOf(existing: Cell | undefined, shown: CellFormat | undefined, raw: string): (Partial<Cell> & { format?: CellFormat }) | null {
  const time = timeEntryOf(raw);
  if (time === null) return null;
  const cell: Partial<Cell> & { format?: CellFormat } = { ...existing, value: time.serial, formula: undefined, formulaAst: undefined };
  if (shown?.type !== 'time' && shown?.type !== 'datetime') {
    cell.formatId = undefined;
    cell.format = { type: 'time', timeFormat: time.timeFormat };
  }
  return cell;
}

/** The room a paste has: the cells of the sheet (`rowCount` rows, `colCount` columns). */
export interface PasteBounds {
  rowCount: number;
  colCount: number;
}

/** The cells a table of text covers from `target`, row by row, leaving out those outside the sheet. */
export function pasteCellsOf(rows: readonly (readonly string[])[], target: { row: number; col: number }, bounds: PasteBounds): Array<{ row: number; col: number; raw: string }> {
  const wanted: Array<{ row: number; col: number; raw: string }> = [];
  for (let rowOffset = 0; rowOffset < rows.length; rowOffset++) {
    for (let colOffset = 0; colOffset < rows[rowOffset].length; colOffset++) {
      const row = target.row + rowOffset;
      const col = target.col + colOffset;
      if (row < 0 || row >= bounds.rowCount || col < 0 || col >= bounds.colCount) continue;
      wanted.push({ row, col, raw: rows[rowOffset][colOffset] });
    }
  }
  return wanted;
}

/**
 * Paste a table of text from outside the grid at `target`: the cells the data validation allows are written (an empty text clears the cell, `=` starts a formula, a number is a number, the rest is text), in one batch;
 * the others are not. Returns what is told of it (`undefined` for nothing).
 */
export function pasteTextRows(workbook: WorkbookImpl, rows: readonly (readonly string[])[], target: { row: number; col: number }, bounds: PasteBounds): string | undefined {
  const judged = judgePasted(workbook, undefined, pasteCellsOf(rows, target, bounds));
  workbook.batch(() => {
    for (const { row, col, raw } of judged.allowed) {
      if (raw === '') {
        workbook.setCellValue(undefined, row, col, null);
      } else if (raw.startsWith('=')) {
        workbook.setFormula(undefined, row, col, raw);
      } else {
        const numValue = Number(raw);
        workbook.setCellValue(undefined, row, col, raw.trim() !== '' && !isNaN(numValue) && isFinite(numValue) ? numValue : raw);
      }
    }
  });
  return judged.notice;
}
