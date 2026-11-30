// What the name manager does, as plain functions (no React, no DOM), so it is tested without either: the rows it lists, the form it fills, what saving
// and deleting do to the workbook, and the reference a new name starts with.

import { DefinedNameError, columnIndexToLabel, sheetPrefix } from '@b32nio/spindle-sheets-core';
import type { DefinedName, Range, WorkbookImpl } from '@b32nio/spindle-sheets-core';
import { isKeptBuiltinName } from '@b32nio/spindle-shared';

/** One line of the list. */
export interface NameRow {
  /** Unique in the list: the scope and the name. */
  key: string;
  name: string;
  /** The id of the sheet the name is local to; absent: the workbook's. */
  scopeId?: string;
  /** `Workbook`, or the name of the sheet. */
  scopeLabel: string;
  refersTo: string;
  comment?: string;
  /** False for a name the editor keeps as text only (it cannot calculate it). */
  evaluable: boolean;
  /** The print area and print titles of a sheet: shown, but their name stays. */
  builtin: boolean;
}

/** The names the list shows: every name but the hidden ones (as Excel's Name Manager does: they are kept in the file, not listed), in the workbook's order. */
export function nameRows(workbook: WorkbookImpl): NameRow[] {
  const rows: NameRow[] = [];
  for (const name of workbook.getDefinedNames()) {
    if (name.hidden) continue;
    rows.push(rowOf(workbook, name));
  }
  return rows;
}

function rowOf(workbook: WorkbookImpl, name: DefinedName): NameRow {
  const row: NameRow = {
    key: `${name.scope ?? ''}\u0000${name.name.toUpperCase()}`,
    name: name.name,
    scopeLabel: name.scope === undefined ? 'Workbook' : (workbook.sheets.get(name.scope) as { name: string }).name,
    refersTo: name.refersTo,
    evaluable: name.evaluable,
    builtin: isKeptBuiltinName(name.name),
  };
  if (name.scope !== undefined) row.scopeId = name.scope;
  if (name.comment !== undefined) row.comment = name.comment;
  return row;
}

/** What the form edits. `scope` is a sheet id, or `''` for the workbook. */
export interface NameForm {
  name: string;
  scope: string;
  refersTo: string;
  comment: string;
}

/** The form of a new name: the selection (as a reference) to refer to, and the workbook as the scope. */
export function emptyForm(refersTo = ''): NameForm {
  return { name: '', scope: '', refersTo, comment: '' };
}

export function formOf(row: NameRow): NameForm {
  return { name: row.name, scope: row.scopeId ?? '', refersTo: row.refersTo, comment: row.comment ?? '' };
}

/** The most rows the list shows at a time (a workbook holds up to 20,000 names: the list is narrowed with the filter, not put in the page whole). */
export const MAX_NAME_ROWS = 200;

/** Whether a row matches the filter: every word of it (any case) is in the name, what it refers to, the comment or the scope. No words match every row. */
export function rowMatches(row: NameRow, filter: string): boolean {
  const words = filter.toLowerCase().split(/\s+/).filter((w) => w !== '');
  if (words.length === 0) return true;
  const text = `${row.name}\u0000${row.refersTo}\u0000${row.comment ?? ''}\u0000${row.scopeLabel}`.toLowerCase();
  return words.every((w) => text.includes(w));
}

/** The rows to show: the first `limit` that match the filter, and how many match in all. */
export function visibleRows(rows: readonly NameRow[], filter: string, limit = MAX_NAME_ROWS): { rows: NameRow[]; total: number } {
  const shown: NameRow[] = [];
  let total = 0;
  for (const row of rows) {
    if (!rowMatches(row, filter)) continue;
    total++;
    if (shown.length < limit) shown.push(row);
  }
  return { rows: shown, total };
}

/** What a save does: a new name, or a change of the one the row shows. */
export type SaveTarget = { kind: 'add' } | { kind: 'edit'; row: NameRow };

export type SaveResult = { ok: true; name: string } | { ok: false; error: string; field: 'name' | 'refersTo' | 'scope' };

/** Which field of the form an error is about. */
function fieldOf(error: DefinedNameError): 'name' | 'refersTo' | 'scope' {
  switch (error.code) {
    case 'refersTo':
      return 'refersTo';
    case 'scope':
      return 'scope';
    default:
      return 'name';
  }
}

/**
 * Saves the form: adds the name, or changes the one being edited (its name, definition and comment; a built-in keeps its name). A refused change
 * is the sentence for the dialog and the field it is about, and the workbook is as it was.
 */
export function saveName(workbook: WorkbookImpl, target: SaveTarget, form: NameForm): SaveResult {
  const comment = form.comment === '' ? undefined : form.comment;
  try {
    if (target.kind === 'add') {
      const added = workbook.addDefinedName({ name: form.name, refersTo: form.refersTo, scope: form.scope === '' ? undefined : form.scope, comment });
      return { ok: true, name: added.name };
    }
    const { row } = target;
    const updated = workbook.updateDefinedName(row.name, row.scopeId, {
      ...(row.builtin ? {} : { name: form.name }),
      // (a definition left as it was is not read again: a name kept as text only can still be renamed, commented or have its comment cleared)
      ...(form.refersTo === row.refersTo ? {} : { refersTo: form.refersTo }),
      comment,
    });
    return { ok: true, name: updated.name };
  } catch (e) {
    if (e instanceof DefinedNameError) return { ok: false, error: e.message, field: fieldOf(e) };
    throw e;
  }
}

/** Deletes the name a row shows (one undo step). */
export function removeName(workbook: WorkbookImpl, row: NameRow): void {
  workbook.deleteDefinedName(row.name, row.scopeId);
}

/**
 * The reference to a block of cells, as a name refers to it: `Sheet1!$A$1` for a cell, `Sheet1!$A$1:$B$3` for a range, on the sheet `sheetId` (default:
 * the active one). Undefined without a block.
 */
export function selectionReference(workbook: WorkbookImpl, range: Range | null | undefined, sheetId?: string): string | undefined {
  if (!range) return undefined;
  const sheet = workbook.getSheet(sheetId);
  const corner = (row: number, col: number): string => `$${columnIndexToLabel(col)}$${row + 1}`;
  const [r1, r2] = [Math.min(range.startRow, range.endRow), Math.max(range.startRow, range.endRow)];
  const [c1, c2] = [Math.min(range.startCol, range.endCol), Math.max(range.startCol, range.endCol)];
  const first = corner(r1, c1);
  return `${sheetPrefix(sheet.name)}${r1 === r2 && c1 === c2 ? first : `${first}:${corner(r2, c2)}`}`;
}

/** The reference a new name starts from: the first selected block, else the active cell. */
export function referenceForSelection(workbook: WorkbookImpl, selection: { ranges: Range[]; activeCell: { row: number; col: number } }): string {
  const range = selection.ranges[0] ?? { startRow: selection.activeCell.row, endRow: selection.activeCell.row, startCol: selection.activeCell.col, endCol: selection.activeCell.col };
  return selectionReference(workbook, range) as string;
}

/**
 * What the name box says for a selection: the name that refers to exactly the selected block (Excel shows it there), else `fallback` (the
 * A1 label of the block). `block` is the selected range, or the active cell as a one-cell block; none gives `fallback`.
 */
export function nameBoxLabel(workbook: WorkbookImpl, block: Range | null, fallback: string): string {
  return (block && workbook.getNameForRange(block)) || fallback;
}

/** Gives the keyboard back to the grid (its canvas) below `root` when a dialog opened from it closes. */
export function focusGridCanvas(root: ParentNode | null): void {
  root?.querySelector('canvas')?.focus({ preventScroll: true });
}
