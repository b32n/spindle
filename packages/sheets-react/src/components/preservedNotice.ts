import { MAX_KEPT_WARNINGS, type PreservedContent, type PreservedItem } from '@b32nio/spindle-sheets-core';

// What the "preserved content" indicator says (S15): the editor keeps drawings, pivot tables, page setup and other content it neither edits nor draws,
// and writes it back as it was. The text is made here, as plain data, so it is tested without a DOM.

export interface PreservedSummary {
  /** The button's text, e.g. `Preserved content (3)`. */
  label: string;
  /** What the workbook keeps as a whole, and what it tells about it that did not follow the rows and columns. */
  workbook: string[];
  workbookTold: string[];
  /** What the sheet shown keeps, and whether it stayed in place when rows or columns were inserted or deleted. */
  sheet?: { name: string; items: string[]; keptInPlace: boolean; told: string[] };
  /** The other sheets that keep something, by name and what. */
  others: string[];
}

/** The lines the panel lists: the first `MAX_KEPT_WARNINGS` and one that counts the rest (a hostile file may have 20,000; the export tells the same number one by one). */
export function cappedTold(told: readonly string[]): string[] {
  if (told.length <= MAX_KEPT_WARNINGS) return [...told];
  return [...told.slice(0, MAX_KEPT_WARNINGS), `${told.length - MAX_KEPT_WARNINGS} more of the ${told.length} that did not follow, told in the same way`];
}

const line = (item: PreservedItem): string => (item.count > 1 ? `${item.label} (${item.count})` : item.label);

/** The summary for the sheet that is shown, or `undefined` when the workbook keeps nothing (no indicator is shown then). */
export function summarizePreserved(content: PreservedContent, activeSheetId: string): PreservedSummary | undefined {
  if (content.workbook.length === 0 && content.sheets.length === 0) return undefined;
  const active = content.sheets.find((s) => s.sheetId === activeSheetId);
  const others = content.sheets.filter((s) => s.sheetId !== activeSheetId).map((s) => `${s.name}: ${s.items.map(line).join(', ')}`);
  const total = content.workbook.length + content.sheets.reduce((n, s) => n + s.items.length, 0);
  return {
    label: `Preserved content (${total})`,
    workbook: content.workbook.map(line),
    workbookTold: cappedTold(content.told),
    ...(active ? { sheet: { name: active.name, items: active.items.map(line), keptInPlace: active.keptInPlace, told: cappedTold(active.told) } } : {}),
    others,
  };
}

/** The sentence that introduces what stayed where it was, or was left out, after rows or columns were inserted or deleted. */
export const KEPT_IN_PLACE_TEXT = 'Some of this content did not follow the rows or columns that were inserted or deleted (the file tells the same when it is saved):';

/** What the panel says about content that is kept and not editable. */
export const PRESERVED_INTRO = 'This workbook has content the editor keeps but does not show or edit. It is saved back as it was.';
