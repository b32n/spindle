import { createHash } from 'node:crypto';
import { canonicalText } from '../../../io/src/xlsx/worker/test-support';
import type { WorkbookImpl } from '../workbook';

// One digest of a workbook as the editor's open leaves it: everything `getData()` holds (every cell with the order of its properties, the order of the cells, the order maps of rows and columns with the
// order they were made in, the sheet settings, the pools with their ids, the names, the kept content), with the made-up ids of the sheets, rows and columns (twelve random characters each) replaced by
// the sheet, row or column they stand for, so that two opens of one file give one digest.

/** The twelve characters of an id (`utils/id.ts`). */
const ID = /[0-9A-HJKMNP-TV-Z]{12}/g;

/** The workbook as one SHA-256: see above. */
export function modelDigest(workbook: WorkbookImpl): string {
  const data = workbook.getData();
  const names = new Map<string, string>();
  data.sheets.forEach((sheet, s) => {
    names.set(sheet.id, `<sheet ${s}>`);
    for (const [row, id] of sheet.rowOrder ?? []) names.set(id, `<row ${s}.${row}>`);
    for (const [col, id] of sheet.colOrder ?? []) names.set(id, `<col ${s}.${col}>`);
    // (the ids of the notes and their replies are made up on load too)
    (sheet.threads ?? []).forEach((thread, t) => {
      names.set(thread.id, `<thread ${s}.${t}>`);
      thread.comments.forEach((comment, c) => names.set(comment.id, `<comment ${s}.${t}.${c}>`));
    });
  });
  const text = canonicalText(data).replace(ID, (id) => names.get(id) ?? id);
  return createHash('sha256').update(text).digest('hex');
}
