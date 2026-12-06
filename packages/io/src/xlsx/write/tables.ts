import type { SpreadsheetSheet } from '@b32nio/spindle-shared/export/xlsx';
import { decodePart } from '../read/package';
import { parseRangeRef } from '../read/cell-ref';
import { scanXml } from '../read/sax';
import { decodeStringEscapes } from '../read/shared-strings';

// ---------------------------------------------------------------------------
// A table kept as written (S15) is only valid while the sheet still has its header: Excel refuses ("repairs") a table whose header cells do not
// hold the column names its definition lists, and the editor edits cells and moves rows without knowing the table is there. So a table definition is
// checked against the cells it is written with, and one whose header no longer matches is left out of the file (and reported); the others are written as they are.
// ---------------------------------------------------------------------------

/** The facts of a table definition that the check needs. */
export interface TableFacts {
  /** The table's `name` (or its `displayName`), for the report. */
  name: string;
  ref: string;
  headerRows: number;
  columns: string[];
}

/** Most columns read from one table definition (the sheet's width). */
const MAX_COLUMNS = 16_384;

/** The range, header row count and column names of a table definition, or `undefined` when it does not read as one (it is then written as it is: nothing says it is wrong). */
export function readTable(bytes: Uint8Array): TableFacts | undefined {
  const facts: TableFacts = { name: '', ref: '', headerRows: 1, columns: [] };
  let depth = 0;
  let seen = false;
  let overflow = false;
  const ok = scanXml(decodePart(bytes), {
    open(tag, attrs) {
      depth++;
      if (depth === 1 && tag === 'table') {
        seen = true;
        facts.ref = attrs.ref ?? '';
        facts.name = attrs.displayName ?? attrs.name ?? '';
        const rows = attrs.headerRowCount;
        if (rows !== undefined && /^\d{1,4}$/.test(rows)) facts.headerRows = Number(rows);
      } else if (depth === 3 && tag === 'tableColumn') {
        if (facts.columns.length >= MAX_COLUMNS) overflow = true;
        else facts.columns.push(attrs.name ?? '');
      }
    },
    close() {
      depth--;
    },
    halted: () => overflow,
  });
  return ok && seen && !overflow ? facts : undefined;
}

/** The text a cell shows in a header, as a table's column name holds it (a number is its digits; anything else is not a name). */
function headerText(value: unknown): string | undefined {
  return typeof value === 'string' ? value : typeof value === 'number' && Number.isFinite(value) ? String(value) : undefined;
}

/** Why a table cannot be written with this sheet, or `undefined` when its header matches (or it has none). */
export function tableProblem(facts: TableFacts, sheet: SpreadsheetSheet): string | undefined {
  if (facts.headerRows === 0) return undefined;
  const range = parseRangeRef(facts.ref);
  if (range === undefined) return 'its range is not a range of the sheet';
  const width = range.endCol - range.startCol + 1;
  if (facts.columns.length !== width) return 'its columns are not as many as its range is wide';
  for (let i = 0; i < width; i++) {
    const cell = sheet.cells instanceof Map ? sheet.cells.get(`${range.startRow}:${range.startCol + i}`) : undefined;
    if (headerText(cell?.value) !== decodeStringEscapes(facts.columns[i])) return 'its header cells no longer hold the names of its columns (the cells were edited, or rows or columns moved)';
  }
  return undefined;
}
