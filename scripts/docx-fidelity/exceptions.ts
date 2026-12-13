/**
 * The named, reviewed exceptions of the DOCX round-trip bar ("0 diffs, accepted exceptions listed"). Two kinds of difference are
 * semantically neutral additions of the writer, and nothing else is excepted: a difference that is not exactly one of these shapes
 * stays a difference.
 *
 * - `hyperlink-run-style`: a link whose run the first import read with no explicit style gets `{underline: true, color: '#0563c1'}`
 *   after export and re-import (the writer gives every external link Word's `Hyperlink` character style, which the second read
 *   resolves). The reader is not changed to produce it on the first read: a package without that style (`edge-malformed` has no
 *   styles part) would then be imported as blue and underlined, formatting its source does not define.
 * - `derived-table-grid`: a table that had no column grid (`w:tblGrid` empty) gets the grid the export derives, `colWidths` on the
 *   table and `colwidth` on its cells. The derivation is an equal split of the section's text width over the table's columns (the
 *   writer passes no widths and the `docx` library splits the text width, in twips rounded to a whole number, read back in px with
 *   two decimals). The text width depends on the page and its margins: the rule accepts only the Letter page with 1 inch margins
 *   of the harness corpus (9360 twips, 624 px), so a table on another page shows as a difference (the safe direction).
 *
 * The matching is on the entry (kind, path, value) and, for a link and a table, on the model the first import produced.
 */
import type { ReportFile } from '../fidelity-core/report';
import type { DiffEntry, DiffReport, Json } from '../fidelity-core/types';
import { isObj } from '../fidelity-core/diff';
import { resolveStyles } from './normalize';

export interface RoundtripExceptionName {
  name: string;
  description: string;
}

export const HYPERLINK_RUN_STYLE = 'hyperlink-run-style';
export const DERIVED_TABLE_GRID = 'derived-table-grid';

/** The committed list: a report may name no exception that is not here. */
export const ROUNDTRIP_EXCEPTIONS: readonly RoundtripExceptionName[] = [
  {
    name: HYPERLINK_RUN_STYLE,
    description:
      'a link run with no explicit style gets the Hyperlink style (underline, #0563c1) after export and re-import',
  },
  {
    name: DERIVED_TABLE_GRID,
    description:
      'a table with no column grid gets the grid the writer derives (colWidths on the table, colwidth on its cells)',
  },
];

/** The style value of exception 1, as the diff prints it. */
export const HYPERLINK_STYLE_VALUE = '{"underline":true,"color":"#0563c1"}';
/** The text width the export splits over the columns (Letter, 1 inch margins: 6.5 in), in twips; 624 px. */
export const DERIVED_GRID_TWIPS = 9360;

/** The width of one column of the derived grid of `columns` columns, as the second read prints it (px, two decimals). */
export const derivedColumnWidth = (columns: number): number =>
  Math.round(((Math.round(DERIVED_GRID_TWIPS / columns) * 96) / 1440) * 100) / 100;

export interface ExceptionHit {
  name: string;
  path: string;
}

const LINK_STYLE_PATH = /\.content\[\d+\]\.style$/;
const TABLE_GRID_PATH = /\.colWidths$/;
const CELL_GRID_PATH = /\.rows\[\d+\]\.cells\[\d+\]\.colwidth$/;

const parseWidths = (text: string | undefined): number[] | null => {
  if (text === undefined) return null;
  let value: unknown;
  try {
    value = JSON.parse(text);
  } catch {
    return null;
  }
  return Array.isArray(value) &&
    value.length > 0 &&
    value.every((w) => typeof w === 'number' && Number.isFinite(w) && w > 0)
    ? (value as number[])
    : null;
};

/** The node of a diff path (`sections[0].blocks[2].content[1]`) in a model, or undefined. */
export function nodeAt(model: Json, path: string): Json | undefined {
  let node: Json | undefined = model;
  for (const step of path.match(/[^.[\]]+/g) ?? []) {
    if (Array.isArray(node)) node = node[Number(step)];
    else if (isObj(node)) node = node[step];
    else return undefined;
  }
  return node;
}

const spanOf = (cell: Json): number =>
  isObj(cell) && typeof cell.colspan === 'number' && cell.colspan > 0 ? cell.colspan : 1;

/** How many grid columns a table of the first-import model spans: the widest row, counting a spanning cell for its span. */
function columnCount(table: Json | undefined): number {
  if (!isObj(table) || !Array.isArray(table.rows)) return 0;
  return Math.max(
    0,
    ...table.rows.map((row) =>
      isObj(row) && Array.isArray(row.cells)
        ? row.cells.reduce((n: number, c) => n + spanOf(c), 0)
        : 0
    )
  );
}

/** Whether widths are the derived grid of their own count of columns: every column the equal share. */
const isEqualSplit = (widths: number[]): boolean =>
  widths.every((w) => w === derivedColumnWidth(widths.length));

const tablePathOfCell = (path: string): string => path.replace(CELL_GRID_PATH, '');

/** The derived grid of a table's `colWidths` entry, or null when the entry is not one (not added, not a grid of the table's columns). */
function derivedGrid(entry: DiffEntry | undefined, before: Json): number[] | null {
  if (!entry || entry.kind !== 'added' || !TABLE_GRID_PATH.test(entry.path)) return null;
  const table = nodeAt(before, entry.path.replace(TABLE_GRID_PATH, ''));
  const widths = parseWidths(entry.after);
  if (!isObj(table) || table.type !== 'table' || table.colWidths !== undefined || !widths)
    return null;
  return widths.length === columnCount(table) && isEqualSplit(widths) ? widths : null;
}

/**
 * The name of the exception an entry is an instance of, or null. `before` is the style-resolved first-import model (paths of an
 * entry that exists on both sides are indexed in it), `entries` the diff's entries (a cell's width is checked against the derived
 * grid of its table).
 */
export function matchException(
  entry: DiffEntry,
  before: Json,
  entries: DiffEntry[]
): string | null {
  if (entry.kind !== 'added') return null;
  if (LINK_STYLE_PATH.test(entry.path)) {
    const run = nodeAt(before, entry.path.replace(/\.style$/, ''));
    return entry.after === HYPERLINK_STYLE_VALUE &&
      isObj(run) &&
      run.type === 'link' &&
      run.style === undefined
      ? HYPERLINK_RUN_STYLE
      : null;
  }
  if (TABLE_GRID_PATH.test(entry.path))
    return derivedGrid(entry, before) ? DERIVED_TABLE_GRID : null;
  if (CELL_GRID_PATH.test(entry.path)) {
    const tablePath = tablePathOfCell(entry.path);
    const grid = derivedGrid(
      entries.find((e) => e.path === `${tablePath}.colWidths`),
      before
    );
    const cell = nodeAt(before, entry.path.replace(/\.colwidth$/, ''));
    const widths = parseWidths(entry.after);
    if (!grid || !widths || !isObj(cell) || cell.colwidth !== undefined) return null;
    // The cell's own columns: from the spans of the cells before it in its row, `colspan` of them.
    const rowPath = entry.path.replace(/\.cells\[\d+\]\.colwidth$/, '');
    const index = Number(/\.cells\[(\d+)\]\.colwidth$/.exec(entry.path)![1]);
    const from = (nodeAt(before, rowPath) as { cells: Json[] }).cells
      .slice(0, index)
      .reduce((n: number, c) => n + spanOf(c), 0);
    // The columns are inside the grid: no row has more columns than the widest row the grid was counted from.
    const own = grid.slice(from, from + spanOf(cell));
    return own.join() === widths.join() ? DERIVED_TABLE_GRID : null;
  }
  return null;
}

/** The exception hits of one file's round-trip diff; `before` is the model the first import produced (unprepared). */
export function roundtripExceptions(diff: DiffReport | null, before: Json | null): ExceptionHit[] {
  if (!diff || before === null) return [];
  const prepared = resolveStyles(before);
  return diff.entries.flatMap((entry) => {
    const name = matchException(entry, prepared, diff.entries);
    return name ? [{ name, path: entry.path }] : [];
  });
}

/**
 * The shape of an exception, checked on the entry alone (no model): what a report that carries a hit must still satisfy, so a hit
 * the matcher above would not give cannot enter the count. `entries` is the diff's entries.
 */
export function hitIsValid(hit: ExceptionHit, entries: DiffEntry[]): boolean {
  if (!ROUNDTRIP_EXCEPTIONS.some((e) => e.name === hit.name)) return false;
  const entry = entries.find((e) => e.path === hit.path);
  if (!entry || entry.kind !== 'added') return false;
  if (hit.name === HYPERLINK_RUN_STYLE)
    return LINK_STYLE_PATH.test(entry.path) && entry.after === HYPERLINK_STYLE_VALUE;
  const widths = parseWidths(entry.after);
  if (!widths) return false;
  if (TABLE_GRID_PATH.test(entry.path)) return isEqualSplit(widths);
  if (!CELL_GRID_PATH.test(entry.path)) return false;
  const tableEntry = entries.find(
    (e) => e.kind === 'added' && e.path === `${tablePathOfCell(entry.path)}.colWidths`
  );
  const grid = tableEntry && parseWidths(tableEntry.after);
  return (
    grid !== null && grid !== undefined && isEqualSplit(grid) && widths.every((w) => w === grid[0])
  );
}

export interface ExceptionStats {
  /** Every difference of the round-tripped files. */
  raw: number;
  /** The hits that are valid instances of a named exception, by name with the files (and how many in each). */
  byName: Array<{ name: string; hits: number; files: Array<{ id: string; hits: number }> }>;
  /** The valid hits: the differences the named exceptions cover. */
  hits: number;
  /** Hits that name no committed exception or do not have its shape; they cover nothing. */
  invalid: number;
  /** Differences nothing covers. */
  remaining: number;
}

/** The raw differences of a report, the part the named exceptions cover, and the rest. */
export function exceptionStats(files: ReportFile[]): ExceptionStats {
  const byName = ROUNDTRIP_EXCEPTIONS.map((e) => ({
    name: e.name,
    hits: 0,
    files: [] as Array<{ id: string; hits: number }>,
  }));
  let raw = 0;
  let hits = 0;
  let invalid = 0;
  for (const f of files) {
    if (f.roundtrip.status !== 'ok') continue;
    raw += f.roundtrip.diff?.total ?? 0;
    const entries = f.roundtrip.diff?.entries ?? [];
    const seen = new Set<string>();
    for (const hit of f.roundtripExceptions ?? []) {
      // A path counts once: a hit listed twice covers one difference.
      const row = byName.find((r) => r.name === hit.name);
      if (!row || !hitIsValid(hit, entries) || seen.has(hit.path)) {
        invalid++;
        continue;
      }
      seen.add(hit.path);
      hits++;
      row.hits++;
      const file = row.files.find((x) => x.id === f.id);
      if (file) file.hits++;
      else row.files.push({ id: f.id, hits: 1 });
    }
  }
  return { raw, byName: byName.filter((r) => r.hits > 0), hits, invalid, remaining: raw - hits };
}
