import type { SpreadsheetCell, SpreadsheetCommentThread, SpreadsheetExportInput, SpreadsheetSheet } from '@b32nio/spindle-shared/export/xlsx';

// ---------------------------------------------------------------------------
// The models the writer is measured on, in a child process (`probe.ts`, `../writer-memory.test.ts`): the biggest ones the app can hold or
// that a hostile document or peer can make it hold. Each shape is a function of nothing: the same model every time.
// ---------------------------------------------------------------------------

export const SHAPES = [
  'cells-1m',
  'styles-100k',
  'strings-distinct-1m',
  'sheets-20k',
  'merges-300k',
  'notes-and-threads',
  'links-100k',
  'huge-texts',
  'full-width',
  'empty',
] as const;
export type Shape = (typeof SHAPES)[number];

/** `count` of something at `scale` (1: the size the shape is measured at; a test builds them small): at least one. */
const at = (count: number, scale: number): number => Math.max(1, Math.round(count * scale));

const sheet = (name: string, cells: Map<string, SpreadsheetCell>, extra: Partial<SpreadsheetSheet> = {}): SpreadsheetSheet => ({ name, cells, ...extra });

/**
 * `count` cells of four kinds (numbers, texts of 5,000 kinds, formulas with their results, booleans) in ten columns, with `looks` different looks (none for 0).
 * The shape `cells-1m` is a million of them with twenty looks, and `scripts/xlsx-fidelity/bench-export.ts` measures any size of them.
 */
export function benchModel(count: number, looks: number): SpreadsheetExportInput {
  const cells = new Map<string, SpreadsheetCell>();
  for (let i = 0; i < count; i++) {
    const row = Math.floor(i / 10);
    const kind = i % 4;
    const cell: SpreadsheetCell = kind === 0 ? { value: i } : kind === 1 ? { value: `text ${i % 5000}` } : kind === 2 ? { value: i * 1.5, formula: `A${row + 1}*1.5` } : { value: i % 2 === 0 };
    if (looks > 0) cell.style = { bold: i % looks === 0, fontSize: 8 + (i % looks), backgroundColor: `#${(0x100000 + (i % looks) * 997).toString(16).padStart(6, '0').slice(0, 6)}` };
    cells.set(`${row}:${i % 10}`, cell);
  }
  return { sheets: [sheet('Big', cells)] };
}

/** A million cells of four kinds in ten columns, twenty looks. */
const cells1m = (scale: number): SpreadsheetExportInput => benchModel(at(1_000_000, scale), 20);

/** Two hundred thousand cells, each with a look of its own (more than the 64,000 cell formats a file may have). */
function styles100k(scale: number): SpreadsheetExportInput {
  const cells = new Map<string, SpreadsheetCell>();
  for (let i = 0; i < at(200_000, scale); i++) {
    const k = i % at(100_000, scale);
    cells.set(`${Math.floor(i / 10)}:${i % 10}`, { value: i, style: { backgroundColor: `#${k.toString(16).padStart(6, '0')}`, fontColor: `#${((k * 7) & 0xffffff).toString(16).padStart(6, '0')}`, bold: k % 2 === 0 } });
  }
  return { sheets: [sheet('Styles', cells)] };
}

function stringsDistinct1m(scale: number): SpreadsheetExportInput {
  const cells = new Map<string, SpreadsheetCell>();
  for (let i = 0; i < at(1_000_000, scale); i++) cells.set(`${Math.floor(i / 10)}:${i % 10}`, { value: `distinct text number ${i}` });
  return { sheets: [sheet('Strings', cells)] };
}

/** Twenty thousand sheets of one cell each. */
function sheets20k(scale: number): SpreadsheetExportInput {
  return { sheets: Array.from({ length: at(20_000, scale) }, (_, i) => sheet(`S${i}`, new Map([['0:0', { value: i }]]))) };
}

/** Three hundred thousand merged ranges (two cells each, one a row), and three hundred thousand array formula extents. */
function merges300k(scale: number): SpreadsheetExportInput {
  const cells = new Map<string, SpreadsheetCell>();
  const mergedRanges = Array.from({ length: at(300_000, scale) }, (_, i) => ({ startRow: i, startCol: 0, endRow: i, endCol: 1 }));
  for (let i = 0; i < at(300_000, scale); i++) cells.set(`${i}:3`, { value: i, formula: `A${i + 1}`, arrayRef: `D${i + 1}:E${i + 1}` });
  return { sheets: [sheet('Merged', cells, { mergedRanges })] };
}

/** More notes than a file holds (100,000) on one sheet, and more threaded comments than it holds (30,000) on another. */
function notesAndThreads(scale: number): SpreadsheetExportInput {
  const notes: SpreadsheetCommentThread[] = Array.from({ length: at(110_000, scale) }, (_, i) => ({ row: i, col: 0, kind: 'note', comments: [{ author: `Author ${i % 500}`, text: `note ${i}` }] }));
  const threads: SpreadsheetCommentThread[] = Array.from({ length: at(35_000, scale) }, (_, i) => ({
    row: i,
    col: 1,
    kind: 'threaded',
    comments: [{ author: `Person ${i % 100}`, text: `thread ${i}`, date: '2026-01-02T03:04:05.000Z' }, { author: 'Reply', text: 'a reply' }],
  }));
  return { sheets: [sheet('Notes', new Map(), { threads: notes }), sheet('Threads', new Map(), { threads })] };
}

/** More links than a sheet holds (65,530), all different. */
function links100k(scale: number): SpreadsheetExportInput {
  const cells = new Map<string, SpreadsheetCell>();
  for (let i = 0; i < at(100_000, scale); i++) cells.set(`${i}:0`, { value: `link ${i}`, hyperlink: `https://example.com/${i}` });
  return { sheets: [sheet('Links', cells)] };
}

/** Texts at and over Excel's limit of 32,767 characters, one of ten million, and every character XML cannot hold. */
function hugeTexts(scale: number): SpreadsheetExportInput {
  const cells = new Map<string, SpreadsheetCell>();
  for (let i = 0; i < at(100, scale); i++) cells.set(`${i}:0`, { value: 'x'.repeat(32_767) });
  for (let i = 0; i < at(10, scale); i++) cells.set(`${i}:1`, { value: 'y'.repeat(at(10_000_000, scale)) });
  cells.set('0:2', { value: Array.from({ length: at(70_000, scale) }, (_, i) => String.fromCharCode(i % 32)).join('') });
  return { sheets: [sheet('Texts', cells)] };
}

/** Every column of the sheet in each of a hundred rows, and the last cell of the sheet. */
function fullWidth(scale: number): SpreadsheetExportInput {
  const cells = new Map<string, SpreadsheetCell>();
  for (let r = 0; r < at(100, scale); r++) for (let c = 0; c < at(16_384, scale); c++) cells.set(`${r}:${c}`, { value: r * c });
  cells.set('1048575:16383', { value: 'corner' });
  const columnWidths = new Map(Array.from({ length: at(16_384, scale) }, (_, c) => [c, 40 + (c % 50)] as const));
  return { sheets: [sheet('Wide', cells, { columnWidths })] };
}

/** A shape at `scale` times its measured size (1 by default; a test of the shapes builds them small). */
export function build(shape: Shape, scale = 1): SpreadsheetExportInput {
  switch (shape) {
    case 'cells-1m':
      return cells1m(scale);
    case 'styles-100k':
      return styles100k(scale);
    case 'strings-distinct-1m':
      return stringsDistinct1m(scale);
    case 'sheets-20k':
      return sheets20k(scale);
    case 'merges-300k':
      return merges300k(scale);
    case 'notes-and-threads':
      return notesAndThreads(scale);
    case 'links-100k':
      return links100k(scale);
    case 'huge-texts':
      return hugeTexts(scale);
    case 'full-width':
      return fullWidth(scale);
    case 'empty':
      return { sheets: [] };
  }
}
