import ExcelJS from 'exceljs';
import { CanvasRenderer, WorkbookImpl, importFromXlsx, type Cell, type RenderState } from '@b32nio/spindle-sheets-core';
import { canvasLineFormats } from './lineFormats';

// The chain behind S-FMT-20/21/22 (the pixel spec these replace): a real xlsx -> importFromXlsx -> WorkbookImpl -> canvasLineFormats (with the
// visible and frozen ranges as CanvasGrid gives them) -> the real CanvasRenderer -> the calls on a recording canvas context. The checks are on
// the rectangles, colours and strokes the renderer asks the context for, so they are exact and need no browser.

const HEADER_W = 40;
const HEADER_H = 20;
const VIEW_W = 700;
const VIEW_H = 400;
const RED = '#ff0000';
const GREEN = '#00ff00';
const BLUE = '#0000ff';
const BACKGROUND = '#ffffff';

type Rect = [x: number, y: number, w: number, h: number];
interface Fill { rect: Rect; color: string }
interface Stroke { from: [number, number]; to: [number, number]; color: string; width: number }

/** A 2D context that records what the renderer paints: each fillRect with its fillStyle, each stroked segment with its strokeStyle and lineWidth. */
function recordingContext() {
  const fills: Fill[] = [];
  const strokes: Stroke[] = [];
  const scales: Array<[number, number]> = [];
  let path: Array<[number, number]> = [];
  const props: Record<string, unknown> = { fillStyle: '#000000', strokeStyle: '#000000', lineWidth: 1 };
  const ctx = new Proxy(props, {
    get(target, key: string) {
      if (key in target) return target[key];
      switch (key) {
        case 'fillRect':
          return (x: number, y: number, w: number, h: number) => fills.push({ rect: [x, y, w, h], color: String(target.fillStyle).toLowerCase() });
        case 'beginPath':
          return () => { path = []; };
        case 'moveTo':
        case 'lineTo':
          return (x: number, y: number) => path.push([x, y]);
        case 'stroke':
          return () => {
            for (let i = 1; i < path.length; i++) {
              strokes.push({ from: path[i - 1], to: path[i], color: String(target.strokeStyle).toLowerCase(), width: Number(target.lineWidth) });
            }
          };
        case 'scale':
          return (x: number, y: number) => scales.push([x, y]);
        case 'measureText':
          return () => ({ width: 10, actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2 });
        default:
          return () => undefined;
      }
    },
    set(target, key: string, value) {
      target[key] = value;
      return true;
    },
  }) as unknown as CanvasRenderingContext2D;
  return { ctx, fills, strokes, scales };
}

/**
 * The workbook of the old pixel spec: column C (index 2) red, row 6 (index 5) green, column E (index 4) a thick blue right edge, row 9 (index 8) a
 * thick blue bottom edge, columns C and E 100 px wide and rows 6 and 9 20 px tall. Column G (index 6) and row 5 (index 4) have no format; the only
 * cell with a value is A1.
 */
async function formattedWorkbook(): Promise<WorkbookImpl> {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Sheet1');
  ws.getCell('A1').value = 'x';
  const solid = (argb: string): ExcelJS.Fill => ({ type: 'pattern', pattern: 'solid', fgColor: { argb } });
  // 100 px: Excel's width in characters is (px - 5) / 7
  ws.getColumn(3).width = 95 / 7;
  ws.getColumn(5).width = 95 / 7;
  ws.getColumn(3).fill = solid('FFFF0000');
  ws.getColumn(5).border = { right: { style: 'thick', color: { argb: 'FF0000FF' } } };
  const row = ws.getRow(6);
  row.height = 15; // points: 20 px
  row.fill = solid('FF00FF00');
  const edge = ws.getRow(9);
  edge.height = 15;
  edge.border = { bottom: { style: 'thick', color: { argb: 'FF0000FF' } } };
  const workbook = new WorkbookImpl('w', 'w');
  await importFromXlsx(new Uint8Array(await wb.xlsx.writeBuffer()), workbook);
  return workbook;
}

interface Frame { fills: Fill[]; strokes: Stroke[]; scales: Array<[number, number]>; left: (col: number) => number; top: (row: number) => number; right: (col: number) => number; bottom: (row: number) => number }

/**
 * Render the workbook's first sheet the way CanvasGrid does (the visible range from the renderer, widened by 5 rows and 2 columns, then
 * `canvasLineFormats` spread into the state) and return what was painted, with the position of every cell edge in the frame.
 */
function render(workbook: WorkbookImpl, options: { dpr?: number; scrollTop?: number; scrollLeft?: number; swap?: boolean } = {}): Frame {
  const dpr = options.dpr ?? 1;
  const { ctx, fills, strokes, scales } = recordingContext();
  const canvas = { getContext: () => ctx, getBoundingClientRect: () => ({ width: VIEW_W, height: VIEW_H }), width: VIEW_W * dpr, height: VIEW_H * dpr, style: {} } as unknown as HTMLCanvasElement;
  const sheet = workbook.getSheet(undefined)!;
  const renderer = new CanvasRenderer({ canvas, devicePixelRatio: dpr, defaultRowHeight: 20, defaultColWidth: 100, headerHeight: HEADER_H, headerWidth: HEADER_W });
  const scrollTop = options.scrollTop ?? 0;
  const scrollLeft = options.scrollLeft ?? 0;
  renderer.setViewport(scrollTop, scrollLeft);

  const rowHeights = new Map<number, number>();
  const colWidths = new Map<number, number>();
  for (let r = 0; r < sheet.rowCount; r++) if (sheet.getRowHeight(r) !== 20) rowHeights.set(r, sheet.getRowHeight(r));
  for (let c = 0; c < sheet.colCount; c++) if (sheet.getColWidth(c) !== 100) colWidths.set(c, sheet.getColWidth(c));
  renderer.calculateVisibleRangeForDimensions(sheet.rowCount, sheet.colCount, rowHeights, colWidths, new Set(), new Set(), 0, 0);
  const viewport = renderer.getViewport();
  const startRow = Math.max(0, viewport.startRow - 5);
  const endRow = Math.min(sheet.rowCount, viewport.endRow + 5);
  const startCol = Math.max(0, viewport.startCol - 2);
  const endCol = Math.min(sheet.colCount, viewport.endCol + 2);

  const cells = new Map<string, Cell>();
  for (let row = startRow; row < endRow; row++) {
    for (let col = startCol; col < endCol; col++) {
      const cell = sheet.getCell(row, col);
      if (cell) cells.set(`${row}:${col}`, cell);
    }
  }
  const styles = workbook.getStylePool();
  const formatPool = workbook.getFormatPool();
  const lineFormats = canvasLineFormats(sheet, { startRow, endRow, startCol, endCol }, { rows: 0, cols: 0 }, styles, formatPool);
  const state: RenderState = {
    ...(options.swap ? { colFormats: lineFormats.rowFormats, rowFormats: lineFormats.colFormats } : lineFormats),
    cells,
    styles: styles.getAllStyles(),
    formats: formatPool.getAllFormats(),
    selection: null,
    activeCell: null,
    editingCell: null,
    rowHeights,
    colWidths,
    rowCount: sheet.rowCount,
    colCount: sheet.colCount,
  };
  renderer.setState(state);
  renderer.renderNow();
  renderer.destroy();

  // the frame's cell edges, from the sizes in the model and the scroll
  const sum = (size: (i: number) => number, n: number, origin: number) => {
    let at = origin;
    for (let i = 0; i < n; i++) at += size(i);
    return at;
  };
  const left = (col: number) => sum((c) => sheet.getColWidth(c), col, HEADER_W) - scrollLeft;
  const top = (row: number) => sum((r) => sheet.getRowHeight(r), row, HEADER_H) - scrollTop;
  return { fills, strokes, scales, left, top, right: (col) => left(col + 1), bottom: (row) => top(row + 1) };
}

const rectOf = (f: Frame, row: number, col: number): Rect => [f.left(col), f.top(row), f.right(col) - f.left(col), f.bottom(row) - f.top(row)];
/** The colours fillRect painted on exactly the cell's rectangle, in painting order. */
const fillsOf = (f: Frame, row: number, col: number): string[] => f.fills.filter((p) => p.rect.every((v, i) => v === rectOf(f, row, col)[i])).map((p) => p.color);
/** Any fill that overlaps the cell's rectangle at all (a cell must be painted by nothing of the formats, however big the rectangle). */
const paintedOver = (f: Frame, row: number, col: number): Fill[] => {
  const [x, y, w, h] = rectOf(f, row, col);
  return f.fills.filter((p) => p.color !== '#ffffff' && p.rect[0] < x + w && p.rect[0] + p.rect[2] > x && p.rect[1] < y + h && p.rect[1] + p.rect[3] > y && p.rect[0] >= HEADER_W && p.rect[1] >= HEADER_H);
};
const blue = (f: Frame) => f.strokes.filter((s) => s.color === BLUE);
/** The blue vertical strokes at the x of the line, and the blue horizontal strokes at the y of the line. */
const blueVerticalAt = (f: Frame, x: number) => blue(f).filter((s) => s.from[0] === s.to[0] && s.from[0] === x);
const blueHorizontalAt = (f: Frame, y: number) => blue(f).filter((s) => s.from[1] === s.to[1] && s.from[1] === y);

// the cells of the old spec by their A1 names: C3 (2, 2), C13 (12, 2), C6 (5, 2), A6 (5, 0), G6 (5, 6), B3 (2, 1), D3 (2, 3), A5 (4, 0), E3 (2, 4)

describe('the formats of columns and rows, from an xlsx to the calls on the canvas', () => {
  let workbook: WorkbookImpl;
  beforeAll(async () => {
    (globalThis as unknown as { document: unknown }).document = { createElement: () => ({ getContext: () => recordingContext().ctx }) };
    (globalThis as unknown as { requestAnimationFrame: unknown }).requestAnimationFrame = () => 1;
    (globalThis as unknown as { cancelAnimationFrame: unknown }).cancelAnimationFrame = () => undefined;
    workbook = await formattedWorkbook();
  });
  afterAll(() => {
    delete (globalThis as { document?: unknown }).document;
    delete (globalThis as { requestAnimationFrame?: unknown }).requestAnimationFrame;
    delete (globalThis as { cancelAnimationFrame?: unknown }).cancelAnimationFrame;
  });

  it('holds the formats and the sizes the file gave, in the model', () => {
    const sheet = workbook.getSheet(undefined)!;
    expect([2, 3].map((c) => sheet.getColFormat(c) !== undefined)).toEqual([true, false]);
    expect(sheet.getRowFormat(5)).toBeDefined();
    expect(sheet.getRowFormat(4)).toBeUndefined();
    expect([sheet.getColWidth(2), sheet.getColWidth(4), sheet.getRowHeight(5), sheet.getRowHeight(8)]).toEqual([100, 100, 20, 20]);
  });

  describe.each([[1], [2]])('at a device pixel ratio of %i', (dpr) => {
    const frame = () => render(workbook, { dpr });

    it('scales the context by the ratio and keeps the coordinates in CSS pixels', () => {
      const f = frame();
      expect(f.scales[0]).toEqual([dpr, dpr]);
      expect(rectOf(f, 2, 2)).toEqual([240, 60, 100, 20]);
    });

    // S-FMT-20
    it('paints an empty cell of a column with a fill in the fill colour (C3 and C13), and none of its neighbours', () => {
      const f = frame();
      expect(fillsOf(f, 2, 2)).toEqual([RED]);
      expect(fillsOf(f, 12, 2)).toEqual([RED]);
      expect(fillsOf(f, 2, 1)).toEqual([BACKGROUND]);
      expect(fillsOf(f, 2, 3)).toEqual([BACKGROUND]);
      expect(paintedOver(f, 2, 1)).toEqual([]);
      expect(paintedOver(f, 2, 3)).toEqual([]);
    });

    // S-FMT-21
    it('paints an empty cell of a row with a fill in the fill colour (A6, G6), and the cell above it not', () => {
      const f = frame();
      expect(fillsOf(f, 5, 0)).toEqual([GREEN]);
      expect(fillsOf(f, 5, 6)).toEqual([GREEN]);
      expect(fillsOf(f, 4, 0)).toEqual([BACKGROUND]);
      expect(paintedOver(f, 4, 0)).toEqual([]);
    });

    it('lets the row win where a formatted row and a formatted column cross (C6 is green, not red)', () => {
      const f = frame();
      expect(fillsOf(f, 5, 2)).toEqual([GREEN]);
      expect(f.fills.filter((p) => p.color === RED && p.rect[1] === f.top(5))).toEqual([]);
    });

    it('paints nothing for an unformatted empty cell: no fill and no stroke but the grid lines', () => {
      const f = frame();
      expect(fillsOf(f, 12, 6)).toEqual([BACKGROUND]);
      expect(paintedOver(f, 12, 6)).toEqual([]);
      expect(blue(f).filter((s) => s.from[0] >= f.left(6) && s.to[0] <= f.right(6) + 1 && s.from[1] >= f.top(12) && s.to[1] <= f.bottom(12) + 1)).toEqual([]);
    });

    // S-FMT-22
    it('strokes the right edge of column E in thick blue, and nothing on its left edge', () => {
      const f = frame();
      const edge = f.right(4) + 0.5;
      const along = blueVerticalAt(f, edge);
      // one segment for each row of the column that is not a row with its own format: its whole height, 3 px wide
      expect(along.find((s) => s.from[1] === f.top(2) + 0.5 && s.to[1] === f.bottom(2) + 0.5)).toEqual({ from: [edge, f.top(2) + 0.5], to: [edge, f.bottom(2) + 0.5], color: BLUE, width: 3 });
      expect(along.every((s) => s.width === 3)).toBe(true);
      expect(along.length).toBeGreaterThan(10);
      // the left edge of column E is the right edge of D: nothing blue there, in any row
      expect(blueVerticalAt(f, f.left(4) + 0.5)).toEqual([]);
      expect(blue(f).filter((s) => s.from[0] === s.to[0] && s.from[0] !== edge)).toEqual([]);
    });

    it('strokes the bottom edge of row 9 in thick blue across the columns, and nothing on its top edge', () => {
      const f = frame();
      const edge = f.bottom(8) + 0.5;
      const along = blueHorizontalAt(f, edge);
      expect(along.find((s) => s.from[0] === f.left(3) + 0.5 && s.to[0] === f.right(3) + 0.5)).toEqual({ from: [f.left(3) + 0.5, edge], to: [f.right(3) + 0.5, edge], color: BLUE, width: 3 });
      expect(along.every((s) => s.width === 3)).toBe(true);
      expect(along.length).toBeGreaterThan(5);
      // the top edge of row 9 is the bottom edge of row 8
      expect(blueHorizontalAt(f, f.top(8) + 0.5)).toEqual([]);
      expect(blue(f).filter((s) => s.from[1] === s.to[1] && s.from[1] !== edge)).toEqual([]);
    });

    it('draws the row format, not the column format, in a cell where they cross: no right border at E9, and none of the row 6 fill at E6', () => {
      const f = frame();
      // E9 is in the row with the bottom border: its stroke is the bottom one only
      expect(blueVerticalAt(f, f.right(4) + 0.5).filter((s) => s.from[1] === f.top(8) + 0.5)).toEqual([]);
      expect(blueVerticalAt(f, f.right(4) + 0.5).filter((s) => s.from[1] === f.top(5) + 0.5)).toEqual([]);
      expect(fillsOf(f, 5, 4)).toEqual([GREEN]);
    });

    it('is not what the frame looks like when the columns and the rows are swapped', () => {
      const real = frame();
      const swapped = render(workbook, { dpr, swap: true });
      // the red column's entry read as a row: the whole of row 3 is red, B3 included (it is not in the real frame), and the thick right edge of E3 is gone
      expect(fillsOf(real, 2, 1)).toEqual([BACKGROUND]);
      expect(fillsOf(swapped, 2, 1)).toEqual([RED]);
      const e3 = (g: Frame) => blueVerticalAt(g, g.right(4) + 0.5).filter((s) => s.from[1] === g.top(2) + 0.5);
      expect(e3(real)).toHaveLength(1);
      expect(e3(swapped)).toEqual([]);
      expect(swapped.fills).not.toEqual(real.fills);
    });
  });

  it('paints the same cells at the same offsets when the sheet is scrolled', () => {
    // 100 px right (column A is off the screen) and 100 px down (rows 1 to 5 are)
    const f = render(workbook, { scrollTop: 100, scrollLeft: 100 });
    expect(rectOf(f, 5, 2)).toEqual([140, 20, 100, 20]);
    expect(fillsOf(f, 5, 2)).toEqual([GREEN]);
    expect(fillsOf(f, 12, 2)).toEqual([RED]);
    expect(fillsOf(f, 5, 6)).toEqual([GREEN]);
    expect(blueVerticalAt(f, f.right(4) + 0.5).find((s) => s.from[1] === f.top(12) + 0.5)).toBeDefined();
    expect(blueHorizontalAt(f, f.bottom(8) + 0.5).length).toBeGreaterThan(5);
    expect(blueHorizontalAt(f, f.top(8) + 0.5)).toEqual([]);
    expect(blueVerticalAt(f, f.left(4) + 0.5)).toEqual([]);
  });
});
