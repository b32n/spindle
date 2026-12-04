import JSZip from 'jszip';
import { CanvasRenderer, DEFAULT_THEME, WorkbookImpl, importFromXlsx, type Cell, type RenderState } from '@b32nio/spindle-sheets-core';
import { canvasLineFormats, widenedVisibleRange, DEFAULT_ROW_HEIGHT, DEFAULT_COL_WIDTH } from './lineFormats';

// The chain behind S-FMT-20/21/22 (the pixel spec these replace): a real xlsx -> importFromXlsx -> WorkbookImpl -> canvasLineFormats (with the
// visible and frozen ranges as CanvasGrid gives them) -> the real CanvasRenderer -> the calls on a recording canvas context. The checks are on
// the rectangles, colours and strokes the renderer asks the context for, so they are exact and need no browser.

// the grid's own defaults: its row header is as wide as a column and its column header as tall as a row (CanvasGrid's headerWidth and headerHeight)
const HEADER_W = DEFAULT_COL_WIDTH;
const HEADER_H = DEFAULT_ROW_HEIGHT;
const VIEW_W = 700;
const VIEW_H = 400;
// how far the scrolled frames of the order tests are scrolled, in both directions
const SCROLL = 100;
// the rows and columns a frame can show, scrolled by at most SCROLL (the border search below needs no more): ceil(500 / 20) = 25 rows, ceil(800 / 100) = 8 columns
const ROWS_IN_FRAME = Math.ceil((VIEW_H + SCROLL) / DEFAULT_ROW_HEIGHT);
const COLS_IN_FRAME = Math.ceil((VIEW_W + SCROLL) / DEFAULT_COL_WIDTH);
const RED = '#ff0000';
const GREEN = '#00ff00';
const BLUE = '#0000ff';
const BACKGROUND = '#ffffff';

type Rect = [x: number, y: number, w: number, h: number];
/** `at` is the index of the call in the frame's call log: what was painted later has the greater one. */
interface Fill { rect: Rect; color: string; at: number }
interface Stroke { from: [number, number]; to: [number, number]; color: string; width: number; at: number }

/** A 2D context that records what the renderer paints: each fillRect with its fillStyle, each stroked segment (a moveTo starts a segment, a lineTo ends it) with its strokeStyle and lineWidth, each with its place in the call order. */
function recordingContext() {
  const fills: Fill[] = [];
  const strokes: Stroke[] = [];
  const scales: Array<[number, number]> = [];
  let calls = 0;
  let path: Array<[[number, number], [number, number]]> = [];
  let current: [number, number] = [0, 0];
  const props: Record<string, unknown> = { fillStyle: '#000000', strokeStyle: '#000000', lineWidth: 1 };
  const ctx = new Proxy(props, {
    get(target, key: string) {
      if (key in target) return target[key];
      switch (key) {
        case 'fillRect':
          return (x: number, y: number, w: number, h: number) => fills.push({ rect: [x, y, w, h], color: String(target.fillStyle).toLowerCase(), at: calls++ });
        case 'beginPath':
          return () => { path = []; };
        case 'moveTo':
          return (x: number, y: number) => { current = [x, y]; };
        case 'lineTo':
          return (x: number, y: number) => { path.push([current, [x, y]]); current = [x, y]; };
        case 'stroke':
          return () => {
            for (const [from, to] of path) strokes.push({ from, to, color: String(target.strokeStyle).toLowerCase(), width: Number(target.lineWidth), at: calls++ });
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
  const MAIN = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
  const RELS = 'xmlns="http://schemas.openxmlformats.org/package/2006/relationships"';
  const OD = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const solid = (rgb: string) => `<fill><patternFill patternType="solid"><fgColor rgb="${rgb}"/><bgColor indexed="64"/></patternFill></fill>`;
  const thick = (side: 'right' | 'bottom') => `<border><left/><right${side === 'right' ? ' style="thick"><color rgb="FF0000FF"/></right>' : '/>'}<top/><bottom${side === 'bottom' ? ' style="thick"><color rgb="FF0000FF"/></bottom>' : '/>'}<diagonal/></border>`;
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>');
  zip.file('_rels/.rels', `<Relationships ${RELS}><Relationship Id="rId1" Type="${OD}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
  zip.file('xl/workbook.xml', `<workbook ${MAIN}><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`);
  zip.file(
    'xl/_rels/workbook.xml.rels',
    `<Relationships ${RELS}><Relationship Id="rId1" Type="${OD}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${OD}/styles" Target="styles.xml"/><Relationship Id="rId3" Type="${OD}/sharedStrings" Target="sharedStrings.xml"/></Relationships>`
  );
  zip.file('xl/sharedStrings.xml', `<sst ${MAIN} count="1" uniqueCount="1"><si><t>x</t></si></sst>`);
  // the formats: xf 1 a red fill (column C), xf 2 a green fill (row 6), xf 3 a thick blue right edge (column E), xf 4 a thick blue bottom edge (row 9)
  zip.file(
    'xl/styles.xml',
    `<styleSheet ${MAIN}><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>` +
      `<fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>${solid('FFFF0000')}${solid('FF00FF00')}</fills>` +
      `<borders count="3"><border><left/><right/><top/><bottom/><diagonal/></border>${thick('right')}${thick('bottom')}</borders>` +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      '<cellXfs count="5"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
      '<xf numFmtId="0" fontId="0" fillId="2" borderId="0" xfId="0" applyFill="1"/>' +
      '<xf numFmtId="0" fontId="0" fillId="3" borderId="0" xfId="0" applyFill="1"/>' +
      '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1"/>' +
      '<xf numFmtId="0" fontId="0" fillId="0" borderId="2" xfId="0" applyBorder="1"/></cellXfs>' +
      '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>'
  );
  // 100 px: Excel's width in characters is (px - 5) / 7; 15 points is 20 px
  zip.file(
    'xl/worksheets/sheet1.xml',
    `<worksheet ${MAIN}><cols><col min="3" max="3" width="${95 / 7}" style="1" customWidth="1"/><col min="5" max="5" width="${95 / 7}" style="3" customWidth="1"/></cols>` +
      '<sheetData><row r="1"><c r="A1" t="s"><v>0</v></c></row>' +
      '<row r="6" s="2" customFormat="1" ht="15" customHeight="1"/>' +
      '<row r="9" s="4" customFormat="1" ht="15" customHeight="1"/></sheetData></worksheet>'
  );
  const workbook = new WorkbookImpl('w', 'w');
  await importFromXlsx(await zip.generateAsync({ type: 'uint8array' }), workbook);
  return workbook;
}

interface Frame { fills: Fill[]; strokes: Stroke[]; scales: Array<[number, number]>; left: (col: number) => number; top: (row: number) => number; right: (col: number) => number; bottom: (row: number) => number }

/**
 * Render the workbook's first sheet the way CanvasGrid does (the visible range from the renderer, widened by `widenedVisibleRange`, then
 * `canvasLineFormats` spread into the state) and return what was painted, with the position of every cell edge in the frame.
 */
function render(workbook: WorkbookImpl, options: { dpr?: number; scrollTop?: number; scrollLeft?: number; swap?: boolean } = {}): Frame {
  const dpr = options.dpr ?? 1;
  const { ctx, fills, strokes, scales } = recordingContext();
  const canvas = { getContext: () => ctx, getBoundingClientRect: () => ({ width: VIEW_W, height: VIEW_H }), width: VIEW_W * dpr, height: VIEW_H * dpr, style: {} } as unknown as HTMLCanvasElement;
  const sheet = workbook.getSheet(undefined)!;
  const renderer = new CanvasRenderer({ canvas, devicePixelRatio: dpr, defaultRowHeight: DEFAULT_ROW_HEIGHT, defaultColWidth: DEFAULT_COL_WIDTH, headerHeight: HEADER_H, headerWidth: HEADER_W });
  const scrollTop = options.scrollTop ?? 0;
  const scrollLeft = options.scrollLeft ?? 0;
  renderer.setViewport(scrollTop, scrollLeft);

  const rowHeights = new Map<number, number>();
  const colWidths = new Map<number, number>();
  for (let r = 0; r < sheet.rowCount; r++) if (sheet.getRowHeight(r) !== DEFAULT_ROW_HEIGHT) rowHeights.set(r, sheet.getRowHeight(r));
  for (let c = 0; c < sheet.colCount; c++) if (sheet.getColWidth(c) !== DEFAULT_COL_WIDTH) colWidths.set(c, sheet.getColWidth(c));
  renderer.calculateVisibleRangeForDimensions(sheet.rowCount, sheet.colCount, rowHeights, colWidths, new Set(), new Set(), sheet.getFrozenRows(), sheet.getFrozenCols());
  const viewport = renderer.getViewport();
  const { startRow, endRow, startCol, endCol } = widenedVisibleRange(viewport, sheet.rowCount, sheet.colCount);

  const cells = new Map<string, Cell>();
  for (let row = startRow; row < endRow; row++) {
    for (let col = startCol; col < endCol; col++) {
      const cell = sheet.getCell(row, col);
      if (cell) cells.set(`${row}:${col}`, cell);
    }
  }
  const styles = workbook.getStylePool();
  const formatPool = workbook.getFormatPool();
  const lineFormats = canvasLineFormats(sheet, { startRow, endRow, startCol, endCol }, { rows: sheet.getFrozenRows(), cols: sheet.getFrozenCols() }, styles, formatPool);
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

const grid = (f: Frame) => f.strokes.filter((s) => s.color === DEFAULT_THEME.gridLineColor.toLowerCase());
/**
 * How many of the pixel columns (rows) a border stroke is wide are left unpainted by what is drawn after it: a later fill over the pixel at the
 * middle of the stroke, or a later grid line PARALLEL to the border (same orientation) that lies on that pixel column and spans the middle.
 */
function visibleWidth(f: Frame, s: Stroke): number {
  const axis = s.from[0] === s.to[0] ? 0 : 1; // the axis the border's own coordinate is on (0: a vertical border at some x)
  const along = 1 - axis;
  const mid = (s.from[along] + s.to[along]) / 2;
  let visible = 0;
  for (let k = 0; k < s.width; k++) {
    const lo = s.from[axis] - s.width / 2 + k;
    const coveredByFill = f.fills.some((p) => p.at > s.at && p.rect[axis] <= lo && p.rect[axis] + p.rect[2 + axis] >= lo + 1 && p.rect[along] < mid && p.rect[along] + p.rect[3 - axis] > mid);
    const coveredByGrid = grid(f).some(
      (g) => g.at > s.at && g.from[axis] === g.to[axis] && g.from[axis] >= lo && g.from[axis] < lo + 1 && Math.min(g.from[along], g.to[along]) < mid && Math.max(g.from[along], g.to[along]) > mid
    );
    if (!coveredByFill && !coveredByGrid) visible++;
  }
  return visible;
}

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
      expect(rectOf(f, 2, 2)).toEqual([HEADER_W + 2 * DEFAULT_COL_WIDTH, HEADER_H + 2 * DEFAULT_ROW_HEIGHT, 100, 20]);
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
      expect(along.find((s) => s.from[1] === f.top(2) + 0.5 && s.to[1] === f.bottom(2) + 0.5)).toMatchObject({ from: [edge, f.top(2) + 0.5], to: [edge, f.bottom(2) + 0.5], color: BLUE, width: 3 });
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
      expect(along.find((s) => s.from[0] === f.left(3) + 0.5 && s.to[0] === f.right(3) + 0.5)).toMatchObject({ from: [f.left(3) + 0.5, edge], to: [f.right(3) + 0.5, edge], color: BLUE, width: 3 });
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
    expect(rectOf(f, 5, 2)).toEqual([HEADER_W + 2 * DEFAULT_COL_WIDTH - 100, HEADER_H + 5 * DEFAULT_ROW_HEIGHT - 100, 100, 20]);
    expect(fillsOf(f, 5, 2)).toEqual([GREEN]);
    expect(fillsOf(f, 12, 2)).toEqual([RED]);
    expect(fillsOf(f, 5, 6)).toEqual([GREEN]);
    expect(blueVerticalAt(f, f.right(4) + 0.5).find((s) => s.from[1] === f.top(12) + 0.5)).toBeDefined();
    expect(blueHorizontalAt(f, f.bottom(8) + 0.5).length).toBeGreaterThan(5);
    expect(blueHorizontalAt(f, f.top(8) + 0.5)).toEqual([]);
    expect(blueVerticalAt(f, f.left(4) + 0.5)).toEqual([]);
  });

  // The painting order, from the order of the calls on the context (the index `at` of each): the pixel spec saw it as a border hidden by a fill
  // painted after it. The renderer paints the frame in passes: every fill, then the grid lines, then the content, then every border.
  describe.each([
    ['at a device pixel ratio of 1', { dpr: 1 }],
    ['at a device pixel ratio of 2', { dpr: 2 }],
    ['scrolled, at a device pixel ratio of 1', { dpr: 1, scrollTop: SCROLL, scrollLeft: SCROLL }],
    ['scrolled, at a device pixel ratio of 2', { dpr: 2, scrollTop: SCROLL, scrollLeft: SCROLL }],
  ])('the order of painting %s', (_name, options) => {
    const frame = () => render(workbook, options);
    const fillOf = (f: Frame, row: number, col: number) => f.fills.filter((p) => p.rect.every((v, i) => v === rectOf(f, row, col)[i]));
    /** The right border strokes of column E by row, and the bottom border strokes of row 9 by column, that the frame holds in the body (a scrolled row under the column header is painted over by the header: not the formats' business). */
    const rightBorders = (f: Frame) => [...Array(ROWS_IN_FRAME + 1).keys()].map((row) => ({ row, stroke: blueVerticalAt(f, f.right(4) + 0.5).find((s) => s.from[1] === f.top(row) + 0.5) })).filter((b) => b.stroke && f.top(b.row) >= HEADER_H);
    const bottomBorders = (f: Frame) => [...Array(COLS_IN_FRAME + 1).keys()].map((col) => ({ col, stroke: blueHorizontalAt(f, f.bottom(8) + 0.5).find((s) => s.from[0] === f.left(col) + 0.5) })).filter((b) => b.stroke && f.left(b.col) >= HEADER_W);
    it('paints the fill of each formatted cell before its own borders (the thick right edge of E, the thick bottom edge of row 9)', () => {
      const f = frame();
      const rights = rightBorders(f);
      const bottoms = bottomBorders(f);
      expect(rights.length).toBeGreaterThan(5);
      expect(bottoms.length).toBeGreaterThan(5);
      for (const { row, stroke } of rights) {
        const fills = fillOf(f, row, 4);
        expect(fills).toHaveLength(1);
        expect(fills[0].at).toBeLessThan(stroke!.at);
      }
      for (const { col, stroke } of bottoms) {
        const fills = fillOf(f, 8, col);
        expect(fills).toHaveLength(1);
        expect(fills[0].at).toBeLessThan(stroke!.at);
      }
    });

    it('paints every fill of a formatted cell (C3, C13, A6, G6) before every grid line of the frame', () => {
      const f = frame();
      const lines = grid(f);
      expect(lines.length).toBeGreaterThan(0);
      const first = Math.min(...lines.map((g) => g.at));
      for (const [row, col] of [[2, 2], [12, 2], [5, 0], [5, 6], [5, 2]]) {
        const fills = fillOf(f, row, col);
        if (fills.length > 0) expect(fills[0].at).toBeLessThan(first);
      }
      // all the cells of the frame are painted before the grid: no fill can hide a grid line
      expect(Math.max(...f.fills.filter((p) => p.rect[0] >= HEADER_W && p.rect[1] >= HEADER_H).map((p) => p.at))).toBeLessThan(first);
    });

    it('paints the cell where a row and a column cross (C6) with the row fill only, once, and before the grid and the borders of the frame', () => {
      const f = frame();
      const fills = fillOf(f, 5, 2);
      expect(fills.map((p) => p.color)).toEqual([GREEN]);
      expect(Math.min(...grid(f).map((g) => g.at))).toBeGreaterThan(fills[0].at);
      // E6 is in the row: the row fill and no border of column E
      expect(fillOf(f, 5, 4).map((p) => p.color)).toEqual([GREEN]);
    });

    it('does not let what is painted after a border hide all of it: the visible part of every thick border stroke is left', () => {
      const f = frame();
      for (const { stroke } of [...rightBorders(f), ...bottomBorders(f)]) expect(visibleWidth(f, stroke!)).toBeGreaterThanOrEqual(1);
    });

    // The frame paints every border after every fill and grid line of the body, so a 3 px border centred on the shared edge of two cells is
    // not covered by the next cell's fill or by the grid line (it was: only the 1 px left of the edge showed).
    it('does not let a later fill or grid line cover any part of a border stroke', () => {
      const f = frame();
      for (const { stroke } of [...rightBorders(f), ...bottomBorders(f)]) expect(visibleWidth(f, stroke!)).toBe(stroke!.width);
    });

    it('paints every border of the body after every fill and every grid line of the body', () => {
      const f = frame();
      const borders = [...rightBorders(f), ...bottomBorders(f)].map((b) => b.stroke!.at);
      const lastFill = Math.max(...f.fills.filter((p) => p.rect[0] >= HEADER_W && p.rect[1] >= HEADER_H).map((p) => p.at));
      const lastGrid = Math.max(...grid(f).map((g) => g.at));
      expect(Math.min(...borders)).toBeGreaterThan(lastFill);
      expect(Math.min(...borders)).toBeGreaterThan(lastGrid);
    });
  });
});

// visibleWidth on hand-made frames: what covers a border must be drawn LATER and lie on it (a grid line parallel to the border, on one of its pixel columns, across its middle)
describe('visibleWidth, the coverage of a border stroke by what is painted after it', () => {
  const GRID = DEFAULT_THEME.gridLineColor.toLowerCase();
  const line = (from: [number, number], to: [number, number], at: number, color = GRID, width = 1): Stroke => ({ from, to, color, width, at });
  const frameOf = (strokes: Stroke[], fills: Fill[] = []): Frame => ({ fills, strokes, scales: [], left: () => 0, top: () => 0, right: () => 0, bottom: () => 0 });
  const vertical = line([200.5, 100], [200.5, 120], 5, BLUE, 3);
  const horizontal = line([100, 200.5], [140, 200.5], 5, BLUE, 3);

  it('is the full width when nothing is painted after the border', () => {
    expect(visibleWidth(frameOf([vertical]), vertical)).toBe(3);
    expect(visibleWidth(frameOf([horizontal]), horizontal)).toBe(3);
  });

  it('loses the pixel column of a later grid line parallel to the border, vertical or horizontal', () => {
    expect(visibleWidth(frameOf([vertical, line([200.5, 0], [200.5, 400], 9)]), vertical)).toBe(2);
    expect(visibleWidth(frameOf([horizontal, line([0, 200.5], [700, 200.5], 9)]), horizontal)).toBe(2);
  });

  it('loses the column the grid line is on, not the middle one: a line on the edge of the stroke covers one pixel column of three', () => {
    expect(visibleWidth(frameOf([vertical, line([199.5, 0], [199.5, 400], 9)]), vertical)).toBe(2);
    expect(visibleWidth(frameOf([vertical, line([201.5, 0], [201.5, 400], 9)]), vertical)).toBe(2);
    expect(visibleWidth(frameOf([vertical, line([199.5, 0], [199.5, 400], 9), line([200.5, 0], [200.5, 400], 10), line([201.5, 0], [201.5, 400], 11)]), vertical)).toBe(0);
  });

  it('is not covered by a grid line perpendicular to the border, even when its coordinate equals the border pixel position (200.5 and 200.5)', () => {
    expect(visibleWidth(frameOf([vertical, line([0, 200.5], [700, 200.5], 9)]), vertical)).toBe(3);
    expect(visibleWidth(frameOf([horizontal, line([200.5, 0], [200.5, 400], 9)]), horizontal)).toBe(3);
  });

  it('is not covered by a parallel grid line at another coordinate, one that was drawn earlier, or one that does not reach the middle of the border', () => {
    expect(visibleWidth(frameOf([vertical, line([300.5, 0], [300.5, 400], 9)]), vertical)).toBe(3);
    expect(visibleWidth(frameOf([line([200.5, 0], [200.5, 400], 1), vertical]), vertical)).toBe(3);
    expect(visibleWidth(frameOf([vertical, line([200.5, 0], [200.5, 105], 9)]), vertical)).toBe(3);
    expect(visibleWidth(frameOf([vertical, line([200.5, 115], [200.5, 400], 9)]), vertical)).toBe(3);
    // a segment drawn from the bottom up covers just the same
    expect(visibleWidth(frameOf([vertical, line([200.5, 400], [200.5, 0], 9)]), vertical)).toBe(2);
  });

  it('loses the columns a later fill covers across the middle, and only those', () => {
    const fill = (rect: Fill['rect'], at: number): Fill => ({ rect, color: BACKGROUND, at });
    expect(visibleWidth(frameOf([vertical], [fill([200, 90, 60, 40], 9)]), vertical)).toBe(1);
    expect(visibleWidth(frameOf([vertical], [fill([200, 90, 60, 40], 1)]), vertical)).toBe(3);
    expect(visibleWidth(frameOf([vertical], [fill([200, 121, 60, 40], 9)]), vertical)).toBe(3);
    expect(visibleWidth(frameOf([horizontal], [fill([90, 200, 60, 40], 9)]), horizontal)).toBe(1);
  });
});
