import { exportXlsx } from '@b32nio/spindle-io/xlsx';
import type { SpreadsheetCell, SpreadsheetCfRule, SpreadsheetConditionalFormat } from '@b32nio/spindle-shared/export/xlsx';
import { CF_ICON_SPECS, drawCfIcon, type CfIconContext } from '../cf-icons';
import type { CfPainter } from '../cf-eval';
import { importFromXlsx } from '../export/xlsx';
import type { SheetImpl } from '../sheet';
import type { Cell } from '../types';
import { WorkbookImpl } from '../workbook';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { CF_BAR_INSET_X, CF_BAR_INSET_Y, CF_ICON_MAX, CF_ICON_PAD } from './cell-renderer';
import { CanvasRenderer } from './renderer';
import { recorder } from '../test-support/recorder';
import type { RenderState } from './types';

// What the canvas draws for conditional formats, through the REAL chain: a file written by the real writer, opened by the real reader into a real workbook, painted by the real renderer on a recording 2D context (no
// pixels): colour scale fills, data bars, the vector paths of every icon of the 17 sets, a rule's fill, font, borders and number format over a cell that has its own style, merged regions, and the frame's budgets.

const HEADER_W = 40;
const HEADER_H = 20;
const ROW = 20;
const COL = 60;
const cellX = (col: number): number => HEADER_W + col * COL;
const cellY = (row: number): number => HEADER_H + row * ROW;

interface Opened {
  wb: WorkbookImpl;
  sheet: SheetImpl;
}

/** A workbook opened from a file with these cells and conditional format blocks. */
async function open(cells: Record<string, SpreadsheetCell>, blocks: SpreadsheetConditionalFormat[], extra: { mergedRanges?: Array<{ startRow: number; startCol: number; endRow: number; endCol: number }> } = {}): Promise<Opened> {
  const bytes = await exportXlsx({ sheets: [{ name: 'S', cells: new Map(Object.entries(cells)), conditionalFormats: blocks, ...(extra.mergedRanges ? { mergedRanges: extra.mergedRanges } : {}) }] });
  const wb = new WorkbookImpl('wb', 'WB');
  await importFromXlsx(bytes, wb);
  return { wb, sheet: wb.getSheet() as SheetImpl };
}

const block = (rules: SpreadsheetCfRule[], endRow = 9, col = 0): SpreadsheetConditionalFormat => ({ ranges: [{ startRow: 0, startCol: col, endRow, endCol: col }], rules });
const column = (values: unknown[], col = 0): Record<string, SpreadsheetCell> => Object.fromEntries(values.map((v, i) => [`${i}:${col}`, { value: v as number }]));

function stateOf(opened: Opened, painter: CfPainter | undefined, extra: Partial<RenderState> = {}): RenderState {
  const cells = new Map<string, Cell>();
  for (const [row, col, cell] of opened.sheet.entries()) cells.set(`${row}:${col}`, cell);
  return {
    cells,
    styles: opened.wb.getStylePool().getAllStyles(),
    formats: opened.wb.getFormatPool().getAllFormats(),
    selection: null,
    activeCell: null,
    editingCell: null,
    rowHeights: new Map(),
    colWidths: new Map(),
    rowCount: 12,
    colCount: 5,
    mergedRegions: opened.sheet.getMergedRegions(),
    ...(painter === undefined ? {} : { conditional: painter }),
    ...extra,
  };
}

/** One frame of the state, on a fresh recorder: every call the renderer made. */
function frame(state: RenderState, onRenderer?: (r: CanvasRenderer) => void): string[] {
  const { ctx, log } = recorder();
  const canvas = { getContext: () => ctx, getBoundingClientRect: () => ({ width: 300, height: 300 }), width: 300, height: 300, style: {} } as unknown as HTMLCanvasElement;
  const r = new CanvasRenderer({ canvas, devicePixelRatio: 1, defaultRowHeight: ROW, defaultColWidth: COL, headerHeight: HEADER_H, headerWidth: HEADER_W });
  r.calculateVisibleRangeForDimensions(state.rowCount, state.colCount, state.rowHeights, state.colWidths, new Set(), new Set(), 0, 0);
  r.setState(state);
  onRenderer?.(r);
  r.renderNow();
  r.destroy();
  return log;
}

/** The calls the context sees for the content of `draw`, as the renderer brackets an icon. */
function recording(draw: (ctx: CfIconContext) => void): string[] {
  const { ctx, log } = recorder();
  draw(ctx as unknown as CfIconContext);
  return log;
}

/** Whether `needle` is in `hay` as one run of consecutive entries. */
function contains(hay: readonly string[], needle: readonly string[]): boolean {
  outer: for (let i = 0; i + needle.length <= hay.length; i++) {
    for (let j = 0; j < needle.length; j++) if (hay[i + j] !== needle[j]) continue outer;
    return true;
  }
  return false;
}

/** The texts drawn in the cells (not the ones of the headers), with where: `fillText("1.5",44,30)`. */
function cellTexts(log: string[]): Array<{ text: string; x: number; y: number }> {
  const out: Array<{ text: string; x: number; y: number }> = [];
  for (const l of log) {
    const m = /^fillText\("(.*)",([\d.-]+),([\d.-]+)\)$/.exec(l);
    if (m !== null && Number(m[2]) >= HEADER_W && Number(m[3]) >= HEADER_H) out.push({ text: m[1], x: Number(m[2]), y: Number(m[3]) });
  }
  return out;
}
const textsOf = (log: string[]): string[] => cellTexts(log).map((t) => t.text);
const textXs = (log: string[]): number[] => cellTexts(log).map((t) => t.x);

beforeAll(() => {
  Object.assign(globalThis, { requestAnimationFrame: () => 1, cancelAnimationFrame: () => undefined });
  (globalThis as unknown as { document: unknown }).document = { createElement: () => ({ getContext: () => recorder().ctx }) };
});

describe('colour scales and data bars', () => {
  it('a colour scale is the background of the cell: each cell’s fill is its colour, before the grid lines', async () => {
    const o = await open(column([0, 50, 100]), [block([{ kind: 'colorScale', priority: 1, stops: [{ value: { type: 'min' }, color: '#000000' }, { value: { type: 'max' }, color: '#ffffff' }] }])]);
    const log = frame(stateOf(o, o.wb.getCfPainter(o.sheet.id)));
    for (const [row, color] of [[0, '#000000'], [1, '#808080'], [2, '#ffffff']] as const) expect(contains(log, [`fillStyle=${color}`, `fillRect(${cellX(0)},${cellY(row)},${COL},${ROW})`])).toBe(true);
    // (the backgrounds are all painted before the first grid line)
    const grid = log.findIndex((l) => l.startsWith('strokeStyle=#e2e2e2'));
    expect(log.indexOf(`fillRect(${cellX(0)},${cellY(2)},${COL},${ROW})`)).toBeLessThan(grid);
  });

  it('a data bar is a rectangle after the background of the cell: at the left, one pixel and two inside, as long as the bar says, in the bar’s colour', async () => {
    const o = await open(column([0, 50, 100]), [block([{ kind: 'dataBar', priority: 1, min: { type: 'min' }, max: { type: 'max' }, color: '#638ec6' }])]);
    const log = frame(stateOf(o, o.wb.getCfPainter(o.sheet.id)));
    for (const [row, length] of [[0, 0.1], [1, 0.5], [2, 0.9]] as const) {
      const at = log.indexOf(`fillRect(${cellX(0)},${cellY(row)},${COL},${ROW})`);
      expect(at).toBeGreaterThan(-1);
      expect(log.slice(at + 1, at + 3)).toEqual(['fillStyle=#638ec6', `fillRect(${cellX(0) + 1},${cellY(row) + 2},${Math.round((COL - 2) * length * 1000) / 1000},${ROW - 4})`]);
    }
  });

  it('a data bar with showValue false has no text, and a cell with no room for a bar has none', async () => {
    const o = await open(column([1, 5]), [block([{ kind: 'dataBar', priority: 1, min: { type: 'min' }, max: { type: 'max' }, color: '#638ec6', showValue: false }])]);
    const log = frame(stateOf(o, o.wb.getCfPainter(o.sheet.id)));
    expect(textsOf(log)).toEqual([]);
    const thin = stateOf(o, o.wb.getCfPainter(o.sheet.id), { rowHeights: new Map([[0, 4], [1, 4]]) });
    const narrow = frame(thin);
    expect(narrow.filter((l) => l.startsWith('fillStyle=#638ec6'))).toEqual([]);
  });
});

describe('icons', () => {
  const thresholds = (n: number) => Array.from({ length: n }, (_, i) => ({ type: 'num' as const, value: String(i) }));

  it.each([...CF_ICON_SPECS].map(([set, list]) => [set, list.length] as const))('%s: the cell with value n has the n-th icon of the set drawn as the table says (path commands in its own colour), before its text, which moves right', async (set, size) => {
    const o = await open(column(Array.from({ length: size }, (_, i) => i)), [block([{ kind: 'iconSet', priority: 1, iconSet: set, thresholds: thresholds(size) }])]);
    const painter = o.wb.getCfPainter(o.sheet.id);
    const withCf = frame(stateOf(o, painter));
    const without = frame(stateOf(o, undefined));
    for (let i = 0; i < size; i++) {
      // (16 pixels square, 2 pixels from the left, centred on the 20 pixel row)
      const expected = ['save()', ...recording((ctx) => drawCfIcon(ctx, set, i, cellX(0) + 2, cellY(i) + 2, 16)), 'restore()'];
      expect(contains(withCf, expected)).toBe(true);
      // (and the sequence is path commands and the colour only)
      expect(expected.slice(1, -1).every((c) => /^(beginPath|moveTo|lineTo|arc|closePath|fill|stroke)\(|^(fillStyle|strokeStyle|lineWidth)=/.test(c))).toBe(true);
    }
    // the text of each cell starts 18 pixels (the icon and its margin) later than it did
    const [a, b] = [textXs(withCf), textXs(without)];
    expect(a).toHaveLength(size);
    a.forEach((x, i) => expect(x - b[i]).toBeCloseTo(18, 5));
    expect(CF_ICON_SPECS.get(set)).toHaveLength(size);
  });

  it('showValue false draws the icon and not the text; reverse draws the other end of the set', async () => {
    const o = await open(column([0, 2]), [block([{ kind: 'iconSet', priority: 1, iconSet: '3Arrows', thresholds: thresholds(3), showValue: false, reverse: true }])]);
    const log = frame(stateOf(o, o.wb.getCfPainter(o.sheet.id)));
    expect(textsOf(log)).toEqual([]);
    // (value 0 is the last icon of the set, value 2 the first)
    expect(contains(log, ['save()', ...recording((ctx) => drawCfIcon(ctx, '3Arrows', 2, cellX(0) + 2, cellY(0) + 2, 16)), 'restore()'])).toBe(true);
    expect(contains(log, ['save()', ...recording((ctx) => drawCfIcon(ctx, '3Arrows', 0, cellX(0) + 2, cellY(1) + 2, 16)), 'restore()'])).toBe(true);
  });

  it('the icon is the cell’s height less 4 pixels when that is under 16, and none is drawn (the text stays) when the cell has no room', async () => {
    const o = await open(column([0, 1]), [block([{ kind: 'iconSet', priority: 1, iconSet: '3Arrows', thresholds: thresholds(3) }])]);
    const small = frame(stateOf(o, o.wb.getCfPainter(o.sheet.id), { rowHeights: new Map([[0, 14]]) }));
    expect(contains(small, ['save()', ...recording((ctx) => drawCfIcon(ctx, '3Arrows', 0, cellX(0) + 2, cellY(0) + 2, 10)), 'restore()'])).toBe(true);
    const sizes = { rowHeights: new Map([[0, 4]]), colWidths: new Map([[0, 10]]) };
    const none = frame(stateOf(o, o.wb.getCfPainter(o.sheet.id), sizes));
    // (the text is where it would be with no conditional format at all, and no icon colour was set)
    expect(textsOf(none)).toHaveLength(2);
    expect(textXs(none)).toEqual(textXs(frame(stateOf(o, undefined, sizes))));
    expect(none.some((l) => l === 'fillStyle=#e03b3b' || l === 'fillStyle=#f2c200' || l === 'fillStyle=#2ea44f')).toBe(false);
  });
});

describe('a rule’s own format over a cell that has a style (S6)', () => {
  it('the rule’s fill, font colour, switched-off italic, borders and number format are laid over the cell’s own style, and a cell the rule is not true of keeps its own look', async () => {
    const own = { bold: true, italic: true, fontColor: '#111111', backgroundColor: '#eeeeee', border: { bottom: { style: 'thin' as const, color: '#222222' } } };
    const o = await open(
      { '0:0': { value: 1.5, style: own, numberFormat: { code: '0.0' } }, '1:0': { value: 0.5, style: own, numberFormat: { code: '0.0' } } },
      [
        block([
          {
            kind: 'cellIs',
            operator: 'greaterThan',
            formulas: ['1'],
            priority: 1,
            format: { numberFormat: { code: '0.00 "x"' }, style: { fontColor: '#9c0006', backgroundColor: '#ffc7ce', italic: false, border: { top: { style: 'thin', color: '#ff0000' } } } },
          },
        ]),
      ]
    );
    const log = frame(stateOf(o, o.wb.getCfPainter(o.sheet.id)));
    // the first cell: the rule's fill (and not the cell's), the number format of the rule, the font colour of the rule, bold kept and italic switched off
    const first = log.indexOf(`fillRect(${cellX(0)},${cellY(0)},${COL},${ROW})`);
    expect(log[first - 1]).toBe('fillStyle=#ffc7ce');
    const text = log.findIndex((l) => l.startsWith('fillText("1.50 x"'));
    expect(text).toBeGreaterThan(-1);
    expect(log.slice(text - 3, text)).toEqual(['font=normal bold 11px Arial', 'fillStyle=#9c0006', 'textAlign=left']);
    // borders: the rule's top and the cell's own bottom (both in the one pass that draws every border)
    expect(log.some((l) => l === 'strokeStyle=#ff0000')).toBe(true);
    expect(log.some((l) => l === 'strokeStyle=#222222')).toBe(true);
    // the second cell is not under the rule: its own fill, its own number format, its own italic
    const second = log.indexOf(`fillRect(${cellX(0)},${cellY(1)},${COL},${ROW})`);
    expect(log[second - 1]).toBe('fillStyle=#eeeeee');
    const plain = log.findIndex((l) => l.startsWith('fillText("0.5"'));
    expect(log[plain - 3]).toBe('font=italic bold 11px Arial');
    expect(log[plain - 2]).toBe('fillStyle=#111111');
  });

  it('a rule’s solid fill over a cell with a pattern fill replaces the pattern (the fill is one group), and a cell the rule is not true of keeps its pattern', async () => {
    const own = { fillPattern: 'darkGrid', patternColor: '#123456', backgroundColor: '#eeeeee' };
    const o = await open(
      { '0:0': { value: 5, style: own }, '1:0': { value: 0, style: own } },
      [block([{ kind: 'cellIs', operator: 'greaterThan', formulas: ['1'], priority: 1, format: { style: { backgroundColor: '#ffc7ce' } } }], 1, 0)]
    );
    const log = frame(stateOf(o, o.wb.getCfPainter(o.sheet.id)));
    const fillOf = (row: number): string => log[log.indexOf(`fillRect(${cellX(0)},${cellY(row)},${COL},${ROW})`) - 1];
    expect(fillOf(0)).toBe('fillStyle=#ffc7ce');
    // (the other cell is drawn with its pattern: not the rule's colour)
    expect(fillOf(1)).not.toBe('fillStyle=#ffc7ce');
    expect(fillOf(1)).toMatch(/^fillStyle=#/);
    // (no colour of the pattern is drawn over the rule's fill: the cell is the rule's colour alone)
    const patternFlat = fillOf(1);
    const first = log.indexOf(`fillRect(${cellX(0)},${cellY(0)},${COL},${ROW})`);
    const second = log.indexOf(`fillRect(${cellX(0)},${cellY(1)},${COL},${ROW})`);
    expect(log.slice(first + 1, second - 1).filter((l) => l === patternFlat)).toEqual([]);
  });

  it('the rule is laid over the format of the row or the column too, for an empty cell', async () => {
    const o = await open({ '0:1': { value: 1 } }, [block([{ kind: 'expression', formula: 'TRUE', priority: 1, format: { style: { backgroundColor: '#ffc7ce' } } }], 1, 0)]);
    const log = frame(stateOf(o, o.wb.getCfPainter(o.sheet.id)));
    expect(log[log.indexOf(`fillRect(${cellX(0)},${cellY(1)},${COL},${ROW})`) - 1]).toBe('fillStyle=#ffc7ce');
  });
});

describe('merged regions and the editing cell', () => {
  it('a merged region has the conditional format of its anchor cell, over its whole area', async () => {
    const o = await open(
      { '0:0': { value: 5 }, '1:0': { value: 1 } },
      [block([{ kind: 'cellIs', operator: 'greaterThan', formulas: ['2'], priority: 1, format: { style: { backgroundColor: '#ffc7ce' } } }])],
      { mergedRanges: [{ startRow: 0, startCol: 0, endRow: 1, endCol: 1 }] }
    );
    const log = frame(stateOf(o, o.wb.getCfPainter(o.sheet.id)));
    expect(log[log.indexOf(`fillRect(${cellX(0)},${cellY(0)},${2 * COL},${2 * ROW})`) - 1]).toBe('fillStyle=#ffc7ce');
  });

  it('the editing cell has no conditional format (its empty background only)', async () => {
    const o = await open(column([0, 50, 100]), [block([{ kind: 'dataBar', priority: 1, min: { type: 'min' }, max: { type: 'max' }, color: '#638ec6' }])]);
    const log = frame(stateOf(o, o.wb.getCfPainter(o.sheet.id), { editingCell: { row: 1, col: 0 } }));
    expect(log.filter((l) => l === 'fillStyle=#638ec6')).toHaveLength(2);
  });
});

describe('the frame and the painter', () => {
  it('without a painter, and with one that has nothing for any cell, the same calls are made', async () => {
    const o = await open(column([1, 2, 3]), [block([{ kind: 'cellIs', operator: 'greaterThan', formulas: ['100'], priority: 1, format: { style: { bold: true } } }])]);
    expect(frame(stateOf(o, o.wb.getCfPainter(o.sheet.id)))).toEqual(frame(stateOf(o, undefined)));
  });

  it('asks the painter for a new frame once per frame and resolves each visible cell once for each region', async () => {
    const o = await open(column([1, 2, 3]), [block([{ kind: 'expression', formula: 'TRUE', priority: 1, format: { style: { bold: true } } }])]);
    const real = o.wb.getCfPainter(o.sheet.id);
    const calls: string[] = [];
    const spy: CfPainter = { begin: () => (calls.push('begin'), real.begin()), resolve: (r, c, cell) => (calls.push(`${r}:${c}`), real.resolve(r, c, cell)), status: real.status, get version() { return real.version; } };
    frame(stateOf(o, spy, { rowCount: 3, colCount: 1 }));
    expect(calls[0]).toBe('begin');
    expect(calls.filter((c) => c === 'begin')).toHaveLength(1);
    expect(calls.slice(1)).toEqual(['0:0', '1:0', '2:0']);
  });

  it('a painter that ran out of room asks for another frame: the renderer paints again after the frame it is in, and the next frame has the cells the first left out', async () => {
    const o = await open(column([1, 2, 3, 4]), [block([{ kind: 'expression', formula: 'TRUE', priority: 1, format: { style: { bold: true } } }])]);
    const callbacks: Array<() => void> = [];
    Object.assign(globalThis, { requestAnimationFrame: (cb: () => void) => (callbacks.push(cb), callbacks.length), cancelAnimationFrame: () => undefined });
    const held: { renderer?: CanvasRenderer } = {};
    const painter = o.wb.getCfPainter(o.sheet.id, { limits: { cellsPerResolve: 2 }, onInvalidate: () => held.renderer?.invalidate() });
    const { ctx, log } = recorder();
    const canvas = { getContext: () => ctx, getBoundingClientRect: () => ({ width: 300, height: 300 }), width: 300, height: 300, style: {} } as unknown as HTMLCanvasElement;
    const renderer = new CanvasRenderer({ canvas, devicePixelRatio: 1, defaultRowHeight: ROW, defaultColWidth: COL, headerHeight: HEADER_H, headerWidth: HEADER_W });
    held.renderer = renderer;
    const state = stateOf(o, painter, { rowCount: 4, colCount: 1 });
    renderer.calculateVisibleRangeForDimensions(4, 1, state.rowHeights, state.colWidths, new Set(), new Set(), 0, 0);
    renderer.setState(state);
    callbacks.length = 0;
    renderer.renderNow();
    // the first frame gave bold to two cells; the painter said so and the renderer has asked for a frame
    expect(painter.status.overBudget).toBeGreaterThan(0);
    expect(callbacks).toHaveLength(1);
    const bolds = (): number => log.filter((l) => l === 'font=normal bold 11px Arial').length;
    expect(bolds()).toBe(2);
    callbacks.shift()?.();
    // (the second frame: the two cells that had their result keep it, the other two get theirs)
    expect(bolds()).toBe(2 + 4);
    renderer.destroy();
    Object.assign(globalThis, { requestAnimationFrame: () => 1, cancelAnimationFrame: () => undefined });
  });
});

describe('the figures of the drawing as the document quotes them', () => {
  const doc = readFileSync(join(__dirname, '../../../../documentation/sheets/conditional-formatting.md'), 'utf8');
  it('the icon is the cell’s height less 4 pixels and at most 16, 2 pixels from the edge; the bar is inside a margin of 1 and 2 pixels', () => {
    expect(CF_ICON_MAX).toBe(16);
    expect(doc).toContain('`min(cell height - 4, 16)`');
    expect(CF_ICON_PAD).toBe(2);
    expect(doc).toContain('2 pixels from its edge');
    expect([CF_BAR_INSET_X, CF_BAR_INSET_Y]).toEqual([1, 2]);
    expect(doc).toContain('x + 1, y + 2');
    expect(doc).toContain("the cell's height less 4");
  });
});
