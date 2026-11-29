import React from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { CellRenderer, DEFAULT_THEME, TextRenderer, WorkbookImpl, formatNumber, parseDateString } from '@b32nio/spindle-sheets-core';
import { EditOverlay } from './EditOverlay';
import { FormatCellsModal } from './FormatCellsModal';
import { getFormulaBarText } from './FormulaBar';
import { dateSystemOf } from './sheetView';

// The same cell (serial 1000, a date format) in a 1900 and a 1904 workbook: every place that shows or edits it must agree on the date.
const SERIAL = 1000;
const FORMAT = { type: 'date' as const, dateFormat: 'YYYY-MM-DD' };
const iso = (ms: number) => new Date(ms).toISOString().slice(0, 10);
const DATE_1904 = iso(Date.UTC(1904, 0, 1) + SERIAL * 86_400_000);
const DATE_1900 = iso(Date.UTC(1899, 11, 30) + SERIAL * 86_400_000);

function workbookOf(date1904: boolean): WorkbookImpl {
  const workbook = new WorkbookImpl('wb', 'WB');
  workbook.setData({
    id: 'wb',
    name: 'WB',
    activeSheetId: 's',
    defaultRowHeight: 20,
    defaultColWidth: 100,
    date1904,
    stylePool: {},
    formatPool: { f1: FORMAT },
    sheets: [{ id: 's', name: 'S', rowCount: 10, colCount: 10, config: {}, cells: [{ key: '0:0', cell: { value: SERIAL, formatId: 'f1' } }] }],
  });
  return workbook;
}

/** A canvas context that records the text drawn. */
function textDrawn(draw: (ctx: CanvasRenderingContext2D) => void): string[] {
  const texts: string[] = [];
  const state: Record<string, unknown> = { font: '', textAlign: '' };
  const ctx = new Proxy(state, {
    get: (t, k: string) =>
      k in t ? t[k] : (...args: unknown[]) => {
        if (k === 'fillText') texts.push(String(args[0]));
        return k === 'measureText' ? { width: 10 * String(args[0]).length, actualBoundingBoxAscent: 8 } : undefined;
      },
    set: (t, k: string, v) => { t[k] = v; return true; },
  }) as unknown as CanvasRenderingContext2D;
  draw(ctx);
  return texts;
}

beforeAll(() => {
  (globalThis as unknown as { document: unknown }).document = { createElement: () => ({ getContext: () => ({ measureText: (s: string) => ({ width: 10 * s.length }), font: '' }) }) };
});

describe.each([
  ['1900', false, DATE_1900],
  ['1904', true, DATE_1904],
])('a date cell in a %s workbook', (_name, date1904, expected) => {
  const workbook = workbookOf(date1904);
  const cell = workbook.getCell(undefined, 0, 0)!;
  const system = dateSystemOf(workbook);
  const bounds = { x: 0, y: 0, width: 200, height: 20 };

  it('shows the same date in the formula bar, the grid, the hyperlink cell, the date picker and the format dialog sample', () => {
    expect(getFormulaBarText(cell, workbook)).toBe(expected);
    expect(formatNumber(SERIAL, FORMAT, { dateSystem: system })).toBe(expected);

    const renderer = new CellRenderer(DEFAULT_THEME, new TextRenderer(DEFAULT_THEME));
    expect(textDrawn((ctx) => renderer.renderCell(ctx, cell, bounds, undefined, FORMAT, system))).toEqual([expected]);
    expect(textDrawn((ctx) => renderer.renderHyperlinkCell(ctx, cell, bounds, undefined, FORMAT, system))).toEqual([expected]);

    const picker = renderToStaticMarkup(
      <EditOverlay value={String(SERIAL)} onChange={() => {}} onCommit={() => {}} onCancel={() => {}} x={0} y={0} width={100} height={20} cellFormat={FORMAT} dateSystem={system} />
    );
    expect(picker).toContain(`type="date"`);
    expect(picker).toContain(`value="${expected}"`);
  });

  it('shows the sample of a date format in the format dialog as that date, and the formula bar takes the default pattern', () => {
    const modal = renderToStaticMarkup(<FormatCellsModal isOpen currentFormat={FORMAT} sampleValue={SERIAL} dateSystem={system} onClose={() => {}} onApply={() => {}} />);
    expect(modal).toContain(expected.slice(0, 4));
    const bare = workbookOf(date1904);
    bare.getFormatPool().get('f1');
    const noPattern = { ...cell, formatId: 'f1' };
    expect(getFormulaBarText(noPattern, workbook)).toBe(expected);
    const [y, m, d] = expected.split('-');
    const plain = workbookOf(date1904);
    plain.setData({ ...plain.getData(), formatPool: { f1: { type: 'date' } } } as never);
    expect(getFormulaBarText(plain.getCell(undefined, 0, 0), plain)).toBe(`${m}/${d}/${y}`);
  });

  it('types the date back to the serial the cell holds (cell editor input, date picker)', () => {
    expect(parseDateString(expected, system)).toBe(SERIAL);
  });
});

it('the two systems really differ (the cases above are not the same date twice)', () => {
  expect(DATE_1900).not.toBe(DATE_1904);
});

describe('the cell editor picks its input from the cell format', () => {
  const html = (format: { type: 'date' | 'time' | 'datetime' | 'number' } | undefined) =>
    renderToStaticMarkup(<EditOverlay value="1000" onChange={() => {}} onCommit={() => {}} onCancel={() => {}} x={0} y={0} width={100} height={20} cellFormat={format} dateSystem={1904} />);
  it('a date, a time, a date and time input; none for another format or none', () => {
    expect(html({ type: 'date' })).toContain('type="date"');
    expect(html({ type: 'time' })).toContain('type="time"');
    expect(html({ type: 'datetime' })).toContain('type="datetime-local"');
    expect(html({ type: 'datetime' })).toContain(`value="${DATE_1904}T00:00"`);
    for (const f of [{ type: 'number' as const }, undefined]) {
      const out = html(f);
      expect(out).not.toContain('type="date"');
      expect(out).not.toContain('type="time"');
      expect(out).not.toContain('datetime-local');
    }
  });
});
