import { FilterManager, WorkbookImpl } from '@b32nio/spindle-sheets-core';
import {
  anchorOf, canvasPixelRatio, dateSystemOf, filterDisplayOf, filterHiddenRows, fittedPixelRatio, gridHiddenRows, floatingInputStart, layoutSize, MAX_CANVAS_PIXELS, MAX_CANVAS_SIDE, pickerSerialOf, pickerValueOf, popupStyle, zoomTransform, hideTab, localOffset, pointerInCanvas, rowHeightOverrides, rowHiddenInGrid, sheetViewState, tabColorStyle, tabMenu, unhideTab, visibleTabs, zoomFactor, zoomOptions, ZOOM_STEPS,
} from './sheetView';

function book(): { wb: WorkbookImpl; ids: string[] } {
  const wb = new WorkbookImpl('w', 'W');
  wb.addSheet('Two');
  wb.addSheet('Three');
  return { wb, ids: [...wb.sheets.keys()] };
}

describe('tabs', () => {
  it('lists the sheets that have a tab, with their colour; hidden and very hidden ones are absent', () => {
    const { wb, ids } = book();
    wb.getSheet(ids[0]).setTabColor('#FF8800');
    wb.setSheetVisibility(ids[1], 'hidden');
    wb.setSheetVisibility(ids[2], 'veryHidden');
    expect(visibleTabs(wb)).toEqual([{ id: ids[0], name: 'Sheet1', color: '#ff8800' }]);
  });

  it('the menu offers Hide unless it is the only tab, and Unhide lists hidden sheets, never very hidden ones', () => {
    const { wb, ids } = book();
    expect(tabMenu(wb)).toEqual({ canHide: true, hidden: [] });
    wb.setSheetVisibility(ids[1], 'hidden');
    wb.setSheetVisibility(ids[2], 'veryHidden');
    expect(tabMenu(wb)).toEqual({ canHide: false, hidden: [{ id: ids[1], name: 'Two' }] });
  });

  it('hideTab and unhideTab change the workbook, refuse the impossible and never show a very hidden sheet', () => {
    const { wb, ids } = book();
    expect(hideTab(wb, ids[1])).toBe(true);
    expect(hideTab(wb, ids[1])).toBe(false);
    expect(hideTab(wb, 'nope')).toBe(false);
    expect(hideTab(wb, ids[2])).toBe(true);
    expect(hideTab(wb, ids[0])).toBe(false);
    wb.setSheetVisibility(ids[2], 'veryHidden');
    expect(unhideTab(wb, ids[2])).toBe(false);
    expect(wb.getSheet(ids[2]).getVisibility()).toBe('veryHidden');
    expect(unhideTab(wb, ids[1])).toBe(true);
    expect(unhideTab(wb, ids[1])).toBe(false);
    expect(visibleTabs(wb).map((t) => t.id)).toEqual([ids[0], ids[1]]);
  });

  it('draws the tab colour as a bar only for a valid #rrggbb', () => {
    expect(tabColorStyle('#00b050')).toEqual({ borderBottom: '3px solid #00b050' });
    for (const bad of [undefined, '', 'red', '#12', 'url(x)', '#00b050; x']) expect(tabColorStyle(bad)).toEqual({});
  });
});

describe('zoom', () => {
  it.each([[100, 1], [150, 1.5], [10, 0.1], [400, 4]])('zoomFactor(%s) = %s', (p, f) => expect(zoomFactor(p)).toBe(f));
  it.each([NaN, Infinity, 0, 9, 401, -100])('zoomFactor(%s) is 1', (p) => expect(zoomFactor(p)).toBe(1));

  it('lays the grid out at the size that fills the area once scaled', () => {
    expect(layoutSize(1000, 2)).toBe(500);
    expect(layoutSize(1000, 0.5)).toBe(2000);
    expect(layoutSize(1000, 1)).toBe(1000);
    expect(layoutSize(1, 4)).toBe(1);
  });

  it('turns a screen position into the grid\'s own pixels at any scale', () => {
    expect(localOffset(300, 100, 800, 800)).toBe(200);
    expect(localOffset(300, 100, 1600, 800)).toBe(100); // 200% on screen
    expect(localOffset(300, 100, 400, 800)).toBe(400); // 50% on screen
    expect(localOffset(300, 100, 0, 800)).toBe(200); // not laid out yet: no scale
    expect(localOffset(300, 100, 800, 0)).toBe(200);
  });

  it('reads both axes of the canvas', () => {
    const canvas = { getBoundingClientRect: () => ({ left: 10, top: 20, width: 600, height: 300 }), offsetWidth: 300, offsetHeight: 150 };
    expect(pointerInCanvas({ clientX: 110, clientY: 120 }, canvas)).toEqual({ x: 50, y: 50 });
  });

  it('draws the canvas at the device ratio times the zoom (as sharp as the screen, and no larger)', () => {
    expect(canvasPixelRatio(1.5, 2)).toBe(3);
    expect(canvasPixelRatio(0.1, 1)).toBeCloseTo(0.1, 12);
    expect(canvasPixelRatio(NaN, 2)).toBe(2);
    expect(canvasPixelRatio(-1, 2)).toBe(2);
    expect(canvasPixelRatio(2)).toBe(2);
    expect(canvasPixelRatio(1, NaN)).toBe(1);
    expect(canvasPixelRatio(Infinity, 2)).toBe(2);
  });

  it('offers the steps and the sheet\'s own zoom when it is none of them', () => {
    expect(zoomOptions(100)).toEqual([...ZOOM_STEPS]);
    expect(zoomOptions(90)).toEqual([50, 75, 90, 100, 125, 150, 200, 300, 400]);
    expect(zoomOptions(10)[0]).toBe(10);
    expect(zoomOptions(400)).toEqual([...ZOOM_STEPS]);
  });

  it('adds nothing that is not a whole zoom in Excel\'s range (a hostile value never reaches the menu)', () => {
    for (const bad of [NaN, Infinity, -Infinity, 0, 9, 401, -50, 90.5, 1e9]) expect(zoomOptions(bad)).toEqual([...ZOOM_STEPS]);
  });
});

describe('sheetViewState', () => {
  it('is empty for a default sheet and sets grid lines off and the 1904 system when the sheet and the workbook have them', () => {
    const { wb } = book();
    expect(sheetViewState(wb.getSheet(), wb)).toEqual({});
    wb.getSheet().setShowGridLines(false);
    wb.setDate1904(true);
    expect(sheetViewState(wb.getSheet(), wb)).toEqual({ showGridLines: false, dateSystem: 1904 });
  });

  it('carries the painter of the sheet’s conditional formats (S17) when there is one, and nothing when there is none', () => {
    const { wb } = book();
    const painter = wb.getCfPainter(wb.getSheet().id);
    expect(sheetViewState(wb.getSheet(), wb, painter)).toEqual({ conditional: painter });
    expect(sheetViewState(wb.getSheet(), wb, undefined)).toEqual({});
    expect(Object.keys(sheetViewState(wb.getSheet(), wb))).toEqual([]);
  });
});

describe('dateSystemOf', () => {
  it('is 1900 unless the workbook is in the 1904 system', () => {
    expect(dateSystemOf({ date1904: false })).toBe(1900);
    expect(dateSystemOf({ date1904: true })).toBe(1904);
  });
});

describe('canvasPixelRatio reads the device ratio from the window when it has one', () => {
  const g = globalThis as unknown as { window?: unknown };
  afterEach(() => {
    delete g.window;
  });
  it('uses window.devicePixelRatio, 1 when it has none, and 1 without a window', () => {
    g.window = { devicePixelRatio: 3 };
    expect(canvasPixelRatio(2)).toBe(6);
    g.window = {};
    expect(canvasPixelRatio(2)).toBe(2);
    delete g.window;
    expect(canvasPixelRatio(1.5)).toBe(1.5);
  });
});

describe('zoomTransform', () => {
  it('is none at 100% and a scale otherwise', () => {
    expect(zoomTransform(1)).toBeUndefined();
    expect(zoomTransform(1.5)).toBe('scale(1.5)');
    expect(zoomTransform(0.5)).toBe('scale(0.5)');
  });
});

describe('menu placement', () => {
  it('anchors above the left edge of a button', () => expect(anchorOf({ left: 10, top: 700 })).toEqual({ x: 10, y: 700 }));
  it('is fixed to the page, drawn above its point', () => {
    expect(popupStyle(10, 700)).toMatchObject({ position: 'fixed', left: 10, top: 700, transform: 'translateY(-100%)', zIndex: 1000 });
  });
});

// The backing store of the canvas: the layout size times the pixel ratio, in both directions.
describe('the size of the canvas at low zooms and on big areas', () => {
  const backing = (area: { width: number; height: number }, percent: number, dpr: number) => {
    const factor = zoomFactor(percent);
    const width = layoutSize(area.width, factor);
    const height = layoutSize(area.height, factor);
    const ratio = fittedPixelRatio(width, height, canvasPixelRatio(factor, dpr));
    return { width: Math.round(width * ratio), height: Math.round(height * ratio), pixels: width * ratio * height * ratio, ratio };
  };

  it.each([[10], [25], [50], [100], [150], [400]])('at %i%% the backing store is the size of the area on screen', (percent) => {
    for (const dpr of [1, 2]) {
      const b = backing({ width: 1400, height: 800 }, percent, dpr);
      expect(b.pixels).toBeLessThanOrEqual(MAX_CANVAS_PIXELS * (1 + 1e-9));
      // (rounding of the layout size to whole pixels moves it by less than a layout pixel)
      expect(Math.abs(b.width - 1400 * dpr)).toBeLessThanOrEqual(Math.ceil(dpr / zoomFactor(percent)) + 1);
      expect(Math.abs(b.height - 800 * dpr)).toBeLessThanOrEqual(Math.ceil(dpr / zoomFactor(percent)) + 1);
    }
    // (at a device ratio of 3 the area on screen is 10 Mpx: under the limit, drawn at the full ratio)
    expect(backing({ width: 1400, height: 800 }, percent, 3).pixels).toBeLessThanOrEqual(MAX_CANVAS_PIXELS * (1 + 1e-9));
  });

  it('a 4K and an 8K area stay under the limits at every zoom and device ratio, and keep the whole area drawn', () => {
    for (const area of [{ width: 3840, height: 2160 }, { width: 7680, height: 4320 }, { width: 16000, height: 16000 }]) {
      for (const percent of [10, 25, 100, 400]) {
        for (const dpr of [1, 2, 3]) {
          const b = backing(area, percent, dpr);
          expect(b.pixels).toBeLessThanOrEqual(MAX_CANVAS_PIXELS * 1.001);
          expect(Math.max(b.width, b.height)).toBeLessThanOrEqual(MAX_CANVAS_SIDE);
          expect(b.ratio).toBeGreaterThan(0);
        }
      }
    }
  });

  it('lowers the resolution only past a limit, by the area and by the longest side', () => {
    expect(fittedPixelRatio(1000, 1000, 2)).toBe(2);
    expect(fittedPixelRatio(4000, 4000, 1)).toBe(1); // 16 Mpx exactly
    expect(fittedPixelRatio(4000, 8000, 1)).toBeCloseTo(Math.sqrt(16_000_000 / 32_000_000), 12);
    expect(fittedPixelRatio(5000, 5000, 1)).toBeCloseTo(0.8, 12); // 25 Mpx: capped at the platform limit
    expect(fittedPixelRatio(2560, 1250, 2)).toBe(2); // a large high-DPI display (12.8 Mpx) keeps its full ratio
    expect(fittedPixelRatio(40_000, 10, 1)).toBeCloseTo(16_384 / 40_000, 12);
    expect(fittedPixelRatio(10, 40_000, 1)).toBeCloseTo(16_384 / 40_000, 12);
    expect(fittedPixelRatio(14_000, 8_000, 1)).toBeLessThan(0.4); // the 112 Mpx grid of 10% on a 1400 x 800 area, drawn at 1 pixel per layout pixel
  });

  it('never takes the ratio below what 100% needs unless the platform limit is passed (every zoom, large areas)', () => {
    for (const area of [{ width: 2560, height: 1250 }, { width: 3840, height: 2160 }, { width: 1920, height: 1080 }]) {
      for (const dpr of [1, 1.5, 2]) {
        const needed = fittedPixelRatio(area.width, area.height, canvasPixelRatio(1, dpr));
        const within = area.width * area.height * dpr * dpr <= MAX_CANVAS_PIXELS && Math.max(area.width, area.height) * dpr <= MAX_CANVAS_SIDE;
        // within the limits at 100%: the ratio is the device ratio itself
        if (within) expect(needed).toBe(dpr);
        for (const percent of [10, 25, 50, 75, 150, 400]) {
          const b = backing(area, percent, dpr);
          // at a zoom the ratio is the device ratio times the factor (the full ratio needed there) wherever 100% needs no cut
          if (within) expect(b.ratio).toBeCloseTo(canvasPixelRatio(zoomFactor(percent), dpr), 12);
          expect(b.pixels).toBeLessThanOrEqual(MAX_CANVAS_PIXELS * (1 + 1e-9));
        }
      }
    }
    // a 2560 x 1250 area at a ratio of 2 and zoom 100%: the canvas is drawn at ratio 2
    expect(backing({ width: 2560, height: 1250 }, 100, 2).ratio).toBe(2);
    // above the platform limit it is cut back, and not below what fits
    const big = backing({ width: 4000, height: 3000 }, 100, 2);
    expect(big.pixels).toBeCloseTo(MAX_CANVAS_PIXELS, -3);
    expect(big.ratio).toBeLessThan(2);
  });

  it('leaves a size that is not one alone', () => {
    expect(fittedPixelRatio(0, 100, 2)).toBe(2);
    expect(fittedPixelRatio(100, NaN, 2)).toBe(2);
    expect(fittedPixelRatio(100, 100, 0)).toBe(0);
  });

  it('CanvasGrid fits the ratio it sets (source guard: the grid component is not instrumented)', () => {
    // eslint-disable-next-line @typescript-eslint/no-require-imports
    const source: string = require('fs').readFileSync(require('path').join(__dirname, 'CanvasGrid.tsx'), 'utf8');
    expect(source).toContain('setPixelRatio(fittedPixelRatio(width, height, canvasPixelRatio(zoom)))');
  });
});

describe('the floating formula input at a zoom (it is outside the zoom layer, the cell is in grid pixels)', () => {
  const cell = { x: 200, y: 100, width: 80, height: 20 };
  const area = { width: 1200, height: 700 };

  it('is below the cell at 100%, 4px under it', () => {
    expect(floatingInputStart(cell, 1, area)).toEqual({ x: 200, y: 124 });
  });

  it('follows the cell on screen at other zooms (the corner is scaled, the gap and the size are not)', () => {
    expect(floatingInputStart(cell, 1.5, area)).toEqual({ x: 300, y: 100 * 1.5 + 20 * 1.5 + 4 });
    expect(floatingInputStart(cell, 0.5, area)).toEqual({ x: 100, y: 50 + 10 + 4 });
    // the screen position of the cell's bottom left corner is the same point the input hangs from, at every zoom
    for (const f of [0.1, 0.5, 1, 1.5, 4]) {
      const p = floatingInputStart(cell, f, { width: 100_000, height: 100_000 });
      expect(p.x).toBeCloseTo(cell.x * f, 9);
      expect(p.y).toBeCloseTo((cell.y + cell.height) * f + 4, 9);
    }
  });

  it('is kept inside the area: left of the right edge, above the cell when there is no room below', () => {
    expect(floatingInputStart({ x: 1100, y: 100, width: 80, height: 20 }, 1, area).x).toBe(1200 - 280 - 8);
    expect(floatingInputStart({ x: 1100, y: 100, width: 80, height: 20 }, 1.5, area).x).toBe(1200 - 280 - 8);
    expect(floatingInputStart({ x: 10, y: 640, width: 80, height: 20 }, 1, area)).toEqual({ x: 10, y: 640 - 80 - 4 });
    expect(floatingInputStart({ x: 10, y: 640, width: 80, height: 20 }, 1.5, area)).toEqual({ x: 15, y: 640 * 1.5 - 84 });
    expect(floatingInputStart({ x: 10, y: 5, width: 80, height: 20 }, 1, { width: 1200, height: 60 })).toEqual({ x: 10, y: 8 });
    expect(floatingInputStart({ x: 0, y: 0, width: 80, height: 20 }, 1, { width: 100, height: 700 }).x).toBe(8);
  });

  it('is the top left corner without a cell, and treats a zoom that is not one as 100%', () => {
    expect(floatingInputStart(null, 2, area)).toEqual({ x: 8, y: 8 });
    expect(floatingInputStart(cell, NaN, area)).toEqual(floatingInputStart(cell, 1, area));
    expect(floatingInputStart(cell, -2, area)).toEqual(floatingInputStart(cell, 1, area));
    expect(floatingInputStart(cell, 0, area)).toEqual(floatingInputStart(cell, 1, area));
  });

  it('WorkbookCanvas places it with this function (source guard: the component is not instrumented)', () => {
    // eslint-disable-next-line @typescript-eslint/no-require-imports
    const source: string = require('fs').readFileSync(require('path').join(__dirname, 'WorkbookCanvas.tsx'), 'utf8');
    expect(source).toContain('floatingInputStart(editingCellPosRef.current, zoom, { width: canvasAreaWidth, height: canvasAreaHeight })');
  });
});

describe('the date and time pickers read and write serials in the workbook\'s system', () => {
  it('shows a serial as the input\'s value', () => {
    expect(pickerValueOf('1000', 'date', 1904)).toBe('1906-09-27');
    expect(pickerValueOf('1000', 'date')).toBe('1902-09-26');
    // (the time of day is not shown: excelDateToJS keeps whole days, as before this change)
    expect(pickerValueOf('1000.5', 'datetime', 1904)).toBe('1906-09-27T00:00');
    expect(pickerValueOf('0.25', 'time', 1900)).toMatch(/^\d\d:\d\d$/);
  });
  it('is empty for text that is no number or no picker', () => {
    expect(pickerValueOf('abc', 'date')).toBe('');
    expect(pickerValueOf('1000', undefined)).toBe('');
  });
  it('turns what was picked back into the serial, the inverse of the above in both systems', () => {
    for (const system of [1900, 1904] as const) {
      expect(pickerSerialOf(pickerValueOf('1000', 'date', system), 'date', system)).toBe('1000');
      expect(pickerSerialOf(pickerValueOf('1000.5', 'datetime', system), 'datetime', system)).toBe('1000');
      expect(pickerSerialOf('1906-09-27T12:00', 'datetime', 1904)).toBe('1000.5');
    }
    expect(pickerSerialOf('', 'date')).toBe('');
    expect(pickerSerialOf('x', undefined)).toBe('x');
    // a time alone takes today's date, in the system
    expect(pickerSerialOf('10:30', 'time', 1900, '2020-01-01')).toBe('43831');
    expect(pickerSerialOf('10:30', 'time', 1904, '2020-01-01')).toBe(String(43831 - 1462));
  });
});

describe('filter display and hidden rows', () => {
  const filtered = () => {
    const wb = new WorkbookImpl('w', 'W');
    const sheet = wb.getSheet();
    wb.setCellValue(undefined, 0, 0, 'H');
    [1.5, 2, 1.5].forEach((value, i) => wb.setCell(undefined, i + 1, 0, { value, format: { type: 'number', decimalPlaces: 2 } } as never));
    wb.setFilter(0, { column: 0, type: 'text', criteria: { type: 'custom', values: new Set(['1.50']) } });
    return { wb, sheet };
  };

  it('filterDisplayOf is the pool and date system, the same object until they change', () => {
    const wb = new WorkbookImpl('w', 'W');
    const a = filterDisplayOf(wb);
    expect(a).toEqual({ formats: wb.getFormatPool(), dateSystem: 1900 });
    expect(filterDisplayOf(wb)).toBe(a);
    wb.setDate1904(true);
    const b = filterDisplayOf(wb);
    expect(b).not.toBe(a);
    expect(b.dateSystem).toBe(1904);
    expect(filterDisplayOf(wb)).toBe(b);
  });

  it('filterHiddenRows matches the text the cells show and is the same set until the sheet changes', () => {
    const { wb, sheet } = filtered();
    const first = filterHiddenRows(sheet, wb);
    expect([...first]).toEqual([2]);
    expect(filterHiddenRows(sheet, wb)).toBe(first);
    expect(FilterManager.getHiddenRows(sheet, sheet.getFilters()).size).toBe(3);
    wb.setCellValue(undefined, 3, 0, 5);
    expect([...filterHiddenRows(sheet, wb)].sort()).toEqual([2, 3]);
  });

  it('gridHiddenRows is the rows the sheet hides and the rows its filters hide, and nothing for a sheet with neither', () => {
    const { wb, sheet } = filtered();
    sheet.hideRow(7);
    expect([...gridHiddenRows(sheet, wb)].sort()).toEqual([2, 7]);
    const plain = new WorkbookImpl('w2', 'W');
    expect(gridHiddenRows(plain.getSheet(), plain).size).toBe(0);
  });

  it('gridHiddenRows of a sheet that hides no row itself is the filters\' rows within the sheet, the same as the walk over every row gives', () => {
    const { wb, sheet } = filtered();
    expect([...gridHiddenRows(sheet, wb)]).toEqual([2]);
    sheet.rowCount = 2;
    expect(gridHiddenRows(sheet, wb).size).toBe(0);
    sheet.rowCount = 100;
    sheet.hideRow(7);
    sheet.showRow(7);
    expect([...gridHiddenRows(sheet, wb)]).toEqual([2]);
  });

  it('rowHeightOverrides lists the rows whose height is not the grid\'s, and walks no row for a sheet with the default and none of its own', () => {
    const wb = new WorkbookImpl('w', 'W');
    const sheet = wb.getSheet();
    const walked = jest.spyOn(sheet, 'getRowHeight');
    expect(rowHeightOverrides(sheet, 20).size).toBe(0);
    expect(walked).not.toHaveBeenCalled();
    expect([...rowHeightOverrides(sheet, 25).keys()].length).toBe(sheet.rowCount);
    sheet.config.defaultRowHeight = undefined;
    expect(rowHeightOverrides(sheet, 20).size).toBe(0);
    sheet.setRowHeight(3, 40);
    expect([...rowHeightOverrides(sheet, 20)]).toEqual([[3, 40]]);
    expect(walked).toHaveBeenCalled();
  });

  it('rowHiddenInGrid is the one rule: hidden by the sheet or by a filter', () => {
    const { wb, sheet } = filtered();
    sheet.hideRow(7);
    const filteredRows = filterHiddenRows(sheet, wb);
    expect([2, 7, 3].map((r) => rowHiddenInGrid(sheet, filteredRows, r))).toEqual([true, true, false]);
  });
});
