import { WorkbookImpl } from '@b32nio/spindle-sheets-core';
import {
  anchorOf, canvasPixelRatio, dateSystemOf, popupStyle, zoomTransform, hideTab, layoutSize, localOffset, pointerInCanvas, sheetViewState, tabColorStyle, tabMenu, unhideTab, visibleTabs, zoomFactor, zoomOptions, ZOOM_STEPS,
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

  it('draws the canvas at the device ratio times the zoom, at least one pixel per pixel', () => {
    expect(canvasPixelRatio(1.5, 2)).toBe(3);
    expect(canvasPixelRatio(0.1, 1)).toBe(1);
    expect(canvasPixelRatio(NaN, 2)).toBe(2);
    expect(canvasPixelRatio(-1, 2)).toBe(2);
    expect(canvasPixelRatio(2)).toBe(2);
  });

  it('offers the steps and the sheet\'s own zoom when it is none of them', () => {
    expect(zoomOptions(100)).toEqual([...ZOOM_STEPS]);
    expect(zoomOptions(90)).toEqual([50, 75, 90, 100, 125, 150, 200, 300, 400]);
    expect(zoomOptions(10)[0]).toBe(10);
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
