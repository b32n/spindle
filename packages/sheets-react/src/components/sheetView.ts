import { filterHiddenRowsOf, dateStringToExcelSerial, dateTimeStringToExcelSerial, excelDateToJS } from '@b32nio/spindle-sheets-core';
import type { CfPainter, FilterDisplay, SheetImpl, WorkbookImpl } from '@b32nio/spindle-sheets-core';

// What the sheet tabs and the grid take from the sheet properties (S7): which sheets have a tab, how a tab is coloured, what the tab menu
// offers, and how a zoom scales the grid. Pure functions: the components only call them.

/** A sheet that has a tab: hidden and very hidden sheets do not. */
export interface TabInfo {
  id: string;
  name: string;
  /** `#rrggbb` or `undefined`. */
  color?: string;
}

export function visibleTabs(workbook: WorkbookImpl): TabInfo[] {
  return workbook.getVisibleSheetIds().map((id) => {
    const sheet = workbook.getSheet(id);
    return { id, name: sheet.name, color: sheet.getTabColor() };
  });
}

/** The style that draws a tab's colour: a bar along its bottom edge (`undefined` colour: none). The colour is a validated `#rrggbb`; anything else draws nothing. */
export function tabColorStyle(color: string | undefined): { borderBottom?: string } {
  return color !== undefined && /^#[0-9a-f]{6}$/i.test(color) ? { borderBottom: `3px solid ${color}` } : {};
}

export interface TabMenu {
  /** Hide is offered unless this is the only sheet with a tab. */
  canHide: boolean;
  /** The sheets Unhide lists: `hidden` ones only, never `veryHidden`. */
  hidden: Array<{ id: string; name: string }>;
}

export function tabMenu(workbook: WorkbookImpl): TabMenu {
  return {
    canHide: workbook.getVisibleSheetIds().length > 1,
    hidden: workbook.getHiddenSheetIds().map((id) => ({ id, name: workbook.getSheet(id).name })),
  };
}

/** The zoom steps the zoom control offers (percent); the sheet's own zoom is added when it is none of them. */
export const ZOOM_STEPS: readonly number[] = [50, 75, 100, 125, 150, 200, 300, 400];

export function zoomOptions(current: number): number[] {
  // (only a whole zoom in Excel's range, 10 to 400, is a step of its own: anything else would put a nonsense entry in the menu)
  const usable = Number.isInteger(current) && current >= 10 && current <= 400;
  return !usable || ZOOM_STEPS.includes(current) ? [...ZOOM_STEPS] : [...ZOOM_STEPS, current].sort((a, b) => a - b);
}

/** The scale factor of a zoom in percent (1 for anything that is not a usable zoom). */
export function zoomFactor(percent: number): number {
  return Number.isFinite(percent) && percent >= 10 && percent <= 400 ? percent / 100 : 1;
}

/**
 * The size the grid is laid out at so that, scaled by `factor`, it fills `size` pixels (the area it is shown in): at 200% it is laid out at
 * half the size and drawn twice as large.
 */
export function layoutSize(size: number, factor: number): number {
  return Math.max(Math.floor(size / factor), 1);
}

/**
 * A pointer position inside an element in the element's own (unscaled) pixels: `client` and `rectStart` are screen coordinates, `rectSize`
 * the element's size on screen (it grows with a zoom) and `layoutSize` its size before scaling. Without a zoom the two sizes are equal and this is `client - rectStart`.
 */
export function localOffset(client: number, rectStart: number, rectSize: number, layoutSizePx: number): number {
  const scale = rectSize > 0 && layoutSizePx > 0 ? rectSize / layoutSizePx : 1;
  return (client - rectStart) / scale;
}

/** The canvas pointer position for a mouse event, in the grid's own pixels whatever the zoom is. */
export function pointerInCanvas(e: { clientX: number; clientY: number }, canvas: { getBoundingClientRect(): { left: number; top: number; width: number; height: number }; offsetWidth: number; offsetHeight: number }): { x: number; y: number } {
  const rect = canvas.getBoundingClientRect();
  return {
    x: localOffset(e.clientX, rect.left, rect.width, canvas.offsetWidth),
    y: localOffset(e.clientY, rect.top, rect.height, canvas.offsetHeight),
  };
}

/**
 * Canvas pixels per layout pixel for a grid shown at `factor` on a device with `devicePixelRatio`. The page scales the canvas by `factor`, so
 * the canvas needs `devicePixelRatio x factor` pixels per layout pixel to be as sharp as the screen: its backing store is then the size of the
 * area on screen whatever the zoom is (a grid laid out at 10 times the area at 10% is drawn at a tenth of a pixel per layout pixel, not at one).
 */
export function canvasPixelRatio(factor: number, devicePixelRatio: number = typeof window === 'undefined' ? 1 : window.devicePixelRatio || 1): number {
  const ratio = devicePixelRatio * (Number.isFinite(factor) && factor > 0 ? factor : 1);
  return Number.isFinite(ratio) && ratio > 0 ? ratio : 1;
}

/**
 * The most pixels a canvas backing store gets (Safari and iOS stop drawing past 16.7 million: this is the platform limit, so a large high-DPI
 * display keeps its full device ratio, a 2560 x 1250 area at a ratio of 2 is 12.8 million) and the longest side (browsers stop at 16384 and more).
 */
export const MAX_CANVAS_PIXELS = 16_000_000;
export const MAX_CANVAS_SIDE = 16_384;

/**
 * The pixel ratio to draw a canvas laid out at `width` x `height` with: `ratio`, or less only when the backing store (the layout size times the
 * ratio) would pass `MAX_CANVAS_PIXELS` or `MAX_CANVAS_SIDE`: it is then drawn at a lower resolution, so the whole area stays drawn (a canvas past
 * the limits is not drawn at all). The backing store of a grid is the size of its area on screen times the device ratio at every zoom (the layout
 * is `area / zoom` and the ratio `device ratio x zoom`), so the ratio is cut back at a zoom only when the area is too big at 100% as well.
 */
export function fittedPixelRatio(width: number, height: number, ratio: number): number {
  if (!(width > 0 && height > 0 && ratio > 0)) return ratio;
  const byArea = Math.sqrt(MAX_CANVAS_PIXELS / (width * height));
  const bySide = MAX_CANVAS_SIDE / Math.max(width, height);
  return Math.min(ratio, byArea, bySide);
}

/**
 * The part of the renderer's state that comes from the sheet's and the workbook's properties: grid lines off, the date system, and the painter of the sheet's conditional formats (S17; none for a sheet without any).
 * Only what is not the default is set.
 */
export function sheetViewState(sheet: SheetImpl, workbook: Pick<WorkbookImpl, 'date1904'>, conditional?: CfPainter): { showGridLines?: false; dateSystem?: 1904; conditional?: CfPainter } {
  return {
    ...(sheet.getShowGridLines() ? {} : { showGridLines: false as const }),
    ...(workbook.date1904 ? { dateSystem: 1904 as const } : {}),
    ...(conditional === undefined ? {} : { conditional }),
  };
}

/** Hide a sheet's tab. False (and nothing changes) when it is the only sheet with a tab, or does not exist. */
export function hideTab(workbook: WorkbookImpl, sheetId: string): boolean {
  if (!workbook.isSheetVisible(sheetId) || workbook.getVisibleSheetIds().length <= 1) return false;
  workbook.setSheetVisibility(sheetId, 'hidden');
  return true;
}

/** Show the tab of a sheet that was hidden. A very hidden sheet is not shown by this (only `hidden` ones are offered): False when there is nothing to do. */
export function unhideTab(workbook: WorkbookImpl, sheetId: string): boolean {
  if (!workbook.getHiddenSheetIds().includes(sheetId)) return false;
  workbook.setSheetVisibility(sheetId, 'visible');
  return true;
}

/** A rectangle in the grid's own pixels (what the grid is laid out in, before the page scales it by the zoom). */
export interface GridRect { x: number; y: number; width: number; height: number }

/**
 * Where the floating formula input (shown while a formula is edited on another sheet) starts, in the pixels of the area it sits in. It is outside
 * the zoom layer, so the cell it is placed by (grid pixels) is scaled by the zoom factor first; it goes 4px below the cell, kept 8px inside the
 * area, and above the cell when there is no room below. No cell: the top left corner.
 */
export function floatingInputStart(cell: GridRect | null, factor: number, area: { width: number; height: number }, size = { width: 280, height: 80 }): { x: number; y: number } {
  if (cell === null) return { x: 8, y: 8 };
  const scale = Number.isFinite(factor) && factor > 0 ? factor : 1;
  const left = cell.x * scale;
  const top = cell.y * scale;
  const x = left + size.width > area.width - 8 ? Math.max(8, area.width - size.width - 8) : left;
  const below = top + cell.height * scale + 4;
  return { x, y: below + size.height > area.height - 8 ? Math.max(8, top - size.height - 4) : below };
}

/** The date system of a workbook as the date helpers take it. */
export function dateSystemOf(workbook: Pick<WorkbookImpl, 'date1904'>): 1900 | 1904 {
  return workbook.date1904 ? 1904 : 1900;
}

/** The CSS transform that scales the grid layer to a zoom factor; none at 100% (the layer is then not transformed at all). */
export function zoomTransform(factor: number): string | undefined {
  return factor === 1 ? undefined : `scale(${factor})`;
}

/** A point above and at the left edge of a button (screen coordinates): where a menu that opens upwards from it is anchored. */
export function anchorOf(rect: { left: number; top: number }): { x: number; y: number } {
  return { x: rect.left, y: rect.top };
}

/**
 * The style of a popup menu opened at a screen point, drawn above the point (the tab strip is at the bottom of the page). It is fixed to the
 * page: the menu is rendered into `document.body`, outside the strip, which clips its content and filters what is behind it (a filtered
 * ancestor becomes the containing block of a fixed element in some browsers, which put the menu off screen).
 */
export function popupStyle(x: number, y: number): Record<string, string | number> {
  return {
    position: 'fixed',
    left: x,
    top: y,
    transform: 'translateY(-100%)',
    backgroundColor: '#fff',
    border: '1px solid #ccc',
    borderRadius: '4px',
    boxShadow: '0 2px 8px rgba(0,0,0,0.15)',
    zIndex: 1000,
    padding: '4px 0',
  };
}

/** What a cell's date and time picker is: a date, a time or a date and time input (`undefined`: none). */
export type PickerKind = 'date' | 'time' | 'datetime' | undefined;

/**
 * The value of the HTML date, time or date-time input for the serial being edited (the text of the editor), in the workbook's date system: `YYYY-MM-DD`,
 * `HH:MM` or `YYYY-MM-DDTHH:MM` (UTC, as the serials are), and an empty string when the text is not a number.
 */
export function pickerValueOf(text: string, kind: PickerKind, system: 1900 | 1904 = 1900): string {
  const serial = parseFloat(text);
  if (isNaN(serial) || kind === undefined) return '';
  const date = excelDateToJS(serial, system);
  if (kind === 'date') return date.toISOString().split('T')[0];
  if (kind === 'time') return date.toTimeString().slice(0, 5);
  return date.toISOString().slice(0, 16);
}

/**
 * The serial a picked value stands for, as the text the editor commits: the inverse of `pickerValueOf` in UTC, so the round trip does not drift by a
 * day in a negative-offset time zone. A time alone takes today's date (as before).
 */
export function pickerSerialOf(picked: string, kind: PickerKind, system: 1900 | 1904 = 1900, today: string = new Date().toISOString().split('T')[0]): string {
  if (!picked) return '';
  if (kind === 'date') return String(dateStringToExcelSerial(picked, system));
  if (kind === 'time') return String(dateStringToExcelSerial(today, system));
  if (kind === 'datetime') return String(dateTimeStringToExcelSerial(picked, system));
  return picked;
}

/** What a cell shows, for a list filter to match against and a dropdown to list: the workbook's number formats and date system. */
export function filterDisplayOf(workbook: WorkbookImpl): FilterDisplay {
  // (the same object while the pool and the date system are: a component may take it as a dependency of an effect)
  const formats = workbook.getFormatPool();
  const dateSystem = dateSystemOf(workbook);
  const known = DISPLAYS.get(formats);
  if (known?.dateSystem === dateSystem) return known;
  const display: FilterDisplay = { formats, dateSystem };
  DISPLAYS.set(formats, display);
  return display;
}
const DISPLAYS = new WeakMap<object, FilterDisplay>();

/** The rows the sheet's filters hide, computed again only when the sheet changed (not on a scroll, a selection or a repaint). The set is shared: do not change it. */
export function filterHiddenRows(sheet: SheetImpl, workbook: WorkbookImpl): ReadonlySet<number> {
  return filterHiddenRowsOf(sheet, workbook);
}

/** Whether the grid draws a row hidden: the sheet hides it, or one of its filters does (`filtered` is `filterHiddenRows`). The canvas and the objects over it use this one rule. */
export function rowHiddenInGrid(sheet: { isRowHidden(row: number): boolean }, filtered: ReadonlySet<number>, row: number): boolean {
  return sheet.isRowHidden(row) || filtered.has(row);
}

/** The rows the grid hides (what it draws, scrolls and hit-tests with): the hidden rows of the sheet and the rows its filters hide. */
export function gridHiddenRows(sheet: SheetImpl, workbook: WorkbookImpl): Set<number> {
  const filtered = filterHiddenRows(sheet, workbook);
  const hidden = new Set<number>();
  // (a sheet that hides no row of its own: only the filters' rows, so a sheet of a hundred thousand rows is not walked row by row on every render)
  if (!sheet.config.hiddenRows?.size) {
    for (const r of filtered) if (r < sheet.rowCount) hidden.add(r);
    return hidden;
  }
  for (let r = 0; r < sheet.rowCount; r++) {
    if (rowHiddenInGrid(sheet, filtered, r)) hidden.add(r);
  }
  return hidden;
}

/** The rows whose height is not `rowHeight` (the grid's default), with their heights: the walk over every row is skipped for a sheet that sets no height of its own and has that default. */
export function rowHeightOverrides(sheet: SheetImpl, rowHeight: number): Map<number, number> {
  const heights = new Map<number, number>();
  if (!sheet.config.rowHeights?.size && (sheet.config.defaultRowHeight ?? 20) === rowHeight) return heights;
  for (let r = 0; r < sheet.rowCount; r++) {
    const h = sheet.getRowHeight(r);
    if (h !== rowHeight) heights.set(r, h);
  }
  return heights;
}
