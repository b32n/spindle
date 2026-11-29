import type { SheetImpl, WorkbookImpl } from '@b32nio/spindle-sheets-core';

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
  return ZOOM_STEPS.includes(current) ? [...ZOOM_STEPS] : [...ZOOM_STEPS, current].sort((a, b) => a - b);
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

/** Canvas pixels per CSS pixel for a grid shown at `factor` on a device with `devicePixelRatio` (the page scales the canvas by `factor`, so it is drawn at that many more pixels). */
export function canvasPixelRatio(factor: number, devicePixelRatio: number = typeof window === 'undefined' ? 1 : window.devicePixelRatio || 1): number {
  return Math.max(devicePixelRatio * (Number.isFinite(factor) && factor > 0 ? factor : 1), 1);
}

/** The part of the renderer's state that comes from the sheet's and the workbook's properties: grid lines off, and the date system. Only what is not the default is set. */
export function sheetViewState(sheet: SheetImpl, workbook: Pick<WorkbookImpl, 'date1904'>): { showGridLines?: false; dateSystem?: 1904 } {
  return {
    ...(sheet.getShowGridLines() ? {} : { showGridLines: false as const }),
    ...(workbook.date1904 ? { dateSystem: 1904 as const } : {}),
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
