import React from 'react';
import { readFileSync } from 'fs';
import { join } from 'path';
import { renderToStaticMarkup } from 'react-dom/server';
import { WorkbookImpl } from '@b32nio/spindle-sheets-core';
import { WorkbookProvider } from '../context/WorkbookContext';
import { SheetTabs, TabContextMenu } from './SheetTabs';

function wbWith(): { wb: WorkbookImpl; ids: string[] } {
  const wb = new WorkbookImpl('w', 'W');
  wb.addSheet('Hidden one');
  wb.addSheet('Secret');
  wb.addSheet('Shown');
  const ids = [...wb.sheets.keys()];
  wb.getSheet(ids[0]).setTabColor('#00b050');
  wb.setSheetVisibility(ids[1], 'hidden');
  wb.setSheetVisibility(ids[2], 'veryHidden');
  return { wb, ids };
}

const html = (node: React.ReactElement, wb: WorkbookImpl): string => renderToStaticMarkup(<WorkbookProvider workbook={wb}>{node}</WorkbookProvider>);

describe('SheetTabs (static markup)', () => {
  beforeAll(() => {
    jest.spyOn(console, 'error').mockImplementation(() => {});
  });
  afterAll(() => jest.restoreAllMocks());

  it('has a tab for each sheet that is not hidden, the colour drawn on it, and the hidden ones absent', () => {
    const { wb, ids } = wbWith();
    const out = html(<SheetTabs />, wb);
    expect(out).toContain('Sheet1');
    expect(out).toContain('Shown');
    expect(out).not.toContain('Hidden one');
    expect(out).not.toContain('Secret');
    expect(out.match(/class="sheet-tab"/g)).toHaveLength(2);
    expect(out).toContain(`data-sheet-id="${ids[0]}"`);
    expect(out).toContain('data-tab-color="#00b050"');
    expect(out).toContain('border-bottom:3px solid #00b050');
    expect(out).not.toContain(`data-sheet-id="${ids[1]}"`);
  });

  it('shows the zoom of the active sheet on a button (not a second combobox: other controls are found by their role)', () => {
    const { wb } = wbWith();
    wb.getSheet().setZoom(90);
    const out = html(<SheetTabs />, wb);
    expect(out).toMatch(/<button[^>]*aria-label="Zoom 90%"[^>]*>90%<\/button>/);
    expect(out).not.toContain('<select');
    expect(html(<SheetTabs readOnly />, wb)).toMatch(/<button[^>]*aria-label="Zoom 90%"[^>]*disabled/);
  });

  it('a read-only strip has no add button', () => {
    const { wb } = wbWith();
    expect(html(<SheetTabs readOnly />, wb)).not.toContain('Add new sheet');
  });

  it('the tab menu offers Hide, and Unhide for the hidden sheets only (never a very hidden one)', () => {
    const { wb, ids } = wbWith();
    wb.setSheetVisibility(ids[2], 'visible');
    const out = html(<TabContextMenu menu={{ sheetId: ids[0], x: 10, y: 400 }} onHide={() => {}} onUnhide={() => {}} onClose={() => {}} />, wb);
    expect(out).toContain('role="menu"');
    expect(out).toMatch(/role="menuitem" tabindex="-1" aria-disabled="false"[^>]*>Hide</);
    expect(out).toContain('Unhide Hidden one');
    wb.setSheetVisibility(ids[2], 'veryHidden');
    expect(html(<TabContextMenu menu={{ sheetId: ids[0], x: 0, y: 0 }} onHide={() => {}} onUnhide={() => {}} onClose={() => {}} />, wb)).not.toContain('Secret');
  });

  it('Hide is disabled on the only tab, and no Unhide appears when nothing is hidden', () => {
    const wb = new WorkbookImpl('w', 'W');
    const out = html(<TabContextMenu menu={{ sheetId: wb.activeSheetId, x: 0, y: 0 }} onHide={() => {}} onUnhide={() => {}} onClose={() => {}} />, wb);
    expect(out).toMatch(/aria-disabled="true"[^>]*>Hide</);
    expect(out).not.toContain('Unhide');
    expect(out).not.toContain('role="separator"');
  });
});

// A source-level guard (CanvasGrid draws on a canvas from effects and cannot be mounted under node): the grid reads pointer positions through the
// zoom-aware helper, draws at the zoomed pixel ratio and hands the sheet's properties to the renderer.
describe('CanvasGrid and WorkbookCanvas use the zoom and sheet properties', () => {
  const grid = readFileSync(join(__dirname, 'CanvasGrid.tsx'), 'utf8');
  const canvas = readFileSync(join(__dirname, 'WorkbookCanvas.tsx'), 'utf8');

  it('reads every pointer position through pointerInCanvas, none from the raw rectangle', () => {
    expect(grid.match(/pointerInCanvas\(e, canvas\)/g)).toHaveLength(4);
    expect(grid).not.toMatch(/e\.clientX - rect\.left/);
  });

  it('sets the pixel ratio from the zoom before resizing, and spreads sheetViewState into the render state', () => {
    expect(grid).toMatch(/setPixelRatio\(fittedPixelRatio\(width, height, canvasPixelRatio\(zoom\)\)\);\s*rendererRef\.current\.resize\(width, height\)/);
    expect(grid).toMatch(/\.\.\.sheetViewState\(sheet, workbook\)/);
    expect(grid).toMatch(/detectSeries\(sourceValues, \{ isDate, dateSystem: dateSystemOf\(workbook\) \}\)/);
  });

  it('reads typed dates and the date picker in the workbook\'s date system', () => {
    expect(canvas.match(/parseDateString\([^)]*dateSystemOf\(workbook\)\)/g)).toHaveLength(2);
    expect(canvas).toMatch(/dateSystem=\{dateSystemOf\(workbook\)\}/);
    const overlay = readFileSync(join(__dirname, 'EditOverlay.tsx'), 'utf8');
    expect(overlay).toMatch(/excelDateToJS\(numValue, dateSystem\)/);
    expect(overlay).toMatch(/dateStringToExcelSerial\(pickerValue, dateSystem\)/);
    expect(overlay).toMatch(/dateTimeStringToExcelSerial\(pickerValue, dateSystem\)/);
  });

  it('lays the grid and its editor out at the zoomed size inside a scaled layer', () => {
    expect(canvas).toMatch(/const zoom = zoomFactor\(workbook\.getSheet\(\)\.getZoom\(\)\)/);
    expect(canvas).toMatch(/width=\{layoutSize\(canvasAreaWidth, zoom\)\}/);
    expect(canvas).toMatch(/zoom=\{zoom\}/);
    expect(canvas).toMatch(/transform: zoomTransform\(zoom\)/);
  });
});
