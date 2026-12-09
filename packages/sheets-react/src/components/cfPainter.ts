import type { CfPainter, SheetImpl, WorkbookImpl } from '@b32nio/spindle-sheets-core';

// The painter of a sheet's conditional formats for the canvas (S17), kept apart from the component so what it decides is tested without a DOM: a sheet with rules has a painter (which works out for itself when the rules,
// the cells or the day have changed: `CfPainter.version`), a sheet without rules has none, so the renderer's state has no `conditional` and it pays one undefined check.

/** The painter of `sheet` when it has conditional formats, else `undefined`. `repaint` is what the painter calls when it left cells without their format for want of time (the grid paints again). */
export function cfPainterFor(workbook: WorkbookImpl, sheet: SheetImpl, repaint: () => void): CfPainter | undefined {
  return sheet.getCfRules().length === 0 ? undefined : workbook.getCfPainter(sheet.id, { onInvalidate: repaint });
}
