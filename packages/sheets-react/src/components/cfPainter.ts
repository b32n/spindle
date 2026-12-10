import type { CfPainter, SheetImpl, WorkbookImpl } from '@b32nio/spindle-sheets-core';

// The painter of a sheet's conditional formats for the canvas (S17), kept apart from the component so what it decides is tested without a DOM: a sheet with rules has a painter (which works out for itself when the rules,
// the cells or the day have changed: `CfPainter.version`), a sheet without rules has none, so the renderer's state has no `conditional` and it pays one undefined check.

/** What the grid was last rendered with, as far as its conditional formats go: whether the sheet had rules, and the painter's version. */
export interface CfSeen {
  rules: boolean;
  version: string | undefined;
}

/** What the conditional formats of `sheet` are now, for `cfChanged`. */
export const cfSeenNow = (sheet: SheetImpl, painter: CfPainter | undefined): CfSeen => ({ rules: sheet.getCfRules().length > 0, version: painter?.version });

/**
 * Whether the grid has to render again for an event of the workbook or a sheet: only when the sheet's rules appeared or went (a painter is to be made or dropped) or the painter says what it gives could differ (its version).
 * A sheet without rules, and an event that moves nothing the painter reads (another sheet's colour, a name nobody reads), renders nothing.
 */
export function cfChanged(seen: CfSeen, sheet: SheetImpl, painter: CfPainter | undefined): boolean {
  const now = cfSeenNow(sheet, painter);
  return now.rules !== seen.rules || now.version !== seen.version;
}

/** The painter of `sheet` when it has conditional formats, else `undefined`. `repaint` is what the painter calls when it left cells without their format for want of time (the grid paints again). */
export function cfPainterFor(workbook: WorkbookImpl, sheet: SheetImpl, repaint: () => void): CfPainter | undefined {
  return sheet.getCfRules().length === 0 ? undefined : workbook.getCfPainter(sheet.id, { onInvalidate: repaint });
}
