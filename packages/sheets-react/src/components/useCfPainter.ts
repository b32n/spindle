import { useEffect, useMemo, useRef, useState } from 'react';
import type { CfPainter, SheetImpl, WorkbookImpl } from '@b32nio/spindle-sheets-core';
import { cfChanged, cfPainterFor, cfSeenNow } from './cfPainter';

/**
 * The painter of the sheet's conditional formats, or `undefined` for a sheet without any (S17), and a `version` that is different whenever what it gives could be (the rules, the cells they read, the day) or the painter
 * left cells out of a frame for want of time and asked to be painted again: the grid paints again when it changes. The painter is made once for a workbook, a sheet and whether it has rules; the component renders again
 * when the workbook or a sheet changes as a whole AND that changes what the grid shows of its conditional formats (the rules appear or go, or the painter's version moves: the names, the sheets, a peer's document; an edit of a cell
 * renders the grid on its own), and when the painter asks to be painted again. A sheet without rules does not render for these events at all.
 */
export function useCfPainter(workbook: WorkbookImpl, sheet: SheetImpl): { painter: CfPainter | undefined; version: string | undefined } {
  const [changes, setChanges] = useState(0);
  const hasRules = sheet.getCfRules().length > 0;
  const painter = useMemo(() => (hasRules ? cfPainterFor(workbook, sheet, () => setChanges((n) => n + 1)) : undefined), [workbook, sheet, hasRules]);
  // what the grid is rendered with now: the events below render again only when it would be different (a sheet without rules renders nothing for them)
  const seen = useRef({ sheet, painter, at: cfSeenNow(sheet, painter) });
  useEffect(() => {
    seen.current = { sheet, painter, at: cfSeenNow(sheet, painter) };
  });
  useEffect(() => {
    const bump = (): void => {
      const now = seen.current;
      if (cfChanged(now.at, now.sheet, now.painter)) setChanges((n) => n + 1);
    };
    const offWorkbook = workbook.on('workbookChange', bump);
    const offSheet = workbook.on('sheetChange', bump);
    return () => {
      offWorkbook();
      offSheet();
    };
  }, [workbook]);
  return { painter, version: painter === undefined ? undefined : `${painter.version}|${changes}` };
}
