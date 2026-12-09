import { useEffect, useMemo, useState } from 'react';
import type { CfPainter, SheetImpl, WorkbookImpl } from '@b32nio/spindle-sheets-core';
import { cfPainterFor } from './cfPainter';

/**
 * The painter of the sheet's conditional formats, or `undefined` for a sheet without any (S17), and a `version` that is different whenever what it gives could be (the rules, the cells they read, the day) or the painter
 * left cells out of a frame for want of time and asked to be painted again: the grid paints again when it changes. The painter is made once for a workbook, a sheet and whether it has rules; the component renders again
 * when the workbook or a sheet changes as a whole (the rules are set, the names, the sheets or a peer's document is loaded: an edit of a cell renders the grid on its own) and when the painter asks to be painted again.
 */
export function useCfPainter(workbook: WorkbookImpl, sheet: SheetImpl): { painter: CfPainter | undefined; version: string | undefined } {
  const [changes, setChanges] = useState(0);
  useEffect(() => {
    const bump = (): void => setChanges((n) => n + 1);
    const offWorkbook = workbook.on('workbookChange', bump);
    const offSheet = workbook.on('sheetChange', bump);
    return () => {
      offWorkbook();
      offSheet();
    };
  }, [workbook]);
  const hasRules = sheet.getCfRules().length > 0;
  const painter = useMemo(() => (hasRules ? cfPainterFor(workbook, sheet, () => setChanges((n) => n + 1)) : undefined), [workbook, sheet, hasRules]);
  return { painter, version: painter === undefined ? undefined : `${painter.version}|${changes}` };
}
