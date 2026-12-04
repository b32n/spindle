import { useCallback, useEffect, useRef, useState } from 'react';
import type { CellHyperlink, CellPosition, WorkbookImpl } from '@b32nio/spindle-sheets-core';
import { followCellLink, followLinkFromKey, isLinkClick, linkOf, openExternalLink } from './linkActions';

const cellOf = (wb: WorkbookImpl, at: CellPosition | null, sheetId?: string) => (at ? wb.getCell(sheetId, at.row, at.col) : undefined);
const placeOf = (sheetId: string, at: CellPosition | null): string => `${sheetId}:${at?.row ?? -1}:${at?.col ?? -1}`;

/**
 * The link of the active cell and what follows it (S10): `link` (for the link bar), `message` (what went wrong the last time), `follow` (the
 * link bar's button), `followFromKey` (Alt+Enter in the global key handler) and `followFromClick` (Ctrl or Cmd with a click on the grid). An internal link on
 * another sheet switches the sheet, then moves the selection once the grid shows it. The functions are stable: they read the latest values
 * through a ref, so the global key handler can hold one.
 */
export function useLinkFollow(
  workbook: WorkbookImpl,
  activeCell: CellPosition | null,
  navigateRef: { current: ((cell: CellPosition) => void) | null },
  refresh: () => void
): { link: CellHyperlink | undefined; message: string; follow: () => void; followFromKey: (e: KeyboardEvent) => boolean; followFromClick: (e: React.MouseEvent) => void } {
  // what was said belongs to the cell it was said on (a message for another cell is not shown)
  const place = placeOf(workbook.activeSheetId, activeCell);
  const [said, setSaid] = useState<{ place: string; text: string }>({ place: '', text: '' });
  const message = said.place === place ? said.text : '';
  const pending = useRef<CellPosition | null>(null);
  const link = linkOf(cellOf(workbook, activeCell));

  const latest = useRef({ workbook, activeCell, refresh });
  useEffect(() => {
    latest.current = { workbook, activeCell, refresh };
  });

  const follow = useCallback(() => {
    const { workbook: wb, activeCell: at, refresh: bump } = latest.current;
    const sheetId = wb.activeSheetId;
    const text = followCellLink(wb, sheetId, cellOf(wb, at, sheetId), {
        open: (url) => openExternalLink(url, globalThis.document),
        jump: (id, cell) => {
          if (id === wb.activeSheetId) navigateRef.current?.(cell);
          else {
            wb.setActiveSheet(id);
            pending.current = cell;
            bump();
          }
        },
      });
    setSaid({ place: placeOf(sheetId, at), text });
  }, [navigateRef]);

  // (the grid of the sheet that was switched to is on screen when this runs, and has handed its navigate function over)
  useEffect(() => {
    // (a jump waits until the grid has handed over its navigate function)
    const navigate = navigateRef.current;
    if (pending.current === null || navigate === null) return;
    navigate(pending.current);
    pending.current = null;
  });

  const hasLink = useCallback(() => linkOf(cellOf(latest.current.workbook, latest.current.activeCell)) !== undefined, []);
  const followFromKey = useCallback((e: KeyboardEvent) => followLinkFromKey(e, hasLink(), follow), [follow, hasLink]);
  const followFromClick = useCallback((e: React.MouseEvent) => {
    if (isLinkClick(e) && hasLink()) follow();
  }, [follow, hasLink]);

  return { link, message, follow, followFromKey, followFromClick };
}
