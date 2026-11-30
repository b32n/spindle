import type { CellFormat, CellStyle, LineFormat } from '@b32nio/spindle-sheets-core';

/** A half-open range of line (row or column) indexes: `[start, end)`. */
export type IndexRange = readonly [start: number, end: number];

/**
 * The default formats of a sheet's columns (or rows) as the canvas draws them, by index, for the indexes in `ranges` (the visible ones and the
 * frozen ones): an empty cell there shows their fill and borders. `lines` holds the formats by stable id, `idAt` gives the id of the line at an
 * index (`undefined` when it has none), and the style and number format they name are looked up in the pools (an id the pool no longer holds
 * gives none). The work is one lookup per index in `ranges`, whatever the number of formatted lines of the sheet: a sheet with a million
 * formatted rows costs a redraw no more than one with a few. A line without a format is left out; `undefined` when there are none at all.
 */
export function lineFormatsInRanges(
  lines: Map<string, LineFormat> | undefined,
  idAt: (index: number) => string | undefined,
  ranges: readonly IndexRange[],
  styles: { get(id: string): CellStyle | undefined },
  formats: { get(id: string): CellFormat | undefined }
): Map<number, { style?: CellStyle; format?: CellFormat }> | undefined {
  if (!lines || lines.size === 0) return undefined;
  const out = new Map<number, { style?: CellStyle; format?: CellFormat }>();
  for (const [start, end] of ranges) {
    for (let index = start; index < end; index++) {
      const id = idAt(index);
      const line = id === undefined ? undefined : lines.get(id);
      if (line === undefined) continue;
      out.set(index, {
        style: line.styleId ? styles.get(line.styleId) : undefined,
        format: line.formatId ? formats.get(line.formatId) : undefined,
      });
    }
  }
  return out;
}

/** What the canvas needs to find the lines of a sheet and their formats: the sheet's formats by id and the id of the line at an index. */
export interface LineFormatSource {
  config: { colStyles?: Map<string, LineFormat>; rowStyles?: Map<string, LineFormat> };
  getColId(col: number): string | undefined;
  getRowId(row: number): string | undefined;
}

/** The columns' and the rows' default formats the canvas draws (see `lineFormatsInRanges`): the visible and the frozen columns and rows. */
export function canvasLineFormats(
  sheet: LineFormatSource,
  visible: { startRow: number; endRow: number; startCol: number; endCol: number },
  frozen: { rows: number; cols: number },
  styles: { get(id: string): CellStyle | undefined },
  formats: { get(id: string): CellFormat | undefined }
) {
  return {
    colFormats: lineFormatsInRanges(sheet.config.colStyles, (col) => sheet.getColId(col), [[visible.startCol, visible.endCol], [0, frozen.cols]], styles, formats),
    rowFormats: lineFormatsInRanges(sheet.config.rowStyles, (row) => sheet.getRowId(row), [[visible.startRow, visible.endRow], [0, frozen.rows]], styles, formats),
  };
}

/** The size of a row and of a column the grid draws when its props do not say (the headers are as big: `headerHeight` defaults to the row height, `headerWidth` is the column width). */
export const DEFAULT_ROW_HEIGHT = 20;
export const DEFAULT_COL_WIDTH = 100;

/** The rows and columns the grid loads around the ones the renderer shows, so a scroll does not show an unloaded edge. */
export const VISIBLE_ROW_MARGIN = 5;
export const VISIBLE_COL_MARGIN = 2;

/** The visible range of the renderer widened by the margins and clipped to the sheet: the half-open range of rows and columns the grid loads and draws. */
export function widenedVisibleRange(viewport: { startRow: number; endRow: number; startCol: number; endCol: number }, rowCount: number, colCount: number) {
  return {
    startRow: Math.max(0, viewport.startRow - VISIBLE_ROW_MARGIN),
    endRow: Math.min(rowCount, viewport.endRow + VISIBLE_ROW_MARGIN),
    startCol: Math.max(0, viewport.startCol - VISIBLE_COL_MARGIN),
    endCol: Math.min(colCount, viewport.endCol + VISIBLE_COL_MARGIN),
  };
}
