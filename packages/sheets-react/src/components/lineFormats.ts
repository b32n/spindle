import type { CellFormat, CellStyle, LineFormat } from '@b32nio/spindle-sheets-core';

/**
 * The default formats of a sheet's columns (or rows) as the canvas draws them, by index: an empty cell there shows their fill and borders.
 * `lines` holds them by stable id, `indexOf` gives an id's current index (`undefined` for a line that is gone, which is left out), and the
 * style and number format they name are looked up in the pools (an id the pool no longer holds gives none). `undefined` when there are none.
 */
export function lineFormatsByIndex(
  lines: Map<string, LineFormat> | undefined,
  indexOf: (id: string) => number | undefined,
  styles: { get(id: string): CellStyle | undefined },
  formats: { get(id: string): CellFormat | undefined }
): Map<number, { style?: CellStyle; format?: CellFormat }> | undefined {
  if (!lines || lines.size === 0) return undefined;
  const out = new Map<number, { style?: CellStyle; format?: CellFormat }>();
  for (const [id, line] of lines) {
    const index = indexOf(id);
    if (index === undefined) continue;
    out.set(index, {
      style: line.styleId ? styles.get(line.styleId) : undefined,
      format: line.formatId ? formats.get(line.formatId) : undefined,
    });
  }
  return out;
}
