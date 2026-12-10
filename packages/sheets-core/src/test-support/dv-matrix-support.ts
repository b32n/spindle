// The paste of the editor's judgement (`judgePasted` in sheets-react), as the matrix test of the checker makes it: one operation of the checker for all the cells; a stop rule leaves a cell out.

import type { DvChecker } from '../dv-check';

export function judgePastedLike(checker: DvChecker, cells: ReadonlyArray<{ row: number; col: number; raw: string }>): { allowed: number; rejected: number } {
  checker.begin();
  let rejected = 0;
  for (const cell of cells) if (!checker.check(cell.row, cell.col, cell.raw).ok) rejected++;
  return { allowed: cells.length - rejected, rejected };
}
