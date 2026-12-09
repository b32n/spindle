// A workbook with conditional formats for the tests of their evaluation and drawing (S17): values go in by column, rules are added by kind with formulas made relative to their anchor, and a painter of the sheet is asked
// what is painted for a cell. Everything is the real chain (the real workbook, its model of rules, its painter): nothing here stands in for the engine.

import type { Cell } from '../types';
import type { CfPaint, CfPainter, CfPainterOptions } from '../cf-eval';
import type { CfFormat, CfFormula, CfKind, CfRule } from '../conditional-format';
import type { SheetImpl } from '../sheet';
import { WorkbookImpl } from '../workbook';
import { formula, region } from './cf-fixtures';

export interface RuleOptions {
  id?: string;
  priority?: number;
  stopIfTrue?: true;
  format?: CfFormat;
  /** The ranges as `[row1, col1, row2, col2]`, default `A1:A100`. */
  ranges?: Array<[number, number, number, number]>;
  /** The original `cfRule` element a rule kept as written has (a rule of kind `opaque` needs one). */
  raw?: string;
}

export class CfFixture {
  readonly wb: WorkbookImpl;
  readonly sheet: SheetImpl;
  rules: CfRule[] = [];
  painter: CfPainter | undefined;

  constructor(date1904 = false) {
    this.wb = new WorkbookImpl('wb', 'WB');
    if (date1904) this.wb.setDate1904(true);
    this.sheet = this.wb.getSheet() as SheetImpl;
  }

  /** Values down a column from `startRow` (a `null` is no cell at all, a blank). */
  put(col: number, values: readonly unknown[], startRow = 0): this {
    values.forEach((v, i) => {
      if (v !== null) this.wb.setCellValue(undefined, startRow + i, col, v);
    });
    return this;
  }

  /** The formula `text` relative to the cell (`row`, `col`), as an import makes it. */
  f(text: string, row = 0, col = 0): CfFormula {
    return formula(this.wb, this.sheet, text, row, col);
  }

  /**
   * Add a rule. `make` is the kind of the rule, or a function of a formula maker (relative to the first cell of the rule's first range). The rule is given the next id (`r00001`...) and the next priority
   * unless the options say.
   */
  add(make: CfKind | ((f: (text: string) => CfFormula) => CfKind), options: RuleOptions = {}): this {
    const spans = options.ranges ?? [[0, 0, 99, 0]];
    const ranges = spans.map(([a, b, c, d]) => region(this.sheet, a, b, c, d));
    const kind = typeof make === 'function' ? make((text) => this.f(text, spans[0][0], spans[0][1])) : make;
    const n = this.rules.length + 1;
    this.rules.push({
      ...kind,
      id: options.id ?? `r${String(n).padStart(5, '0')}`,
      ranges,
      anchor: { rowId: ranges[0].startRowId, colId: ranges[0].startColId },
      priority: options.priority ?? n,
      ...(options.stopIfTrue === true ? { stopIfTrue: true as const } : {}),
      ...(options.format === undefined ? {} : { format: options.format }),
      ...(options.raw === undefined ? {} : { raw: options.raw }),
    } as CfRule);
    return this;
  }

  /** Give the sheet the rules added so far. */
  apply(): this {
    this.wb.setConditionalFormats(this.sheet.id, this.rules);
    return this;
  }

  /** A painter of the sheet (kept: `at` uses it). Its clock stands still unless one is given: a test of results is not cut by a frame's real deadline on a busy machine. */
  paint(options: CfPainterOptions = {}): CfPainter {
    this.painter = this.wb.getCfPainter(this.sheet.id, { clock: () => 0, ...options });
    return this.painter;
  }

  /** What is painted for the cell, in a frame of its own. */
  at(row: number, col = 0, cell?: Cell): CfPaint | undefined {
    const painter = this.painter ?? this.paint();
    painter.begin();
    return painter.resolve(row, col, cell);
  }

  /** What is painted for the cells of a column, in one frame. */
  column(rows: number, col = 0, startRow = 0): Array<CfPaint | undefined> {
    const painter = this.painter ?? this.paint();
    painter.begin();
    return Array.from({ length: rows }, (_, i) => painter.resolve(startRow + i, col));
  }

  /** The rows (from `startRow`) of the column whose paint has the given test true. */
  rowsWhere(count: number, test: (paint: CfPaint | undefined) => boolean, col = 0, startRow = 0): number[] {
    return this.column(count, col, startRow).flatMap((p, i) => (test(p) ? [startRow + i] : []));
  }
}

/** A paint that has been given the bold of the rules' format (what the tests of true or false rules look for). */
export const BOLD: CfFormat = { bold: true };
export const isBold = (p: CfPaint | undefined): boolean => p?.style?.bold === true;
