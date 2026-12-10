// Data validation rules for the tests (S18): rules built the way an import builds them (ranges at the ids of the sheet's lines, formulas as trees relative to the first range's top left), on a real workbook, and its real checker.

import type { SpreadsheetDvOperator, SpreadsheetDvType } from '@b32nio/spindle-shared/export/xlsx';
import type { CfFormula } from '../conditional-format';
import type { DvChecker, DvLimits } from '../dv-check';
import type { DvRule } from '../data-validation';
import type { SheetImpl } from '../sheet';
import { WorkbookImpl } from '../workbook';
import { formula, region } from './cf-fixtures';

export interface DvOptions {
  id?: string;
  /** The ranges as `[row1, col1, row2, col2]`, default `A1:A100`. */
  ranges?: Array<[number, number, number, number]>;
  operator?: SpreadsheetDvOperator;
  /** The text of the first and second formula (as the file has them, no `=`). */
  f1?: string;
  f2?: string;
  items?: string[];
  flags?: Partial<Pick<DvRule, 'allowBlank' | 'hideDropDown' | 'showInputMessage' | 'showErrorMessage' | 'errorStyle' | 'errorTitle' | 'error' | 'promptTitle' | 'prompt' | 'imeMode'>>;
}

export class DvFixture {
  readonly wb: WorkbookImpl;
  readonly sheet: SheetImpl;
  rules: DvRule[] = [];

  constructor(date1904 = false) {
    this.wb = new WorkbookImpl('wb', 'WB');
    if (date1904) this.wb.setDate1904(true);
    this.sheet = this.wb.getSheet() as SheetImpl;
  }

  /** Values down a column from `startRow` (a `null` is no cell at all). */
  put(col: number, values: readonly unknown[], startRow = 0): this {
    values.forEach((v, i) => {
      if (v !== null) this.wb.setCellValue(undefined, startRow + i, col, v);
    });
    return this;
  }

  f(text: string, row: number, col: number): CfFormula {
    return formula(this.wb, this.sheet, text, row, col);
  }

  /** Add a rule of `type` (the next id `v00001`... unless given). A comparing type has the operator `between` unless one is given. */
  add(type: SpreadsheetDvType, options: DvOptions = {}): this {
    const spans = options.ranges ?? [[0, 0, 99, 0]];
    const ranges = spans.map(([a, b, c, d]) => region(this.sheet, a, b, c, d));
    const n = this.rules.length + 1;
    const compares = ['whole', 'decimal', 'date', 'time', 'textLength'].includes(type);
    this.rules.push({
      id: options.id ?? `v${String(n).padStart(5, '0')}`,
      ranges,
      anchor: { rowId: ranges[0].startRowId, colId: ranges[0].startColId },
      type,
      ...(compares ? { operator: options.operator ?? 'between' } : {}),
      ...(options.f1 === undefined ? {} : { formula1: this.f(options.f1, spans[0][0], spans[0][1]) }),
      ...(options.f2 === undefined ? {} : { formula2: this.f(options.f2, spans[0][0], spans[0][1]) }),
      ...(options.items === undefined ? {} : { items: options.items }),
      ...options.flags,
    });
    return this;
  }

  /** Give the sheet the rules added so far, and return a checker of them (with smaller bounds when a test has no room for a big sheet). */
  checker(limits?: Partial<DvLimits>): DvChecker {
    this.wb.setDataValidations(this.sheet.id, this.rules);
    return this.wb.getDvChecker(this.sheet.id, limits);
  }
}
