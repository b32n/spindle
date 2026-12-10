// Data validations between the file's interchange form (`SpreadsheetDataValidation`: ranges and a rule, formulas as the file's A1 text relative to the top left cell of the rule's first range) and the editor's model
// (`data-validation.ts`: rules with ranges in stable ids and formulas as trees in stable ids), for the XLSX import and export (S18).
//
// Import (`importDvRules`, once the sheets of the file have been made, so that rows and columns have ids): one rule of the model for each rule of the file, given the ids `v00001`, `v00002`... in the order of the file (zero
// padded: the keys the rules are shared under sort in the order of the file, which is the order that decides when two rules cover a cell); a list typed in (`"Yes,No"`) is its items; any other formula is parsed relative to the anchor
// (the top left cell of the rule's first range) and made a tree in stable ids; a formula the engine cannot calculate (or one over the bounds of a rule's tree) is kept as its text only, and the rule is not enforced: the loss
// detector counts the rule in `xlsx.dataValidation` as kept (`cfFormulaUsable` is what it asks, so the report and the import agree by construction). What the editor's model cannot hold (over `MAX_DV_RULES_PER_SHEET` rules
// or `MAX_DV_RANGES_SHEET` ranges on a sheet) is cut in file order and counted (`xlsx.package.sizeLimit`); a rule with a formula over `MAX_DV_FORMULA_CHARS` is left out and counted by the loss detector (the same bound, `maxDvFormulaChars`).
//
// Export (`exportDvRules`): the rules that have a range left where the rows and columns are now (a rule whose lines were all deleted is gone as a deleted range is), each formula rendered to A1 text relative to the CURRENT
// anchor from its tree (moved by the difference when the first range that is left is not at the rule's anchor) (a rule without a tree is written with its text as it came), a list typed in as `"a,b"` with its quotes doubled;
// the writer (`@b32nio/spindle-io`) checks every value again.

import type { ImportLossItem, SpreadsheetDataValidation, SpreadsheetMergedRange } from '@b32nio/spindle-shared/export/xlsx';
import type { CfFormula } from '../conditional-format';
import {
  MAX_DV_FORMULA_CHARS,
  MAX_DV_RANGES_SHEET,
  MAX_DV_RULES_PER_SHEET,
  MAX_DV_RULES_ROOM,
  dvRuleIdAt,
  inlineListText,
  parseInlineList,
  type DvLeftOut,
  type DvRule,
} from '../data-validation';
import { adjustStableAstForCopy, renderStableAst, type SheetResolver, type StableFormulaNode } from '../formula-parser/stable-ast';
import type { MergedRegion, Sheet } from '../types';
import { formulaIn, type CfFormulaHost } from './xlsx-conditional-format';

// ---- import ----------------------------------------------------------------------------------------------------------------------------------

/** What the import of one sheet's data validations left out of the model. */
export interface DvImported {
  rules: DvRule[];
  /** Rules the model's limits could not hold: over the rules or ranges of a sheet. */
  cut: number;
  /** Rules left out for a formula over the length a rule keeps: the loss detector counts those (`maxDvFormulaChars`), so the import does not tell them again. */
  tooLong: number;
}

/**
 * The rules of a sheet's `dataValidations` for the model, in file order. `sheet` has its rows and columns (ids are made at the corners of the ranges). A rule is cut (and counted) when the sheet already has
 * `MAX_DV_RULES_PER_SHEET` rules or would have over `MAX_DV_RANGES_SHEET` ranges (the rules after the first one that does not fit are cut too: a cut by order); a rule with a formula over `MAX_DV_FORMULA_CHARS`
 * characters is left out (`tooLong`). The caps are parameters so the logic is tested with small ones.
 */
export function importDvRules(list: readonly SpreadsheetDataValidation[], sheet: Sheet, host: CfFormulaHost, limits: { rules?: number; ranges?: number } = {}): DvImported {
  const maxRules = limits.rules ?? MAX_DV_RULES_PER_SHEET;
  let rangeRoom = limits.ranges ?? MAX_DV_RANGES_SHEET;
  const rules: DvRule[] = [];
  let cut = 0;
  let tooLong = 0;
  let full = false;
  for (const dv of list) {
    if (dv.ranges.length === 0) continue;
    if (full || rules.length >= maxRules || dv.ranges.length > rangeRoom) {
      full = true;
      cut++;
      continue;
    }
    const anchor = dv.ranges[0];
    const texts = [dv.formula1, dv.formula2];
    if (texts.some((t) => t !== undefined && t.length > MAX_DV_FORMULA_CHARS)) {
      tooLong++;
      continue;
    }
    const ranges: MergedRegion[] = dv.ranges.map((r) => ({ startRowId: sheet.ensureRowId(r.startRow), startColId: sheet.ensureColId(r.startCol), endRowId: sheet.ensureRowId(r.endRow), endColId: sheet.ensureColId(r.endCol) }));
    const one = (text: string): CfFormula => formulaIn(text, host, sheet, anchor.startRow, anchor.startCol);
    const items = dv.type === 'list' && dv.formula1 !== undefined ? parseInlineList(dv.formula1) : undefined;
    rangeRoom -= ranges.length;
    rules.push({
      id: dvRuleIdAt(rules.length),
      ranges,
      // (the anchor cell as ids, taken once: where it is later is read from the order maps, so the formulas keep their meaning when the first range goes or moves)
      anchor: { rowId: ranges[0].startRowId, colId: ranges[0].startColId },
      type: dv.type,
      ...(dv.operator === undefined ? {} : { operator: dv.operator }),
      ...(dv.formula1 === undefined || items !== undefined ? {} : { formula1: one(dv.formula1) }),
      ...(dv.formula2 === undefined ? {} : { formula2: one(dv.formula2) }),
      ...(items === undefined ? {} : { items }),
      ...(dv.allowBlank === true ? { allowBlank: true as const } : {}),
      ...(dv.hideDropDown === true ? { hideDropDown: true as const } : {}),
      ...(dv.showInputMessage === true ? { showInputMessage: true as const } : {}),
      ...(dv.showErrorMessage === true ? { showErrorMessage: true as const } : {}),
      ...(dv.errorStyle === undefined ? {} : { errorStyle: dv.errorStyle }),
      ...(dv.errorTitle === undefined ? {} : { errorTitle: dv.errorTitle }),
      ...(dv.error === undefined ? {} : { error: dv.error }),
      ...(dv.promptTitle === undefined ? {} : { promptTitle: dv.promptTitle }),
      ...(dv.prompt === undefined ? {} : { prompt: dv.prompt }),
      ...(dv.imeMode === undefined ? {} : { imeMode: dv.imeMode }),
    });
  }
  return { rules, cut, tooLong };
}

const lostIn = (list: readonly string[]): string[] => list.slice(0, 5);

/** The import item for the rules the editor's model could not hold: over the rules or ranges a sheet has (`xlsx.package.sizeLimit`, counted, in file order). */
export function dvCutItem(count: number, where: readonly string[]): ImportLossItem {
  return {
    id: 'xlsx.package.sizeLimit',
    label: 'data validation rule(s) past the limits of the editor',
    count,
    where: lostIn(where),
    effect: `lost: the editor keeps at most ${MAX_DV_RULES_PER_SHEET} data validation rules and ${MAX_DV_RANGES_SHEET} ranges for a sheet (the rules of a file are taken in the order of the file), so the ${count} rule(s) that did not fit are not in the workbook and are not written back`,
    state: 'lost',
  };
}

/** The import item for the rules a file opened into a shared workbook could not bring to the room: over its cap (`xlsx.package.sizeLimit`, counted; they are not in the shared workbook). */
export function roomDvItem(left: DvLeftOut, max: number = MAX_DV_ROOM): ImportLossItem {
  return {
    id: 'xlsx.package.sizeLimit',
    label: 'data validation rule(s) left out of the shared workbook because they are over what a room carries',
    count: left.count,
    where: left.where,
    effect: `lost: a shared workbook carries at most ${max} data validation rules over all its sheets, whatever the import limits are (the rules of the file are taken in the order of its sheets and rules), so the others are not in the shared workbook and are not written back; open the file in a workbook that is not shared to keep them all`,
    state: 'lost',
  };
}

const MAX_DV_ROOM = MAX_DV_RULES_ROOM;

// ---- export ----------------------------------------------------------------------------------------------------------------------------------

const refOf = (r: { startRow: number; startCol: number; endRow: number; endCol: number }): SpreadsheetMergedRange => ({ startRow: r.startRow, startCol: r.startCol, endRow: r.endRow, endCol: r.endCol });

/**
 * The data validations of `sheet` for the file: its rules that have a range left (where the rows and columns are now), in the order of their ids. The formulas of a tree are rendered to A1 text with the sheet's resolver
 * (a reference to a line that was deleted is `#REF!`, as in a cell's formula); what the writer cannot write it leaves out and reports (`xlsx.dv.dropped`). `undefined` when no rule is left.
 */
export function exportDvRules(sheet: Sheet, resolver: SheetResolver): SpreadsheetDataValidation[] | undefined {
  const resolved = sheet.getDataValidations();
  if (resolved.length === 0) return undefined;
  return resolved.map(({ rule, ranges, anchor }) => {
    const files = ranges.map(refOf);
    // (the file's formulas are relative to the top left cell of the rule's first range, and the rule's are to its anchor: when the first range that is left is not at the anchor, a relative reference is moved by the difference)
    const [dRow, dCol] = [ranges[0].startRow - anchor.row, ranges[0].startCol - anchor.col];
    const shifted = (ast: StableFormulaNode): StableFormulaNode => (dRow === 0 && dCol === 0 ? ast : adjustStableAstForCopy(ast, resolver, sheet, anchor.row, anchor.col, ranges[0].startRow, ranges[0].startCol));
    const text = (f: CfFormula): string => (f.ast === undefined ? f.text : renderStableAst(shifted(f.ast), resolver, sheet).slice(1));
    return {
      ranges: files,
      type: rule.type,
      ...(rule.operator === undefined ? {} : { operator: rule.operator }),
      ...(rule.items !== undefined ? { formula1: inlineListText(rule.items) } : rule.formula1 === undefined ? {} : { formula1: text(rule.formula1) }),
      ...(rule.formula2 === undefined ? {} : { formula2: text(rule.formula2) }),
      ...(rule.allowBlank === true ? { allowBlank: true as const } : {}),
      ...(rule.hideDropDown === true ? { hideDropDown: true as const } : {}),
      ...(rule.showInputMessage === true ? { showInputMessage: true as const } : {}),
      ...(rule.showErrorMessage === true ? { showErrorMessage: true as const } : {}),
      ...(rule.errorStyle === undefined ? {} : { errorStyle: rule.errorStyle }),
      ...(rule.errorTitle === undefined ? {} : { errorTitle: rule.errorTitle }),
      ...(rule.error === undefined ? {} : { error: rule.error }),
      ...(rule.promptTitle === undefined ? {} : { promptTitle: rule.promptTitle }),
      ...(rule.prompt === undefined ? {} : { prompt: rule.prompt }),
      ...(rule.imeMode === undefined ? {} : { imeMode: rule.imeMode }),
    };
  });
}

/** Every formula text of the rules passed through `fn` (the file's sheet names differ from the editor's when a name does not fit the file format). */
export function mapDvFormulaTexts(list: readonly SpreadsheetDataValidation[], fn: (text: string) => string): void {
  for (const dv of list) {
    if (dv.formula1 !== undefined) dv.formula1 = fn(dv.formula1);
    if (dv.formula2 !== undefined) dv.formula2 = fn(dv.formula2);
  }
}
