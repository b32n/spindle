import type { DetectXlsxLossOptions } from '@b32nio/spindle-shared/export/xlsx';
import { isKeptBuiltinName } from '@b32nio/spindle-shared';
import { getRegisteredFunctionNames } from '../formula-parser/functions';
import { isFaithfulFormatCode } from '../number-format';
import { MAX_CF_FORMULA_CHARS } from '../conditional-format';
import { MAX_DV_FORMULA_CHARS } from '../data-validation';
import { cfFormulaUsable } from './xlsx-conditional-format';
import { normalizeExcelNumberFormatCode } from './xlsx-number-format';
import { definedNameSupport, isFormulaEvaluable } from './xlsx-formulas';

/**
 * True when a number format code survives import and export unchanged (a structured type or `custom` with the
 * verbatim code, see `fromExcelNumberFormatCode`) and the engine displays it the way Excel does. Only codes the
 * engine cannot read (an Excel-invalid code, a non-Gregorian calendar, `[DBNum1]`) or would show with another
 * language's month and day names are left: they are kept verbatim but shown in General or in English.
 */
function isNumberFormatExact(code: string): boolean {
  return isFaithfulFormatCode(normalizeExcelNumberFormatCode(code));
}

/**
 * What the loss detector needs to know about this editor: its function catalog and its number-format mapping, and the engine's answers about formulas. One list for the scan on the page's thread
 * (`inspectXlsx`, the import) and for the scan in the import worker (`import-worker.ts`), so the two reports are the same. `fromFileFormula` is the io package's (the editor's form of a file's formula text).
 */
export function lossOptionsFor(fromFileFormula: (formula: string) => string, detail?: DetectXlsxLossOptions['detail']): DetectXlsxLossOptions {
  return {
    detail,
    knownFunctions: getRegisteredFunctionNames(),
    isNumberFormatExact,
    isFormulaEvaluable: (formula, usableNames) => isFormulaEvaluable(fromFileFormula(formula), usableNames),
    isCfFormulaUsable: (formula) => cfFormulaUsable(fromFileFormula(formula)),
    maxCfFormulaChars: MAX_CF_FORMULA_CHARS,
    maxDvFormulaChars: MAX_DV_FORMULA_CHARS,
    isDefinedNameSupported: ({ name, ref }) => definedNameSupport(fromFileFormula(ref), isKeptBuiltinName(name)),
  };
}
