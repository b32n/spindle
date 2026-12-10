import type { SpreadsheetDataValidation, SpreadsheetDataValidationSettings, SpreadsheetMergedRange } from '@b32nio/spindle-shared/export/xlsx';
import { DEFAULT_IMPORT_LIMITS } from '../../common/safe-zip';
import { DV_COMPARE_TYPES, DV_ERROR_STYLES, DV_IME_MODES, DV_OPERATORS, DV_TWO_BOUNDS, DV_TYPES, MAX_DV_BLOCK_RANGES, MAX_DV_MESSAGE, MAX_DV_READ_FORMULA, MAX_DV_TITLE } from '../dv-values';
import { toFileFormula } from '../future-functions';
import { abbreviate } from '../read/capped';
import { columnLetters } from '../read/cell-ref';
import { namespaceOf, scanXml } from '../read/sax';
import { namespaceCode, NOT_XML } from '../xml';
import { validRange } from './overlap';
import { xmlAttr, xmlText } from './xml';

// ---------------------------------------------------------------------------
// The data validations of a sheet, written (S18): the `dataValidations` element of CT_Worksheet, one `dataValidation` for each rule of the model that has a valid range and can be written, in the order of the model.
// The model is whatever the editor holds (a peer or a hostile document can put anything in it), so every value is checked again against the schema of ECMA-376 (CT_DataValidations, CT_DataValidation; sml.xsd is the
// only text of the standard on hand, its clause numbers are not quoted) and what is not valid is left out and reported, never thrown on: a message that starts with `xlsx.dv.dropped`, naming the sheet and the rule (the
// first `MAX_DV_MESSAGES` over the workbook, then one that counts the rest).
//
//   - A rule that cannot be written (a type or an operator outside the lists, a type without the formula it needs, a formula that is not valid or too long, no valid range) is left out whole; a message or title that is not
//     valid text, or over Excel's limits (32 and 255 characters), is left out of the rule and the rule is written without it (reported).
//   - The schema's defaults are not written: `type="none"`, `operator="between"`, `errorStyle="stop"`, a flag that is off. `showDropDown="1"` is written for the model's `hideDropDown` (the file's attribute HIDES the arrow).
//   - A file written here holds at most the default import limits' rules and ranges (`maxDvRules`, `maxDvRanges`) over the workbook, so that it opens whole; the rest are left out and reported.
//   - The Excel 2010 form (`x14:dataValidations` in the sheet's kept extension list) is written back with that list as it was; it is counted and told as `xlsx.dv.crossSheet` (kept, not enforced by the editor).
// ---------------------------------------------------------------------------

/** The id the export's warnings about data validations that were left out start with. */
export const DV_DROPPED_ID = 'xlsx.dv.dropped';
/** The id the export's warning about validations kept in their Excel 2010 form starts with (the import's `xlsx.dv.crossSheet`). */
export const DV_KEPT_ID = 'xlsx.dv.crossSheet';

/** How many messages are given one by one over the workbook; the rest are counted in one more. */
export const MAX_DV_MESSAGES = 20;

/** The most data validation rules and ranges a workbook is written with: the default import limits, so that a file written here opens whole. */
export const MAX_DV_RULES_WRITTEN = DEFAULT_IMPORT_LIMITS.maxDvRules;
export const MAX_DV_RANGES_WRITTEN = DEFAULT_IMPORT_LIMITS.maxDvRanges;
/** The most `x14:dataValidation` elements counted in a kept extension list (the count is for the warning only). */
const MAX_COUNTED = 1_000_000;

/** What the writer left out of the data validations of a workbook, and what it has written so far (the totals the caps are about). */
export class DvReport {
  private readonly lines: string[] = [];
  private more = 0;
  rules = 0;
  ranges = 0;

  /** One thing left out of a sheet (the sheet's name in the file, quoted shortened). */
  drop(sheet: string, what: string): void {
    if (this.lines.length < MAX_DV_MESSAGES) this.lines.push(`${DV_DROPPED_ID}: sheet "${abbreviate(sheet)}": ${what}`);
    else this.more++;
  }

  /** What is kept in the Excel 2010 form on a sheet. */
  kept(sheet: string, count: number): void {
    if (count > 0) this.lines.push(`${DV_KEPT_ID}: sheet "${abbreviate(sheet)}": ${count} data validation(s) in the Excel 2010 form (x14, the sheet's extension list) are written back as they were; the editor does not enforce them.`);
  }

  /** The messages for the writer's `onWarning`, in order, with the count of the ones past the first `MAX_DV_MESSAGES`. */
  messages(): string[] {
    return this.more === 0 ? this.lines : [...this.lines, `${DV_DROPPED_ID}: ${this.more} more data validation item(s) were left out (the first ${MAX_DV_MESSAGES} are named above).`];
  }
}

/** What the writer of a sheet's data validations is given besides the rules. */
export interface DvWriteContext {
  /** The name the sheet has in the file. */
  sheetName: string;
  /** The sheet's kept extension list as written, if it has one (its Excel 2010 validations are counted for the warning). */
  extLst: string | undefined;
  report: DvReport;
}

const ref = (r: SpreadsheetMergedRange): string =>
  r.startRow === r.endRow && r.startCol === r.endCol ? `${columnLetters(r.startCol)}${r.startRow + 1}` : `${columnLetters(r.startCol)}${r.startRow + 1}:${columnLetters(r.endCol)}${r.endRow + 1}`;

/** A formula as the file holds it: no leading `=`, the prefixes of newer functions, within the reader's length and with no character XML cannot hold; `undefined` otherwise. */
function formulaOf(value: unknown): string | undefined {
  if (typeof value !== 'string') return undefined;
  const body = value.trimStart();
  const text = toFileFormula(body.startsWith('=') ? body.slice(1) : value);
  return text.trim() === '' || text.length > MAX_DV_READ_FORMULA || NOT_XML.test(text) ? undefined : text;
}

const xmlFormula = (text: string): string => xmlText(text).replace(/\r/g, '&#13;');

/** The count of `x14:dataValidation` elements in a kept extension list (bounded; the text is a part the reader kept, so it is well formed, but a model can hold anything). */
export function countX14Validations(extLst: string | undefined): number {
  if (extLst === undefined) return 0;
  let n = 0;
  scanXml(extLst, {
    open(name, _attrs, _selfClosing, _start, _end, scope, qname) {
      if (name === 'dataValidation' && namespaceCode(namespaceOf(scope, qname)) === 'x14' && n < MAX_COUNTED) n++;
    },
    close() {},
  });
  return n;
}

/** A message or title for an attribute: the text when it is valid and within `max`, `undefined` when there is none, a string of why when it is not. */
function messageOf(value: unknown, max: number): string | undefined | { why: string } {
  if (value === undefined) return undefined;
  if (typeof value !== 'string') return { why: 'it is not text' };
  if (value === '') return undefined;
  if (value.length > max) return { why: `it is over ${max} characters` };
  return NOT_XML.test(value) ? { why: 'it has a character XML cannot hold' } : value;
}

/** One rule as its element, or the reason it cannot be written (a string). */
function ruleXml(rule: unknown, sqref: string, drop: (what: string) => void): string | { why: string } {
  if (typeof rule !== 'object' || rule === null) return { why: 'it is not a rule' };
  const r = rule as Partial<SpreadsheetDataValidation>;
  const type = r.type;
  if (typeof type !== 'string' || !DV_TYPES.has(type)) return { why: `its type is not one of the file format's (${String(type).slice(0, 20)})` };
  const compares = DV_COMPARE_TYPES.has(type);
  const operator = compares ? (r.operator ?? 'between') : undefined;
  if (operator !== undefined && (typeof operator !== 'string' || !DV_OPERATORS.has(operator))) return { why: `its operator is not one of the file format's (${String(operator).slice(0, 20)})` };
  const f1 = r.formula1 === undefined ? undefined : formulaOf(r.formula1);
  const f2 = r.formula2 === undefined ? undefined : formulaOf(r.formula2);
  if (r.formula1 !== undefined && f1 === undefined) return { why: 'its first formula is not valid (not text, empty, or over the length a formula may have)' };
  if (r.formula2 !== undefined && f2 === undefined) return { why: 'its second formula is not valid (not text, empty, or over the length a formula may have)' };
  if ((compares || type === 'custom' || type === 'list') && f1 === undefined) return { why: `a rule of type ${type} needs its formula` };
  const two = operator !== undefined && DV_TWO_BOUNDS.has(operator);
  if (two && f2 === undefined) return { why: `a rule with the operator ${String(operator)} needs its second formula` };
  let attrs = '';
  if (type !== 'none') attrs += ` type="${type}"`;
  if (r.errorStyle !== undefined) {
    if (typeof r.errorStyle !== 'string' || !DV_ERROR_STYLES.has(r.errorStyle)) return { why: 'its error style is not one of the file format\'s' };
    if ((r.errorStyle as string) !== 'stop') attrs += ` errorStyle="${r.errorStyle}"`;
  }
  if (r.imeMode !== undefined) {
    if (typeof r.imeMode !== 'string' || !DV_IME_MODES.has(r.imeMode)) return { why: 'its IME mode is not one of the file format\'s' };
    attrs += ` imeMode="${r.imeMode}"`;
  }
  if (operator !== undefined && operator !== 'between') attrs += ` operator="${operator}"`;
  if (r.allowBlank === true) attrs += ' allowBlank="1"';
  if (r.hideDropDown === true) attrs += ' showDropDown="1"';
  if (r.showInputMessage === true) attrs += ' showInputMessage="1"';
  if (r.showErrorMessage === true) attrs += ' showErrorMessage="1"';
  for (const [field, max] of [['errorTitle', MAX_DV_TITLE], ['error', MAX_DV_MESSAGE], ['promptTitle', MAX_DV_TITLE], ['prompt', MAX_DV_MESSAGE]] as const) {
    const m = messageOf(r[field], max);
    if (typeof m === 'string') attrs += ` ${field}="${xmlAttr(m)}"`;
    else if (m !== undefined) drop(`its ${field} was left out: ${m.why}`);
  }
  attrs += ` sqref="${sqref}"`;
  const kids = (f1 === undefined ? '' : `<formula1>${xmlFormula(f1)}</formula1>`) + (f2 === undefined || !two ? '' : `<formula2>${xmlFormula(f2)}</formula2>`);
  return `<dataValidation${attrs}>${kids}</dataValidation>`;
}

/** The `dataValidations` element of a sheet's rules, as one string, or `undefined` when none can be written. Never throws. */
export function dataValidationsXml(rules: unknown, settings: unknown, ctx: DvWriteContext): string | undefined {
  ctx.report.kept(ctx.sheetName, countX14Validations(ctx.extLst));
  if (rules === undefined) return undefined;
  const report = ctx.report;
  if (!Array.isArray(rules)) {
    report.drop(ctx.sheetName, 'the data validations are not a list; none was written.');
    return undefined;
  }
  const out: string[] = [];
  rules.forEach((rule: unknown, index) => {
    const label = `rule ${index + 1}`;
    const drop = (what: string): void => report.drop(ctx.sheetName, `${label}: ${what}`);
    const ranges = typeof rule === 'object' && rule !== null && Array.isArray((rule as { ranges?: unknown }).ranges) ? ((rule as { ranges: unknown[] }).ranges) : undefined;
    if (ranges === undefined) {
      drop('it has no list of ranges; it was left out.');
      return;
    }
    const valid = ranges.filter((r): r is SpreadsheetMergedRange => validRange(r));
    if (valid.length < ranges.length) drop(`${ranges.length - valid.length} range(s) are not ranges of the sheet and were left out.`);
    let usable = valid.slice(0, MAX_DV_BLOCK_RANGES);
    if (valid.length > usable.length) drop(`${valid.length - usable.length} range(s) past ${MAX_DV_BLOCK_RANGES} were left out.`);
    if (usable.length === 0) {
      drop('it has no range of the sheet; it was left out.');
      return;
    }
    if (report.rules >= MAX_DV_RULES_WRITTEN) {
      drop(`it is past the ${MAX_DV_RULES_WRITTEN} rules a file written here holds (the default import limit maxDvRules); it was left out.`);
      return;
    }
    if (report.ranges + usable.length > MAX_DV_RANGES_WRITTEN) {
      drop(`its ranges are past the ${MAX_DV_RANGES_WRITTEN} a file written here holds (the default import limit maxDvRanges); it was left out.`);
      usable = [];
      return;
    }
    const made = ruleXml(rule, usable.map(ref).join(' '), drop);
    if (typeof made !== 'string') {
      drop(`${made.why}; it was left out.`);
      return;
    }
    report.rules++;
    report.ranges += usable.length;
    out.push(made);
  });
  if (out.length === 0) return undefined;
  let head = `count="${out.length}"`;
  if (typeof settings === 'object' && settings !== null) {
    const s = settings as SpreadsheetDataValidationSettings;
    const u32 = (v: unknown): v is number => typeof v === 'number' && Number.isInteger(v) && v >= 0 && v <= 4_294_967_295;
    if (s.disablePrompts === true) head += ' disablePrompts="1"';
    if (u32(s.xWindow)) head += ` xWindow="${s.xWindow}"`;
    if (u32(s.yWindow)) head += ` yWindow="${s.yWindow}"`;
  }
  return `<dataValidations ${head}>${out.join('')}</dataValidations>`;
}
