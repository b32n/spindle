import type { SpreadsheetDataValidation, SpreadsheetDvErrorStyle, SpreadsheetDvImeMode, SpreadsheetDvOperator, SpreadsheetDvType } from '@b32nio/spindle-shared/export/xlsx';
import { MAX_CF_BLOCK_RANGES, MAX_CF_FORMULA_CHARS, UINT_MAX, xsdInteger } from './cf-values';
import { flat } from './read/capped';
import { xsdBoolAttr } from './read/values';
import { isMain, NOT_XML, type XmlElement } from './xml';

// ---------------------------------------------------------------------------
// What data validation (`dataValidations`, `dataValidation`) may hold in a file, as the schema of ECMA-376 defines it (CT_DataValidations, CT_DataValidation, ST_DataValidationType, ST_DataValidationOperator,
// ST_DataValidationErrorStyle, ST_DataValidationImeMode; sml.xsd is the only text of the standard available to check against: the clause numbers of its prose are not quoted, and nothing here says what Excel
// does with a value, D8). One module for the reader, the writer, the structural validator and the loss detector, so the four agree; `dv-values.test.ts` pins the lists to the allow-list made from the schema
// (`schema/attributes.json`). The limits of a title (32 characters) and a message (255) are the ones Excel's own dialog is understood to have (not in the schema: UNVERIFIED against the standard's text).
// ---------------------------------------------------------------------------

/** `ST_DataValidationType`. */
export const DV_TYPES: ReadonlySet<string> = new Set<SpreadsheetDvType>(['none', 'whole', 'decimal', 'list', 'date', 'time', 'textLength', 'custom']);

/** The types that compare the entry with one or two bounds. */
export const DV_COMPARE_TYPES: ReadonlySet<string> = new Set(['whole', 'decimal', 'date', 'time', 'textLength']);

/** `ST_DataValidationOperator`. */
export const DV_OPERATORS: ReadonlySet<string> = new Set<SpreadsheetDvOperator>(['between', 'notBetween', 'equal', 'notEqual', 'lessThan', 'lessThanOrEqual', 'greaterThan', 'greaterThanOrEqual']);

/** The operators that take two bounds. */
export const DV_TWO_BOUNDS: ReadonlySet<string> = new Set(['between', 'notBetween']);

/** `ST_DataValidationErrorStyle`. */
export const DV_ERROR_STYLES: ReadonlySet<string> = new Set(['stop', 'warning', 'information']);

/** `ST_DataValidationImeMode`. */
export const DV_IME_MODES: ReadonlySet<string> = new Set<SpreadsheetDvImeMode>(['noControl', 'off', 'on', 'disabled', 'hiragana', 'fullKatakana', 'halfKatakana', 'fullAlpha', 'halfAlpha', 'fullHangul', 'halfHangul']);

/** The attributes of CT_DataValidation (the ones outside it are not modelled, and are not kept). */
export const DV_ATTRIBUTES: ReadonlySet<string> = new Set(['type', 'errorStyle', 'imeMode', 'operator', 'allowBlank', 'showDropDown', 'showInputMessage', 'showErrorMessage', 'errorTitle', 'error', 'promptTitle', 'prompt', 'sqref']);

/** The most characters of a title and of a message (the limits Excel's dialog is understood to have, UNVERIFIED). */
export const MAX_DV_TITLE = 32;
export const MAX_DV_MESSAGE = 255;
/** The longest formula the reader reads (Excel's limit for a formula), and the most ranges one `dataValidation` keeps (as a conditional format block). */
export const MAX_DV_READ_FORMULA = MAX_CF_FORMULA_CHARS;
export const MAX_DV_BLOCK_RANGES = MAX_CF_BLOCK_RANGES;

/** What a `dataValidation` is, apart from its ranges. */
export type DvFields = Omit<SpreadsheetDataValidation, 'ranges'>;

/** What `parseDataValidation` makes of an element: the rule (and whether a message was cut to Excel's limit), or why it is not one. */
export type DvParsed = { kind: 'ok'; rule: DvFields; cut: boolean } | { kind: 'unsupported' } | { kind: 'tooLong'; rule?: undefined };

const kidsOf = (el: XmlElement, name: string): XmlElement[] => el.children.filter((c) => c.name === name && isMain(c));

/** The text of a formula element when it is one the editor can hold (not empty, no character XML cannot hold); `undefined` when not, and `false` when it is over the reader's bound. */
function formulaOf(el: XmlElement): string | undefined | false {
  const t = el.text;
  if (t.trim() === '' || NOT_XML.test(t)) return undefined;
  return t.length > MAX_DV_READ_FORMULA ? false : flat(t);
}

/**
 * One `dataValidation` (without its ranges) as the editor holds it. `unsupported`: a value the schema does not allow for an attribute, a type without what it needs (a bound, a source, a formula), a formula that is not
 * one; `tooLong`: a formula over `MAX_DV_READ_FORMULA`. A title or message over Excel's limit is cut to it (`cut`). The ranges (`sqref`) are `parseSqref`'s. Never throws; everything it keeps is a copy of its own.
 */
export function parseDataValidation(el: XmlElement): DvParsed {
  const a = el.attrs;
  const type = a.type ?? 'none';
  if (!DV_TYPES.has(type)) return { kind: 'unsupported' };
  const operator = a.operator;
  if (operator !== undefined && !DV_OPERATORS.has(operator)) return { kind: 'unsupported' };
  const style = a.errorStyle;
  if (style !== undefined && !DV_ERROR_STYLES.has(style)) return { kind: 'unsupported' };
  const ime = a.imeMode;
  if (ime !== undefined && !DV_IME_MODES.has(ime)) return { kind: 'unsupported' };
  const flags: Record<string, true> = {};
  for (const [attr, field] of [['allowBlank', 'allowBlank'], ['showDropDown', 'hideDropDown'], ['showInputMessage', 'showInputMessage'], ['showErrorMessage', 'showErrorMessage']] as const) {
    if (a[attr] === undefined) continue;
    const flag = xsdBoolAttr(a[attr]);
    if (flag === undefined) return { kind: 'unsupported' };
    if (flag) flags[field] = true;
  }
  const first = kidsOf(el, 'formula1');
  const second = kidsOf(el, 'formula2');
  if (first.length > 1 || second.length > 1) return { kind: 'unsupported' };
  const [f1, f2] = [first.length === 0 ? undefined : formulaOf(first[0]), second.length === 0 ? undefined : formulaOf(second[0])];
  // (a formula that is there and is not text is not valid; one over the bound is a rule the host cannot hold)
  if ((first.length === 1 && f1 === undefined) || (second.length === 1 && f2 === undefined)) return { kind: 'unsupported' };
  if (f1 === false || f2 === false) return { kind: 'tooLong' };
  const compares = DV_COMPARE_TYPES.has(type);
  const op = compares ? operator ?? 'between' : undefined;
  if ((compares || type === 'custom' || type === 'list') && f1 === undefined) return { kind: 'unsupported' };
  const two = op !== undefined && DV_TWO_BOUNDS.has(op);
  if (two && f2 === undefined) return { kind: 'unsupported' };
  let cut = false;
  const message = (value: string | undefined, max: number): string | undefined => {
    if (value === undefined || value === '') return undefined;
    if (NOT_XML.test(value)) return undefined;
    if (value.length > max) {
      cut = true;
      return flat(value.slice(0, max));
    }
    return flat(value);
  };
  const [errorTitle, error, promptTitle, prompt] = [message(a.errorTitle, MAX_DV_TITLE), message(a.error, MAX_DV_MESSAGE), message(a.promptTitle, MAX_DV_TITLE), message(a.prompt, MAX_DV_MESSAGE)];
  const rule: DvFields = {
    type: type as SpreadsheetDvType,
    ...(op === undefined ? {} : { operator: op as SpreadsheetDvOperator }),
    ...(f1 === undefined ? {} : { formula1: f1 }),
    ...(f2 === undefined || !two ? {} : { formula2: f2 }),
    ...flags,
    ...(style === 'warning' || style === 'information' ? { errorStyle: style as SpreadsheetDvErrorStyle } : {}),
    ...(errorTitle === undefined ? {} : { errorTitle }),
    ...(error === undefined ? {} : { error }),
    ...(promptTitle === undefined ? {} : { promptTitle }),
    ...(prompt === undefined ? {} : { prompt }),
    ...(ime === undefined ? {} : { imeMode: ime as SpreadsheetDvImeMode }),
  };
  return { kind: 'ok', rule, cut };
}

/** The attributes of the `dataValidations` element beside its list. */
export function parseDvSettings(attrs: Record<string, string>): { disablePrompts?: true; xWindow?: number; yWindow?: number } {
  const x = xsdInteger(attrs.xWindow, 0, UINT_MAX);
  const y = xsdInteger(attrs.yWindow, 0, UINT_MAX);
  return {
    ...(attrs.disablePrompts !== undefined && xsdBoolAttr(attrs.disablePrompts) === true ? { disablePrompts: true as const } : {}),
    ...(x === undefined ? {} : { xWindow: x }),
    ...(y === undefined ? {} : { yWindow: y }),
  };
}

/** The most characters (of the text between the quotes) and items a list typed into a rule holds: the limit of Excel's Source box as understood (UNVERIFIED), and what a file's reader of the editor keeps as a list typed in (`sheets-core` `parseInlineList` is the same rule: a test holds them together). */
export const MAX_DV_TYPED_CHARS = 255;
export const MAX_DV_TYPED_ITEMS = 128;

/** Whether the text of a `formula1` is a list typed in (`"Yes,No"`): a string literal alone, a doubled quote inside, at most `MAX_DV_TYPED_CHARS` characters and `MAX_DV_TYPED_ITEMS` items. Such a rule has no formula to calculate. */
export function isTypedList(text: string): boolean {
  const t = text.trim();
  if (t.length < 2 || t[0] !== '"' || t[t.length - 1] !== '"') return false;
  let chars = 0;
  let items = 1;
  for (let i = 1; i < t.length - 1; i++) {
    if (t[i] === '"') {
      if (t[i + 1] !== '"' || i + 1 >= t.length - 1) return false;
      i++;
    }
    if (t[i] === ',') items++;
    chars++;
    if (chars > MAX_DV_TYPED_CHARS || items > MAX_DV_TYPED_ITEMS) return false;
  }
  return chars > 0;
}
