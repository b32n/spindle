import type { SpreadsheetCellStyle, SpreadsheetCfRule, SpreadsheetCfValue, SpreadsheetDefaultFormat, SpreadsheetMergedRange } from '@b32nio/spindle-shared/export/xlsx';
import { cfRawProblem, ruleExtras, type RuleExtras } from '../cf-keep';
import {
  CF_COMPARISONS,
  CF_EXT_ID_URI,
  CF_FORMULA_TYPES,
  CF_GUID,
  CF_ICON_SETS,
  CF_NUMERIC_VALUE_TYPES,
  CF_OWN_ATTRIBUTES,
  CF_TEXT_FILE_TYPE,
  CF_TIME_PERIODS,
  CF_TWO_OPERANDS,
  CF_VALUE_TYPES,
  cellName,
  INT_MAX,
  INT_MIN,
  MAX_CF_BLOCK_RANGES,
  MAX_CF_FORMULA_CHARS,
  MAX_CF_TEXT,
  rewriteStartTag,
  textRuleFormula,
  timePeriodFormula,
  UINT_MAX,
  xsdInteger,
} from '../cf-values';
import { DEFAULT_IMPORT_LIMITS } from '../../common/safe-zip';
import { toFileFormula } from '../future-functions';
import { abbreviate } from '../read/capped';
import { columnLetters } from '../read/cell-ref';
import { parseDecimal } from '../read/values';
import { toArgb } from '../style-values';
import { NOT_XML, NS_X14 } from '../xml';
import { validRange } from './overlap';
import type { StyleTable } from './styles';
import { hasLoneSurrogate, xmlAttr, xmlText } from './xml';

// ---------------------------------------------------------------------------
// The conditional formats of a sheet, written (S17): the `conditionalFormatting` elements of CT_Worksheet, one for each block of the model that has a valid range and a rule that can be written, in the order of the
// model. The model is whatever the editor holds (a peer or a hostile document can put anything in it), so every value is checked again against the schema of ECMA-376 (CT_CfRule, CT_ColorScale, CT_DataBar,
// CT_IconSet, CT_Cfvo; sml.xsd is the only text of the standard on hand, its clause numbers are not quoted) and what is not valid is left out and reported, never thrown on: a message that starts with
// `xlsx.cf.dropped`, naming the sheet and the rule (the first `MAX_MESSAGES` over the workbook, then one that counts the rest).
//
//   - A rule is written from its structured part (the kind and its fields: formulas, thresholds, texts, colours, flags, the anchor), always: a structural edit of the sheet changes a formula, and a text kept from the file would
//     not know. A rule that also has `raw` (a rule the editor models and the file has more of) is written from its structured part plus the extras of that text (`cf-keep.ts` `ruleExtras`: attributes of the schema the type does
//     not model and the extensions of the rule's own list, but the link to the Excel 2010 twin, which is made again from `extId`), after the strict check the reader makes too (one predicate for the reader, the writer and the loss
//     detector): one element, `cfRule` in the main namespace, no document type, entity or processing instruction, within `MAX_CF_RAW_CHARS`, and valid against the schema as the structured part is (`cf-check.ts`). A rule kept as
//     written only (kind `opaque`) is written from that text, only its start tag rewritten (the model's `priority`, stop flag and `dxfId` in place of the file's), what is inside written as it came. The formula of a text rule is made
//     again from its `text` relative to the top left cell of the block's first range, and so is that of a time period rule (`cf-values.ts`; UNVERIFIED in Excel, the spellings producers use). A kept text that is not valid is
//     left out of a rule that has a structured part (reported), and a rule with none is left out.
//   - Normalisations that are not reported (the model has no more than the file format's meaning of it): a differential format that models nothing has no `dxfId` (an empty `dxf` is not written); a threshold's number is
//     written trimmed; the formula of a text rule is the one the editor makes for its text, not the file's own (the text is what the editor applies, and the formula must follow the anchor); an extension of a threshold, colour scale, data bar or icon set element (inside the structured part) is not carried; a priority that is not 1 or more is renumbered (see below).
//   - The `dxfId` is made by the style table (`StyleTable.addDxf`, deduplicated, at most 64,000); a format is written as the closed record the editor models (font flags and colour, fill, borders, number format code).
//   - The link of a data bar or icon set to its Excel 2010 twin (`extId`) is written only when the sheet's kept extension list holds that GUID (a link to a twin that is not there is no link).
//   - Priorities are written as the model has them when every one is a whole number of 32 bits that is 1 or more (the file may repeat a priority across blocks; the editor's own reading of a lower one is UNVERIFIED in Excel, so it is
//     not written), else the rules are numbered 1.. in the order of their priority (an invalid one last), ties in the order of the model.
// ---------------------------------------------------------------------------

/** The id the export's warnings about conditional formats start with. */
export const CF_DROPPED_ID = 'xlsx.cf.dropped';

/** How many messages are given one by one over the workbook; the rest are counted in one more. */
export const MAX_CF_MESSAGES = 20;

/** The most conditional format rules, ranges and characters of raw text a workbook is written with: the default import limits, so that a file written here opens whole. */
export const MAX_CF_RULES_WRITTEN = DEFAULT_IMPORT_LIMITS.maxCfRules;
export const MAX_CF_RANGES_WRITTEN = DEFAULT_IMPORT_LIMITS.maxCfRanges;
export const MAX_CF_RAW_WRITTEN = DEFAULT_IMPORT_LIMITS.maxCfRawChars;

/** What the writer left out of the conditional formats of a workbook, and what it has written so far (the totals the caps are about). */
export class CfReport {
  private readonly lines: string[] = [];
  private more = 0;
  rules = 0;
  ranges = 0;
  raw = 0;

  /** One thing left out of a sheet (the sheet's name in the file, quoted shortened). */
  drop(sheet: string, what: string): void {
    if (this.lines.length < MAX_CF_MESSAGES) this.lines.push(`${CF_DROPPED_ID}: sheet "${abbreviate(sheet)}": ${what}`);
    else this.more++;
  }

  /** The messages for the writer's `onWarning`, in order, with the count of the ones past the first `MAX_CF_MESSAGES`. */
  messages(): string[] {
    return this.more === 0 ? this.lines : [...this.lines, `${CF_DROPPED_ID}: ${this.more} more conditional format item(s) were left out (the first ${MAX_CF_MESSAGES} are named above).`];
  }
}

/** What the writer of a sheet's conditional formats is given besides the blocks. */
export interface CfWriteContext {
  /** The name the sheet has in the file. */
  sheetName: string;
  styles: StyleTable;
  /** The sheet's kept extension list as written (an `x14:id` link is written only when it holds the GUID), if it has one. */
  extLst: string | undefined;
  report: CfReport;
}

const ref = (r: SpreadsheetMergedRange): string =>
  r.startRow === r.endRow && r.startCol === r.endCol ? `${columnLetters(r.startCol)}${r.startRow + 1}` : `${columnLetters(r.startCol)}${r.startRow + 1}:${columnLetters(r.endCol)}${r.endRow + 1}`;

/** A formula as the file holds it: no leading `=`, the prefixes of newer functions, within Excel's length and with no character XML cannot hold; `undefined` otherwise. */
function formulaOf(value: unknown): string | undefined {
  if (typeof value !== 'string') return undefined;
  const body = value.trimStart();
  const text = toFileFormula(body.startsWith('=') ? body.slice(1) : value);
  return text.trim() === '' || text.length > MAX_CF_FORMULA_CHARS || NOT_XML.test(text) ? undefined : text;
}

const xmlFormula = (text: string): string => xmlText(text).replace(/\r/g, '&#13;');
const formulaXml = (text: string): string => `<formula>${xmlFormula(text)}</formula>`;

/** A threshold (`cfvo`), `undefined` when it is not one the file format holds. */
function cfvoXml(value: unknown): string | undefined {
  if (typeof value !== 'object' || value === null) return undefined;
  const { type, value: val, gte } = value as Partial<SpreadsheetCfValue>;
  if (typeof type !== 'string' || !CF_VALUE_TYPES.has(type)) return undefined;
  let attrs = `type="${type}"`;
  if (CF_NUMERIC_VALUE_TYPES.has(type)) {
    if (typeof val !== 'string' || parseDecimal(val) === undefined) return undefined;
    attrs += ` val="${xmlAttr(val.trim())}"`;
  } else if (type === 'formula') {
    const text = formulaOf(val);
    if (text === undefined) return undefined;
    attrs += ` val="${xmlAttr(text)}"`;
  }
  if (gte === false) attrs += ' gte="0"';
  return `<cfvo ${attrs}/>`;
}

/** A colour (`#rrggbb`, `#aarrggbb` or `#rgb`) as the `color` element, `undefined` for anything else. */
function colorXml(value: unknown): string | undefined {
  const argb = typeof value === 'string' ? toArgb(value) : undefined;
  return argb === undefined ? undefined : `<color rgb="${argb}"/>`;
}

/** The closed record of a differential format the editor models, from whatever the model holds (nothing is copied but the fields named). */
function dxfOf(format: unknown): { style: SpreadsheetCellStyle; numberFormat?: { code: string } } | undefined {
  if (typeof format !== 'object' || format === null) return undefined;
  const { style, numberFormat } = format as SpreadsheetDefaultFormat;
  const out: SpreadsheetCellStyle = {};
  if (typeof style === 'object' && style !== null) {
    if (typeof style.bold === 'boolean') out.bold = style.bold;
    if (typeof style.italic === 'boolean') out.italic = style.italic;
    if (typeof style.underline === 'boolean') out.underline = style.underline;
    if (typeof style.underlineStyle === 'string') out.underlineStyle = style.underlineStyle;
    if (typeof style.strikethrough === 'boolean') out.strikethrough = style.strikethrough;
    if (typeof style.fontColor === 'string') out.fontColor = style.fontColor;
    if (typeof style.backgroundColor === 'string') out.backgroundColor = style.backgroundColor;
    if (typeof style.fillPattern === 'string') out.fillPattern = style.fillPattern;
    if (typeof style.patternColor === 'string') out.patternColor = style.patternColor;
    if (typeof style.border === 'object' && style.border !== null) {
      const border: NonNullable<SpreadsheetCellStyle['border']> = {};
      for (const side of ['top', 'right', 'bottom', 'left'] as const) {
        const s = style.border[side];
        if (typeof s === 'object' && s !== null) border[side] = { style: s.style, ...(typeof s.color === 'string' ? { color: s.color } : {}) };
      }
      if (Object.keys(border).length > 0) out.border = border;
    }
  }
  const code = typeof numberFormat === 'object' && numberFormat !== null ? numberFormat.code : undefined;
  return { style: out, ...(typeof code === 'string' ? { numberFormat: { code } } : {}) };
}

/** A rule ready to be written, once its priority is known. */
interface Prepared {
  priority: unknown;
  build: (priority: number) => string;
  /** The characters of raw text it writes. */
  raw: number;
}

/** What a rule is written from when it is not written from its original text: its `type`, the attributes after the common ones, and what is inside. */
interface Core {
  type: string;
  extra: string;
  inner: string;
  /** The `ext` element of the link to the Excel 2010 twin, when the rule has it. */
  link: string;
}

const isInt32 = (n: unknown): n is number => typeof n === 'number' && Number.isInteger(n) && n >= INT_MIN && n <= INT_MAX;
/** A priority the writer keeps: a whole number of 32 bits that is 1 or more. */
const valid = (n: unknown): n is number => isInt32(n) && n >= 1;

/** What is worked out once for a sheet's conditional formats: the GUIDs its kept extension list holds (one pass over the list, however many rules link to it). */
interface Shared {
  guids?: Set<string>;
}

const GUID_IN_TEXT = /\{[0-9A-Fa-f]{8}(?:-[0-9A-Fa-f]{4}){3}-[0-9A-Fa-f]{12}\}/g;

/** The `ext` element of the link of the rule to its Excel 2010 twin, when the GUID is one and the sheet's kept extension list has it. */
function linkXml(extId: unknown, ctx: CfWriteContext, shared: Shared): string {
  if (typeof extId !== 'string' || !CF_GUID.test(extId) || ctx.extLst === undefined) return '';
  shared.guids ??= new Set((ctx.extLst.match(GUID_IN_TEXT) ?? []).map((g) => g.toUpperCase()));
  return shared.guids.has(extId.toUpperCase()) ? `<ext uri="${CF_EXT_ID_URI}" xmlns:x14="${NS_X14}"><x14:id>${extId}</x14:id></ext>` : '';
}

/** The attributes the model owns on the start tag of a rule. */
const ownAttributes = (dxfId: number | undefined, priority: number, stop: boolean): string => `${dxfId === undefined ? '' : ` dxfId="${dxfId}"`} priority="${priority}"${stop ? ' stopIfTrue="1"' : ''}`;

/**
 * Make the writer of one rule: `Prepared` when it can be written (the `dxfId` is allocated then, not before), or the reason it cannot. `anchor` is the A1 name of the top left cell of the block's first range.
 */
function prepare(value: unknown, anchor: string, ctx: CfWriteContext, upper: Shared): Prepared | string {
  if (typeof value !== 'object' || value === null) return 'it is not a rule';
  const rule = value as SpreadsheetCfRule & Record<string, unknown>;
  const core = prepareStructured(rule, anchor, ctx, upper);
  // a rule kept as written is written from that text; one whose text is not valid is written from its structured part, when it has one
  let rawText: string | undefined;
  if (rule.raw !== undefined) {
    // (a text past what the workbook may still keep is not looked at: a million rules of 16 KiB would otherwise be read for nothing)
    const problem =
      typeof rule.raw !== 'string'
        ? 'its original text is not text'
        : ctx.report.raw + rule.raw.length > MAX_CF_RAW_WRITTEN
          ? `the original text of the rules is past the ${MAX_CF_RAW_WRITTEN} characters a file written here holds (the default import limit maxCfRawChars)`
          : cfRawProblem(rule.raw);
    if (problem === undefined) rawText = rule.raw as string;
    else if (typeof core === 'string') return problem;
    else ctx.report.drop(ctx.sheetName, `a conditional format rule (${String(rule.kind).slice(0, 20)}): ${problem}; it was written from what the editor models of it.`);
  }
  if (rawText === undefined && typeof core === 'string') return core;
  // the format: a rule with one has a differential format of the table (deduplicated); one that models nothing has no `dxfId` (the table gives `null`: an empty `dxf` is not written)
  let dxfId: number | undefined;
  if (rule.format !== undefined) {
    const dxf = dxfOf(rule.format);
    if (dxf === undefined) return 'its format is not a format';
    const id = ctx.styles.addDxf(dxf);
    if (id === undefined) return 'the workbook already has 64,000 differential formats, so its format cannot be written';
    if (id !== null) dxfId = id;
  }
  const stop = rule.stopIfTrue === true;
  // a rule kept as written only (or whose structured part is not valid) is written from its text, the start tag rewritten
  if (rawText !== undefined && (rule.kind === 'opaque' || typeof core === 'string')) {
    const text = rawText;
    return { priority: rule.priority, raw: text.length, build: (priority) => rewriteStartTag(text, CF_OWN_ATTRIBUTES, ownAttributes(dxfId, priority, stop)) };
  }
  // any other rule is written from its structured part, with the extras of its text beside it
  const { type, extra, inner, link } = core as Core;
  const extras: RuleExtras = rawText === undefined ? { attrs: '', exts: [] } : ruleExtras(rawText, type);
  const list = link + extras.exts.join('');
  return {
    priority: rule.priority,
    raw: rawText === undefined ? 0 : rawText.length,
    build: (priority) => {
      const body = `${inner}${list === '' ? '' : `<extLst>${list}</extLst>`}`;
      return `<cfRule type="${type}"${ownAttributes(dxfId, priority, stop)}${extra}${extras.attrs}${body === '' ? '/>' : `>${body}</cfRule>`}`;
    },
  };
}

/** What a rule is written from when it has no valid original text, or the reason it cannot be written. */
function prepareStructured(rule: SpreadsheetCfRule & Record<string, unknown>, anchor: string, ctx: CfWriteContext, upper: Shared): Core | string {
  const made = (type: string, extra: string, inner: string, link = ''): Core => ({ type, extra, inner, link });
  switch (rule.kind) {
    case 'cellIs': {
      const operator = rule.operator;
      const wanted = typeof operator === 'string' && CF_TWO_OPERANDS.has(operator) ? 2 : 1;
      if (typeof operator !== 'string' || !CF_COMPARISONS.has(operator)) return 'its operator is not one of the comparisons';
      const formulas = Array.isArray(rule.formulas) ? (rule.formulas as unknown[]).map(formulaOf) : [];
      if (formulas.length !== wanted || formulas.some((f) => f === undefined)) return `it needs ${wanted} formula(s) that are valid (not empty, up to ${MAX_CF_FORMULA_CHARS} characters)`;
      return made('cellIs', ` operator="${operator}"`, (formulas as string[]).map(formulaXml).join(''));
    }
    case 'expression': {
      const formula = formulaOf(rule.formula);
      if (formula === undefined) return `its formula is not valid (not empty, up to ${MAX_CF_FORMULA_CHARS} characters)`;
      const fileType = rule.fileType;
      if (fileType !== undefined && (typeof fileType !== 'string' || !CF_FORMULA_TYPES.has(fileType))) return 'its type is not one of the formula types';
      return made(fileType ?? 'expression', '', formulaXml(formula));
    }
    case 'top10': {
      const rank = typeof rule.rank === 'number' ? xsdInteger(String(rule.rank), 1, UINT_MAX) : undefined;
      if (rank === undefined) return 'its rank is not a whole number from 1';
      return made('top10', `${rule.percent === true ? ' percent="1"' : ''}${rule.bottom === true ? ' bottom="1"' : ''} rank="${rank}"`, '');
    }
    case 'aboveAverage': {
      const stdDev = rule.stdDev === undefined ? undefined : typeof rule.stdDev === 'number' ? xsdInteger(String(rule.stdDev), 1, INT_MAX) : undefined;
      if (rule.stdDev !== undefined && stdDev === undefined) return 'its number of standard deviations is not a whole number from 1';
      return made('aboveAverage', `${rule.below === true ? ' aboveAverage="0"' : ''}${rule.equalAverage === true ? ' equalAverage="1"' : ''}${stdDev === undefined ? '' : ` stdDev="${stdDev}"`}`, '');
    }
    case 'duplicateValues':
      return made(rule.unique === true ? 'uniqueValues' : 'duplicateValues', '', '');
    case 'containsText': {
      const type = typeof rule.match === 'string' ? CF_TEXT_FILE_TYPE.get(rule.match) : undefined;
      const text = rule.text;
      if (type === undefined) return 'its match is not one of contains, notContains, beginsWith, endsWith';
      if (typeof text !== 'string' || text === '') return 'its text is empty';
      if (text.length > MAX_CF_TEXT) return `its text is over ${MAX_CF_TEXT} characters`;
      if (NOT_XML.test(text) || hasLoneSurrogate(text)) return 'its text has a character XML cannot hold';
      const operator = type === 'notContainsText' ? 'notContains' : type;
      // (the formula for a text of at most 255 characters is under 600: far below the length Excel allows)
      return made(type, ` operator="${operator}" text="${xmlAttr(text)}"`, formulaXml(textRuleFormula(rule.match as 'contains', text, anchor)));
    }
    case 'timePeriod': {
      const period = rule.period;
      if (typeof period !== 'string' || !CF_TIME_PERIODS.has(period)) return 'its period is not one of the time periods';
      return made('timePeriod', ` timePeriod="${period}"`, formulaXml(timePeriodFormula(period as 'today', anchor)));
    }
    case 'colorScale': {
      const stops = Array.isArray(rule.stops) ? (rule.stops as Array<{ value?: unknown; color?: unknown } | null>) : [];
      if (stops.length !== 2 && stops.length !== 3) return 'a colour scale has two or three stops';
      const values = stops.map((s) => cfvoXml(s?.value));
      const colors = stops.map((s) => colorXml(s?.color));
      if (values.some((v) => v === undefined) || colors.some((c) => c === undefined)) return 'a stop of its colour scale is not valid (a threshold and a colour)';
      return made('colorScale', '', `<colorScale>${values.join('')}${colors.join('')}</colorScale>`);
    }
    case 'dataBar': {
      const min = cfvoXml(rule.min);
      const max = cfvoXml(rule.max);
      const color = colorXml(rule.color);
      if (min === undefined || max === undefined || color === undefined) return 'its minimum, maximum or colour is not valid';
      const length = (n: unknown): number | undefined | null => (n === undefined ? undefined : typeof n === 'number' ? (xsdInteger(String(n), 0, 100) ?? null) : null);
      const minLength = length(rule.minLength);
      const maxLength = length(rule.maxLength);
      if (minLength === null || maxLength === null) return 'its minimum or maximum length is not a whole number from 0 to 100';
      const attrs = `${minLength === undefined ? '' : ` minLength="${minLength}"`}${maxLength === undefined ? '' : ` maxLength="${maxLength}"`}${rule.showValue === false ? ' showValue="0"' : ''}`;
      return made('dataBar', '', `<dataBar${attrs}>${min}${max}${color}</dataBar>`, linkXml(rule.extId, ctx, upper));
    }
    case 'iconSet': {
      const name = rule.iconSet;
      const count = typeof name === 'string' ? CF_ICON_SETS.get(name) : undefined;
      if (count === undefined) return 'its icon set is not one of the 17 of the file format';
      const thresholds = Array.isArray(rule.thresholds) ? (rule.thresholds as unknown[]).map(cfvoXml) : [];
      if (thresholds.length !== count || thresholds.some((t) => t === undefined)) return `an icon set of ${count} icons has ${count} valid thresholds`;
      const attrs = ` iconSet="${name as string}"${rule.showValue === false ? ' showValue="0"' : ''}${rule.percent === false ? ' percent="0"' : ''}${rule.reverse === true ? ' reverse="1"' : ''}`;
      return made('iconSet', '', `<iconSet${attrs}>${thresholds.join('')}</iconSet>`, linkXml(rule.extId, ctx, upper));
    }
    case 'opaque':
      return 'it is kept as written only, and has no valid original text';
    default:
      return `its kind is not one the editor writes (${String((rule as { kind?: unknown }).kind).slice(0, 20)})`;
  }
}

/** The `conditionalFormatting` elements of a sheet's blocks, as one string, or `undefined` when none can be written. Never throws. */
export function conditionalFormattingXml(blocks: unknown, ctx: CfWriteContext): string | undefined {
  if (blocks === undefined) return undefined;
  if (!Array.isArray(blocks)) {
    ctx.report.drop(ctx.sheetName, 'the conditional formats are not a list; none was written.');
    return undefined;
  }
  const upper: Shared = {};
  const kept: Array<{ sqref: string; pivot: boolean; rules: Prepared[] }> = [];
  const report = ctx.report;
  const drop = (n: number, text: string): void => report.drop(ctx.sheetName, `block ${n}: ${text}`);
  blocks.forEach((block: unknown, index) => {
    const n = index + 1;
    if (typeof block !== 'object' || block === null || !Array.isArray((block as { ranges?: unknown }).ranges) || !Array.isArray((block as { rules?: unknown }).rules)) {
      drop(n, 'it is not a block of ranges and rules; it was left out.');
      return;
    }
    const { ranges, rules, pivot } = block as { ranges: unknown[]; rules: unknown[]; pivot?: unknown };
    const valid = ranges.filter((r): r is SpreadsheetMergedRange => validRange(r));
    if (valid.length < ranges.length) drop(n, `${ranges.length - valid.length} range(s) are not ranges of the sheet and were left out.`);
    let usable = valid.slice(0, MAX_CF_BLOCK_RANGES);
    if (valid.length > usable.length) drop(n, `${valid.length - usable.length} range(s) past ${MAX_CF_BLOCK_RANGES} were left out.`);
    if (report.ranges + usable.length > MAX_CF_RANGES_WRITTEN) {
      drop(n, `its ranges are past the ${MAX_CF_RANGES_WRITTEN} a file written here holds (the default import limit maxCfRanges); they were left out.`);
      usable = [];
    }
    if (usable.length === 0) {
      if (rules.length > 0) drop(n, `${rules.length} rule(s) have no range of the sheet and were left out.`);
      return;
    }
    const anchor = cellName(usable[0].startRow, usable[0].startCol);
    const prepared: Prepared[] = [];
    rules.forEach((rule, k) => {
      const kind = typeof (rule as { kind?: unknown } | null)?.kind === 'string' ? String((rule as { kind: string }).kind).slice(0, 20) : 'unknown';
      const label = `rule ${k + 1} (${kind})`;
      if (report.rules >= MAX_CF_RULES_WRITTEN) {
        drop(n, `${label} is past the ${MAX_CF_RULES_WRITTEN} rules a file written here holds (the default import limit maxCfRules); it was left out.`);
        return;
      }
      const made = prepare(rule, anchor, ctx, upper);
      if (typeof made === 'string') {
        drop(n, `${label}: ${made}; it was left out.`);
        return;
      }
      report.raw += made.raw;
      report.rules++;
      prepared.push(made);
    });
    if (prepared.length > 0) report.ranges += usable.length;
    if (prepared.length > 0) kept.push({ sqref: usable.map(ref).join(' '), pivot: pivot === true, rules: prepared });
  });
  if (kept.length === 0) return undefined;
  // the priorities: as the model has them when all are whole numbers of 32 bits, else 1.. in the order of the priority (an invalid one last), ties in the order of the model
  const all = kept.flatMap((b) => b.rules);
  let numbers: number[];
  if (all.every((r) => valid(r.priority))) numbers = all.map((r) => r.priority as number);
  else {
    const order = all.map((_, i) => i).sort((a, b) => (isInt32(all[a].priority) ? all[a].priority : Infinity) - (isInt32(all[b].priority) ? all[b].priority : Infinity) || a - b);
    numbers = new Array<number>(all.length);
    order.forEach((i, rank) => (numbers[i] = rank + 1));
  }
  let at = 0;
  return kept.map((b) => `<conditionalFormatting sqref="${b.sqref}"${b.pivot ? ' pivot="1"' : ''}>${b.rules.map((r) => r.build(numbers[at++])).join('')}</conditionalFormatting>`).join('');
}
