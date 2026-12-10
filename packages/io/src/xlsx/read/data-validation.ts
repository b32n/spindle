import type { SpreadsheetDataValidation, SpreadsheetDataValidationSettings } from '@b32nio/spindle-shared/export/xlsx';
import { namespaceCode, type XmlElement } from '../xml';
import { cfElement } from '../cf-keep';
import { MAX_DV_BLOCK_RANGES, parseDataValidation, parseDvSettings } from '../dv-values';
import { parseSqref } from './conditional-format';
import { namespaceOf, type SaxAttrs, type SaxScope } from './sax';
import type { ReadBudget } from './sheet';

// ---------------------------------------------------------------------------
// The data validations of a worksheet (S18): the `dataValidations` element and its `dataValidation` children, read as events beside `sheetData` (a rule is a tiny tree of its own: its attributes and at most two formulas, built
// when it starts and dropped when it is read). Everything is checked against the schema of ECMA-376 (`dv-values.ts`: CT_DataValidations, CT_DataValidation), an attribute outside its enumeration makes the rule not valid (not
// kept, counted `xlsx.dv.unsupported`), a title or message over Excel's limit is cut (`xlsx.dv.messageCut`). The Excel 2010 form (`x14:dataValidations` in the sheet's `extLst`) is not read here: it stays in the kept
// extension list.
//
// Bounds (hostile files): rules and ranges draw on the package's budget (`ImportLimits.maxDvRules`, `maxDvRanges`; one rule keeps at most `MAX_DV_BLOCK_RANGES` ranges); every cut is counted in the loss report
// (`xlsx.package.sizeLimit`) and a warning. A rule past the rules budget is not built at all, so a million of them cost a scan and no memory. The strings kept are copies of their own. Attributes come as null-prototype
// objects and nothing is indexed by a name of the file.
// ---------------------------------------------------------------------------

/** What the reader of a sheet gives the reader of its data validations. */
export interface DvEnvironment {
  budget: ReadBudget;
  /** The sheet's name as quoted in a warning, and as the loss items name it. */
  label: string;
  name: string;
  warn: (message: string) => void;
}

interface RuleState {
  root: XmlElement;
  ranges: ReturnType<typeof parseSqref>;
  /** Depth of the formula element that is open (0 for none): its text is kept. */
  formula: XmlElement | undefined;
  /** Elements inside the rule that are not its formulas (their content is ignored). */
  ignoring: number;
}

/** Reads the `dataValidations` element of one sheet from the scanner's events (the sheet reader routes them while it is open). */
export class DvReader {
  readonly validations: SpreadsheetDataValidation[] = [];
  settings: SpreadsheetDataValidationSettings | undefined;
  private rule: RuleState | undefined;
  /** The depth of an element whose content is ignored (a rule past the budget, a child that is not a rule). */
  private ignoring = 0;
  private rulesCut = 0;
  private rangesCut = 0;
  private unsupported = 0;
  private tooLong = 0;
  private cutMessages = 0;
  private noRange = 0;
  private foreign = 0;
  private badRanges = 0;

  constructor(private readonly env: DvEnvironment) {}

  /** The start of the `dataValidations` element (depth 2). */
  openList(attrs: SaxAttrs): void {
    const settings = parseDvSettings(attrs as Record<string, string>);
    this.settings = Object.keys(settings).length > 0 ? settings : undefined;
  }

  /** An element inside the list (depth 3 and deeper). */
  start(depth: number, tag: string, attrs: SaxAttrs, scope: SaxScope | undefined, qname: string): void {
    if (this.ignoring > 0) return;
    if (depth === 3) {
      const ns = namespaceCode(namespaceOf(scope, qname));
      if (tag !== 'dataValidation' || (ns !== 'main' && ns !== '')) {
        // (an extension list or a foreign element: not modelled, not kept)
        this.foreign++;
        this.ignoring = depth;
        return;
      }
      if (this.env.budget.dvRules <= 0) {
        this.rulesCut++;
        this.ignoring = depth;
        return;
      }
      this.env.budget.dvRules--;
      const { ranges, invalid, leftOut } = parseSqref(attrs.sqref ?? '', this.env.budget.dvRanges);
      this.badRanges += invalid;
      this.rangesCut += leftOut;
      this.rule = { root: cfElement(tag, ns, attrs), ranges: { ranges, invalid, leftOut }, formula: undefined, ignoring: 0 };
      return;
    }
    // (below a rule: only its two formulas hold text; anything else is ignored with what is inside it)
    const rule = this.rule as RuleState;
    if (rule.ignoring > 0 || depth !== 4 || (tag !== 'formula1' && tag !== 'formula2')) {
      rule.ignoring++;
      return;
    }
    const el = cfElement(tag, namespaceCode(namespaceOf(scope, qname)), attrs);
    rule.root.children.push(el);
    rule.formula = el;
  }

  /** Character data inside the list: kept only for the open formula, and only as much as a formula may have (one more, so that a longer one is told). */
  text(chunk: string): void {
    const el = this.rule?.formula;
    if (el === undefined) return;
    const room = 8192 + 2 - el.text.length;
    if (room > 0) el.text += chunk.length > room ? chunk.slice(0, room) : chunk;
  }

  /** The end of an element inside the list (`depth` as at its start). */
  end(depth: number): void {
    if (this.ignoring > 0) {
      if (depth === this.ignoring) this.ignoring = 0;
      return;
    }
    const rule = this.rule as RuleState;
    if (depth === 3) {
      this.finishRule(rule);
      this.rule = undefined;
    } else if (rule.ignoring > 0) rule.ignoring--;
    else rule.formula = undefined;
  }

  private finishRule(rule: RuleState): void {
    const { budget } = this.env;
    const parsed = parseDataValidation(rule.root);
    if (parsed.kind === 'unsupported') {
      this.unsupported++;
      return;
    }
    if (parsed.kind === 'tooLong') {
      this.tooLong++;
      return;
    }
    const { ranges } = rule.ranges;
    if (ranges.length === 0) {
      // (a rule whose ranges were all left out by the budget loses itself to it, counted above; one with none valid has no cell)
      if (rule.ranges.leftOut === 0) this.noRange++;
      return;
    }
    if (parsed.cut) this.cutMessages++;
    budget.dvRanges -= ranges.length;
    this.validations.push({ ranges, ...parsed.rule });
  }

  /** Tell the warnings and the loss report what this sheet's list left out. */
  finish(): void {
    const { budget, label, name, warn } = this.env;
    if (this.rulesCut > 0 && budget.loss.add('dvRules', name, this.rulesCut)) warn(`${label}: data validation rules past the import limit maxDvRules (${budget.limits.maxDvRules}, for the workbook) were left out; the other sheets that lose some are counted in the import report.`);
    if (this.rangesCut > 0 && budget.loss.add('dvRanges', name, this.rangesCut)) warn(`${label}: data validation ranges past the import limit maxDvRanges (${budget.limits.maxDvRanges}, for the workbook) or ${MAX_DV_BLOCK_RANGES} in one rule were left out; the rules apply to fewer cells than the file says.`);
    if (this.badRanges > 0) warn(`${label}: ${this.badRanges} data validation range(s) are not a range of the sheet (sqref); they were left out.`);
    if (this.noRange > 0) warn(`${label}: ${this.noRange} data validation rule(s) have no usable range (sqref="..."); they were left out (xlsx.dv.unsupported).`);
    if (this.foreign > 0) warn(`${label}: ${this.foreign} extension list(s) or foreign element(s) of the data validations were not kept (xlsx.dv.unsupported).`);
    if (this.unsupported > 0) warn(`${label}: ${this.unsupported} data validation rule(s) are not valid for the file format (a value outside its list, a type without its bound, its source or its formula); they were not kept (xlsx.dv.unsupported).`);
    if (this.tooLong > 0) warn(`${label}: ${this.tooLong} data validation rule(s) have a formula over 8192 characters; they were not kept (xlsx.package.sizeLimit).`);
    if (this.cutMessages > 0) warn(`${label}: ${this.cutMessages} data validation title(s) or message(s) were cut to Excel's limits (32 and 255 characters; xlsx.dv.messageCut).`);
  }
}
