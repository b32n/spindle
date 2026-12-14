/**
 * The per-item loss report check (launch row L8: "every lost or kept item appears in the loss report with its state"). The
 * counterpart of the PPTX `loss-claims` test, for the XLSX corpus: the constructs of a source package are found here by rules of
 * the harness's own, read from the package's parts and the schema's element and attribute names, and not by the loss detector; each
 * is then looked up in the file's loss report.
 *
 * A claim names one construct of the loss catalogue (a loss id of `documentation/import-loss.md`), how it is found in a package, and
 * the state words the catalogue gives it (`lost`, `kept` or `approximated`; some are `kept` when the editor holds the part and `lost`
 * when nothing names it). A construct found in a file must be in that file's report with one of those words at the start of its
 * effect. A claim marked `exact` is also read the other way: the report names the id only when the construct is in the package, so an
 * item with no construct behind it is a finding too (a report that tells a loss the file does not have).
 *
 * Scope: every loss id that occurs on the corpus is covered by one of two kinds of evidence (`evidenceOf`). A claim here reads the construct
 * from the package (`found`), or a necessary condition of it (`necessaryOnly`: the report may tell the id only if the package holds a candidate).
 * An id whose state depends on what the editor can calculate or draw has a claim that reads the same thing from the file against the editor's
 * own table where one exists (the function names its engine has: `LossEnv`; the limits the catalogue documents), and an id whose decision is
 * a cost model (`xlsx.images.svgOverBudget`, `xlsx.charts.overBudget`) is covered by a unit test that exercises it end to end, named in
 * `LOSS_TESTS` and looked up by the scoreboard (a deleted test leaves the id uncovered). A rule here is deliberately the narrow reading (a
 * construct that is certainly there); a construct a rule does not see is not checked: that makes the check smaller, and it is the way a false negative would hide (a construct in the package that no rule reads and the report does not tell). The row states the items that are read only against a candidate.
 */
import type { OoxmlParts } from '../fidelity-core/ooxml-package';
import type { LossItem } from '../fidelity-core/types';
import {
  attrOf,
  controlAnchors,
  functionsOf,
  hasExternalReference,
  hasTableReference,
  invalidCandidates,
  invalidParts,
  isOn,
  isUncalculable,
  keptContent,
  linkAddresses,
  longFormulas,
  noVisibleWorksheet,
  problemNames,
  sheetParts,
  sourceFormulas,
  styleCounts,
  VOLATILE,
  type LossEnv,
} from './source-facts';
import { unescapeXml } from './values';

export type LossState = 'lost' | 'kept' | 'approximated';

export interface LossClaim {
  /** The loss ids that may carry the construct (the first present one is read). */
  ids: readonly string[];
  /** The construct as the page names it. */
  construct: string;
  /** The state words the catalogue gives the item. */
  states: readonly LossState[];
  /** True when the item can only be in a report if the construct is in the package. */
  exact: boolean;
  /** How many of the construct the package holds. */
  found(parts: OoxmlParts, env: LossEnv): number;
  /** How many of what the report may tell this id for the package holds (all of them for an `exact` claim): an item with none of it is a finding. */
  reportable?(parts: OoxmlParts, env: LossEnv): number;
  /** True when `found` is not the construct but a candidate of it (an SVG, a chart part): the report is read against it only for an item with no candidate behind it, and the decision itself is covered by a unit test (`LOSS_TESTS`). */
  necessaryOnly?: true;
}

const SHEET = /^xl\/worksheets\/[^/]+\.xml$/;
const DRAWING = /^xl\/drawings\/drawing\d*\.xml$/;

const count = (re: RegExp, text: string): number => text.match(re)?.length ?? 0;
/** The sum of `re` over the XML parts whose name matches `names`. */
const inParts = (parts: OoxmlParts, names: RegExp, re: RegExp): number =>
  Object.entries(parts.xml).reduce((n, [name, text]) => (names.test(name) ? n + count(re, text) : n), 0);
const partsNamed = (re: RegExp) => (parts: OoxmlParts): number => parts.names.filter((n) => re.test(n)).length;

/** An XSD boolean attribute written true: `name="1"` or `name="true"`. */
const on = (name: string): string => `\\b${name}\\s*=\\s*["'](?:1|true)["']`;
/** A start tag of an element by local name (any prefix), with its attributes in the group. */
const startTag = (local: string, prefix = '(?:[\\w.-]+:)?'): RegExp => new RegExp(`<${prefix}${local}\\b((?:"[^"]*"|'[^']*'|[^>"'])*)>`, 'g');
/** The count of start tags of an element whose attribute text matches `attrs`. */
const withAttr = (local: string, attrs: RegExp, prefix?: string) => (text: string): number =>
  [...text.matchAll(startTag(local, prefix))].filter((m) => attrs.test(m[1])).length;

const CF_TYPES = new Set([
  'expression', 'cellIs', 'colorScale', 'dataBar', 'iconSet', 'top10', 'uniqueValues', 'duplicateValues', 'containsText', 'notContainsText',
  'beginsWith', 'endsWith', 'containsBlanks', 'notContainsBlanks', 'containsErrors', 'notContainsErrors', 'timePeriod', 'aboveAverage',
]);
const DV_TYPES = new Set(['none', 'whole', 'decimal', 'list', 'date', 'time', 'textLength', 'custom']);

/** Start tags of `local` (main namespace, no prefix) in the sheets whose `attr` is not one of `known`. */
const outsideEnumeration = (parts: OoxmlParts, local: string, attr: string, known: ReadonlySet<string>): number =>
  Object.entries(parts.xml)
    .filter(([name]) => SHEET.test(name))
    .reduce(
      (n, [, text]) =>
        n +
        [...text.matchAll(startTag(local, ''))].filter((m) => {
          const type = new RegExp(`\\b${attr}\\s*=\\s*["']([^"']*)["']`).exec(m[1])?.[1];
          return type !== undefined && !known.has(type);
        }).length,
      0
    );

const MAIN_HEADERS = /<(?:oddHeader|oddFooter|evenHeader|evenFooter|firstHeader|firstFooter)\b[^>]*>[^<]*[^<\s][^<]*</g;
const FILTER_KINDS = /<(?:colorFilter|iconFilter|top10|dynamicFilter)\b/g;
const ENCRYPTED = /E\0n\0c\0r\0y\0p\0t\0e\0d\0P\0a\0c\0k\0a\0g\0e\0/;
const isEncrypted = (parts: OoxmlParts): boolean => ENCRYPTED.test(Buffer.from(parts.raw).toString('latin1'));

/** How many formulas of the sheets of a package pass a test. */
const formulaCount = (test: (text: string, f: ReturnType<typeof sourceFormulas>[number], env: LossEnv) => boolean) => (p: OoxmlParts, env: LossEnv): number =>
  sourceFormulas(p).filter((f) => test(f.text, f, env)).length;

const RICH_RUN = /<(?:[\w.-]+:)?r\b[^>]*>\s*<(?:[\w.-]+:)?rPr\b/;
/** Shared strings, and inline strings of the sheets, with a run that has its own formatting. */
const richTexts = (p: OoxmlParts): number =>
  [...(p.xml['xl/sharedStrings.xml'] ?? '').matchAll(/<(?:[\w.-]+:)?si\b[^>]*?(?:\/>|>([\s\S]*?)<\/(?:[\w.-]+:)?si>)/g)].filter((m) => RICH_RUN.test(m[1] ?? '')).length +
  sheetParts(p).reduce((n, [, xml]) => n + [...xml.matchAll(/<(?:[\w.-]+:)?is\b[^>]*>([\s\S]*?)<\/(?:[\w.-]+:)?is>/g)].filter((m) => RICH_RUN.test(m[1])).length, 0);

const linksOf = (kind: 'encoded' | 'unsafe') => (p: OoxmlParts): number => linkAddresses(p).filter((k) => k === kind).length;

/** Shapes and connectors of the drawings (a text box and a shape a control or an embedded object owns are not shapes here). */
function shapes(p: OoxmlParts): number {
  const owned = new Set<string>();
  for (const [, xml] of sheetParts(p))
    for (const m of xml.matchAll(/<(?:[\w.-]+:)?(?:control|oleObject)\b([^>]*)>/g)) {
      const id = attrOf(m[1], 'shapeId');
      if (id !== undefined) owned.add(id);
    }
  let n = 0;
  for (const [name, xml] of Object.entries(p.xml)) {
    if (!DRAWING.test(name)) continue;
    for (const m of xml.matchAll(/<(?:xdr:)?(sp|cxnSp)\b[^>]*>([\s\S]*?)<\/(?:xdr:)?\1>/g)) {
      const box = isOn(attrOf(/<(?:[\w.-]+:)?cNvSpPr\b([^>]*)>/.exec(m[2])?.[1] ?? '', 'txBox'));
      const id = attrOf(/<(?:[\w.-]+:)?cNvPr\b([^>]*)>/.exec(m[2])?.[1] ?? '', 'id');
      if ((m[1] === 'cxnSp' || !box) && !(id !== undefined && owned.has(id))) n++;
    }
  }
  return n;
}

/** The limit the catalogue gives for the formula of a rule (characters), and the ones for a part and for a package. */
export const SIZE_LIMITS = { ruleFormulaChars: 2048, partBytes: 64 * 1024 * 1024, cellDataBytes: 48 * 1024 * 1024, packageBytes: 100 * 1024 * 1024 };

/** The elements of a sheet with their start tag and content (`<dataValidation ...>...</dataValidation>`, no prefix: the main namespace). */
const rulesOf = (p: OoxmlParts, local: string): Array<{ tag: string; body: string }> =>
  sheetParts(p).flatMap(([, xml]) => [...xml.matchAll(new RegExp(`<${local}\\b([^>]*?)(?:/>|>([\\s\\S]*?)</${local}>)`, 'g'))].map((m) => ({ tag: m[1], body: m[2] ?? '' })));

const validations = (p: OoxmlParts) => rulesOf(p, 'dataValidation').filter((r) => DV_TYPES.has(attrOf(r.tag, 'type') ?? 'none') && (attrOf(r.tag, 'sqref') ?? '').trim() !== '');
const formulasOf = (body: string, tags: readonly string[]): string[] =>
  tags.flatMap((t) => [...body.matchAll(new RegExp(`<${t}>([\\s\\S]*?)</${t}>`, 'g'))].map((m) => unescapeXml(m[1])));
const tooLong = (text: string): boolean => text.length > SIZE_LIMITS.ruleFormulaChars;

/** Conditional format rules by how the catalogue says the editor holds them: kept as written, not applied. */
function keptRules(p: OoxmlParts, env: LossEnv): number {
  let n = sheetParts(p).reduce((k, [, xml]) => k + [...xml.matchAll(/<x14:cfRule\b([^>]*)>/g)].filter((m) => !['dataBar', 'iconSet'].includes(attrOf(m[1], 'type') ?? '')).length, 0);
  for (const block of rulesOf(p, 'conditionalFormatting')) {
    const pivot = isOn(attrOf(block.tag, 'pivot'));
    for (const rule of [...block.body.matchAll(/<cfRule\b([^>]*?)(?:\/>|>([\s\S]*?)<\/cfRule>)/g)]) {
      const type = attrOf(rule[1], 'type') ?? '';
      const body = rule[2] ?? '';
      const formulas = formulasOf(body, ['formula']);
      if (!CF_TYPES.has(type) || formulas.some(tooLong)) continue;
      if (pivot || (type === 'colorScale' && count(/<cfvo\b/g, body) >= 4) || formulas.some((f) => isUncalculable(f, env))) n++;
    }
  }
  return n;
}

/** Data validations whose formula the editor cannot calculate, and the ones with a title or a message over Excel's limits. */
const keptValidations = (p: OoxmlParts, env: LossEnv): number =>
  validations(p).filter((r) => formulasOf(r.body, ['formula1', 'formula2']).some((f) => !tooLong(f) && isUncalculable(f, env))).length;
const cutMessages = (p: OoxmlParts): number =>
  validations(p).filter((r) => ['errorTitle', 'promptTitle'].some((a) => (attrOf(r.tag, a) ?? '').length > 32) || ['error', 'prompt'].some((a) => (attrOf(r.tag, a) ?? '').length > 255)).length;

/** What is over a limit the catalogue gives: the formula of a rule, a part, the package. */
function overLimits(p: OoxmlParts): number {
  const formulas = [...validations(p).flatMap((r) => formulasOf(r.body, ['formula1', 'formula2'])), ...rulesOf(p, 'cfRule').flatMap((r) => formulasOf(r.body, ['formula']))];
  return formulas.filter(tooLong).length + p.oversized.length + (p.kind === 'zip' && p.raw.length > SIZE_LIMITS.packageBytes ? 1 : 0);
}
const bigSheets = (p: OoxmlParts): number => sheetParts(p).filter(([name]) => (p.sizes[name]?.uncompressed ?? 0) > SIZE_LIMITS.cellDataBytes).length;

const claim = (
  id: string,
  construct: string,
  states: readonly LossState[],
  exact: boolean,
  found: LossClaim['found'],
  reportable?: LossClaim['reportable']
): LossClaim => ({ ids: [id], construct, states, exact, found, ...(reportable ? { reportable } : {}) });
/** A claim for an id whose decision the package cannot show: `candidates` of it are all the report may be telling. */
const candidate = (id: string, construct: string, states: readonly LossState[], candidates: LossClaim['found']): LossClaim => ({
  ...claim(id, construct, states, false, () => 0, candidates),
  necessaryOnly: true,
});

export const LOSS_CLAIMS: readonly LossClaim[] = [
  claim('xlsx.package.encrypted', 'a password-protected package (an OLE file holding an EncryptedPackage stream)', ['lost'], true, (p) => (p.kind === 'ole' && isEncrypted(p) ? 1 : 0)),
  claim('xlsx.package.legacyBinary', 'a legacy binary workbook (an OLE file with no EncryptedPackage stream)', ['lost'], true, (p) => (p.kind === 'ole' && !isEncrypted(p) ? 1 : 0)),
  claim('xlsx.macros', 'a macro project (xl/vbaProject.bin)', ['lost'], true, partsNamed(/^xl\/vbaProject\.bin$/)),
  claim('xlsx.externalLinks', 'an external workbook link part', ['kept'], true, partsNamed(/^xl\/externalLinks\/externalLink\d*\.xml$/)),
  claim('xlsx.pivotTables', 'a pivot table part', ['kept'], true, partsNamed(/^xl\/pivotTables\/pivotTable\d*\.xml$/)),
  claim('xlsx.tables', 'a table part', ['kept'], true, partsNamed(/^xl\/tables\/table\d*\.xml$/)),
  claim('xlsx.slicers', 'a slicer part', ['kept'], true, partsNamed(/^xl\/slicers\/slicer\d*\.xml$/)),
  claim('xlsx.charts', 'a chart part', ['kept', 'lost'], true, partsNamed(/^xl\/charts\/chart\d*\.xml$/)),
  // (a picture of a format the editor draws is imported as a picture and is not a loss: the item names the pictures it does not draw)
  claim('xlsx.images', 'an image part in a format a browser cannot draw (EMF, WMF, TIFF)', ['kept', 'lost'], false, partsNamed(/^xl\/media\/[^/]+\.(?:emf|wmf|tiff?)$/i), partsNamed(/^xl\/media\//)),
  claim('xlsx.objects.embeddedObjects', 'an embedded object part (xl/embeddings)', ['kept', 'lost'], true, partsNamed(/^xl\/embeddings\//)),
  claim('xlsx.objects.formControls', 'a form control properties part (xl/ctrlProps)', ['kept', 'lost'], true, partsNamed(/^xl\/ctrlProps\//)),
  claim('xlsx.objects.activeX', 'an ActiveX control part', ['lost'], true, partsNamed(/^xl\/activeX\/activeX\d*\.xml$/)),
  claim('xlsx.comments.threaded', 'a threaded comments part', ['kept'], true, partsNamed(/^xl\/threadedComments\/[^/]+\.xml$/)),
  claim('xlsx.workbook.externalData', 'a data connection or a query table part', ['lost'], true, partsNamed(/^xl\/(?:connections\.xml|queryTables\/[^/]+\.xml)$/)),
  claim('xlsx.sheetProtection', 'a protected sheet (sheetProtection sheet="1")', ['kept'], true, (p) =>
    inParts(p, SHEET, /<sheetProtection\b[^>]*?\bsheet\s*=\s*["'](?:1|true)["']/g)
  ),
  claim('xlsx.workbookProtection', 'workbook protection (lockStructure or lockWindows)', ['kept'], true, (p) =>
    withAttr('workbookProtection', new RegExp(`${on('lockStructure')}|${on('lockWindows')}`))(p.xml['xl/workbook.xml'] ?? '')
  ),
  claim('xlsx.sparklines', 'a sparkline group', ['kept'], true, (p) => inParts(p, SHEET, /<(?:[\w.-]+:)?sparklineGroup\b/g)),
  claim('xlsx.outline', 'a grouped row or column (outlineLevel above 0)', ['approximated'], true, (p) =>
    inParts(p, SHEET, /<(?:row|col)\b[^>]*?\boutlineLevel\s*=\s*["'][1-9]\d*["']/g)
  ),
  claim('xlsx.sheet.rtl', 'a right-to-left sheet view', ['approximated'], true, (p) => inParts(p, SHEET, new RegExp(`<sheetView\\b[^>]*?${on('rightToLeft')}`, 'g'))),
  claim('xlsx.sheet.customViews', 'a custom sheet or workbook view', ['kept'], true, (p) =>
    inParts(p, SHEET, /<customSheetView\b/g) + count(/<customWorkbookView\b/g, p.xml['xl/workbook.xml'] ?? '')
  ),
  claim('xlsx.print.breaks', 'a manual page break', ['kept'], true, (p) => inParts(p, SHEET, /<brk\b/g)),
  claim('xlsx.print.headersFooters', 'a sheet header or footer with text', ['kept'], true, (p) => (inParts(p, SHEET, MAIN_HEADERS) > 0 ? 1 : 0)),
  // (the item is told too for a paper size, a scale, print options or margins that differ from the model's defaults: the candidate is any of the elements that hold them)
  claim('xlsx.print.setup', 'a landscape or fit-to-page print setup', ['kept'], false, (p) =>
    inParts(p, SHEET, /<pageSetup\b[^>]*?\borientation\s*=\s*["']landscape["']/g) + inParts(p, SHEET, new RegExp(`<pageSetUpPr\\b[^>]*?${on('fitToPage')}`, 'g')),
    (p) => inParts(p, SHEET, /<(?:pageSetup|pageMargins|printOptions)\b/g)
  ),
  claim('xlsx.dv.crossSheet', 'a data validation in the Excel 2010 form (x14)', ['kept'], true, (p) => inParts(p, SHEET, /<x14:dataValidation\b/g)),
  claim('xlsx.cf.dataBarExt', 'a data bar with Excel 2010 extensions (x14)', ['approximated'], false, (p) => inParts(p, SHEET, /<x14:dataBar\b/g)),
  claim('xlsx.cf.iconSetExt', 'an icon set with Excel 2010 extensions (x14)', ['approximated'], false, (p) => inParts(p, SHEET, /<x14:iconSet\b/g)),
  claim('xlsx.cf.unsupported', 'a conditional format rule of a type the file format does not define', ['lost'], false, (p) => outsideEnumeration(p, 'cfRule', 'type', CF_TYPES)),
  claim('xlsx.dv.unsupported', 'a data validation of a type the file format does not define', ['lost'], false, (p) => outsideEnumeration(p, 'dataValidation', 'type', DV_TYPES)),
  claim('xlsx.links.internal', 'an internal hyperlink (a location with no relationship)', ['kept'], false, (p) =>
    Object.entries(p.xml)
      .filter(([name]) => SHEET.test(name))
      .reduce((n, [, text]) => n + [...text.matchAll(startTag('hyperlink', ''))].filter((m) => /\blocation\s*=/.test(m[1]) && !/\br:id\s*=/.test(m[1])).length, 0)
  ),
  claim('xlsx.autoFilter', 'a filter by colour, icon, top 10 or date rule', ['approximated'], false, (p) => inParts(p, SHEET, FILTER_KINDS)),
  claim('xlsx.objects.textBoxes', 'a text box in a drawing (txBox="1")', ['kept'], false, (p) =>
    inParts(p, DRAWING, new RegExp(`<(?:[\\w.-]+:)?cNvSpPr\\b[^>]*?${on('txBox')}`, 'g'))
  ),
  claim('xlsx.workbook.calcSettings', 'a non-default calculation setting (manual mode, iteration, precision as displayed, R1C1)', ['approximated'], false, (p) =>
    withAttr('calcPr', /\bcalcMode\s*=\s*["']manual["']|\biterate\s*=\s*["'](?:1|true)["']|\bfullPrecision\s*=\s*["'](?:0|false)["']|\brefMode\s*=\s*["']R1C1["']/)(p.xml['xl/workbook.xml'] ?? '')
  ),
  claim('xlsx.formulas.array', 'an array formula (t="array" with no cell metadata)', ['kept'], true, formulaCount((_t, f) => f.type === 'array' && !f.hasMetadata)),
  claim('xlsx.formulas.dynamicArray', 'a dynamic-array formula (t="array" on a cell with metadata)', ['approximated'], true, formulaCount((_t, f) => f.type === 'array' && f.hasMetadata)),
  claim('xlsx.formulas.externalRef', 'a formula that reads another workbook ([1]Sheet!A1)', ['kept'], true, formulaCount((t) => hasExternalReference(t))),
  claim('xlsx.formulas.structuredRefs', 'a formula that reads a table by name or with [#This Row] or [@Col]', ['kept'], false, formulaCount((t) => hasTableReference(t)), formulaCount((t) => t.includes('['))),
  claim('xlsx.formulas.volatile', 'a formula that calls NOW, TODAY, RAND, RANDBETWEEN, RANDARRAY, OFFSET, INDIRECT or INFO', ['approximated'], true, formulaCount((t) => functionsOf(t).some((fn) => VOLATILE.has(fn)))),
  claim('xlsx.formulas.unsupported', 'a formula that calls a function the editor does not have (its function catalogue)', ['kept'], true, formulaCount((t, _f, env) => functionsOf(t).some((fn) => !env.functions.has(fn)))),
  claim('xlsx.formulas.cachedOnly', 'a formula the editor cannot calculate (an unknown function, a table reference, another workbook)', ['kept'], false, formulaCount((t, _f, env) => isUncalculable(t, env)), formulaCount(() => true)),
  claim('xlsx.richText', 'a string with a run that has its own formatting (shared or inline)', ['approximated'], true, richTexts),
  claim('xlsx.links.unsafeScheme', 'a hyperlink whose address is not http, https, mailto or tel as written (script, file, data, relative, blanks, hidden characters)', ['approximated'], true, linksOf('unsafe')),
  claim('xlsx.links.addressEncoded', 'a mailto or tel hyperlink with a plain space in the address', ['approximated'], true, linksOf('encoded')),
  claim('xlsx.objects.shapes', 'a shape or connector in a drawing (not a text box, not one a control or an embedded object owns)', ['kept'], true, shapes),
  claim('xlsx.conditionalFormatting', 'a conditional format rule kept as written: a colour scale of four stops or more, a rule over a pivot table, a formula the editor cannot calculate, an Excel 2010 rule that is not a data bar or an icon set', ['kept'], false, keptRules, (p) => sheetParts(p).reduce((n, [, xml]) => n + count(/<(?:x14:)?cfRule\b/g, xml), 0)),
  claim('xlsx.dataValidation', 'a data validation whose formula the editor cannot calculate (an unknown function, a table, another workbook)', ['kept'], false, keptValidations, (p) => rulesOf(p, 'dataValidation').length),
  claim('xlsx.dv.messageCut', 'a data validation with a title over 32 characters or a message over 255', ['approximated'], false, cutMessages, (p) => rulesOf(p, 'dataValidation').length),
  claim('xlsx.definedNames', 'a defined name the editor leaves out (not a valid name, a repeat, no definition, a scope that is no sheet) or keeps as text (a definition it cannot calculate)', ['lost', 'approximated'], false, (p, env) => {
    const n = problemNames(p, env);
    return n.leftOut + n.textOnly;
  }, (p) => count(/<(?:[\w.-]+:)?definedName\b(?![^>]*\bname\s*=\s*["']_xlnm\.)/g, p.xml['xl/workbook.xml'] ?? '')),
  claim('xlsx.styles.patternFill', 'a cell format in use with a pattern fill (any pattern but none and solid)', ['approximated'], true, (p) => styleCounts(p).patternFill),
  claim('xlsx.styles.gradientFill', 'a cell format in use with a gradient fill', ['approximated'], true, (p) => styleCounts(p).gradientFill),
  claim('xlsx.styles.diagonalBorder', 'a cell format in use with a diagonal border', ['lost'], true, (p) => styleCounts(p).diagonalBorder),
  claim('xlsx.styles.borderStyles', 'a cell format in use with a hair or slantDashDot border', ['approximated'], true, (p) => styleCounts(p).approximateBorder),
  claim('xlsx.styles.shrinkToFit', 'a cell format in use that shrinks the text to fit', ['approximated'], true, (p) => styleCounts(p).shrinkToFit),
  claim('xlsx.styles.namedStyles', 'a cell format in use that is made from a named style other than Normal', ['approximated'], true, (p) => styleCounts(p).namedStyles),
  claim('xlsx.package.sizeLimit', 'a rule formula over 2,048 characters, a part over 64 MiB, a package over 100 MiB', ['lost'], false, overLimits, (p) => overLimits(p) + bigSheets(p)),
  candidate('xlsx.images.svgOverBudget', 'an SVG image part (the paint budget decides which are drawn)', ['kept'], partsNamed(/^xl\/media\/[^/]+\.svg$/i)),
  candidate('xlsx.charts.overBudget', 'a chart part (the drawing budget decides which are drawn)', ['kept'], partsNamed(/^xl\/charts\/chart\d*\.xml$/)),
];

/**
 * The claims for the loss ids that the import report has and the inspect report does not (`importFromXlsx` returns the detector's items and adds what only the
 * import knows: a file with every sheet hidden, kept content left out, ranges and anchors that stay, what a limit cut). Each reads the package with rules of
 * its own (`source-facts.ts`: the relationships between the parts, the sheets of the workbook, the formulas), never the importer.
 */
export const IMPORT_CLAIMS: readonly LossClaim[] = [
  claim('xlsx.hiddenSheets', 'a workbook in which every worksheet is hidden (or the only visible sheets are chart sheets)', ['approximated'], true, (p) => (noVisibleWorksheet(p) ? 1 : 0)),
  claim(
    'xlsx.package.invalidParts',
    'kept content that is not valid: a part no relationship names, a relationship to a part the package lacks, a drawing two parts claim, a kept part that is not well-formed, an unsafe address of a drawing, a table with a query table or a control that is ActiveX',
    ['lost'],
    false,
    invalidParts,
    (p) => invalidParts(p) + invalidCandidates(p)
  ),
  claim('xlsx.package.keptAnchor', 'a form control or an embedded object (its anchor stays where the file put it)', ['kept'], false, controlAnchors, keptContent),
  // (the formula of a rule over 2,048 characters, a part or a package over its limit, and a formula over 8,192 characters the importer keeps as its value)
  claim('xlsx.package.sizeLimit', 'a rule formula over 2,048 characters, a formula over 8,192, a part over 64 MiB, a package over 100 MiB', ['lost', 'approximated'], false, (p) => overLimits(p) + longFormulas(p), (p) => overLimits(p) + longFormulas(p) + bigSheets(p)),
];

/** The claims read against the import report: those of the inspect report, but for the size limit (the import tells more of it), and the ones made for the import. */
export const IMPORT_CHECKED: readonly LossClaim[] = [...LOSS_CLAIMS.filter((c) => !IMPORT_CLAIMS.some((i) => i.ids[0] === c.ids[0])), ...IMPORT_CLAIMS];

export interface LossFinding {
  /** The construct as the page names it. */
  construct: string;
  /** The loss id looked up. */
  id: string;
  /** `absent`: the construct is in the file and the report has no item for it; `state`: the item is there but does not start with an expected state word; `phantom`: the report has the item and the file has no such construct. */
  problem: 'absent' | 'state' | 'phantom';
  /** The state word found (`state`), or what the claim expected. */
  detail: string;
}

export interface LossCheck {
  /** Constructs of the claims found in the package (a construct counts once per claim, however many times it occurs). */
  checked: number;
  /** Of them, in the report with a state word the catalogue gives it. */
  reported: number;
  /** The ids of the report items that were read against a candidate in the package and not against the construct (an item of a claim that found none, with a candidate behind it). */
  candidateOnly: string[];
  /** Findings: constructs missing from the report, in it with the wrong state, and items of the report with no construct behind them. */
  findings: LossFinding[];
}

/** The state word an item starts with: `kept: stored ...` gives `kept`; `undefined` when it starts with none of the three. */
export const stateOf = (item: LossItem): LossState | undefined => /^(lost|kept|approximated)\b/.exec(item.effect)?.[1] as LossState | undefined;

/**
 * The claims against one report of one file: its package parts and a loss report. `reads` are the claims whose construct is looked up in the report
 * whether or not it has an item (a construct with no item is a finding); for any other claim an item that is there is read (its state, its construct)
 * and one that is not is not asked for.
 */
export function lossCheck(parts: OoxmlParts, report: readonly LossItem[], env: LossEnv, claims: readonly LossClaim[] = LOSS_CLAIMS, reads: readonly LossClaim[] = claims): LossCheck {
  const result: LossCheck = { checked: 0, reported: 0, candidateOnly: [], findings: [] };
  for (const c of claims) {
    const items = report.filter((i) => c.ids.includes(i.id));
    const present = c.found(parts, env) > 0;
    if (present && (items.length > 0 || reads.includes(c))) {
      result.checked++;
      const item = items[0];
      const state = item && stateOf(item);
      if (!item) result.findings.push({ construct: c.construct, id: c.ids[0], problem: 'absent', detail: c.states.join(' or ') });
      else if (state === undefined || !c.states.includes(state)) result.findings.push({ construct: c.construct, id: item.id, problem: 'state', detail: `${state ?? 'no state word'} (expected ${c.states.join(' or ')})` });
      else result.reported++;
    } else if (!present && items.length > 0) {
      if ((c.reportable ?? (c.exact ? c.found : () => 1))(parts, env) === 0) result.findings.push({ construct: c.construct, id: items[0].id, problem: 'phantom', detail: 'the package has no such construct' });
      else result.candidateOnly.push(items[0].id);
    }
  }
  return result;
}

/** Both reports of one file against the claims: the inspect report (every claim, both ways) and the import report (the claims made for it both ways, the others for the items it has). */
export const lossChecks = (parts: OoxmlParts, inspect: readonly LossItem[], imported: readonly LossItem[], env: LossEnv) => ({
  inspect: lossCheck(parts, inspect, env),
  import: lossCheck(parts, imported, env, IMPORT_CHECKED, IMPORT_CLAIMS),
});

/** The kind of evidence that covers a loss id: a claim that reads its construct from the package, or a unit test that exercises it end to end (`LOSS_TESTS`). */
export type Evidence = 'claim' | 'test';

/** The ids whose claim reads the construct itself (not only a candidate of it). */
export const CLAIMED_IDS: readonly string[] = [...new Set([...LOSS_CLAIMS, ...IMPORT_CLAIMS].filter((c) => c.necessaryOnly !== true).flatMap((c) => c.ids))];
/** The ids whose construct is also looked up in the import report. */
export const IMPORT_CLAIMED_IDS: readonly string[] = IMPORT_CLAIMS.flatMap((c) => c.ids);

/**
 * The loss ids whose decision is a cost model and not a construct of the file (what an SVG or a chart costs to paint, against a budget calibrated on
 * the browsers): the package shows only that a candidate is there, so the decision is covered by the unit tests named here, which build a small package
 * and read the report. The scoreboard looks each one up in its file (`citedTests`), so that a test that is renamed or deleted leaves its id uncovered.
 */
export const LOSS_TESTS: ReadonlyArray<{ id: string; file: string; test: string }> = [
  { id: 'xlsx.images.svgOverBudget', file: 'packages/io/src/xlsx/loss.test.ts', test: 'tells an SVG over the paint budget at the extent the file gives it once for its part, as xlsx.images.svgOverBudget, kept, and counts it as a picture that is not drawn (a small one, a hidden one and a part used twice are not told twice)' },
  { id: 'xlsx.charts.overBudget', file: 'packages/io/src/xlsx/loss.test.ts', test: 'tells a chart that the editor would draw read only but whose drawing is over the paint budget at the extent the file gives it, once for its part, as xlsx.charts.overBudget, kept (a small chart, a hidden one, a chart the editor does not draw at all and a part used twice are not told twice)' },
];

/** The index after the comment or string literal that starts at `from`; `undefined` when what starts there is neither. */
function skipped(source: string, from: number): number | undefined {
  const two = source.slice(from, from + 2);
  if (two === '//') return source.indexOf('\n', from) < 0 ? source.length : source.indexOf('\n', from);
  if (two === '/*') return source.indexOf('*/', from + 2) < 0 ? source.length : source.indexOf('*/', from + 2) + 2;
  if (!/['"`]/.test(source[from])) return undefined;
  for (let i = from + 1; i < source.length; i++) {
    if (source[i] === '\\') i++;
    else if (source[i] === source[from]) return i + 1;
    // the code of a `${}` in a template can hold strings and templates of its own
    else if (source[from] === '`' && source.slice(i, i + 2) === '${') i = codeEnd(source, i + 2) - 1;
  }
  return source.length;
}

/** The index after the `}` that closes a `${` whose code starts at `from`. */
function codeEnd(source: string, from: number): number {
  for (let i = from, depth = 0; i < source.length; ) {
    const next = skipped(source, i);
    if (next !== undefined) i = next;
    else if (source[i] === '}' && depth === 0) return i + 1;
    else {
      depth += source[i] === '{' ? 1 : source[i] === '}' ? -1 : 0;
      i++;
    }
  }
  return source.length;
}

/** A wrapper that does not run what is in it: a skipped, todo or conditional `describe`/`it`/`test`, an `xdescribe`/`xit`/`xtest`, an `if (…)` whose condition is not the literal `true` or `1` earlier in the statement (whatever form the callback takes), an `else`. */
const DISABLED = /\b(?:(?:describe|context|suite|it|test)\.(?:skip|todo|skipIf|runIf)|x(?:describe|context|it|test))\b|\bif\s*\((?!\s*(?:true|1)\s*\))|\belse\s*$/;

/**
 * Whether a test file has a test whose title is exactly `title`: a call of `it` or `test` (not `it.skip`, `it.todo`, `xit` or a method of another name) in the code, with a
 * string literal for its first argument. Comments and the text of string literals are skipped as the file is read, so a title in a comment, in a string or in the body
 * of another test is not a test; a title that only starts with `title` is not it either. A test inside a wrapper that does not run it is not found either: the text
 * before each `{` and before the call (back to the last `;`, `{` or `}`) is read for `describe.skip`, `.todo`, `.skipIf`, `.runIf`, `xdescribe`, an `if` whose condition is not
 * literally `true` or `1` (so `if (false)` and `if (0)`, and also `if (flag)`, which cannot be decided here) and an `else`. The limits of a lexical reading: a wrapper under another name (`const d = describe.skip; d(...)`) is not seen and its tests read as live, and a condition that is computed elsewhere is not evaluated (`if (flag)` is read as disabled whatever `flag` is); a quote inside a regular expression literal is read as the start of a string.
 * Forms it does not detect, and whose tests read as live: `describe.concurrent.skip`, `describe.sequential.skip`, `describe.each(…).skip` and `describe?.skip`; bracket access (`describe['skip']`) and a space before the dot (`describe .skip`); `while (false)`, `for (;false;)`, `false && it(…)` and a ternary statement; an early `return;`; a wrapper function that is never called; an aliased wrapper. These are limits and are not chased in code. The two tests cited in `LOSS_TESTS` are live today because CI runs them; the scoreboard cannot prove that they ran.
 */
export function hasTest(source: string, title: string): boolean {
  const open: boolean[] = [];
  let off = 0;
  let statement = 0;
  for (let i = 0; i < source.length; ) {
    const next = skipped(source, i);
    const call = next === undefined ? /^(?:it|test)\(\s*(?=['"`])/.exec(source.slice(i, i + 40)) : null;
    if (next !== undefined) i = next;
    else if (source[i] === '{') {
      open.push(DISABLED.test(source.slice(statement, i)));
      off += open[open.length - 1] ? 1 : 0;
      statement = ++i;
    } else if (source[i] === '}') {
      off -= open.pop() ? 1 : 0;
      statement = ++i;
    } else if (source[i] === ';') statement = ++i;
    else if (call !== null && !/[\w$.]/.test(source[i - 1] ?? ' ')) {
      const start = i + call[0].length;
      const end = skipped(source, start) as number;
      if (source.slice(start + 1, end - 1) === title && source[end - 1] === source[start] && off === 0 && !DISABLED.test(source.slice(statement, i))) return true;
      i = end;
    } else i++;
  }
  return false;
}

/** The cited tests with whether each is found in its file (`read` gives the text of a file of the repository, `undefined` when it is not there). */
export function citedTests(read: (file: string) => string | undefined, tests: typeof LOSS_TESTS = LOSS_TESTS): Array<{ id: string; file: string; test: string; found: boolean }> {
  return tests.map((t) => ({ ...t, found: hasTest(read(t.file) ?? '', t.test) }));
}
