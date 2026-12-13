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
 * Scope: only the constructs that have a claim below are checked. The rest of the catalogue is not: the ids whose state depends on
 * what the editor's engine can evaluate (conditional-format and data-validation rules kept as written, formulas the engine lacks,
 * number formats it cannot show, styles in use) cannot be found from the package without repeating the importer's own decisions,
 * so no claim is made for them. A rule here is deliberately the narrow reading (a construct that is certainly there); a construct
 * the rule does not see is not checked, which can only make the check smaller, never louder.
 */
import type { OoxmlParts } from '../fidelity-core/ooxml-package';
import type { LossItem } from '../fidelity-core/types';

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
  found(parts: OoxmlParts): number;
  /** How many of what the report may tell this id for the package holds (all of them for an `exact` claim): an item with none of it is a finding. */
  reportable?(parts: OoxmlParts): number;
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

const claim = (
  id: string,
  construct: string,
  states: readonly LossState[],
  exact: boolean,
  found: LossClaim['found'],
  reportable?: LossClaim['reportable']
): LossClaim => ({ ids: [id], construct, states, exact, found, ...(reportable ? { reportable } : {}) });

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
  claim('xlsx.print.setup', 'a landscape or fit-to-page print setup', ['kept'], false, (p) =>
    inParts(p, SHEET, /<pageSetup\b[^>]*?\borientation\s*=\s*["']landscape["']/g) + inParts(p, SHEET, new RegExp(`<pageSetUpPr\\b[^>]*?${on('fitToPage')}`, 'g'))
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
];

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
  /** Findings: constructs missing from the report, in it with the wrong state, and items of the report with no construct behind them. */
  findings: LossFinding[];
}

/** The state word an item starts with: `kept: stored ...` gives `kept`; `undefined` when it starts with none of the three. */
export const stateOf = (item: LossItem): LossState | undefined => /^(lost|kept|approximated)\b/.exec(item.effect)?.[1] as LossState | undefined;

/** The claims against one file: its package parts and its loss report. */
export function lossCheck(parts: OoxmlParts, report: readonly LossItem[], claims: readonly LossClaim[] = LOSS_CLAIMS): LossCheck {
  const result: LossCheck = { checked: 0, reported: 0, findings: [] };
  for (const c of claims) {
    const items = report.filter((i) => c.ids.includes(i.id));
    if (c.found(parts) > 0) {
      result.checked++;
      const item = items[0];
      const state = item && stateOf(item);
      if (!item) result.findings.push({ construct: c.construct, id: c.ids[0], problem: 'absent', detail: c.states.join(' or ') });
      else if (state === undefined || !c.states.includes(state)) result.findings.push({ construct: c.construct, id: item.id, problem: 'state', detail: `${state ?? 'no state word'} (expected ${c.states.join(' or ')})` });
      else result.reported++;
    } else if ((c.reportable ?? (c.exact ? c.found : () => 1))(parts) === 0 && items.length > 0) result.findings.push({ construct: c.construct, id: items[0].id, problem: 'phantom', detail: 'the package has no such construct' });
  }
  return result;
}
