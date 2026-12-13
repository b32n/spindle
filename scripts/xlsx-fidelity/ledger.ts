/**
 * The package ledger: every part of an input package gets exactly one status.
 *
 *   mapped       the part's content flows into the sheets-core model (or it is package plumbing that an export
 *                rebuilds). A mapped part can still carry features the model lacks; those are reported through
 *                loss ids, not through the ledger.
 *   opaque       the part is kept byte-for-byte and written back on export (S15): the workbook's graph of kept parts names it
 *                (`isOpaque`), and it wins over every rule below.
 *   dropped      the part is not imported and the loss report says so: a loss id covers it (`loss` lists the ids).
 *   refused      the package is refused on import by design (the manifest expects the import error): nothing was read, so its parts
 *                are counted apart from `unaccounted` and reported on their own line. Only a file whose manifest entry expects the error.
 *   unaccounted  nothing accounts for the part: it is not read and no reported loss covers it. The count is
 *                recorded as is (plan row L8 wants 0). A part no rule knows is covered by the detector's
 *                catch-all `xlsx.package.unaccountedParts`, so it is `dropped` rather than silent.
 *
 * Rules are the first-match table below, keyed by part name. A `dropped` rule only holds when the file's loss
 * report really contains one of the rule's loss ids; otherwise the part is `unaccounted`. If the import threw,
 * nothing reached the model, so `mapped` parts become `refused` (the manifest expects the error) or `unaccounted` (dropped parts keep their status:
 * the loss report is produced independently of the import).
 */
import { relationshipTargets, type OoxmlParts } from '../fidelity-core/ooxml-package';
import type { LedgerTotals } from '../fidelity-core/types';

export type PartStatus = 'mapped' | 'opaque' | 'dropped' | 'refused' | 'unaccounted';

export interface LedgerRule {
  /** Stable name of the rule, recorded next to each part so a golden diff says why a status changed. */
  id: string;
  match: RegExp;
  /**
   * `mapped`; or the loss ids that would cover the part if reported (the first one present wins).
   */
  outcome: 'mapped' | { dropped: string[] };
}

const CATCH_ALL = 'xlsx.package.unaccountedParts';

export const LEDGER_RULES: readonly LedgerRule[] = [
  { id: 'package.contentTypes', match: /^\[Content_Types\]\.xml$/i, outcome: 'mapped' },
  { id: 'package.relationships', match: /\.rels$/i, outcome: 'mapped' },
  // The writer rebuilds document properties and the calculation chain is a cache: nothing to carry over.
  { id: 'docProps', match: /^docProps\//, outcome: 'mapped' },
  { id: 'calcChain', match: /^xl\/calcChain\.xml$/, outcome: 'mapped' },
  { id: 'workbook', match: /^xl\/workbook\.xml$/, outcome: 'mapped' },
  { id: 'worksheet', match: /^xl\/worksheets\/[^/]+\.xml$/, outcome: 'mapped' },
  { id: 'sharedStrings', match: /^xl\/sharedStrings\.xml$/, outcome: 'mapped' },
  { id: 'styles', match: /^xl\/styles\.xml$/, outcome: 'mapped' },
  // theme colours are resolved into the cell styles on import (S2b)
  { id: 'theme', match: /^xl\/theme\//, outcome: 'mapped' },
  {
    id: 'printerSettings',
    match: /^xl\/printerSettings\//,
    outcome: { dropped: ['xlsx.print.setup'] },
  },
  {
    id: 'metadata',
    match: /^xl\/metadata\.xml$/,
    outcome: { dropped: ['xlsx.formulas.dynamicArray'] },
  },
  { id: 'chartsheet', match: /^xl\/chartsheets\//, outcome: { dropped: ['xlsx.charts'] } },
  {
    id: 'vmlDrawing',
    match: /^xl\/drawings\/[^/]*\.vml$/,
    // the VML of a sheet's notes is read as notes (S9: the cell is the note's `ref`) and written again; any other legacy drawing holds form controls or
    // OLE objects and is kept as written (S15) or dropped with them
    outcome: { dropped: ['xlsx.objects.formControls', 'xlsx.images'] },
  },
  {
    id: 'drawing',
    match: /^xl\/drawings\//,
    outcome: {
      dropped: [
        'xlsx.images',
        'xlsx.charts',
        'xlsx.objects.shapes',
        'xlsx.objects.textBoxes',
        'xlsx.objects.formControls',
        'xlsx.objects.embeddedObjects',
      ],
    },
  },
  {
    id: 'media',
    match: /^xl\/media\//,
    outcome: { dropped: ['xlsx.images', 'xlsx.objects.cellImages'] },
  },
  { id: 'chart', match: /^xl\/charts\//, outcome: { dropped: ['xlsx.charts'] } },
  // notes, threaded comments and their persons are read into the comment threads (S9); what threaded comments lose on export is `xlsx.comments.threaded`
  {
    id: 'comments',
    match: /^xl\/(comments[^/]*\.xml|comments\/|threadedComments\/|persons\/)/,
    outcome: 'mapped',
  },
  { id: 'table', match: /^xl\/tables\//, outcome: { dropped: ['xlsx.tables'] } },
  {
    id: 'pivot',
    match: /^xl\/(pivotTables|pivotCache)\//,
    outcome: { dropped: ['xlsx.pivotTables'] },
  },
  { id: 'slicer', match: /^xl\/(slicers|slicerCaches)\//, outcome: { dropped: ['xlsx.slicers'] } },
  {
    id: 'externalLink',
    match: /^xl\/externalLinks\//,
    outcome: { dropped: ['xlsx.externalLinks'] },
  },
  // ActiveX controls are components that run code: never kept, and reported as lost under their own id
  { id: 'activeX', match: /^xl\/activeX\//, outcome: { dropped: ['xlsx.objects.activeX'] } },
  {
    id: 'controls',
    match: /^xl\/ctrlProps\//,
    outcome: { dropped: ['xlsx.objects.formControls'] },
  },
  {
    id: 'embedding',
    match: /^xl\/embeddings\//,
    outcome: { dropped: ['xlsx.objects.embeddedObjects'] },
  },
  {
    id: 'richData',
    match: /^xl\/(richData\/|cellimages\.xml$)/,
    outcome: {
      dropped: ['xlsx.workbook.richData', 'xlsx.objects.cellImages', 'xlsx.images'],
    },
  },
  {
    id: 'externalData',
    match: /^xl\/(connections\.xml$|queryTables\/|model\/)/,
    outcome: { dropped: ['xlsx.workbook.externalData'] },
  },
  {
    id: 'macro',
    match: /^xl\/vbaProject\.bin$|^xl\/vbaProjectSignature\.bin$/,
    outcome: { dropped: ['xlsx.macros'] },
  },
  {
    id: 'customXml',
    match: /^customXml\//,
    outcome: { dropped: ['xlsx.package.invalidParts'] },
  },
  // Any other part: covered only by the detector's catch-all report (`full` detail), which names it.
  {
    id: 'unknownPart',
    match: /./,
    outcome: { dropped: ['xlsx.package.unaccountedParts'] },
  },
];

export interface LedgerPart {
  name: string;
  status: PartStatus;
  /** The rule that decided, or `none` when no rule matched. */
  rule: string;
  /** For `dropped`: the loss ids that cover the part. */
  loss?: string[];
}

export interface LedgerSnapshot {
  /** `zip` = readable package, `ole` = OLE compound file (encrypted or legacy binary), `unreadable` = neither. */
  package: OoxmlParts['kind'];
  importError: boolean;
  totals: LedgerTotals;
  parts: LedgerPart[];
}

export interface LedgerInput {
  parts: Pick<OoxmlParts, 'kind' | 'names'>;
  /** Ids of the loss items reported for the file. */
  lossIds: string[];
  importFailed: boolean;
  /** The manifest expects the import to fail (`expectImportError`): the parts of that package are `refused` rather than `unaccounted`. A file that fails without being expected to keeps `unaccounted`. */
  refusedByDesign?: boolean;
  /** Part names kept in the workbook's graph of opaque parts. */
  isOpaque?: (name: string) => boolean;
  /** Notes and threaded comment parts that no sheet's relationships name: the importer never reads them (see `unreferencedComments`). */
  unreferenced?: ReadonlySet<string>;
  /** The VML drawings of sheets that have notes (see `notesDrawings`): the notes' own, which the importer reads as notes and the export writes again. */
  notesDrawings?: ReadonlySet<string>;
}

/** The status of a part that would be `mapped` when the import threw: nothing reached the model, so it is `refused` when the manifest expects the refusal, `unaccounted` when it does not. */
function readStatus(input: Pick<LedgerInput, 'importFailed' | 'refusedByDesign'>): PartStatus {
  if (!input.importFailed) return 'mapped';
  return input.refusedByDesign === true ? 'refused' : 'unaccounted';
}

export function classifyPart(
  name: string,
  input: Pick<LedgerInput, 'lossIds' | 'importFailed' | 'refusedByDesign' | 'isOpaque' | 'unreferenced' | 'notesDrawings'>
): LedgerPart {
  if (input.isOpaque?.(name)) return { name, status: 'opaque', rule: 'opaque' };
  const rule = LEDGER_RULES.find((r) => r.match.test(name));
  if (!rule) return { name, status: 'unaccounted', rule: 'none' };
  // a comments part nothing refers to is never read: it is covered only by the detector's catch-all report, like a part no rule knows
  if (rule.id === 'comments' && input.unreferenced?.has(name)) {
    return input.lossIds.includes(CATCH_ALL)
      ? { name, status: 'dropped', rule: rule.id, loss: [CATCH_ALL] }
      : { name, status: 'unaccounted', rule: rule.id };
  }
  if (rule.id === 'vmlDrawing' && input.notesDrawings?.has(name)) return { name, status: readStatus(input), rule: rule.id };
  if (rule.outcome === 'mapped')
    return { name, status: readStatus(input), rule: rule.id };
  const covering = rule.outcome.dropped.filter((id) => input.lossIds.includes(id));
  if (covering.length === 0) return { name, status: 'unaccounted', rule: rule.id };
  return { name, status: 'dropped', rule: rule.id, loss: [covering[0]] };
}

/** The notes and threaded comment parts of a package that no worksheet's relationships point at. */
export function unreferencedComments(parts: Pick<OoxmlParts, 'names' | 'xml'>): Set<string> {
  const named = new Set<string>();
  for (const name of parts.names) {
    if (!/^xl\/worksheets\/_rels\/[^/]+\.rels$/.test(name)) continue;
    for (const { target } of relationshipTargets(name, parts.xml[name] ?? '')) if (target !== null) named.add(target);
  }
  return new Set(parts.names.filter((n) => /^xl\/(?:comments[^/]*\.xml|comments\/|threadedComments\/)/.test(n) && !named.has(n)));
}

/** The legacy VML drawings that the relationships of a worksheet that also has notes or threaded comments name: the notes' own. */
export function notesDrawings(parts: Pick<OoxmlParts, 'names' | 'xml'>): Set<string> {
  const found = new Set<string>();
  for (const name of parts.names) {
    if (!/^xl\/worksheets\/_rels\/[^/]+\.rels$/.test(name)) continue;
    const xml = parts.xml[name] ?? '';
    // (the targets and the type attributes of the `<Relationship>` elements, in the same order)
    const targets = relationshipTargets(name, xml);
    const types = [...xml.matchAll(/<Relationship\b[^>]*>/g)].map((m) => /\bType="[^"]*\/([^"/]*)"/.exec(m[0])?.[1] ?? '');
    if (!types.some((t) => t === 'comments' || t === 'threadedComment')) continue;
    targets.forEach(({ target }, i) => {
      if (types[i] === 'vmlDrawing' && target !== null) found.add(target);
    });
  }
  return found;
}

export function buildLedger(input: LedgerInput): LedgerSnapshot {
  const parts = [...input.parts.names].sort().map((n) => classifyPart(n, input));
  const count = (s: PartStatus) => parts.filter((p) => p.status === s).length;
  const refused = count('refused');
  return {
    package: input.parts.kind,
    importError: input.importFailed,
    totals: {
      mapped: count('mapped'),
      opaque: count('opaque'),
      dropped: count('dropped'),
      unaccounted: count('unaccounted'),
      // only when there is one: the goldens of the files that import carry no `refused` key
      ...(refused > 0 ? { refused } : {}),
      total: parts.length,
    },
    parts,
  };
}
