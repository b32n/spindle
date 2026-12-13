/**
 * The package ledger: every part of an input package gets exactly one status.
 *
 *   mapped       the part's content will flow into the slides-core model (or it is package plumbing that an export
 *                rebuilds). A mapped part can still carry features the model lacks; those are reported through
 *                loss ids, not through the ledger. The reader (K9) maps the package plumbing, the presentation, the theme and
 *                the slide, layout and master parts it reads; what it reads from a slide or a layout grows over the K9
 *                PRs (the slide list and theme first, layouts and slide content next), so `mapped` says "this kind of
 *                part is read", not "everything in it is carried": the loss ids say what is not.
 *   opaque       the part is kept byte-for-byte in the opaque part store and written back on export (plan K11: the parts of
 *                charts, SmartArt, OLE objects and controls, audio and video, ink, and their relationship parts). The reader
 *                names them in its result; `isOpaque` carries that to the ledger and wins over every rule below.
 *   dropped      the part is not imported and the loss report says so: a loss id covers it (`loss` lists the ids).
 *   refused      the package is refused on import by design (the manifest expects the import error): nothing was read, so its parts
 *                are counted apart from `unaccounted` and reported on their own line. Only a file whose manifest entry expects the error.
 *   unaccounted  nothing accounts for the part: it is not read and no reported loss covers it. The count is
 *                recorded as is (plan row L13 wants 0). A part no rule knows is covered by the detector's
 *                catch-all `pptx.package.unaccountedParts`, so it is `dropped` rather than silent.
 *
 * Rules are the first-match table below, keyed by part name. A `dropped` rule only holds when the file's loss
 * report really contains one of the rule's loss ids; otherwise the part is `unaccounted`. If the import threw (it
 * fails, as for a file that is not a presentation), `mapped` parts become `refused` (the manifest expects the error) or `unaccounted`; dropped parts keep their status, because the loss
 * report is produced independently of the import.
 */
import type { OoxmlParts } from '../fidelity-core/ooxml-package';
import type { LedgerTotals } from '../fidelity-core/types';

export type PartStatus = 'mapped' | 'opaque' | 'dropped' | 'refused' | 'unaccounted';

export interface LedgerRule {
  /** Stable name of the rule, recorded next to each part so a golden diff says why a status changed. */
  id: string;
  match: RegExp;
  /** `mapped`, or the loss ids that would cover the part if reported (the first one present wins). */
  outcome: 'mapped' | { dropped: string[] };
}

const AUDIO_VIDEO = /\.(?:mp3|mp4|m4a|m4v|mov|wav|wma|wmv|avi|mpg|mpeg|mid|midi|ogg|oga|ogv|webm|flac|aac)$/i;
const VECTOR = /\.(?:emf|wmf|emz|wmz)$/i;

export const LEDGER_RULES: readonly LedgerRule[] = [
  { id: 'package.contentTypes', match: /^\[Content_Types\]\.xml$/i, outcome: 'mapped' },
  { id: 'package.relationships', match: /(?:^|\/)_rels\/[^/]*\.rels$/i, outcome: 'mapped' },
  // The writer rebuilds document properties; presentation and view properties and the table style list are settings
  // the exporter will write afresh; printer settings are a binary printer configuration with no content.
  { id: 'docProps', match: /^docProps\//, outcome: 'mapped' },
  { id: 'presentation', match: /^ppt\/presentation\.xml$/, outcome: 'mapped' },
  { id: 'presProps', match: /^ppt\/(?:presProps|viewProps)\.xml$/, outcome: 'mapped' },
  { id: 'tableStyles', match: /^ppt\/tableStyles\.xml$/, outcome: 'mapped' },
  { id: 'printerSettings', match: /^ppt\/printerSettings\//, outcome: 'mapped' },
  { id: 'slide', match: /^ppt\/slides\/[^/]+\.xml$/, outcome: 'mapped' },
  { id: 'layout', match: /^ppt\/slideLayouts\/[^/]+\.xml$/, outcome: 'mapped' },
  { id: 'master', match: /^ppt\/slideMasters\/[^/]+\.xml$/, outcome: 'mapped' },
  { id: 'theme', match: /^ppt\/theme\//, outcome: 'mapped' },
  // notes pages and the notes master (the base of the notes text's styles) are read (K10c); what of the page is not kept is reported by `pptx.notes` and `pptx.masters.notesMaster`
  { id: 'notesSlide', match: /^ppt\/notesSlides\//, outcome: 'mapped' },
  { id: 'notesMaster', match: /^ppt\/notesMasters\//, outcome: 'mapped' },
  {
    id: 'handoutMaster',
    match: /^ppt\/handoutMasters\//,
    outcome: { dropped: ['pptx.masters.handoutMaster'] },
  },
  { id: 'chart', match: /^ppt\/charts\//, outcome: { dropped: ['pptx.charts'] } },
  { id: 'diagram', match: /^ppt\/diagrams\//, outcome: { dropped: ['pptx.smartArt'] } },
  { id: 'audioVideo', match: new RegExp(`^ppt/media/.*${AUDIO_VIDEO.source}`, 'i'), outcome: { dropped: ['pptx.media'] } },
  {
    id: 'vectorPicture',
    match: new RegExp(`^ppt/media/.*${VECTOR.source}`, 'i'),
    outcome: { dropped: ['pptx.images.unsupportedFormat'] },
  },
  // every other media part is a picture the importer will read
  { id: 'picture', match: /^ppt\/media\//, outcome: 'mapped' },
  {
    id: 'embedding',
    match: /^ppt\/embeddings\//,
    outcome: { dropped: ['pptx.embeddedObjects', 'pptx.charts'] },
  },
  {
    id: 'controls',
    match: /^ppt\/activeX\//,
    outcome: { dropped: ['pptx.embeddedObjects'] },
  },
  // legacy and modern comments become threads of their slide (K10c)
  { id: 'comments', match: /^ppt\/(?:comments\/|commentAuthors\.xml$|authors\.xml$)/, outcome: 'mapped' },
  { id: 'ink', match: /^ppt\/ink\//, outcome: { dropped: ['pptx.ink'] } },
  {
    id: 'macro',
    match: /^ppt\/vbaProject(?:Signature)?\.bin$/,
    outcome: { dropped: ['pptx.macros'] },
  },
  { id: 'signature', match: /^_xmlsignatures\//, outcome: { dropped: ['pptx.signatures'] } },
  // Any other part: covered only by the detector's catch-all report (`full` detail), which names it.
  {
    id: 'unknownPart',
    match: /./,
    outcome: { dropped: ['pptx.package.unaccountedParts'] },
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
  /** Part names stored in the opaque part store (the reader's `opaqueParts` and the elements' part references). */
  isOpaque?: (name: string) => boolean;
}

/** The status of a part that would be `mapped` when the import threw: nothing reached the model, so it is `refused` when the manifest expects the refusal, `unaccounted` when it does not. */
function readStatus(input: Pick<LedgerInput, 'importFailed' | 'refusedByDesign'>): PartStatus {
  if (!input.importFailed) return 'mapped';
  return input.refusedByDesign === true ? 'refused' : 'unaccounted';
}

export function classifyPart(
  name: string,
  input: Pick<LedgerInput, 'lossIds' | 'importFailed' | 'refusedByDesign' | 'isOpaque'>
): LedgerPart {
  if (input.isOpaque?.(name)) return { name, status: 'opaque', rule: 'opaque' };
  const rule = LEDGER_RULES.find((r) => r.match.test(name));
  if (!rule) return { name, status: 'unaccounted', rule: 'none' };
  if (rule.outcome === 'mapped')
    return { name, status: readStatus(input), rule: rule.id };
  const covering = rule.outcome.dropped.filter((id) => input.lossIds.includes(id));
  if (covering.length === 0) return { name, status: 'unaccounted', rule: rule.id };
  return { name, status: 'dropped', rule: rule.id, loss: [covering[0]] };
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
