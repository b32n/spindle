import { sniffImage, type ImageInfo } from '@b32nio/spindle-shared';
import { createOpaqueStore, type OpaquePart, type OpaqueStore } from '@b32nio/spindle-shared/opaque';
import type {
  SpreadsheetSheet,
  XlsxOpaqueDropped,
  XlsxOpaqueFragment,
  XlsxOpaquePart,
  XlsxOpaqueRel,
  XlsxOpaqueSheet,
  XlsxOpaqueWorkbook,
  XlsxRelationship,
  XlsxSheetRef,
} from '@b32nio/spindle-shared/export/xlsx';
import type { ImportLimits } from '../../common/safe-zip';
import { abbreviate, CappedWarnings, flat } from '../read/capped';
import { LimitLoss } from '../read/limit-loss';
import { type XlsxPackage } from '../read/package';
import { scanXml } from '../read/sax';
import { NS_R } from '../write/xml';
import { closeOver, type ClosureBudget } from './closure';
import { readDrawingBytes } from './drawings';
import { declaredIn, keptElement, relationshipIds, standalone, wrappedElement } from './fragments';
import { judgeImage, type ImageUse } from './images';
import { BARE_SHEET_KINDS, BARE_WORKBOOK_KINDS, isKeptArea, KEPT_WORKBOOK_ELEMENTS, LEGACY_DRAWING_GROUP, WRAPPED_SHEET_ELEMENTS, safeExternalTarget, vmlHoldsControls } from './policy';

// ---------------------------------------------------------------------------
// The kept content of a package (S15): for each element of a sheet or of the workbook that is kept as written, the relationships it names are
// followed (`closeOver`) and the parts they reach are put in the opaque part store (X5, content-addressed), all or nothing. What cannot be kept is
// counted: a limit as an `xlsx.package.sizeLimit` loss (`pkg.loss`), anything else as `dropped`, which `importFromXlsx` reports as `xlsx.package.invalidParts`.
// Elements are looked at in a fixed order (the workbook's, then each sheet's), so the same package keeps the same content.
// ---------------------------------------------------------------------------

/** The content type of a drawing part. */
const DRAWING_TYPE = 'application/vnd.openxmlformats-officedocument.drawing+xml';

/** The relationship prefix an element may use without declaring it (the writer's own root declares it). */
const INHERITED: ReadonlyMap<string, string> = new Map([['r', NS_R]]);

/** Most reports of left-out content that are kept one by one (the rest are counted in one more). */
export const MAX_DROPPED = 200;

/** What the reader of a package gives back for its kept content. */
export interface OpaqueResult {
  workbook: XlsxOpaqueWorkbook;
  /** The bytes of the kept parts (content-addressed; a part of equal bytes is given once). */
  parts: OpaquePart[];
  dropped: XlsxOpaqueDropped[];
}

export class OpaqueReader {
  readonly dropped: XlsxOpaqueDropped[] = [];
  private readonly store: OpaqueStore;
  private readonly parts: XlsxOpaquePart[] = [];
  private readonly kept = new Set<string>();
  /** The parts that an element named directly (its roots): a second element naming one is refused. */
  private readonly claimed = new Set<string>();
  private keptBytes = 0;
  /** The names (lower-cased) of the parts looked at while following relationships, kept or not. */
  private readonly seen = new Set<string>();
  /** The sheets given to `sheet`, in order, with the `sheetId` the file gave each (set on the ones that need it when the result is made). */
  private readonly placed: Array<{ sheet: SpreadsheetSheet; sheetId: number }> = [];
  private readonly warnings: CappedWarnings;
  /** Reports kept after the first `MAX_DROPPED`: counted into one entry, so the result does not grow with what a file can make this refuse. */
  private overflow = 0;
  /** What the pictures kept say they are (by lower-cased part name), read when the part was gathered: only what the signature and the header give, never the bytes. */
  private readonly images = new Map<string, { info: ImageInfo; size: number }>();
  /** The bytes of the drawing parts gathered and not yet read for their objects (a drawing is read once, by the sheet that names it). */
  private readonly drawings = new Map<string, Uint8Array>();
  private objectsUsed = 0;
  private readonly imageUse: ImageUse = { count: 0, bytes: 0 };

  constructor(
    private readonly pkg: XlsxPackage,
    private readonly limits: ImportLimits,
    /** Lower-cased names of the parts that are the workbook's own: nothing kept may point at one. */
    private readonly structural: ReadonlySet<string>,
    private readonly loss: LimitLoss,
    warn: (message: string) => void
  ) {
    this.store = createOpaqueStore({ maxPartBytes: limits.maxOpaquePartBytes, maxTotalBytes: limits.maxOpaqueTotalBytes });
    this.warnings = new CappedWarnings(warn, 'warnings about kept content');
  }

  private drop(what: string, where: string, reason: XlsxOpaqueDropped['reason'], detail: string): void {
    this.report({ what, where, reason, detail });
  }

  /** Something the reader left out of the kept content, told by the reader or by the sheet reader. */
  report(dropped: XlsxOpaqueDropped): void {
    if (this.dropped.length < MAX_DROPPED) this.dropped.push({ ...dropped, where: abbreviate(dropped.where) });
    else this.overflow++;
    this.warnings.add(`${abbreviate(dropped.where)}: ${dropped.what} was not kept: ${dropped.detail}.`);
  }

  private budget(): ClosureBudget {
    return {
      kept: this.kept,
      structural: this.structural,
      bytes: this.limits.maxOpaqueTotalBytes - this.keptBytes,
      parts: this.limits.maxOpaqueParts - this.parts.length,
      partBytes: this.limits.maxOpaquePartBytes,
    };
  }

  /**
   * Keep what a set of relationships of `owner` reach, all together or not at all: the roots (their parts), and everything they need. Returns the
   * relationships as the model holds them (ids as written, internal targets by the part's name), or `undefined` when something could not be kept (counted and warned).
   */
  private async keep(rels: readonly XlsxRelationship[], what: string, where: string): Promise<XlsxOpaqueRel[] | undefined> {
    const roots: string[] = [];
    const out: XlsxOpaqueRel[] = [];
    for (const rel of rels) {
      if (rel.external) {
        if (!safeExternalTarget(rel.target)) {
          this.drop(what, where, 'invalid', `it has a relationship (${abbreviate(rel.id)}) to an address that is not kept (an unsafe scheme, a control character, or over 4,096 characters)`);
          return undefined;
        }
        out.push({ id: rel.id, type: rel.type, target: flat(rel.target), external: true });
        continue;
      }
      const exact = this.pkg.resolve(rel.target);
      if (exact === undefined) {
        this.drop(what, where, 'invalid', `it names ${abbreviate(rel.target)}, which is not a part of the package`);
        return undefined;
      }
      if (this.claimed.has(exact.toLowerCase())) {
        this.drop(what, where, 'invalid', `${abbreviate(exact)} is named by another element too (a part belongs to one)`);
        return undefined;
      }
      roots.push(exact);
      out.push({ id: rel.id, type: rel.type, target: exact });
    }
    const closure = await closeOver(this.pkg, roots, this.budget(), this.seen);
    if (!closure.ok) {
      if (closure.kind === 'limit') {
        this.loss.add('opaque', where);
        this.warnings.add(`${abbreviate(where)}: ${what} was not kept: ${closure.detail}.`);
      } else this.drop(what, where, closure.reason, closure.detail);
      return undefined;
    }
    // (the drawing a sheet names is read for its objects whatever content type the package gives it: the loss detector reads it the same way, so the two agree on which pictures are drawn)
    const drawingRoots = new Set(rels.filter((r) => !r.external && r.kind.toLowerCase() === 'drawing').map((r) => this.pkg.resolve(r.target)?.toLowerCase()));
    for (const part of closure.parts) {
      const lower = part.name.toLowerCase();
      if (/^image\//i.test(part.contentType) || lower.startsWith('xl/media/')) this.images.set(lower, { info: sniffImage(part.bytes), size: part.bytes.length });
      if (part.contentType === DRAWING_TYPE || drawingRoots.has(lower)) this.drawings.set(lower, part.bytes);
      // (the budget was checked against the sizes the zip declares, so the store cannot refuse a part it is given)
      const put = (await this.store.put({ bytes: part.bytes, contentType: part.contentType, role: 'part', partName: part.name })) as { ok: true; ref: { hash: string } };
      this.parts.push({ name: part.name, hash: put.ref.hash, contentType: part.contentType, ...(part.rels.length > 0 ? { rels: part.rels } : {}) });
      this.kept.add(part.name.toLowerCase());
      this.keptBytes += part.bytes.length;
    }
    for (const root of roots) this.claimed.add(root.toLowerCase());
    return out;
  }

  /** The relationships `ids` of `owner`, in the order asked, or `undefined` (and a report) when one is not there. */
  private async lookup(owner: string, ids: readonly string[], what: string, where: string): Promise<XlsxRelationship[] | undefined> {
    const all = new Map<string, XlsxRelationship>();
    for (const rel of await this.pkg.relsAll(owner)) all.set(rel.id, rel);
    const found: XlsxRelationship[] = [];
    for (const id of ids) {
      const rel = all.get(id);
      if (rel === undefined) {
        this.drop(what, where, 'invalid', `it names the relationship ${abbreviate(id)}, which its part does not have`);
        return undefined;
      }
      found.push(rel);
    }
    return found;
  }

  /** One element read from a part, kept with what its relationships reach; `undefined` when it cannot be. */
  private async fragment(owner: string, element: string, xml: string, where: string): Promise<XlsxOpaqueFragment | undefined> {
    const ids = relationshipIds(xml, INHERITED);
    if (ids === undefined) {
      this.drop(element, where, 'invalid', 'its markup cannot be read (a prefix that stands for two namespaces, or a tag that is cut short)');
      return undefined;
    }
    if (ids.length === 0) return { element, xml };
    const rels = await this.lookup(owner, ids, element, where);
    const kept = rels && (await this.keep(rels, element, where));
    return kept ? { element, xml, rels: kept } : undefined;
  }

  /** The kept content of the workbook part: its elements and the custom XML its relationships name. */
  async workbook(part: string, text: string | undefined): Promise<void> {
    const fragments: XlsxOpaqueFragment[] = [];
    const seen = new Set<string>();
    const where = part;
    const cut: Array<{ element: string; xml: string }> = [];
    if (text !== undefined) {
      let rootDeclared: ReadonlyMap<string, string> = new Map();
      let depth = 0;
      let start = -1;
      let element = '';
      scanXml(text, {
        open: (tag, _attrs, _selfClosing, at, _end, scope, qname) => {
          depth++;
          if (depth === 1) rootDeclared = declaredIn(scope);
          else if (depth === 2) {
            const kept = keptElement(KEPT_WORKBOOK_ELEMENTS, tag, scope, qname);
            // (an `mc:AlternateContent` of the workbook (an absolute path, a version stamp) is not kept)
            if (kept !== undefined && kept !== 'AlternateContent') {
              start = at;
              element = kept;
            }
          }
        },
        close: (_tag, end) => {
          if (depth === 2 && start >= 0) {
            cut.push({ element, xml: standalone(flat(text.slice(start, end)), rootDeclared) });
            start = -1;
          }
          depth--;
        },
      });
    }
    for (const { element, xml } of cut) {
      if (seen.has(element)) {
        this.drop(element, where, 'invalid', `the element ${element} is repeated (the first one is kept)`);
        continue;
      }
      seen.add(element);
      const kept = await this.fragment(part, element, xml, where);
      if (kept) fragments.push(kept);
    }
    const named = new Set(fragments.flatMap((f) => (f.rels ?? []).map((r) => r.id)));
    const rels: XlsxOpaqueRel[] = [];
    for (const rel of await this.pkg.relsAll(part)) {
      if (!BARE_WORKBOOK_KINDS.has(rel.kind.toLowerCase()) || named.has(rel.id)) continue;
      const kept = await this.keep([rel], 'custom XML', where);
      if (kept) rels.push(...kept);
    }
    this.workbookContent = { fragments, rels };
  }

  private workbookContent: { fragments: XlsxOpaqueFragment[]; rels: XlsxOpaqueRel[] } = { fragments: [], rels: [] };

  /** The parts an element left out names are looked at (they are not orphans: they went with the element). */
  private async markSeen(owner: string, xml: string): Promise<void> {
    const ids = relationshipIds(xml, INHERITED) ?? [];
    for (const rel of await this.pkg.relsAll(owner)) if (!rel.external && ids.includes(rel.id)) this.seen.add((this.pkg.resolve(rel.target) ?? rel.target).toLowerCase());
  }

  /** Whether the VML a `legacyDrawing` names holds shapes other than notes. */
  private async holdsControls(owner: string, xml: string): Promise<boolean> {
    const ids = relationshipIds(xml, INHERITED) ?? [];
    for (const rel of await this.pkg.relsAll(owner)) {
      if (rel.external || !ids.includes(rel.id) || this.pkg.declaredSize(rel.target) > this.limits.maxOpaquePartBytes) continue;
      const vml = await this.pkg.text(rel.target);
      if (vml !== undefined && vmlHoldsControls(vml)) return true;
    }
    return false;
  }

  /**
   * The kept content of a sheet: the elements the sheet reader cut out (`sheet.opaque`), each with what its relationships reach, and the
   * relationships that no element names but that are kept (pivot tables). `hasNotes`: the file has notes or threaded comments for the sheet, which the
   * editor writes in the drawing the form controls and OLE objects are in, so those are not kept.
   */
  async sheet(ref: XlsxSheetRef, sheet: SpreadsheetSheet, hasNotes: boolean): Promise<void> {
    const raw = sheet.opaque;
    const part = ref.part as string;
    const where = `sheet "${abbreviate(sheet.name)}"`;
    const out: XlsxOpaqueSheet = { fragments: [] };
    if (raw?.rowBreaks) out.rowBreaks = raw.rowBreaks;
    if (raw?.colBreaks) out.colBreaks = raw.colBreaks;
    if (raw?.ignoredErrors) out.ignoredErrors = raw.ignoredErrors;
    const seen = new Set<string>();
    for (const f of raw?.fragments ?? []) {
      // (an `mc:AlternateContent` stands for the element it wraps)
      const element: string | undefined = f.element === 'AlternateContent' ? wrappedElement(f.xml, WRAPPED_SHEET_ELEMENTS) : f.element;
      if (element === undefined) {
        this.drop('markup-compatibility block', where, 'invalid', 'it wraps something other than form controls or embedded objects');
        continue;
      }
      if (seen.has(element)) {
        this.drop(element, where, 'invalid', `the element ${element} is repeated (the first one is kept)`);
        continue;
      }
      seen.add(element);
      if (hasNotes && LEGACY_DRAWING_GROUP.has(element)) {
        // the legacy drawing of a sheet with notes is the notes' own, which the editor writes again: only what else is in it is a loss
        if (element !== 'legacyDrawing' || (await this.holdsControls(part, f.xml))) this.drop(element === 'legacyDrawing' ? 'form controls in the legacy drawing' : element, where, 'conflict', 'the sheet has notes, which are written in the same legacy drawing');
        await this.markSeen(part, f.xml);
        continue;
      }
      const kept = await this.fragment(part, element, f.xml, where);
      if (kept) out.fragments.push({ ...kept, element });
    }
    const named = new Set(out.fragments.flatMap((f) => (f.rels ?? []).map((r) => r.id)));
    for (const rel of await this.pkg.relsAll(part)) {
      if (!BARE_SHEET_KINDS.has(rel.kind.toLowerCase()) || named.has(rel.id)) continue;
      const kept = await this.keep([rel], rel.kind, where);
      if (kept) (out.rels ??= []).push(...kept);
    }
    await this.objects(out, where);
    if (out.fragments.length > 0 || out.rowBreaks || out.colBreaks || out.ignoredErrors || out.rels) sheet.opaque = out;
    else delete sheet.opaque;
    this.placed.push({ sheet, sheetId: ref.sheetId });
  }

  /**
   * The objects of the sheet's drawing, when it keeps one (S16): read from the drawing's text (the same text the editor reads it back as, so the places in it stay valid), each
   * picture judged (`judgeImage`). What is over a limit is counted (`objects`, `images`) and told; the anchors not read stay where the file put them (`objectsRest`).
   */
  private async objects(out: XlsxOpaqueSheet, where: string): Promise<void> {
    const rel = out.fragments.find((f) => f.element === 'drawing')?.rels?.find((r) => r.external !== true);
    if (rel === undefined) return;
    const lower = rel.target.toLowerCase();
    const bytes = this.drawings.get(lower);
    this.drawings.delete(lower);
    if (bytes === undefined) return;
    const rels = new Map((this.parts.find((p) => p.name === rel.target)?.rels ?? []).filter((r) => r.external !== true).map((r) => [r.id, r.target] as const));
    const read = readDrawingBytes(bytes, rel.target, rels, Math.max(0, this.limits.maxObjects - this.objectsUsed));
    this.objectsUsed += read.objects.length;
    if (read.overRoom > 0) {
      this.loss.add('objects', where, read.overRoom);
      this.warnings.add(`${abbreviate(where)}: ${read.overRoom} drawing objects were not modelled: over maxObjects (${this.limits.maxObjects}).`);
    }
    for (const object of read.objects) {
      if (object.kind !== 'image') continue;
      const known = object.parts[0] === undefined ? undefined : this.images.get(object.parts[0].toLowerCase());
      const verdict = judgeImage(known?.info, known?.size ?? 0, this.imageUse, this.limits, object.parts[0]?.toLowerCase());
      object.image = verdict;
      // (the width and the height are both there or both not: `judgeImage` gives both; a header that gives no pixels, or zero of them, is not over a limit: the detector tells it as a picture that is kept and not drawn, `xlsx.images`)
      if (verdict.why === 'count' || verdict.why === 'bytes' || (verdict.why === 'size' && (verdict.width ?? 0) > 0 && (verdict.height as number) > 0)) {
        this.loss.add('images', where);
        this.warnings.add(`${abbreviate(where)}: the picture ${abbreviate(object.name ?? (object.parts[0] as string))} is not drawn: over a picture limit (${verdict.why}).`);
      }
    }
    if (read.objects.length > 0) out.objects = read.objects;
    // (0 is told too: a drawing that was read and has nothing left over is not one nobody read)
    out.objectsRest = read.rest;
  }

  /** The kept content of the package, and the bytes of its parts. */
  result(): OpaqueResult {
    // a workbook that keeps content may keep what names a sheet by its `sheetId` (a slicer cache, a custom view): a sheet whose id is not its place keeps the id
    const keeps = this.parts.length > 0 || this.workbookContent.fragments.length > 0 || this.workbookContent.rels.length > 0 || this.placed.some((p) => p.sheet.opaque !== undefined);
    if (keeps) this.placed.forEach(({ sheet, sheetId }, index) => sheetId !== index + 1 && ((sheet.opaque ??= { fragments: [] }).sheetId = sheetId));
    // the parts of the kinds that are kept that nothing named: told, as the part is not kept
    for (const name of this.pkg.partNames) if (isKeptArea(name) && !this.seen.has(name.toLowerCase())) this.drop('part', name, 'orphan', 'no relationship of the workbook or of a kept sheet or part names it');
    for (const name of this.pkg.duplicateNames) this.drop('part', name, 'invalid', 'another entry of the package has the same name in some case; the first is the part and this one is not read');
    this.warnings.close();
    if (this.overflow > 0) this.dropped.push({ what: 'more elements', where: 'the workbook', reason: 'invalid', detail: `${this.overflow} more were left out in the same way`, count: this.overflow });
    return { workbook: { parts: this.parts, fragments: this.workbookContent.fragments, rels: this.workbookContent.rels }, parts: this.store.list(), dropped: this.dropped };
  }
}

