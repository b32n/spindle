import type { OpaquePart } from '@b32nio/spindle-shared/opaque';
import { isOpaqueHash } from '@b32nio/spindle-shared/opaque';
import type {
  SpreadsheetMergedRange,
  SpreadsheetSheet,
  XlsxOpaqueBreak,
  XlsxOpaqueContent,
  XlsxOpaqueFragment,
  XlsxOpaqueIgnoredError,
  XlsxOpaquePart,
  XlsxOpaqueRel,
} from '@b32nio/spindle-shared/export/xlsx';
import { DEFAULT_IMPORT_LIMITS, isUnsafePartName } from '../../common/safe-zip';
import { isWellFormed, unsafeMarkup, isWellFormedText } from '../opaque/closure';
import { relationshipIds, wrappedElement } from '../opaque/fragments';
import { KEPT_SHEET_ELEMENTS, KEPT_WORKBOOK_ELEMENTS, isXmlContent, LEGACY_DRAWING_GROUP, MAX_EXTERNAL_TARGET, safeExternalTarget } from '../opaque/policy';
import { isIgnoredErrorFlag, MAX_BREAKS, MAX_IGNORED_ERRORS, MAX_IGNORED_RANGES } from '../opaque/structured';
import { CappedWarnings } from '../read/capped';
import { decodePart } from '../read/package';
import { MAX_COL, MAX_ROW } from '../read/cell-ref';
import { NOT_XML } from '../xml';
import { readTable, tableProblem, type TableFacts } from './tables';
import { int, validRange } from './overlap';
import type { PackageBuilder, Relationships } from './package';
import { rangeRef, type WorksheetChild } from './sheet';
import { NS_R, xmlAttr } from './xml';

// ---------------------------------------------------------------------------
// The kept content of a workbook written back (S15): the parts as the store holds them (byte for byte), their relationships (ids as the file had
// them, targets by the names the parts get here), and the sheet and workbook elements as written. Nothing in a model is trusted: a document, a peer or a
// hostile caller can hold anything, so each part, relationship and element is checked again, and what is not valid is left out whole and reported to
// `onWarning` (`xlsx.package.invalidParts`, with where it was), never thrown on. Parts get the names they had unless one would meet a part the writer makes
// (or another kept one, in upper or lower case), and then a numbered name; the bytes do not change, and neither does anything inside a part.
// ---------------------------------------------------------------------------

/** The id the export's warnings about kept content start with. */
export const INVALID_PARTS_ID = 'xlsx.package.invalidParts';

/** The children of `workbook` that are kept, in the order of CT_Workbook (the writer puts each where the schema has it). */
export type WorkbookChild = 'workbookProtection' | 'externalReferences' | 'oleSize' | 'customWorkbookViews' | 'pivotCaches' | 'extLst';

/** The names of the parts the writer makes whatever the workbook (a kept part named like one is given another name, numbered: `styles.xml` is `styles-2.xml`). */
const WRITER_NAMES: readonly RegExp[] = [/^\[content_types\]\.xml$/i, /^xl\/(workbook|styles|sharedstrings|metadata)\.xml$/i];

/** What the writer will make of the workbook it is given: how many sheets, and which of them (by number, from 1) have notes (each such sheet has a comments part, a legacy drawing and perhaps threaded comments, named by its number). */
export interface WriterPlan {
  sheets: number;
  notes: readonly number[];
}

/** The lower-cased names of the parts the writer makes for a plan: the sheets, and the notes' parts of the sheets that have notes. */
export function plannedNames(plan: WriterPlan): Set<string> {
  const names = new Set<string>();
  for (let n = 1; n <= plan.sheets; n++) names.add(`xl/worksheets/sheet${n}.xml`);
  for (const n of plan.notes) names.add(`xl/comments${n}.xml`).add(`xl/drawings/vmldrawing${n}.vml`).add(`xl/threadedcomments/threadedcomment${n}.xml`);
  return names;
}

/** The names the writer owns by folder or extension: no number gets a name out of their way, so such a part goes under `opaque/`. */
const WRITER_AREAS: readonly RegExp[] = [/\.rels$/i, /(^|\/)_rels\//i, /^docprops\//i, /^xl\/threadedcomments\//i, /^xl\/persons\//i];

/** The writer's own bound on the length of a part name (characters); it is not a limit taken from a specification or from Excel. */
const MAX_PART_NAME = 260;
const REL_ID = /^[A-Za-z_][A-Za-z0-9_.-]{0,63}$/;
const CONTENT_TYPE = /^[A-Za-z0-9][A-Za-z0-9!#$&^_.+-]*\/[A-Za-z0-9][A-Za-z0-9!#$&^_.+-]*$/;
/** Most relationships of one part, and longest relationship type. */
const MAX_PART_RELS = 4096;
const MAX_TYPE = 512;
/** Longest sheet element written (characters): the bound the reader keeps them to, and `extLst` its own. */
const MAX_FRAGMENT = 8 * 1024 * 1024;
const PAGE_SETUP_PR = /^<pageSetUpPr(?: fitToPage="1")?(?: autoPageBreaks="0")?\/>$/;
const INHERITED: ReadonlyMap<string, string> = new Map([['r', NS_R]]);

const ABSOLUTE_NO = /[^A-Za-z0-9._/-]/g;

/** The path of `target` from the folder of `owner`, both part names (`xl/drawings/drawing1.xml` to `xl/charts/chart1.xml` is `../charts/chart1.xml`). */
export function relativeTarget(owner: string, target: string): string {
  const from = owner.split('/').slice(0, -1);
  const to = target.split('/');
  let i = 0;
  while (i < from.length && i < to.length - 1 && from[i] === to[i]) i++;
  return [...from.slice(i).map(() => '..'), ...to.slice(i)].join('/');
}

/** The page breaks of an axis as `rowBreaks` / `colBreaks`: the valid ones, by position, one for each. `undefined` when none is left. Counts what was left out. */
export function breaksXml(axis: 'row' | 'col', breaks: readonly XlsxOpaqueBreak[] | undefined, left: { n: number }): string | undefined {
  if (!Array.isArray(breaks)) return undefined;
  const limit = axis === 'row' ? MAX_ROW : MAX_COL;
  const across = axis === 'row' ? MAX_COL : MAX_ROW;
  const seen = new Set<number>();
  const kept: XlsxOpaqueBreak[] = [];
  for (const b of breaks) {
    const id = (b as Partial<XlsxOpaqueBreak> | null)?.id;
    if (!int(id, 0, limit - 1) || seen.has(id) || kept.length >= MAX_BREAKS) {
      left.n++;
      continue;
    }
    seen.add(id);
    kept.push(b);
  }
  if (kept.length === 0) return undefined;
  kept.sort((a, b) => a.id - b.id);
  const tag = axis === 'row' ? 'rowBreaks' : 'colBreaks';
  const manual = kept.filter((b) => b.man === true).length;
  return (
    `<${tag} count="${kept.length}" manualBreakCount="${manual}">` +
    kept.map((b) => `<brk id="${b.id}"${int(b.min, 0, across - 1) ? ` min="${b.min}"` : ''}${int(b.max, 0, across - 1) ? ` max="${b.max}"` : ''}${b.man === true ? ' man="1"' : ''}${b.pt === true ? ' pt="1"' : ''}/>`).join('') +
    `</${tag}>`
  );
}

/** The `ignoredErrors` element for the entries given: the valid ranges and the checks of the file format. `undefined` when none is left. */
export function ignoredErrorsXml(entries: readonly XlsxOpaqueIgnoredError[] | undefined, left: { n: number }): string | undefined {
  if (!Array.isArray(entries)) return undefined;
  const out: string[] = [];
  for (const entry of entries) {
    const ranges = Array.isArray(entry?.ranges) ? (entry.ranges as unknown[]).filter((r): r is SpreadsheetMergedRange => validRange(r)).slice(0, MAX_IGNORED_RANGES) : [];
    if (ranges.length === 0 || out.length >= MAX_IGNORED_ERRORS) {
      left.n++;
      continue;
    }
    const flags = Array.isArray(entry.flags) ? [...new Set((entry.flags as unknown[]).filter((f): f is string => typeof f === 'string' && isIgnoredErrorFlag(f)))] : [];
    out.push(`<ignoredError sqref="${ranges.map(rangeRef).join(' ')}"${flags.map((f) => ` ${f}="1"`).join('')}/>`);
  }
  return out.length === 0 ? undefined : `<ignoredErrors>${out.join('')}</ignoredErrors>`;
}

export interface WrittenOpaqueSheet {
  /** The elements to put in the sheet, by the child of `worksheet` they are. */
  children: Partial<Record<WorksheetChild, string>>;
  /** The `pageSetUpPr` that goes inside `sheetPr`. */
  pageSetUpPr?: string;
}

export class OpaqueWriter {
  /** Source name to the part (valid ones whose bytes and every part they point at are there). */
  private readonly good = new Map<string, XlsxOpaquePart>();
  /** The names (lower case) of parts the model names but holds no bytes for, and of those that need one: a part over what a room carries is left out of a shared workbook, a part a peer could not verify is not there. */
  private readonly unavailable = new Set<string>();
  private readonly names = new Map<string, string>();
  private readonly bytes = new Map<string, Uint8Array>();
  private readonly needed = new Set<string>();
  /** The parts an element named directly: a second element naming one is left out. */
  private readonly claimed = new Set<string>();
  private readonly warnings: CappedWarnings;
  private readonly planned: ReadonlySet<string>;

  constructor(
    private readonly pkg: PackageBuilder,
    private readonly content: XlsxOpaqueContent | undefined,
    parts: readonly OpaquePart[] | undefined,
    warn: ((message: string) => void) | undefined,
    plan: WriterPlan = { sheets: 0, notes: [] }
  ) {
    this.warnings = new CappedWarnings((m) => warn?.(m), 'warnings about kept content');
    this.planned = plannedNames(plan);
    for (const p of Array.isArray(parts) ? parts : []) if (isOpaqueHash(p?.hash) && p.bytes instanceof Uint8Array && !this.bytes.has(p.hash)) this.bytes.set(p.hash, p.bytes);
    this.prepare();
  }

  private warn(what: string, where: string, why: string): void {
    this.warnings.add(`${INVALID_PARTS_ID}: ${what} of ${where} was not written: ${why}.`);
  }

  /** The parts of the graph that can be written, with the names they get. */
  private prepare(): void {
    const listed = Array.isArray(this.content?.workbook?.parts) ? (this.content as XlsxOpaqueContent).workbook.parts : [];
    const byName = new Map<string, XlsxOpaquePart>();
    for (const part of listed.slice(0, DEFAULT_IMPORT_LIMITS.maxOpaqueParts)) {
      const name = part?.name;
      if (typeof name !== 'string' || name.length === 0 || name.length > MAX_PART_NAME || isUnsafePartName(name) || NOT_XML.test(name) || byName.has(name.toLowerCase())) {
        this.warn('a part', 'the workbook', 'its name is not a part name, or another part has it');
        continue;
      }
      if (!this.bytes.has(part.hash)) {
        this.unavailable.add(name.toLowerCase());
        this.warn(`the part ${name.slice(0, 64)}`, 'the workbook', 'its bytes are not in this workbook (it was left out of the shared workbook: over what a room carries, or it did not arrive)');
        continue;
      }
      if (typeof part.contentType !== 'string' || !CONTENT_TYPE.test(part.contentType)) {
        this.warn(`the part ${name.slice(0, 64)}`, 'the workbook', 'its content type is not valid');
        continue;
      }
      // the bytes are written as they are, so what the reader refuses in a part it keeps is refused here too (a model can hold what no file was read as): markup
      // that is not well-formed (nesting and attributes within the scanner's bounds), a DOCTYPE, an entity declaration or a processing instruction
      if (isXmlContent(part.contentType, name)) {
        const bytes = this.bytes.get(part.hash) as Uint8Array;
        const unsafe = isWellFormed(bytes) ? unsafeMarkup(decodePart(bytes)) : 'markup that is not well-formed XML';
        if (unsafe !== undefined) {
          this.warn(`the part ${name.slice(0, 64)}`, 'the workbook', `it holds ${unsafe}`);
          continue;
        }
      }
      byName.set(name.toLowerCase(), part);
    }
    // a part is good when its own relationships are valid and every part they point at is good (a cycle is fine): the parts whose own are not, and
    // those that need one, are found by following the relationships backwards from the first kind
    const needs = new Map<string, string[]>();
    const bad: string[] = [];
    // (the parts that need one whose bytes are not there are told as that too, not as not valid)
    const lacking = new Set<string>();
    for (const [key, part] of byName) {
      const rels = part.rels === undefined ? [] : part.rels;
      let ok = Array.isArray(rels) && rels.length <= MAX_PART_RELS;
      const ids = new Set<string>();
      if (ok) {
        for (const rel of rels) {
          const target = rel?.external === true || typeof rel?.target !== 'string' ? undefined : byName.get(rel.target.toLowerCase());
          if (!this.validRel(rel) || ids.has(rel.id) || (rel.external !== true && target?.name !== rel.target)) {
            ok = false;
            if (rel?.external !== true && target === undefined && typeof rel?.target === 'string' && this.unavailable.has(rel.target.toLowerCase())) lacking.add(key);
            break;
          }
          ids.add(rel.id);
          if (rel.external !== true) (needs.get(rel.target.toLowerCase()) ?? needs.set(rel.target.toLowerCase(), []).get(rel.target.toLowerCase()) as string[]).push(key);
        }
      }
      if (!ok) bad.push(key);
    }
    const gone = new Set<string>();
    while (bad.length > 0) {
      const key = bad.pop() as string;
      if (gone.has(key)) continue;
      gone.add(key);
      if (lacking.has(key)) this.unavailable.add(key);
      for (const next of needs.get(key) ?? []) {
        if (lacking.has(key)) lacking.add(next);
        bad.push(next);
      }
    }
    for (const [key, part] of byName) if (!gone.has(key)) this.good.set(part.name, part);
    const taken = new Set<string>();
    for (const part of this.good.values()) this.names.set(part.name, this.allocate(part.name, taken));
  }

  private validRel(rel: unknown): rel is XlsxOpaqueRel {
    if (typeof rel !== 'object' || rel === null) return false;
    const { id, type, target, external } = rel as XlsxOpaqueRel;
    if (typeof id !== 'string' || !REL_ID.test(id) || typeof type !== 'string' || type.length === 0 || type.length > MAX_TYPE || NOT_XML.test(type) || typeof target !== 'string' || target.length === 0) return false;
    if (external === true) return target.length <= MAX_EXTERNAL_TARGET && !NOT_XML.test(target) && safeExternalTarget(target);
    return external === undefined;
  }

  /** The name `name` is written under: itself unless it is the writer's, or another kept part has it in some case; characters outside `A-Za-z0-9._/-` become `_`. */
  private allocate(name: string, taken: Set<string>): string {
    const clean = name.replace(ABSOLUTE_NO, '_');
    const free = (candidate: string): boolean => !taken.has(candidate.toLowerCase()) && !this.planned.has(candidate.toLowerCase()) && !WRITER_NAMES.some((re) => re.test(candidate)) && !WRITER_AREAS.some((re) => re.test(candidate));
    let final = clean;
    if (!free(clean)) {
      // (a name with no extension in its last segment is numbered whole)
      const dot = clean.lastIndexOf('.');
      const hasExt = dot > clean.lastIndexOf('/');
      const stem = hasExt ? clean.slice(0, dot) : clean;
      const ext = hasExt ? clean.slice(dot) : '';
      const inArea = WRITER_AREAS.some((re) => re.test(clean));
      // (a numbered name ends the loop: the writer's own names end in digits only, and the taken ones are finite; a name in an area of the writer's has no number that gets out of it)
      for (let n = 2; ; n++) {
        final = inArea ? `opaque/part-${n - 1}.bin` : `${stem}-${n}${ext}`;
        if (free(final)) break;
      }
    }
    taken.add(final.toLowerCase());
    return final;
  }

  /** Whether an element's text can be written: text XML can hold, balanced, with no declaration or processing instruction, whose root is the element (or a markup-compatibility block that wraps it). */
  private validXml(f: XlsxOpaqueFragment, allowed: ReadonlySet<string>): boolean {
    const { element, xml } = f;
    if (typeof element !== 'string' || !allowed.has(element) || typeof xml !== 'string' || xml.length === 0 || xml.length > MAX_FRAGMENT || NOT_XML.test(xml)) return false;
    if (/<!DOCTYPE|<!ENTITY|<\?/.test(xml) || !isWellFormedText(xml)) return false;
    const root = /^<([^\s/>]+)/.exec(xml);
    const name = root === null ? '' : root[1].slice(root[1].indexOf(':') + 1);
    return name === element || (name === 'AlternateContent' && wrappedElement(xml, new Set([element])) === element);
  }

  /** Put one element's relationships into `rels` (ids as the model gives them) and mark the parts they reach as needed; false (and a report) when it cannot be written. */
  private accept(f: XlsxOpaqueFragment, allowed: ReadonlySet<string>, rels: Relationships, owner: string, where: string): boolean {
    const what = typeof f?.element === 'string' ? f.element.slice(0, 40) : 'an element';
    if (typeof f !== 'object' || f === null || !this.validXml(f, allowed)) {
      this.warn(what, where, 'its markup is not valid');
      return false;
    }
    const given = f.rels === undefined ? [] : f.rels;
    const ids = relationshipIds(f.xml, INHERITED);
    if (!Array.isArray(given) || ids === undefined || given.length > MAX_PART_RELS || !ids.every((id) => given.some((r) => r?.id === id)) || !given.every((r) => this.validRel(r))) {
      this.warn(what, where, 'its relationships are missing or not valid');
      return false;
    }
    return this.reserve(given, rels, owner, what, where);
  }

  /** Reserve relationships of a part or element, checking each target is a good part nothing else named; all or none. */
  private reserve(given: readonly XlsxOpaqueRel[], rels: Relationships, owner: string, what: string, where: string): boolean {
    const roots: string[] = [];
    for (const rel of given) {
      const clash = rels.list.find((r) => r.id === rel.id);
      if (clash !== undefined && (clash.type !== rel.type || clash.external !== (rel.external === true))) {
        this.warn(what, where, `the relationship id ${rel.id} is used twice`);
        return false;
      }
      if (rel.external !== true) {
        if (!this.good.has(rel.target)) {
          this.warn(what, where, this.unavailable.has(rel.target.toLowerCase()) ? `the part ${rel.target.slice(0, 64)} is not in this workbook (it was left out of the shared workbook: over what a room carries, or it did not arrive)` : `the part ${rel.target.slice(0, 64)} is not there or is not valid`);
          return false;
        }
        if (this.claimed.has(rel.target.toLowerCase())) {
          this.warn(what, where, `the part ${rel.target.slice(0, 64)} belongs to another element`);
          return false;
        }
        roots.push(rel.target);
      }
    }
    for (const rel of given) {
      const target = rel.external === true ? rel.target : relativeTarget(owner, this.names.get(rel.target) as string);
      rels.reserve({ id: rel.id, type: rel.type, target, external: rel.external === true });
    }
    for (const root of roots) {
      this.claimed.add(root.toLowerCase());
      this.need(root);
    }
    return true;
  }

  private need(name: string): void {
    const stack = [name];
    while (stack.length > 0) {
      const next = stack.pop() as string;
      if (this.needed.has(next)) continue;
      this.needed.add(next);
      for (const rel of (this.good.get(next) as XlsxOpaquePart).rels ?? []) if (!rel.external) stack.push(rel.target);
    }
  }

  /** The `tableParts` of a sheet without the tables whose header the cells no longer hold (each is reported as `xlsx.tables`); `undefined` when none is left. */
  private tables(f: XlsxOpaqueFragment, sheet: SpreadsheetSheet, where: string): XlsxOpaqueFragment | undefined {
    const rels: XlsxOpaqueRel[] = Array.isArray(f.rels) ? f.rels : [];
    const keep: XlsxOpaqueRel[] = [];
    for (const rel of rels) {
      const part = typeof rel === 'object' && rel !== null && rel.external !== true && typeof rel.target === 'string' ? this.good.get(rel.target) : undefined;
      const bytes = part === undefined ? undefined : this.bytes.get(part.hash);
      const facts = bytes === undefined ? undefined : readTable(bytes);
      const problem = facts === undefined ? undefined : tableProblem(facts, sheet);
      if (problem === undefined) keep.push(rel);
      else this.warnings.add(`xlsx.tables: the table "${(facts as TableFacts).name.slice(0, 64)}" of ${where} was not written: ${problem}.`);
    }
    if (keep.length === rels.length) return f;
    return keep.length === 0 ? undefined : { element: 'tableParts', xml: `<tableParts count="${keep.length}">${keep.map((r) => `<tablePart r:id="${xmlAttr(r.id)}"/>`).join('')}</tableParts>`, rels: keep };
  }

  /** The kept elements of `workbook.xml`, written; their relationships and the custom XML of the workbook are put into `rels` (the relationships of `xl/workbook.xml`). */
  workbook(rels: Relationships, owner: string): Partial<Record<WorkbookChild, string>> {
    const out: Partial<Record<WorkbookChild, string>> = {};
    const where = 'the workbook';
    const fragments = Array.isArray(this.content?.workbook?.fragments) ? (this.content as XlsxOpaqueContent).workbook.fragments : [];
    for (const f of fragments) {
      const element = (f as Partial<XlsxOpaqueFragment> | null)?.element as WorkbookChild;
      if (typeof element === 'string' && element in out) {
        this.warn(element, where, 'the element is there twice');
        continue;
      }
      if (this.accept(f, KEPT_WORKBOOK_ELEMENTS, rels, owner, where)) out[element] = f.xml;
    }
    const bare = Array.isArray(this.content?.workbook?.rels) ? (this.content as XlsxOpaqueContent).workbook.rels : [];
    for (const rel of bare) {
      if (!this.validRel(rel)) this.warn('a relationship', where, 'it is not valid');
      else this.reserve([rel], rels, owner, 'custom XML', where);
    }
    return out;
  }

  /** The kept elements of a sheet, written, with their relationships put into `rels` (the relationships of the sheet's part). `hasNotes`: the sheet's notes are written in the legacy drawing, which the form controls and OLE objects need too. */
  sheet(sheet: SpreadsheetSheet, rels: Relationships, owner: string, hasNotes: boolean): WrittenOpaqueSheet {
    const out: WrittenOpaqueSheet = { children: {} };
    const opaque = sheet.opaque;
    if (opaque === undefined || opaque === null || typeof opaque !== 'object') return out;
    const where = `the sheet "${String(sheet.name).slice(0, 64)}"`;
    const allowed: ReadonlySet<string> = new Set([...KEPT_SHEET_ELEMENTS, 'pageSetUpPr']);
    const fragments = Array.isArray(opaque.fragments) ? opaque.fragments : [];
    for (const f of fragments) {
      const element = (f as Partial<XlsxOpaqueFragment> | null)?.element;
      if (element === 'pageSetUpPr') {
        if (typeof f.xml === 'string' && PAGE_SETUP_PR.test(f.xml) && out.pageSetUpPr === undefined) out.pageSetUpPr = f.xml;
        else this.warn('pageSetUpPr', where, 'it is not valid or is there twice');
        continue;
      }
      if (typeof element === 'string' && element in out.children) {
        this.warn(element, where, 'the element is there twice');
        continue;
      }
      if (hasNotes && typeof element === 'string' && LEGACY_DRAWING_GROUP.has(element)) {
        this.warn(element === 'legacyDrawing' ? 'the legacy drawing' : element, where, 'the sheet has notes, which are written in the same legacy drawing');
        continue;
      }
      // a table is written only while its header cells hold its column names (Excel repairs the file otherwise)
      const written = element === 'tableParts' ? this.tables(f, sheet, where) : f;
      if (written !== undefined && this.accept(written, allowed, rels, owner, where)) out.children[element as WorksheetChild] = written.xml;
    }
    const bare = Array.isArray(opaque.rels) ? opaque.rels : [];
    for (const rel of bare) {
      if (!this.validRel(rel)) this.warn('a relationship', where, 'it is not valid');
      else this.reserve([rel], rels, owner, 'a relationship', where);
    }
    const left = { n: 0 };
    const rowBreaks = breaksXml('row', opaque.rowBreaks, left);
    const colBreaks = breaksXml('col', opaque.colBreaks, left);
    const ignored = ignoredErrorsXml(opaque.ignoredErrors, left);
    if (rowBreaks !== undefined) out.children.rowBreaks = rowBreaks;
    if (colBreaks !== undefined) out.children.colBreaks = colBreaks;
    if (ignored !== undefined) out.children.ignoredErrors = ignored;
    if (left.n > 0) this.warn('page breaks and ignored errors', where, `${left.n} entry(ies) are not valid in the file format`);
    return out;
  }

  /** Write the parts the elements need, each with its relationships, into the package; close the warnings. */
  finish(): void {
    for (const name of this.needed) {
      const part = this.good.get(name) as XlsxOpaquePart;
      const final = this.names.get(name) as string;
      this.pkg.add(final, this.bytes.get(part.hash) as Uint8Array, part.contentType);
      if (part.rels !== undefined && part.rels.length > 0) {
        const rels = this.pkg.rels(final);
        for (const rel of part.rels) rels.reserve({ id: rel.id, type: rel.type, target: rel.external === true ? rel.target : relativeTarget(final, this.names.get(rel.target) as string), external: rel.external === true });
      }
    }
    this.warnings.close();
  }
}
