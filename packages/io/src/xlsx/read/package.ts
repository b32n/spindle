import type JSZip from 'jszip';
import type { XlsxRelationship } from '@b32nio/spindle-shared/export/xlsx';
import { declaredEntrySize, openSafeZip, resolveLimits, type ImportLimits } from '../../common/safe-zip';
import type { XmlElement } from '../xml';
import { abbreviate } from './capped';
import { contentTypeOf, EMPTY_CONTENT_TYPES, parseContentTypes, type ContentTypes } from './content-types';
import { LimitLoss } from './limit-loss';
import { parseRelationships, relsPart, type ListProblem } from './relationships';
import { parseTree, type ParsedTree } from './tree';

/**
 * The relationships the reader uses, by kind (the last segment of the type, lower-cased): those of sheets and the workbook-level parts, and
 * of the hyperlinks, comments and drawings of a sheet, and any that the caller names by id (the workbook's `<sheet r:id>`: the kind of
 * what a sheet entry points at is the sheet's kind, whatever it is). Every other relationship (images, tables, printer settings, a million made up) is read, counted
 * against `ImportLimits.maxRelationships` and dropped, so what a package can make the reader keep does not grow with its relationship parts.
 */
const KEPT_KINDS: ReadonlySet<string> = new Set([
  'officedocument', 'worksheet', 'chartsheet', 'dialogsheet', 'xlmacrosheet', 'xlintlmacrosheet',
  'sharedstrings', 'styles', 'theme', 'person',
  'hyperlink', 'comments', 'vmldrawing', 'threadedcomment', 'drawing',
]);

export interface OpenXlsxOptions {
  /** Overrides of the import limits (`DEFAULT_IMPORT_LIMITS`). */
  limits?: Partial<ImportLimits>;
}

/** Text of a part: UTF-8 (BOM removed) or, for the rare producer that writes it, UTF-16 with a byte order mark. */
export function decodePart(bytes: Uint8Array): string {
  if (bytes.length >= 2 && bytes[0] === 0xff && bytes[1] === 0xfe) return new TextDecoder('utf-16le').decode(bytes.subarray(2));
  if (bytes.length >= 2 && bytes[0] === 0xfe && bytes[1] === 0xff) return new TextDecoder('utf-16be').decode(bytes.subarray(2));
  const start = bytes.length >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf ? 3 : 0;
  return new TextDecoder('utf-8').decode(bytes.subarray(start));
}

/**
 * An opened XLSX package: the safe zip (`openSafeZip`, so every limit of X4 has already been enforced), its content types,
 * and lazy, DOM-per-part access. Reading never throws: a part that is absent or not well-formed XML comes back `undefined`
 * and is recorded in `warnings`.
 *
 * Parts are read when asked for and nothing is kept (apart from the small relationship lists), so a reader can take the
 * workbook-level parts through `xml()` and leave a large `sheetData` to a forward-only event reader over `text()`/`bytes()` (`readSheet`, S2b; a worker, S20).
 */
export class XlsxPackage {
  /** Non-fatal problems found while reading, in the order met. */
  readonly warnings: string[] = [];
  contentTypes: ContentTypes = EMPTY_CONTENT_TYPES;
  private readonly byLowerName = new Map<string, string>();
  /** Entries whose name is one an earlier entry has in another case (or the same): the first is the part, these are not read. */
  readonly duplicateNames: string[] = [];
  private readonly relCache = new Map<string, readonly XlsxRelationship[]>();
  /** What the limits cut from the package, as loss items (`limitLoss` of the result). */
  readonly loss: LimitLoss;
  /** Relationship entries that may still be read over the package (`ImportLimits.maxRelationships`). */
  private readonly relBudget: { left: number };
  /** The same for the kept content (`relsAll`), which reads every relationship of the parts it follows: its own count, so the reader's budget is not spent twice on one part. */
  private readonly allRelBudget: { left: number };
  private readonly allRelCache = new Map<string, readonly XlsxRelationship[]>();
  /** Relationship parts the reader's own pass found over a limit (and counted): the kept content's pass over the same part does not count them again. */
  private readonly relsOverLimit = new Set<string>();

  private constructor(
    private readonly zip: JSZip,
    /** The limits this package was opened with (the defaults where not overridden), for the readers that bound their own work by them. */
    readonly limits: ImportLimits
  ) {
    this.loss = new LimitLoss(limits);
    this.relBudget = { left: limits.maxRelationships };
    this.allRelBudget = { left: limits.maxRelationships };
    for (const name of Object.keys(zip.files)) {
      if (zip.files[name].dir) continue;
      // a duplicated name differing only by case keeps the first, as the exact spelling is looked up first anyway
      if (!this.byLowerName.has(name.toLowerCase())) this.byLowerName.set(name.toLowerCase(), name);
      else this.duplicateNames.push(name);
    }
  }

  /** Open `bytes`. The only errors are `ImportError`s from `openSafeZip` (not a package, encrypted, too large, corrupt). */
  static async open(bytes: Uint8Array, options: OpenXlsxOptions = {}): Promise<XlsxPackage> {
    const zip = await openSafeZip(bytes, { limits: options.limits, target: 'an Excel workbook (.xlsx)' });
    const pkg = new XlsxPackage(zip, resolveLimits(options.limits));
    const types = await pkg.text('[Content_Types].xml');
    if (types !== undefined) pkg.contentTypes = parseContentTypes(types, pkg.listOptions('[Content_Types].xml'));
    return pkg;
  }

  /** Names of the file entries (directories excluded), in archive order. */
  get partNames(): string[] {
    return [...this.byLowerName.values()];
  }

  /** The exact entry name for `name` (a part name with or without a leading slash, any case), or `undefined`. */
  resolve(name: string): string | undefined {
    const bare = name.replace(/^\/+/, '');
    return this.zip.file(bare) ? bare : this.byLowerName.get(bare.toLowerCase());
  }

  has(name: string): boolean {
    return this.resolve(name) !== undefined;
  }

  /** The uncompressed size the zip declares for a part (0 when it is absent): what `openSafeZip` enforced its limits with, known before anything is inflated. */
  declaredSize(name: string): number {
    const exact = this.resolve(name);
    return exact === undefined ? 0 : declaredEntrySize(this.zip.file(exact) as JSZip.JSZipObject);
  }

  contentType(name: string): string | undefined {
    return contentTypeOf(this.contentTypes, name);
  }

  /** The inflated bytes of a part, or `undefined` when it is absent or cannot be inflated. */
  async bytes(name: string): Promise<Uint8Array | undefined> {
    const exact = this.resolve(name);
    if (exact === undefined) return undefined;
    try {
      return await (this.zip.file(exact) as JSZip.JSZipObject).async('uint8array');
    } catch {
      this.warnings.push(`The part ${abbreviate(exact)} could not be read.`);
      return undefined;
    }
  }

  async text(name: string): Promise<string | undefined> {
    const bytes = await this.bytes(name);
    return bytes === undefined ? undefined : decodePart(bytes);
  }

  /**
   * A part parsed into an element tree (not cached: the caller decides how long to hold it). The tree is built from events under
   * the element budget `limits.maxPartElements`: a part with more elements than that, or one that is not well-formed, is not read
   * (`undefined` and one warning), and memory never exceeds the budget however long the part is.
   */
  async xml(name: string): Promise<XmlElement | undefined> {
    const text = await this.text(name);
    return text === undefined ? undefined : this.report(name, parseTree(text, this.limits.maxPartElements));
  }

  /** The root of a tree parsed from the part `name` (by `parseTree`, or a reader's own pass over it); a part that is over the budget or not well-formed is reported (a warning and, over the budget, a loss item) and has no root. */
  report(name: string, { root, overLimit }: ParsedTree): XmlElement | undefined {
    if (overLimit) {
      this.warnings.push(`The part ${abbreviate(name)} has more than ${this.limits.maxPartElements} elements (the import limit maxPartElements) and was skipped.`);
      this.loss.add('parts', name);
    } else if (root === undefined) this.warnings.push(`The part ${abbreviate(name)} is not well-formed XML and was skipped.`);
    return root;
  }

  /** What a part read as a list of entries (relationships, content types) says about its problems: one warning each, naming the part. */
  private listOptions(name: string): { max: number; problem: (what: ListProblem) => void } {
    return {
      max: this.limits.maxPartElements,
      problem: (what) => {
        if (what !== 'damaged') this.relsOverLimit.add(name);
        if (what === 'over') {
          this.warnings.push(`The part ${abbreviate(name)} has more than ${this.limits.maxPartElements} entries (the import limit maxPartElements); the rest were not read.`);
          this.loss.add('parts', name);
        } else if (what === 'budget') {
          // one warning for the package, whichever part the budget ran out in; the loss item lists the parts
          if (this.loss.add('relationships', name)) this.warnings.push(`The package has more than ${this.limits.maxRelationships} relationships (the import limit maxRelationships); the rest, from ${abbreviate(name)} on, were not read.`);
        } else this.warnings.push(`The part ${abbreviate(name)} is not well-formed XML; it was read as far as the damage.`);
      },
    };
  }

  /**
   * The relationships of a part (`''` for the package itself) that the reader uses (`KEPT_KINDS`): empty when it has none or its `.rels` is
   * unreadable. The list is cached and shared by every caller, so it (and each entry) is frozen: read-only.
   */
  async rels(part: string, also?: ReadonlySet<string>): Promise<readonly XlsxRelationship[]> {
    const owner = part.replace(/^\/+/, '');
    const cached = this.relCache.get(owner);
    if (cached) return cached;
    const relsName = owner === '' ? '_rels/.rels' : relsPart(owner);
    const rels = Object.freeze(parseRelationships(await this.text(relsName), owner, { ...this.listOptions(relsName), budget: this.relBudget, keep: (kind, id) => KEPT_KINDS.has(kind.toLowerCase()) || (also?.has(id) ?? false) }).map((r) => Object.freeze(r)));
    this.relCache.set(owner, rels);
    return rels;
  }

  /**
   * Every relationship of a part (`''` for the package), of any kind: what the kept content follows (`rels` keeps only the kinds the reader
   * itself uses). Cached, frozen, read under its own budget (`ImportLimits.maxRelationships`) and the part's own `maxPartElements`.
   */
  async relsAll(part: string): Promise<readonly XlsxRelationship[]> {
    const owner = part.replace(/^\/+/, '');
    const cached = this.allRelCache.get(owner);
    if (cached) return cached;
    const relsName = owner === '' ? '_rels/.rels' : relsPart(owner);
    const problem = (what: ListProblem): void => {
      // (a limit the reader's own pass over the same part has already counted is not counted again: the kept content says what it could not find)
      if (what === 'damaged') this.warnings.push(`The part ${abbreviate(relsName)} is not well-formed XML; it was read as far as the damage.`);
      else if (!this.relsOverLimit.has(relsName) && this.loss.add('opaque', relsName)) this.warnings.push(`The relationships of ${abbreviate(owner)} are over a limit (maxPartElements ${this.limits.maxPartElements}, or maxRelationships ${this.limits.maxRelationships} for the workbook); the content it keeps may be missing parts.`);
    };
    const rels = Object.freeze(parseRelationships(await this.text(relsName), owner, { max: this.limits.maxPartElements, problem, budget: this.allRelBudget }).map((r) => Object.freeze(r)));
    this.allRelCache.set(owner, rels);
    return rels;
  }
}
