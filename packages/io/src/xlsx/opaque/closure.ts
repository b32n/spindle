import type { XlsxOpaqueDropReason, XlsxOpaqueRel } from '@b32nio/spindle-shared/export/xlsx';
import { isUnsafePartName } from '../../common/safe-zip';
import { abbreviate, flat } from '../read/capped';
import type { XlsxPackage } from '../read/package';
import { scanXml } from '../read/sax';
import { decodePart } from '../read/package';
import { isXmlContent, neverKept, safeExternalTarget } from './policy';

// ---------------------------------------------------------------------------
// The parts reachable from the roots of one kept element (S15): the closure of the relationships. It is computed whole before anything is
// kept, so an element is kept with everything it needs or not at all (a drawing without its chart is a file Excel repairs). Everything a file
// can make this do is bounded: parts per element, how deep relationships are followed, parts and bytes for the package (judged by the sizes the zip
// declares, before a byte is inflated), and each part is read once however many relationships name it.
// ---------------------------------------------------------------------------

/** Parts one kept element may gather, and how many relationships deep it may reach (a chart reaches its embedded workbook in one step). */
export const MAX_ROOT_PARTS = 256;
export const MAX_DEPTH = 8;

/** One part of a closure: its bytes, content type and relationships (targets named by part name, as the package spells them). */
export interface ClosurePart {
  name: string;
  bytes: Uint8Array;
  contentType: string;
  rels: XlsxOpaqueRel[];
}

export type ClosureFailure =
  | { ok: false; kind: 'limit'; what: string; detail: string }
  | { ok: false; kind: 'drop'; reason: XlsxOpaqueDropReason; detail: string };

export type Closure = { ok: true; parts: ClosurePart[] } | ClosureFailure;

/** What a closure may draw on: what was already kept (not walked again), the names that are the document's own structure, and what is left of the budgets. */
export interface ClosureBudget {
  /** Lower-cased names of parts already kept (their own closure is kept with them). */
  kept: ReadonlySet<string>;
  /** Lower-cased names of parts that are the workbook's own (sheets, styles, strings, theme, notes...): a relationship to one is not followed and the element is refused. */
  structural: ReadonlySet<string>;
  /** Bytes and parts that may still be kept in all. */
  bytes: number;
  parts: number;
  /** The most one part may be. */
  partBytes: number;
}

const failDrop = (reason: XlsxOpaqueDropReason, detail: string): ClosureFailure => ({ ok: false, kind: 'drop', reason, detail });
const failLimit = (what: string, detail: string): ClosureFailure => ({ ok: false, kind: 'limit', what, detail });

/** Whether a text is well-formed XML with a root (balanced, within the depth cap), by the forward scanner: no tree is built. */
export function isWellFormedText(text: string): boolean {
  let elements = 0;
  const ok = scanXml(text, { open: () => void elements++, close: () => undefined });
  return ok && elements > 0;
}

/** The same for the bytes of a part. */
export const isWellFormed = (bytes: Uint8Array): boolean => isWellFormedText(decodePart(bytes));

/**
 * What in the markup of a part that is kept as written makes it unsafe to hand on, or `undefined`: a document type declaration (`<!DOCTYPE`, whose internal
 * subset declares entities that a reader downstream may expand: nested ones grow about 10^8 times) or an entity declaration (`<!ENTITY`), and any processing
 * instruction other than the XML declaration at the very start (`<?xml ...?>`). No part of a workbook the editor writes has one, and the part is not rewritten,
 * so it would be written back as it came: it is left out instead. Found by plain searches, once each, front to back (the depth and the attributes of an element
 * are bounded by the scanner `isWellFormedText` runs, with the limits the other readers use).
 */
export function unsafeMarkup(text: string): string | undefined {
  if (/<!DOCTYPE/i.test(text)) return 'a document type declaration (<!DOCTYPE)';
  if (/<!ENTITY/i.test(text)) return 'an entity declaration (<!ENTITY)';
  const declared = /^\uFEFF?\s*<\?xml[\s?]/.test(text.slice(0, 64));
  const first = text.indexOf('<?');
  if (first < 0) return undefined;
  const second = declared ? text.indexOf('<?', first + 2) : first;
  return second < 0 ? undefined : 'a processing instruction (<?)';
}

/** The text of a part that is markup, by what it holds and not by its name or type: UTF-16 (a byte order mark, or `<` as the first character with a zero byte beside it), or UTF-8 text whose first character, after a byte order mark and white space, is `<`. Anything else (an image, printer settings, an OLE object) is binary and is `undefined`. */
export function markupText(bytes: Uint8Array): string | undefined {
  const head = bytes.length >= 2 ? [bytes[0], bytes[1]] : [];
  if (head[0] === 0x3c && head[1] === 0) return new TextDecoder('utf-16le').decode(bytes);
  if (head[0] === 0 && head[1] === 0x3c) return new TextDecoder('utf-16be').decode(bytes);
  const text = decodePart(bytes);
  return text.replace(/^[\uFEFF\s]+/, '').startsWith('<') ? text : undefined;
}

/** What in a kept part makes it unsafe to write back as it came, whatever its name or type (VML, an XML part under any extension, UTF-16 or UTF-8 with a byte order mark), or `undefined`: see `unsafeMarkup`; a binary part has none. */
export function unsafeBytes(bytes: Uint8Array): string | undefined {
  const text = markupText(bytes);
  return text === undefined ? undefined : unsafeMarkup(text);
}

/**
 * The closure of `roots` (part names, as relationship targets resolved them). Fails whole: a missing part, a target that is not a safe part
 * name or is the document's own, an unsafe external address, a part that is not well-formed XML, executable content (`neverKept`), too many parts or bytes.
 */
export async function closeOver(pkg: XlsxPackage, roots: readonly string[], budget: ClosureBudget, seen: Set<string>): Promise<Closure> {
  const found = new Map<string, ClosurePart>();
  let bytes = 0;
  let queue = roots.map((name) => ({ name, depth: 0 }));
  while (queue.length > 0) {
    const next: typeof queue = [];
    for (const { name, depth } of queue) {
      // (every part looked at, whether or not the element is kept: the reader tells the parts nothing names)
      seen.add((pkg.resolve(name) ?? name).toLowerCase());
      const part = await gather(pkg, name, found, budget, bytes);
      if ('ok' in part) {
        // (what the part that failed names is looked at too, one step: it is left out with the element, not an orphan of its own)
        for (const rel of await pkg.relsAll(name)) if (!rel.external) seen.add((pkg.resolve(rel.target) ?? rel.target).toLowerCase());
        return part;
      }
      if (part.part === undefined) continue;
      found.set(part.part.name.toLowerCase(), part.part);
      bytes += part.part.bytes.length;
      if (depth >= MAX_DEPTH && part.part.rels.some((r) => !r.external)) return failLimit('relationship chain', `relationships are followed ${MAX_DEPTH} levels deep at most`);
      for (const rel of part.part.rels) if (!rel.external) next.push({ name: rel.target, depth: depth + 1 });
    }
    queue = next;
  }
  return { ok: true, parts: [...found.values()] };
}

/** One part of the walk: `part` is undefined for one already kept or already found, or the failure. */
async function gather(pkg: XlsxPackage, name: string, found: Map<string, ClosurePart>, budget: ClosureBudget, used: number): Promise<{ part: ClosurePart | undefined } | ClosureFailure> {
  const lower = name.toLowerCase();
  if (budget.kept.has(lower) || found.has(lower)) return { part: undefined };
  const label = abbreviate(name);
  if (budget.structural.has(lower)) return failDrop('invalid', `it names ${label}, a part that is the workbook's own`);
  if (found.size >= MAX_ROOT_PARTS) return failLimit('parts', `more than ${MAX_ROOT_PARTS} parts reached from one element`);
  if (found.size >= budget.parts) return failLimit('parts', 'more parts than the package may keep');
  const exact = isUnsafePartName(name) ? undefined : pkg.resolve(name);
  if (exact === undefined) return failDrop('invalid', `it names ${label}, which is not a part of the package`);
  const contentType = pkg.contentType(exact) ?? 'application/octet-stream';
  const never = neverKept('', exact, contentType);
  if (never) return failDrop('never-kept', `it needs a ${never.what} (${label}), which is never kept`);
  const declared = pkg.declaredSize(exact);
  if (declared > budget.partBytes) return failLimit('part', `${label} is ${declared} bytes, over the ${budget.partBytes} a kept part may have`);
  if (used + declared > budget.bytes) return failLimit('parts', 'more bytes than the package may keep');
  const data = await pkg.bytes(exact);
  if (data === undefined) return failDrop('invalid', `${label} could not be read`);
  if (isXmlContent(contentType, exact)) {
    const text = decodePart(data);
    if (!isWellFormedText(text)) return failDrop('invalid', `${label} is not well-formed XML`);
  }
  // (every part, by its content: VML is not well-formed XML but a reader of it expands entities all the same)
  const unsafe = unsafeBytes(data);
  if (unsafe !== undefined) return failDrop('invalid', `${label} holds ${unsafe}, which is never kept`);
  const rels: XlsxOpaqueRel[] = [];
  for (const rel of await pkg.relsAll(exact)) {
    if (rel.external) {
      if (!safeExternalTarget(rel.target)) return failDrop('invalid', `${label} has a relationship to an address that is not kept (an unsafe scheme, a control character, or over 4,096 characters)`);
      rels.push({ id: rel.id, type: rel.type, target: flat(rel.target), external: true });
      continue;
    }
    const target = isUnsafePartName(rel.target) ? undefined : pkg.resolve(rel.target);
    if (target === undefined) return failDrop('invalid', `${label} has a relationship to ${abbreviate(rel.target)}, which is not a part of the package`);
    const refused = neverKept(rel.kind, target, pkg.contentType(target) ?? '');
    if (refused) return failDrop('never-kept', `${label} needs a ${refused.what} (${abbreviate(target)}), which is never kept`);
    rels.push({ id: rel.id, type: rel.type, target });
  }
  return { part: { name: exact, bytes: data, contentType: flat(contentType), rels } };
}
