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

/** What in the declarations of a text makes it unsafe to hand on, or `undefined`: a document type declaration (`<!DOCTYPE`, whose internal subset declares entities that a reader downstream may expand: nested ones grow about 10^8 times) or an entity declaration (`<!ENTITY`). */
function unsafeDeclaration(text: string): string | undefined {
  if (/<!DOCTYPE/i.test(text)) return 'a document type declaration (<!DOCTYPE)';
  if (/<!ENTITY/i.test(text)) return 'an entity declaration (<!ENTITY)';
  return undefined;
}

/** A processing instruction in markup other than the XML declaration at the very start (`<?xml ...?>`; Office writes no other in a part of a package), or `undefined`. */
function unsafeInstruction(text: string): string | undefined {
  const declared = /^\uFEFF?\s*<\?xml[\s?]/.test(text.slice(0, 64));
  const first = text.indexOf('<?');
  if (first < 0) return undefined;
  const second = declared ? text.indexOf('<?', first + 2) : first;
  return second < 0 ? undefined : 'a processing instruction (<?)';
}

/**
 * What in the markup of a part that is kept as written makes it unsafe to hand on, or `undefined`: a document type declaration or an entity declaration, and
 * any processing instruction other than the XML declaration at the very start. No part of a workbook the editor writes has one, and the part is not rewritten,
 * so it would be written back as it came: it is left out instead. Found by plain searches, once each, front to back (the depth and the attributes of an element
 * are bounded by the scanner `isWellFormedText` runs, with the limits the other readers use).
 */
export function unsafeMarkup(text: string): string | undefined {
  return unsafeDeclaration(text) ?? unsafeInstruction(text);
}

/**
 * The parts that are binary by a positive signature of their first bytes (the kinds the closure keeps: images, OLE objects, an embedded package or workbook,
 * a PDF, gzip). A reader of XML does not take such a part for markup, so it is not searched. A part whose type says binary but that has no signature is not
 * trusted: it is searched like any other (a signature is not a name or a type, but a part that begins with one is not a document an XML parser reads).
 */
const SIGNATURES: ReadonlyArray<readonly number[]> = [
  [0x89, 0x50, 0x4e, 0x47], // PNG
  [0xff, 0xd8, 0xff], // JPEG
  [0x47, 0x49, 0x46, 0x38], // GIF
  [0x42, 0x4d], // BMP
  [0x49, 0x49, 0x2a, 0x00], // TIFF (little endian)
  [0x4d, 0x4d, 0x00, 0x2a], // TIFF (big endian)
  [0xd7, 0xcd, 0xc6, 0x9a], // WMF (placeable)
  [0x01, 0x00, 0x09, 0x00], // WMF
  [0x02, 0x00, 0x09, 0x00], // WMF
  [0x50, 0x4b], // ZIP, OPC (an embedded package or workbook)
  [0xd0, 0xcf, 0x11, 0xe0], // OLE2 compound file
  [0x25, 0x50, 0x44, 0x46], // PDF
  [0x1f, 0x8b], // gzip
];

function hasSignature(bytes: Uint8Array): boolean {
  // (EMF has its signature, " EMF", at byte 40 of the header, after the record type 1)
  if (bytes.length >= 44 && bytes[0] === 1 && bytes[1] === 0 && bytes[2] === 0 && bytes[3] === 0 && bytes[40] === 0x20 && bytes[41] === 0x45 && bytes[42] === 0x4d && bytes[43] === 0x46) return true;
  return SIGNATURES.some((sig) => bytes.length >= sig.length && sig.every((b, i) => bytes[i] === b));
}

/** The EBCDIC letters, digits and marks XML markup is written with (cp037 and cp500 agree on all but `!`, which is 0x5A in one and 0x4F in the other: both are read as `!`). */
const EBCDIC = (() => {
  const table = new Array<string>(256).fill('\u0000');
  const put = (from: number, chars: string): void => [...chars].forEach((c, i) => void (table[from + i] = c));
  put(0xc1, 'ABCDEFGHI');
  put(0xd1, 'JKLMNOPQR');
  put(0xe2, 'STUVWXYZ');
  put(0x81, 'abcdefghi');
  put(0x91, 'jklmnopqr');
  put(0xa2, 'stuvwxyz');
  put(0xf0, '0123456789');
  put(0x40, ' ');
  put(0x4b, '.');
  put(0x4c, '<');
  put(0x4f, '!');
  put(0x5a, '!');
  put(0x60, '-');
  put(0x61, '/');
  put(0x6d, '_');
  put(0x6e, '>');
  put(0x6f, '?');
  put(0x7a, ':');
  put(0x7d, "'");
  put(0x7e, '=');
  put(0x7f, '"');
  return table;
})();

/** Whether the bytes begin with the EBCDIC form of `<?xm` (after blanks): the one head an XML reader takes for EBCDIC (XML 1.0, appendix F). */
function ebcdicPrologue(bytes: Uint8Array): boolean {
  let at = 0;
  while (at < bytes.length && bytes[at] === 0x40) at++;
  return bytes[at] === 0x4c && bytes[at + 1] === 0x6f && bytes[at + 2] === 0xa7 && bytes[at + 3] === 0x94;
}

/** The EBCDIC encodings that are searched (the names `SEARCHED_ENCODING` has for them). */
const EBCDIC_ENCODING = /^(?:cp-?037|cp-?500|ibm-?037|ibm-?500|ebcdic-cp-(?:us|ca|nl|wt|ch))$/i;

/**
 * The ways a part can be read as text by a reader that detects its encoding from the bytes: as UTF-8 (or UTF-16 with a byte order mark), with every zero
 * byte left out (UTF-16 and UTF-32 of either order, with or without a mark, with white space or a zero byte before the document, at any alignment), and as
 * EBCDIC when it begins as the EBCDIC prologue does or when an XML declaration in one of the other views names an EBCDIC encoding (an ASCII declaration, then
 * bytes in EBCDIC: a reader may switch). A reader can take only one of them, but which is up to the bytes, so all are searched. `whole` is set for the
 * EBCDIC view of a declared encoding: its start is the ASCII declaration, not markup in that view, so all of it is searched.
 */
function textViews(bytes: Uint8Array): Array<{ text: string; whole: boolean }> {
  const views = [{ text: decodePart(bytes), whole: false }];
  if (bytes.includes(0)) views.push({ text: new TextDecoder('latin1').decode(bytes.filter((b) => b !== 0)), whole: false });
  const prologue = ebcdicPrologue(bytes);
  const declared = !prologue && views.some(({ text }) => EBCDIC_ENCODING.test(xmlDeclaration(markupFrom(text) ?? '')?.encoding ?? ''));
  if (prologue || declared) {
    let text = '';
    for (const b of bytes) text += EBCDIC[b];
    views.push({ text, whole: declared });
  }
  return views;
}

/** The text from the first `<` when only white space and the bytes of a byte order mark come before it (what a reader takes for the start of a document), else `undefined`. */
const markupFrom = (text: string): string | undefined => /^[\s\uFEFF\u00EF\u00BB\u00BF\u00FF\u00FE]*</.test(text) ? text.slice(text.indexOf('<')) : undefined;

/** The type of a part that is markup (legacy VML, XML): whatever its first bytes, a reader of it can take it for a document. */
const isMarkupType = (contentType: string): boolean => /vmldrawing|(?:\+xml|\/xml)$/i.test(contentType);

/** The encodings the views of `textViews` cover: Unicode, ASCII, the ISO-8859 and windows-125x pages (ASCII-compatible, the declarations are the same bytes), and the EBCDIC pages searched. */
const SEARCHED_ENCODING = /^(?:utf-?8|utf-?16(?:le|be)?|utf-?32(?:le|be)?|ucs-?[24]|us-ascii|ascii|iso[-_]?8859-\d{1,2}|windows-125\d|cp125\d|cp-?037|cp-?500|ibm-?037|ibm-?500|ebcdic-cp-(?:us|ca|nl|wt|ch))$/i;

/** The XML declaration as the XML 1.0 grammar has it (`XMLDecl`, productions 23 to 36): `<?xml` S version=quoted [S encoding=quoted] [S standalone=quoted] S? `?>`, quotes matched, names in that order and in lower case. */
const XML_DECLARATION = /^<\?xml[ \t\r\n]+version[ \t\r\n]*=[ \t\r\n]*(?:"1\.[0-9]+"|'1\.[0-9]+')(?:[ \t\r\n]+encoding[ \t\r\n]*=[ \t\r\n]*(?:"([A-Za-z][A-Za-z0-9._-]*)"|'([A-Za-z][A-Za-z0-9._-]*)'))?(?:[ \t\r\n]+standalone[ \t\r\n]*=[ \t\r\n]*(?:"(?:yes|no)"|'(?:yes|no)'))?[ \t\r\n]*\?>/;

/**
 * The XML declaration at the start of markup: `undefined` when the markup does not begin with `<?xml` (as a name: `<?xml-stylesheet` is another instruction),
 * `null` when it does and the declaration is not the one the XML grammar has (an unquoted or unterminated value, names out of order, another case: a
 * lenient reader may honour what a strict one refuses, so the part cannot be checked), else the encoding it names (`''` when it names none).
 */
function xmlDeclaration(markup: string): { encoding: string } | null | undefined {
  if (!/^<\?xml(?=[\s?])/i.test(markup)) return undefined;
  const match = XML_DECLARATION.exec(markup);
  return match ? { encoding: match[1] ?? match[2] ?? '' } : null;
}

/**
 * What in a kept part makes it unsafe to write back as it came, whatever its name or type (VML, an XML part under any extension, any encoding a reader
 * detects), or `undefined`. A part that begins with a binary signature (`SIGNATURES`) and has a type that is not markup is binary and is not searched; one
 * of a markup type (VML, XML) is searched all the same (it is no image, and a tolerant reader may skip a prefix), as a whole. Every other part is read in each
 * plausible encoding (`textViews`) and searched for a DOCTYPE and an entity declaration; where a view is markup, also for a processing instruction other
 * than the XML declaration (Office writes none in a part of a package), and its XML declaration must be the one the XML grammar has and name an encoding that is searched (`SEARCHED_ENCODING`:
 * UTF-7, ISO-2022, SCSU and the like are not decoded, so nothing hidden in them could be seen). A part of a markup content type (`contentType`) that has
 * a zero byte in its first KiB and is markup in no encoding cannot be checked and is refused as such; a part of any other type with no signature
 * (printer settings) is searched and kept.
 */
export function unsafeBytes(bytes: Uint8Array, contentType = ''): string | undefined {
  const markupType = isMarkupType(contentType);
  const signed = hasSignature(bytes);
  if (signed && !markupType) return undefined;
  let markup = false;
  for (const { text, whole } of textViews(bytes)) {
    const unsafe = unsafeDeclaration(text);
    if (unsafe !== undefined) return unsafe;
    const from = signed || whole ? text : markupFrom(text);
    if (from === undefined) continue;
    markup = true;
    const instruction = unsafeInstruction(from);
    if (instruction !== undefined) return instruction;
    const declaration = xmlDeclaration(from);
    if (declaration === null) return 'an XML declaration that is not the one the XML grammar has (it cannot be checked)';
    if (declaration !== undefined && declaration.encoding !== '' && !SEARCHED_ENCODING.test(declaration.encoding)) return `an XML declaration that names the encoding ${abbreviate(declaration.encoding)} (it cannot be checked)`;
  }
  if (!markup && markupType && bytes.subarray(0, 1024).includes(0)) return 'bytes that cannot be checked (a zero byte, and no encoding of markup)';
  return undefined;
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
  const unsafe = unsafeBytes(data, contentType);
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
