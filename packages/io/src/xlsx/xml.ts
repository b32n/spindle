import { parseXmlTree } from '../common/safe-xml';

// ---------------------------------------------------------------------------
// A small, safe XML tree for the XLSX loss detector. Same parser and approach as docx/xml-tree.ts
// (preserveOrder, no value coercion), turned into a plain element tree with namespaces resolved, so a
// producer that writes `<x:worksheet>` or an x14 extension under any prefix is read like the usual markup.
//
// Safety: the parser and its limits (no entity expansion, DOCTYPE removed, depth cap) are `common/safe-xml.ts`. The
// five predefined entities and numeric references are decoded here, one pass, with no recursion. Parsing
// never throws: damaged XML yields `null`.
// ---------------------------------------------------------------------------

export interface XmlElement {
  /** Local name, no prefix. */
  name: string;
  /** Short code for the namespaces the detector cares about, the raw URI for others, '' when none. */
  ns: string;
  /** Attributes by local name (a prefixed attribute loses its prefix unless an unprefixed one of that name exists). */
  attrs: Record<string, string>;
  /** Attributes in the officeDocument relationships namespace (`r:id`, `r:embed`) by local name, whatever prefix they were written with; absent when there are none. */
  rattrs?: Record<string, string>;
  /** Set (true) on an element with a `Requires` attribute (an `mc:Choice`) that `requiresX14` accepts under the namespace declarations in scope there: a flag, so no namespace map outlives the parse. */
  x14?: true;
  /** Concatenated character data directly inside the element. */
  text: string;
  children: XmlElement[];
}

/** The namespaces of the spreadsheet drawing (transitional and ISO strict), and of markup compatibility: what the drawing reader and the loss detector both look elements up by. */
export const NS_XDR = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
// network-allow: XML namespace identifier of the ISO strict variant, never requested
export const NS_XDR_STRICT = 'http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing';
export const NS_MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';

const NAMESPACES: Record<string, string> = {
  'http://schemas.openxmlformats.org/spreadsheetml/2006/main': 'main',
  // network-allow: XML namespace identifier of the ISO strict variant, never requested
  'http://purl.oclc.org/ooxml/spreadsheetml/main': 'main',
  'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main': 'x14',
  'http://schemas.microsoft.com/office/spreadsheetml/2010/11/main': 'x15',
  'http://schemas.microsoft.com/office/excel/2006/main': 'xm',
  [NS_MC]: 'mc',
  [NS_XDR]: 'xdr',
  [NS_XDR_STRICT]: 'xdr',
  'http://schemas.openxmlformats.org/package/2006/relationships': 'rel',
};

/** The x14 namespace of [MS-XLSX], where the `iconFilter` of a filter column lives. */
export const NS_X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';

/**
 * Whether a `Choice` of markup compatibility ([ISO/IEC 29500-3] 7.5) is one this code reads: its `Requires` names prefixes (whitespace-separated, at least one),
 * each of which must stand for the x14 namespace where the `Choice` is (`resolve` gives a prefix's namespace there). The one rule for reading and for detecting.
 */
export function requiresX14(requires: string | undefined, resolve: (prefix: string) => string | undefined): boolean {
  const prefixes = (requires ?? '').split(/\s+/).filter((r) => r !== '');
  return prefixes.length > 0 && prefixes.every((r) => resolve(r) === NS_X14);
}

/** The short code of a namespace (`main`, `x14`...), the URI for one this code does not name, `''` for none: the `ns` of an `XmlElement`. */
export const namespaceCode = (uri: string | undefined): string => (uri === undefined ? '' : Object.prototype.hasOwnProperty.call(NAMESPACES, uri) ? NAMESPACES[uri] : uri);

const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
// network-allow: XML namespace identifier of the ISO strict variant, never requested
const REL_NS_STRICT = 'http://purl.oclc.org/ooxml/officeDocument/relationships';

const ENTITY = /&(?:#(\d+)|#x([0-9a-fA-F]+)|(lt|gt|amp|quot|apos));/g;
const NAMED: Record<string, string> = { lt: '<', gt: '>', amp: '&', quot: '"', apos: "'" };

const replaceEntity = (whole: string, dec: string | undefined, hex: string | undefined, named: string | undefined): string => {
  if (named) return NAMED[named];
  const code = dec !== undefined ? Number(dec) : parseInt(hex as string, 16);
  return code > 0 && code <= 0x10ffff && !(code >= 0xd800 && code <= 0xdfff) ? String.fromCodePoint(code) : whole;
};

/** Characters decoded at a time: the callback's garbage and the intermediate strings of one `replace` stay this size, whatever the text's. */
export const ENTITY_WINDOW = 64 * 1024;

/**
 * The end of the window that starts at `from`: about `size` characters on, moved on past the `;` of a reference that the cut
 * would split (a `&` after the last `;` of the window has no `;` yet), so decoding windows one by one gives what decoding the whole
 * text would. Looking back is bounded by the window; a reference never ends at a `&`, so a stretch with no `;` extends the window
 * to the next one (or the end), which is linear in the text over all windows.
 */
function windowEnd(s: string, from: number, size: number): number {
  const cut = from + size;
  if (cut >= s.length) return s.length;
  for (let k = cut - 1; k >= from; k--) {
    const c = s.charCodeAt(k);
    if (c === 59 /* ; */) return cut;
    if (c === 38 /* & */) {
      const semicolon = s.indexOf(';', cut);
      return semicolon < 0 ? s.length : semicolon + 1;
    }
  }
  return cut;
}

/**
 * Decode the predefined and numeric character references; anything else (a DOCTYPE entity) stays as written. The text is decoded in
 * windows (`ENTITY_WINDOW`), so a part of 100 MB made of references costs the result and a window, not the intermediate strings of
 * one whole-text `replace` (several times the text).
 */
export function decodeEntities(s: string, size: number = ENTITY_WINDOW): string {
  if (!s.includes('&')) return s;
  if (s.length <= size) return s.replace(ENTITY, replaceEntity);
  const out: string[] = [];
  for (let from = 0; from < s.length; ) {
    const end = windowEnd(s, from, size);
    const piece = s.slice(from, end);
    out.push(piece.includes('&') ? piece.replace(ENTITY, replaceEntity) : piece);
    from = end;
  }
  return out.join('');
}

type RawNode = Record<string, unknown> & { ':@'?: Record<string, string> };

function convert(raw: RawNode[], scope: Map<string, string>): XmlElement[] {
  const out: XmlElement[] = [];
  for (const node of raw) {
    const tag = Object.keys(node).find((k) => k !== ':@');
    if (!tag || tag === '#text' || tag.startsWith('?') || tag.startsWith('!')) continue;
    const rawAttrs = node[':@'] ?? {};
    let inner = scope;
    for (const key of Object.keys(rawAttrs)) {
      if (key === '@_xmlns' || key.startsWith('@_xmlns:')) {
        if (inner === scope) inner = new Map(scope);
        inner.set(key === '@_xmlns' ? '' : key.slice(8), rawAttrs[key]);
      }
    }
    const colon = tag.indexOf(':');
    const uri = inner.get(colon < 0 ? '' : tag.slice(0, colon));
    const attrs: Record<string, string> = {};
    let rattrs: Record<string, string> | undefined;
    for (const key of Object.keys(rawAttrs)) {
      const name = key.slice(2);
      if (name === 'xmlns' || name.startsWith('xmlns:')) continue;
      const colon2 = name.indexOf(':');
      const local = name.slice(colon2 + 1);
      if (local === name || !(local in attrs)) attrs[local] = decodeEntities(rawAttrs[key]);
      if (colon2 > 0) {
        const attrUri = inner.get(name.slice(0, colon2));
        if (attrUri === REL_NS || attrUri === REL_NS_STRICT) (rattrs ??= {})[local] = decodeEntities(rawAttrs[key]);
      }
    }
    const kids = node[tag] as RawNode[];
    let text = '';
    for (const kid of kids) if ('#text' in kid) text += String(kid['#text']);
    out.push({
      name: tag.slice(colon + 1),
      ns: namespaceCode(uri),
      attrs,
      ...(rattrs ? { rattrs } : {}),
      ...('Requires' in attrs && requiresX14(attrs.Requires, (r) => inner.get(r)) ? { x14: true as const } : {}),
      text: decodeEntities(text),
      children: convert(kids, inner),
    });
  }
  return out;
}

/** Parse a part into its root element, or `null` when it is empty, not XML or too deeply nested. Never throws. */
export function parseXml(xml: string): XmlElement | null {
  const tree = parseXmlTree(xml);
  if (tree === null) return null;
  return convert(tree as RawNode[], new Map())[0] ?? null;
}

/** Main-namespace markup, tolerating a part that forgot to declare any namespace. */
export const isMain = (el: XmlElement): boolean => el.ns === 'main' || el.ns === '';

/** Direct children with a local name (any namespace). */
export function kids(el: XmlElement | undefined, name: string): XmlElement[] {
  return el ? el.children.filter((c) => c.name === name) : [];
}

export function kid(el: XmlElement | undefined, name: string): XmlElement | undefined {
  return el?.children.find((c) => c.name === name);
}

/**
 * Pre-order walk of the descendants (the element itself excluded). `mc:Fallback` branches are skipped: they repeat
 * what the matching `mc:Choice` holds, and counting both would double every object.
 */
export function walk(el: XmlElement | undefined, visit: (e: XmlElement) => void): void {
  if (!el) return;
  const stack: XmlElement[] = [...el.children].reverse();
  while (stack.length > 0) {
    const e = stack.pop() as XmlElement;
    if (e.name === 'Fallback' && e.ns === 'mc') continue;
    visit(e);
    for (let i = e.children.length - 1; i >= 0; i--) stack.push(e.children[i]);
  }
}

/** Every descendant with a local name (and optionally a namespace code), in document order. */
export function descendants(el: XmlElement | undefined, name: string, ns?: string): XmlElement[] {
  const found: XmlElement[] = [];
  walk(el, (e) => {
    if (e.name === name && (ns === undefined || e.ns === ns)) found.push(e);
  });
  return found;
}

/** An OOXML boolean attribute: `1` or `true`. */
export const isTrue = (v: string | undefined): boolean => v === '1' || v === 'true';

/** An OOXML boolean attribute that defaults to true: anything but `0` or `false`. */
export const isOn = (v: string | undefined): boolean => v !== '0' && v !== 'false';

/** Characters XML 1.0 cannot hold (controls other than tab, line feed and carriage return, the two non-characters, a lone surrogate). */
// eslint-disable-next-line no-control-regex -- the point of the expression: the characters XML 1.0 forbids
export const NOT_XML = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]|[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/;

const NOT_XML_ALL = new RegExp(NOT_XML.source, 'g');

/** `text` without the characters XML 1.0 cannot hold (a numeric reference such as `&#1;` decodes to one, and the editor's text can have them). */
export const stripNotXml = (text: string): string => (NOT_XML.test(text) ? text.replace(NOT_XML_ALL, '') : text);
