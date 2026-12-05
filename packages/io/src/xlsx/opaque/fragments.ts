import { namespaceOf, type SaxScope } from '../read/sax';
import { NS_MAIN, NS_R, xmlAttr } from '../write/xml';

// ---------------------------------------------------------------------------
// Elements of `worksheet` and `workbook` that are kept as written (S15). The parsed trees drop namespace declarations and attributes nobody
// read, so a fragment is cut from the part's own text, byte for byte, and made to stand alone: the namespaces the root declares and the
// fragment uses are put on its own tag, so the export can set it down inside a root of its own.
//
// All of it is linear in the text and bounded by the caller: the tag scanner below reads each character once and holds one tag at a time.
// ---------------------------------------------------------------------------

/** The relationships namespace of the strict variant of the format (the fragment is not kept: see `isKeptNamespace`), declared so it is recognised and refused, not read as another prefix. */
// network-allow: XML namespace identifier of the ISO strict variant, never requested
const NS_R_STRICT = 'http://purl.oclc.org/ooxml/officeDocument/relationships';
export const NS_MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';

/** Most attributes one tag of a fragment may have (the part scanner's limit, `MAX_ATTRIBUTES`, for the same reason). */
const MAX_TAG_ATTRIBUTES = 1024;

const ATTR = /\s*([^\s=/>]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/y;
const NAME = /[^\s/>]+/y;

/** The local part of a possibly prefixed name. */
const local = (name: string): string => name.slice(name.indexOf(':') + 1);

export interface FragmentTag {
  /** The name as written (`x14:slicer`). */
  name: string;
  /** Attributes as written, in order (`r:id`, `xmlns:x14`), values undecoded. */
  attrs: Array<[string, string]>;
}

/**
 * Call `onTag` for each start tag of `xml`, front to back. Comments, CDATA, processing instructions and declarations are skipped. Returns
 * `false` for markup this cannot follow (a tag cut short, a tag with over 1,024 attributes), `true` otherwise; it does not check that tags balance
 * (the part scanner has, before a fragment is cut out of it).
 */
export function scanTags(xml: string, onTag: (tag: FragmentTag) => void): boolean {
  const n = xml.length;
  let i = 0;
  while (i < n) {
    const lt = xml.indexOf('<', i);
    if (lt < 0) return true;
    i = lt + 1;
    const c = xml.charCodeAt(i);
    if (c === 63 /* ? */) {
      const end = xml.indexOf('?>', i);
      if (end < 0) return false;
      i = end + 2;
    } else if (c === 33 /* ! */) {
      const closer = xml.startsWith('!--', i) ? '-->' : xml.startsWith('![CDATA[', i) ? ']]>' : '>';
      const end = xml.indexOf(closer, i + 1);
      if (end < 0) return false;
      i = end + closer.length;
    } else if (c === 47 /* / */) {
      const end = xml.indexOf('>', i);
      if (end < 0) return false;
      i = end + 1;
    } else {
      NAME.lastIndex = i;
      const m = NAME.exec(xml);
      if (m === null) return false;
      i += m[0].length;
      const attrs: Array<[string, string]> = [];
      for (;;) {
        ATTR.lastIndex = i;
        const a = ATTR.exec(xml);
        if (a === null) break;
        if (attrs.length >= MAX_TAG_ATTRIBUTES) return false;
        i += a[0].length;
        attrs.push([a[1], a[2] ?? a[3]]);
      }
      const end = xml.indexOf('>', i);
      if (end < 0) return false;
      i = end + 1;
      onTag({ name: m[0], attrs });
    }
  }
  return true;
}

/** The prefix of a name as written (`''` for none). */
const prefixOf = (name: string): string => (name.includes(':') ? name.slice(0, name.indexOf(':')) : '');

/** The namespaces a name's prefix stands for in the declarations of a tag (`xmlns`, `xmlns:p`), as a map prefix to URI. */
function declarationsOf(tag: FragmentTag): Array<[string, string]> {
  const out: Array<[string, string]> = [];
  for (const [key, value] of tag.attrs) if (key === 'xmlns' || key.startsWith('xmlns:')) out.push([key === 'xmlns' ? '' : key.slice(6), value]);
  return out;
}

/**
 * The relationship ids a fragment names: the values of the attributes in the relationships namespace (`r:id`, `r:embed`, `r:link`...), in
 * the order found, each once; empty values (`r:id=""`) name nothing. `undefined` when the fragment cannot be read this way: markup the
 * tag scanner cannot follow, or a prefix that stands for the relationships namespace in one place and for another namespace in another
 * (which would make an attribute's meaning depend on where it is: not a file Excel writes).
 */
export function relationshipIds(xml: string, inherited: ReadonlyMap<string, string>): string[] | undefined {
  const relPrefixes = new Set<string>();
  const otherPrefixes = new Set<string>();
  const declare = (prefix: string, uri: string): void => {
    if (prefix !== '') (uri === NS_R || uri === NS_R_STRICT ? relPrefixes : otherPrefixes).add(prefix);
  };
  for (const [prefix, uri] of inherited) declare(prefix, uri);
  const found: Array<[string, string]> = [];
  const readable = scanTags(xml, (tag) => {
    for (const [prefix, uri] of declarationsOf(tag)) declare(prefix, uri);
    for (const [key, value] of tag.attrs) if (key.includes(':') && !key.startsWith('xmlns:')) found.push([prefixOf(key), value]);
  });
  if (!readable) return undefined;
  for (const prefix of relPrefixes) if (otherPrefixes.has(prefix)) return undefined;
  const ids: string[] = [];
  for (const [prefix, value] of found) if (relPrefixes.has(prefix) && value !== '' && !ids.includes(value)) ids.push(value);
  return ids;
}

/** The first of `names` that a fragment (an `mc:AlternateContent`) holds as an element, by local name. */
export function wrappedElement(xml: string, names: ReadonlySet<string>): string | undefined {
  let found: string | undefined;
  scanTags(xml, (tag) => {
    const name = local(tag.name);
    if (found === undefined && names.has(name)) found = name;
  });
  return found;
}

/**
 * `fragment` with the namespace declarations it needs added to its first tag: of those `declared` on the part's root, each that the tag does not
 * declare itself and that is not the default or `r` the writer's own root provides. A prefix's declaration is added when the prefix appears in the
 * fragment at all (in a name, or in an attribute value such as `Requires="x14"`), so the text stays small and nothing it uses is left out; a default
 * namespace other than the main one is always added (the fragment's own tag is a prefixed main element then, and what is inside it may not be).
 */
export function standalone(fragment: string, declared: ReadonlyMap<string, string>): string {
  const open = /^<[^\s/>]+/.exec(fragment) as RegExpExecArray;
  const head: FragmentTag = { name: open[0].slice(1), attrs: [] };
  let at = open[0].length;
  for (;;) {
    ATTR.lastIndex = at;
    const a = ATTR.exec(fragment);
    if (a === null) break;
    at += a[0].length;
    head.attrs.push([a[1], a[2] ?? a[3]]);
  }
  const own = new Set(declarationsOf(head).map(([prefix]) => prefix));
  let added = '';
  for (const [prefix, uri] of declared) {
    if (own.has(prefix) || (prefix === '' && uri === NS_MAIN) || (prefix === 'r' && uri === NS_R)) continue;
    if (prefix !== '' && !fragment.includes(prefix)) continue;
    added += ` ${prefix === '' ? 'xmlns' : `xmlns:${prefix}`}="${xmlAttr(uri)}"`;
  }
  return added === '' ? fragment : `${open[0]}${added}${fragment.slice(open[0].length)}`;
}

/** The namespaces `scope` declares, all of them, nearest first winning, as one map. */
export function declaredIn(scope: SaxScope | undefined): Map<string, string> {
  const out = new Map<string, string>();
  for (let s = scope; s !== undefined; s = s.parent) for (const [prefix, uri] of s.declared) if (!out.has(prefix)) out.set(prefix, uri);
  return out;
}

/**
 * The name a child of a part's root is kept under, from its local name and qualified name in the scope the scanner reports, or `undefined` when it is not
 * kept: an element of the main namespace that `wanted` lists, or an `mc:AlternateContent` (kept under that name; the caller finds what it wraps).
 */
export function keptElement(wanted: ReadonlySet<string>, name: string, scope: SaxScope | undefined, qname: string): string | undefined {
  const namespace = namespaceOf(scope, qname);
  if (namespace === NS_MAIN && wanted.has(name)) return name;
  return namespace === NS_MC && name === 'AlternateContent' ? name : undefined;
}
