import { NOT_XML } from '../xml';

// ---------------------------------------------------------------------------
// One element of XML text that is written as it is (a conditional format rule kept as written, S17), checked to be XML in the strict sense a parser of the file has to read it in: the readers of the editor are lenient (a stray `&`,
// an `<` in an attribute value, a repeated attribute and a prefix that stands for nothing are read, and a parser that refuses them refuses the whole file), so the text is held to the grammar here, by a tokenizer
// of its own: one element and nothing before or after it, tags of the form `<name attr="value"...>`, attribute values without `<` and with only the five predefined entities and valid character references, each
// attribute once, end tags that close the element that is open, every prefix declared on the element or one around it, no comment, CDATA section, document type or processing instruction (none is written back; a file Office
// writes has none in a rule), no character XML cannot hold, and nesting no deeper than `maxDepth`. Linear in the text; the sticky expressions below match one token each from a given place, so nothing is tried twice.
// ---------------------------------------------------------------------------

const NAME = '[A-Za-z_][A-Za-z0-9_.-]*';
const QNAME = `${NAME}(?::${NAME})?`;
const START_NAME = new RegExp(`<(${QNAME})`, 'y');
const ATTRIBUTE = new RegExp(`\\s+(${QNAME})\\s*=\\s*(?:"([^<"]*)"|'([^<']*)')`, 'y');
const TAG_END = /\s*(\/?)>/y;
const END_TAG = new RegExp(`</(${QNAME})\\s*>`, 'y');
const REFERENCE = /&(?:(#x[0-9A-Fa-f]{1,6}|#[0-9]{1,7})|amp|lt|gt|quot|apos);/g;

/** Whether a character reference (`#65`, `#x41`) is a character XML allows. */
function referenceOk(body: string): boolean {
  const code = body.startsWith('#x') ? parseInt(body.slice(2), 16) : Number(body.slice(1));
  return code === 9 || code === 10 || code === 13 || (code >= 0x20 && code <= 0xd7ff) || (code >= 0xe000 && code <= 0xfffd) || (code >= 0x10000 && code <= 0x10ffff);
}

/** Whether `text` has an `&` that does not start a valid reference. */
const badReference = (text: string): boolean => text.includes('&') && text.replace(REFERENCE, (_whole, numeric: string | undefined) => (numeric === undefined || referenceOk(numeric) ? '' : '&')).includes('&');

/** Why `xml` is not one element of strict XML (see the header), or `undefined` when it is. */
export function strictElementProblem(xml: string, maxDepth = 32): string | undefined {
  if (NOT_XML.test(xml)) return 'it has a character XML cannot hold';
  if (!xml.startsWith('<')) return 'it does not begin with an element';
  // the namespace prefixes in scope for each open element, and its name
  const open: Array<{ name: string; prefixes: ReadonlyMap<string, string> }> = [];
  const bound = (prefixes: ReadonlyMap<string, string>, prefix: string): boolean => prefix === 'xml' || prefixes.has(prefix);
  let at = 0;
  let closed = false;
  while (at < xml.length) {
    const lt = xml.indexOf('<', at);
    const text = xml.slice(at, lt < 0 ? xml.length : lt);
    if (text !== '') {
      if (open.length === 0) return 'it has text outside the element';
      if (badReference(text) || text.includes(']]>')) return 'it has text with an & that is not a reference, or ]]>';
    }
    if (lt < 0) break;
    at = lt;
    if (closed) return 'it has more than the one element';
    if (xml.startsWith('</', at)) {
      END_TAG.lastIndex = at;
      const m = END_TAG.exec(xml);
      const top = open.pop();
      if (m === null || top === undefined || m[1] !== top.name) return 'an end tag is not of the element that is open';
      at += m[0].length;
      if (open.length === 0) closed = true;
      continue;
    }
    // (a comment, a CDATA section, a document type and a processing instruction all begin `<!` or `<?`: none is a tag)
    START_NAME.lastIndex = at;
    const name = START_NAME.exec(xml);
    if (name === null) return 'it has markup that is not an element (a comment, CDATA, a document type or an instruction) or a tag that is not of the form <name attr="value">';
    at += name[0].length;
    const attrs = new Map<string, string>();
    const own = new Map<string, string>();
    for (;;) {
      ATTRIBUTE.lastIndex = at;
      const a = ATTRIBUTE.exec(xml);
      if (a === null) break;
      at += a[0].length;
      const value = a[2] ?? a[3];
      if (attrs.has(a[1])) return `the attribute ${a[1].slice(0, 40)} is there twice`;
      attrs.set(a[1], value);
      if (badReference(value)) return `the attribute ${a[1].slice(0, 40)} has an & that is not a reference`;
      if (a[1] === 'xmlns' || a[1].startsWith('xmlns:')) {
        if (a[1] !== 'xmlns' && value === '') return 'a prefix is declared as nothing';
        own.set(a[1] === 'xmlns' ? '' : a[1].slice(6), value);
      }
    }
    TAG_END.lastIndex = at;
    const end = TAG_END.exec(xml);
    if (end === null) return 'a tag is not of the form <name attr="value">';
    at += end[0].length;
    const outer = open.length === 0 ? new Map<string, string>() : open[open.length - 1].prefixes;
    const prefixes = own.size === 0 ? outer : new Map([...outer, ...own]);
    const prefixOf = (q: string): string | undefined => (q.includes(':') ? q.slice(0, q.indexOf(':')) : undefined);
    const elementPrefix = prefixOf(name[1]);
    if (elementPrefix !== undefined && !bound(prefixes, elementPrefix)) return `the prefix ${elementPrefix.slice(0, 40)} is not declared`;
    for (const key of attrs.keys()) {
      const prefix = prefixOf(key);
      if (prefix !== undefined && prefix !== 'xmlns' && !bound(prefixes, prefix)) return `the prefix ${prefix.slice(0, 40)} is not declared`;
    }
    if (end[1] === '/') {
      if (open.length === 0) closed = true;
      continue;
    }
    if (open.length >= maxDepth) return `it is nested deeper than ${maxDepth} elements`;
    open.push({ name: name[1], prefixes });
  }
  return open.length === 0 && closed ? undefined : 'an element is not closed';
}
