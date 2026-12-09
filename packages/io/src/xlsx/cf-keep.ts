import { cfRuleProblem } from './cf-check';
import { CF_OWN_ATTRIBUTES, MAX_CF_RAW_CHARS, readStartTag } from './cf-values';
import { unsafeMarkup } from './opaque/closure';
import { namespaceOf, scanXml, type SaxAttrs } from './read/sax';
import { strictElementProblem } from './write/strict-xml';
import { namespaceCode, NOT_XML, type XmlElement } from './xml';

// ---------------------------------------------------------------------------
// What a rule kept as written must be to be kept (S17): ONE predicate for the reader (which keeps the text of a rule the editor does not fully model), the writer (which writes it back) and the loss detector (which says
// which rules are kept), so the three agree by construction. A `cfRule` is kept only when it is one element of well-formed XML within `MAX_CF_RAW_CHARS` and valid against the schema of ECMA-376 (CT_CfRule and what is inside
// it, `cf-check.ts`; sml.xsd is the only text of the standard on hand, clause numbers not quoted), with the attributes the model owns (`priority`, `dxfId`, `stopIfTrue`) taken out of its start tag and a priority put in
// their place, since the writer makes those again. A rule that is not (a `type` the file format does not define, a value out of its enumeration, a child the schema does not have there) cannot be written back, so the reader
// does not keep it and the detector reports it (`xlsx.cf.unsupported`, lost). Part of the build (the reader and the writer use it).
// ---------------------------------------------------------------------------

/** A tree element as the readers make them: namespace as a code, attributes by local name, no text unless the caller adds it. */
export const cfElement = (name: string, ns: string, attrs: SaxAttrs): XmlElement => ({ name, ns, attrs: attrs as Record<string, string>, text: '', children: [] });

/**
 * The element tree of the text of one rule (a rule kept as written, which the writer checks before it writes it back): namespaces as codes, attributes by local name in null-prototype objects (a name of the
 * prototype is a name like any other), no text kept. The text is one element and as long as a rule may be (`MAX_CF_RAW_CHARS`), so the tree is small; `undefined` for text that is not XML or has no element.
 */
export function parseRuleXml(xml: string): XmlElement | undefined {
  const stack: XmlElement[] = [];
  let root: XmlElement | undefined;
  scanXml(xml, {
    open(name, attrs, _selfClosing, _start, _end, scope, qname) {
      const el = cfElement(name, namespaceCode(namespaceOf(scope, qname)), attrs);
      if (stack.length > 0) stack[stack.length - 1].children.push(el);
      else root ??= el;
      stack.push(el);
    },
    close() {
      stack.pop();
    },
    // (only the text of an `ext` matters to the check: the schema allows none there)
    text(chunk) {
      const top = stack[stack.length - 1];
      if (top !== undefined && top.name === 'ext' && top.text.length <= MAX_CF_RAW_CHARS) top.text += chunk;
    },
  });
  return root;
}

/** Why a rule as a tree (the element of the file, or the tree of a text) could not be written back as it is, or `undefined` when it can: the schema's check of it with the model's own attributes replaced. */
export function cfTreeProblem(rule: XmlElement | undefined): string | undefined {
  if (rule === undefined) return cfRuleProblem(rule);
  const attrs: Record<string, string> = Object.create(null);
  for (const key of Object.keys(rule.attrs)) if (!CF_OWN_ATTRIBUTES.has(key)) attrs[key] = rule.attrs[key];
  attrs.priority = '1';
  return cfRuleProblem({ ...rule, attrs });
}

/** Why the text of a rule kept as written cannot be written back, or `undefined` when it is one element that is valid (see the header). */
export function cfRawProblem(raw: string): string | undefined {
  if (raw.length > MAX_CF_RAW_CHARS) return `its original text is over ${MAX_CF_RAW_CHARS} characters`;
  if (NOT_XML.test(raw)) return 'its original text has a character XML cannot hold';
  const unsafe = unsafeMarkup(raw);
  if (unsafe !== undefined) return `its original text has ${unsafe}`;
  const strict = strictElementProblem(raw);
  if (strict !== undefined) return `its original text is not one element of XML: ${strict}`;
  // (the start tag is read by `readStartTag`, whose grammar is wider than the tokenizer's, so it reads what the tokenizer accepted; an attribute of another namespace on the rule is not one of CT_CfRule)
  const tag = readStartTag(raw) as NonNullable<ReturnType<typeof readStartTag>>;
  if (tag.attrs.some((a) => a.name.includes(':') && !a.name.startsWith('xmlns:'))) return 'its original text has an attribute with a prefix on the rule, which the schema has not';
  // (the same check of the tree as the detector makes of the file's element)
  const problem = cfTreeProblem(parseRuleXml(raw));
  return problem === undefined ? undefined : `its original text is not valid: ${problem}`;
}

/**
 * `xml` without its comments (a comment carries nothing and the writer's check does not allow one in the element it writes back; the detector reads the rule as a tree, which has none, so the two agree).
 * Linear: one pass with `indexOf`. The text is the scanner's, so a comment is closed; one that is not is left (the check refuses it).
 */
export function withoutComments(xml: string): string {
  let at = xml.indexOf('<!--');
  if (at < 0) return xml;
  let out = '';
  let from = 0;
  while (at >= 0) {
    const end = xml.indexOf('-->', at + 4);
    if (end < 0) break;
    out += xml.slice(from, at);
    from = end + 3;
    at = xml.indexOf('<!--', from);
  }
  return out + xml.slice(from);
}
