import { cfRuleProblem } from './cf-check';
import { CF_EXT_ID_URI, CF_GUID, CF_MODELLED_ATTRIBUTES, CF_OWN_ATTRIBUTES, MAX_CF_RAW_CHARS, readStartTag } from './cf-values';
import { flat } from './read/capped';
import { unsafeMarkup } from './opaque/closure';
import { namespaceOf, scanXml, type SaxAttrs } from './read/sax';
import { strictElementProblem } from './write/strict-xml';
import { isMain, namespaceCode, NOT_XML, type XmlElement } from './xml';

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
    // (only the text of an `ext` matters to the check: the schema allows none there; the text of an `id` is the GUID of the link to the Excel 2010 twin)
    text(chunk) {
      const top = stack[stack.length - 1];
      if (top !== undefined && (top.name === 'ext' || top.name === 'id') && top.text.length <= MAX_CF_RAW_CHARS) top.text += chunk;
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


/**
 * The `x14:id` link of a `cfRule`'s own extension list: the GUID when `ext` is the one extension with the uri `CF_EXT_ID_URI` holding only an `x14:id` with a GUID, `undefined` for anything else.
 * (The reader models the link as `extId`, and the writer makes it again from `extId`, so a rule kept as written is not given it twice.)
 */
export function extLink(ext: XmlElement): string | undefined {
  if (!isMain(ext) || ext.attrs.uri?.toUpperCase() !== CF_EXT_ID_URI || Object.keys(ext.attrs).length !== 1 || ext.children.length !== 1) return undefined;
  const id = ext.children[0];
  const text = id.text.trim();
  return id.name === 'id' && id.ns === 'x14' && Object.keys(id.attrs).length === 0 && id.children.length === 0 && CF_GUID.test(text) ? flat(text) : undefined;
}

/** What a rule kept as written holds that the editor does not model (see `ruleExtras`). */
export interface RuleExtras {
  /** Attributes for the start tag (a leading blank each): the namespace declarations of the text and the attributes the rule's type does not model. */
  attrs: string;
  /** The `ext` elements of its extension list as written, but the link to the Excel 2010 twin (`extLink`), which the model holds as `extId`. */
  exts: string[];
}

/**
 * What the text of a rule the editor MODELS holds beyond what the model holds, to be written beside the structured part (S17): the writer makes the formulas, thresholds, texts, colours and flags again from the model (a
 * structural edit changes a formula, which the old text does not know), so the text is used for these extras only, never for a value the model owns. The text has passed `cfRawProblem`, so it is one element and valid:
 * attributes of the schema that the type does not model (`percent` on an expression rule) and the extensions of the rule's own list. Whatever is inside a colour scale, data bar or icon set beyond the model (an extension of a
 * threshold) is not carried  (UNVERIFIED in Excel what it holds; the Excel 2010 form of a bar or set is the sheet's kept extension list, which is not touched). Linear: one scan, positions from the scanner. `writtenAs` is the type the writer writes the rule as (the text may say another: a peer's value), whose attributes the writer made itself and the text must not repeat.
 */
export function ruleExtras(raw: string, writtenAs?: string): RuleExtras {
  const none: RuleExtras = { attrs: '', exts: [] };
  const tag = readStartTag(raw);
  const tree = parseRuleXml(raw);
  if (tag === undefined || tree === undefined) return none;
  const allowed = CF_MODELLED_ATTRIBUTES.get(writtenAs ?? (tree.attrs.type as string)) ?? CF_OWN_ATTRIBUTES;
  const attrs = tag.attrs.filter((a) => (a.name.startsWith('xmlns:') ? true : !allowed.has(a.name) && a.name !== 'xmlns' && a.name !== 'type')).map((a) => ` ${a.text}`).join('');
  // (the spans of the `ext` elements of the first extension list, which is a child of the rule: found with the scanner's offsets, in the order of the tree's)
  const spans: Array<[number, number]> = [];
  let depth = 0;
  let list = false;
  let listDone = false;
  let open = 0;
  scanXml(raw, {
    open(name, _attrs, _selfClosing, start) {
      depth++;
      if (depth === 2 && name === 'extLst' && !listDone) list = true;
      else if (depth === 3 && list) open = start;
    },
    close(_name, end) {
      if (depth === 3 && list) spans.push([open, end]);
      else if (depth === 2 && list) {
        list = false;
        listDone = true;
      }
      depth--;
    },
  });
  const extLst = tree.children.find((c) => c.name === 'extLst');
  const exts: string[] = [];
  (extLst?.children ?? []).forEach((ext, i) => {
    // (the tree and the scan see the same elements, so there is a span for each `ext`)
    if (extLink(ext) === undefined) exts.push(raw.slice(spans[i][0], spans[i][1]));
  });
  return { attrs, exts };
}
