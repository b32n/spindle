// Whether an SVG is purely graphical (S16): decided on a real, bounded parse of the document as written, never on a copy with parts removed by a pattern. The document is walked once by a
// small tokenizer that accepts only well-formed XML made of what a picture needs and refuses everything else: so what a browser would load or run (a nested image, a style sheet, a script,
// a link, a filter whose cost is not bounded by its box) is not drawn because it is not on a list, not because a pattern failed to spell it.

/** The most elements of an SVG that is drawn (an injectable limit of `svgIsDrawable`): a logo or a chart is a few hundred. */
export const MAX_SVG_ELEMENTS = 5000;

/** The deepest nesting of an SVG that is drawn (an injectable limit of `svgIsDrawable`). */
export const MAX_SVG_DEPTH = 32;

/** The most references (`url(#id)` and `href="#id"`) an SVG that is drawn holds in all: each is a clip or a paint that the renderer applies again where it is used (an injectable limit of `svgIsDrawable`). */
export const MAX_SVG_REFERENCES = 32;

/** The most clip paths and gradients an SVG that is drawn defines in all (an injectable limit of `svgIsDrawable`). */
export const MAX_SVG_DEFINITIONS = 16;

/** The most characters of path data (`d` and `points`, all of them together) of an SVG that is drawn: a path costs the renderer in proportion to its segments (an injectable limit of `svgIsDrawable`). */
export const MAX_SVG_PATH_DATA = 100_000;

/** The most characters of text (in `text`, `tspan`, `title` and `desc`, all of them together) of an SVG that is drawn (an injectable limit of `svgIsDrawable`). */
export const MAX_SVG_TEXT = 2000;

/** The longest `transform` or `gradientTransform` of an SVG that is drawn: a list of a few transforms, not a thousand (an injectable limit of `svgIsDrawable`). */
export const MAX_SVG_TRANSFORM = 256;

export interface SvgLimits {
  elements: number;
  depth: number;
  references: number;
  definitions: number;
  pathData: number;
  text: number;
  transform: number;
}

const DEFAULT_LIMITS: SvgLimits = {
  elements: MAX_SVG_ELEMENTS,
  depth: MAX_SVG_DEPTH,
  references: MAX_SVG_REFERENCES,
  definitions: MAX_SVG_DEFINITIONS,
  pathData: MAX_SVG_PATH_DATA,
  text: MAX_SVG_TEXT,
  transform: MAX_SVG_TRANSFORM,
};

const SVG_NS = 'http://www.w3.org/2000/svg';
const XLINK_NS = 'http://www.w3.org/1999/xlink';

// Purely graphical elements. Not here, so never drawn: image, foreignObject, script, style, a, switch, animate*, set (they load or run), use, symbol, mask, pattern, marker (they repeat or nest
// what is drawn: the cost of the picture would not be bounded by its size), filter and every fe* (a blur over a large box costs the renderer more than the file costs to write), textPath.
const ELEMENTS: ReadonlySet<string> = new Set([
  'svg', 'g', 'defs', 'path', 'rect', 'circle', 'ellipse', 'line', 'polyline', 'polygon', 'text', 'tspan', 'title', 'desc', 'linearGradient', 'radialGradient', 'stop', 'clipPath',
]);

/** The elements whose text is drawn or read as a label: text anywhere else is not allowed. */
const TEXT_ELEMENTS: ReadonlySet<string> = new Set(['text', 'tspan', 'title', 'desc']);

// Presentation, geometry and paint attributes, and the same list names the properties a `style` may set (but `id`, `style` and `href`, which are not properties). Not here: `class`, `filter`, `mask`,
// `marker-*`, `stroke-dasharray` (a tiny dash on a long path is a loop for the renderer), event handlers, `src`.
const ATTRIBUTES: ReadonlySet<string> = new Set([
  'id', 'version', 'viewBox', 'preserveAspectRatio', 'width', 'height', 'x', 'y', 'x1', 'x2', 'y1', 'y2', 'cx', 'cy', 'r', 'rx', 'ry', 'fx', 'fy', 'd', 'points', 'transform', 'gradientTransform',
  'gradientUnits', 'spreadMethod', 'clipPathUnits', 'clip-path', 'clip-rule', 'offset', 'fill', 'fill-opacity', 'fill-rule', 'stroke', 'stroke-width', 'stroke-opacity', 'stroke-linecap',
  'stroke-linejoin', 'stroke-miterlimit', 'stop-color', 'stop-opacity', 'opacity', 'display', 'visibility', 'font-family', 'font-size', 'font-weight', 'font-style', 'text-anchor', 'dx', 'dy',
  'rotate', 'style', 'href',
]);

// What a value may be made of: no quote, no `&` (so no character reference and no entity), no `<`, no `/` (so no address, no `//`), no `@` (no `@import`), no backslash (no CSS escape).
/** The properties a `style` may set: the attributes of a drawing, as a property. */
const STYLE_PROPERTIES: ReadonlySet<string> = new Set([...ATTRIBUTES].filter((a) => !['id', 'style', 'href', 'version', 'viewBox', 'preserveAspectRatio'].includes(a)));

/** The elements that define what other elements refer to, and so are counted (`MAX_SVG_DEFINITIONS`). */
const GRADIENTS: ReadonlySet<string> = new Set(['linearGradient', 'radialGradient']);

// What a reference may name, by where it is: a paint is a gradient, a clip is a clip path. A reference that names anything else, or nothing in the document, is refused. A clip path (and what is in it)
// may not itself be clipped, so a clip is never a chain and what a clip costs is the cost of its own shapes.
const REFERENCE_KINDS: ReadonlyMap<string, 'gradient' | 'clipPath'> = new Map([['fill', 'gradient'], ['stroke', 'gradient'], ['href', 'gradient'], ['clip-path', 'clipPath']]);

const VALUE_CHARS = /^[A-Za-z0-9 \t\r\n.,:;#%()_+-]*$/;
const FRAGMENT = /^#[A-Za-z0-9_.-]+$/;
const NUMBERS = /^[0-9eE.,+\- %\t\r\n]*$/;
const CALLS: ReadonlySet<string> = new Set(['rgb', 'rgba', 'hsl', 'hsla', 'matrix', 'translate', 'scale', 'rotate', 'skewx', 'skewy']);
const VALUE_TOKENS: readonly string[] = ['data:', 'javascript:', 'http'];
const LETTER = /[A-Za-z]/;

const NAME = '[A-Za-z_][A-Za-z0-9_.-]*(?::[A-Za-z_][A-Za-z0-9_.-]*)?';
const XML_DECL = /<\?xml version=(["'])1\.[01]\1(?:[ \t\r\n]+encoding=(["'])[Uu][Tt][Ff]-8\2)?(?:[ \t\r\n]+standalone=(["'])(?:yes|no)\3)?[ \t\r\n]*\?>/y;
const OPEN = new RegExp(`<(${NAME})`, 'y');
const CLOSE = new RegExp(`</(${NAME})[ \\t\\r\\n]*>`, 'y');
const ATTRIBUTE = new RegExp(`[ \\t\\r\\n]+(${NAME})[ \\t\\r\\n]*=[ \\t\\r\\n]*(?:"([^"<]*)"|'([^'<]*)')`, 'y');
const TAG_END = /[ \t\r\n]*(\/?)>/y;
// (in a text: an `&` that is not one of the five predefined entities, and a backslash)
const TEXT_REFUSED = /&(?!(?:amp|lt|gt|quot|apos);)|\\/;

function callOk(name: string, arg: string): boolean {
  return name === 'url' ? FRAGMENT.test(arg) : CALLS.has(name) && NUMBERS.test(arg);
}

/** Whether every function in `v` is a colour or a transform on numbers, or a reference to a fragment of the document (`url(#id)`), and nothing else is in parentheses. A forward scan. */
function callsOk(v: string): boolean {
  let pos = 0;
  for (;;) {
    const open = v.indexOf('(', pos);
    const stray = v.indexOf(')', pos);
    if (open < 0) return stray < 0;
    if (stray >= 0 && stray < open) return false;
    let from = open;
    while (from > pos && LETTER.test(v[from - 1])) from--;
    const close = v.indexOf(')', open + 1);
    if (close < 0) return false;
    const arg = v.slice(open + 1, close);
    if (arg.includes('(') || !callOk(v.slice(from, open).toLowerCase(), arg)) return false;
    pos = close + 1;
  }
}

function valueOk(name: string, value: string): boolean {
  if (!VALUE_CHARS.test(value)) return false;
  if (name === 'href') return FRAGMENT.test(value);
  const lower = value.toLowerCase();
  return !VALUE_TOKENS.some((t) => lower.includes(t)) && callsOk(value);
}

type Reference = readonly ['gradient' | 'clipPath', string];

/** The `url(#id)` ids in `v` (callsOk has already allowed no other address in a call). */
function fragmentsOf(v: string): string[] {
  return [...v.matchAll(/url\(#([^)]*)\)/gi)].map((m) => m[1]);
}

/**
 * Whether `value` of the property `name` is allowed on an element named `local` (`clipped`: in a clip path or is one), with the references it makes added to `refs`. A style is checked
 * declaration by declaration, each property against the same list as an attribute and with the same rules (a `:` in a value is never plain).
 */
function propertyOk(local: string, clipped: boolean, name: string, value: string, refs: Reference[], limits: SvgLimits): boolean {
  if (name === 'style') {
    for (const declaration of value.split(';')) {
      if (declaration.trim() === '') continue;
      const at = declaration.indexOf(':');
      const property = declaration.slice(0, at).trim();
      const v = declaration.slice(at + 1).trim();
      if (at < 0 || v.includes(':') || !STYLE_PROPERTIES.has(property) || !propertyOk(local, clipped, property, v, refs, limits)) return false;
    }
    return true;
  }
  if (!valueOk(name, value)) return false;
  if ((name === 'd' || name === 'points') && (limits.pathData -= value.length) < 0) return false;
  if ((name === 'transform' || name === 'gradientTransform') && value.length > limits.transform) return false;
  if (name === 'clip-path' && clipped) return false;
  if (name === 'href') {
    if (!GRADIENTS.has(local)) return false;
    refs.push(['gradient', value.slice(1)]);
    return true;
  }
  const fragments = fragmentsOf(value);
  const kind = REFERENCE_KINDS.get(name);
  if (fragments.length > 0 && kind === undefined) return false;
  for (const id of fragments) refs.push([kind as 'gradient' | 'clipPath', id]);
  return true;
}

interface Frame {
  name: string;
  local: string;
  declared: Map<string, string>;
}

function resolve(stack: readonly Frame[], prefix: string): string | undefined {
  for (let k = stack.length - 1; k >= 0; k--) {
    const uri = stack[k].declared.get(prefix);
    if (uri !== undefined) return uri;
  }
  return undefined;
}

/**
 * Whether `text` is a well-formed SVG made only of drawn elements, allowed attributes and text where text is shown, within `limits`. Refuses a document type, an entity or character reference,
 * a CDATA section, a processing instruction (other than the plain XML declaration at the very start), a namespace other than the two exact ones, an element or attribute not listed, a value that
 * is not plain, a second root and anything after the root but white space and comments. Comments are skipped to their end and never read. A single forward pass over `text`.
 */
export function svgIsDrawable(text: string, given: Partial<SvgLimits> = {}, stats?: { elements: number }): boolean {
  // (the data and the text are counted down in these copies)
  const limits: SvgLimits = { ...DEFAULT_LIMITS, ...given };
  let textLeft = limits.text;
  const refs: Reference[] = [];
  const ids = new Map<string, string>();
  let definitions = 0;
  const n = text.length;
  let i = 0;
  if (text.startsWith('<?')) {
    XML_DECL.lastIndex = 0;
    const decl = XML_DECL.exec(text);
    if (decl === null) return false;
    i = XML_DECL.lastIndex;
  }
  const stack: Frame[] = [];
  let count = 0;
  let rooted = false;
  for (;;) {
    const lt = text.indexOf('<', i);
    const chunk = text.slice(i, lt < 0 ? n : lt);
    if (chunk.trim() !== '' && (stack.length === 0 || !TEXT_ELEMENTS.has(stack[stack.length - 1].local) || TEXT_REFUSED.test(chunk) || (textLeft -= chunk.length) < 0)) return false;
    if (lt < 0) {
      const ok = rooted && stack.length === 0 && refs.length <= limits.references && refs.every(([kind, id]) => (kind === 'clipPath' ? ids.get(id) === 'clipPath' : GRADIENTS.has(ids.get(id) ?? '')));
      if (ok && stats !== undefined) stats.elements = count;
      return ok;
    }
    if (text.startsWith('<!--', lt)) {
      const end = text.indexOf('-->', lt + 4);
      if (end < 0) return false;
      i = end + 3;
      continue;
    }
    if (text.startsWith('</', lt)) {
      CLOSE.lastIndex = lt;
      const close = CLOSE.exec(text);
      if (close === null || stack.length === 0 || stack[stack.length - 1].name !== close[1]) return false;
      stack.pop();
      i = CLOSE.lastIndex;
      continue;
    }
    OPEN.lastIndex = lt;
    const open = OPEN.exec(text);
    if (open === null || (rooted && stack.length === 0) || ++count > limits.elements || stack.length >= limits.depth) return false;
    i = OPEN.lastIndex;
    const frame: Frame = { name: open[1], local: open[1], declared: new Map() };
    const attrs: Array<[string, string]> = [];
    const seen = new Set<string>();
    for (;;) {
      ATTRIBUTE.lastIndex = i;
      const a = ATTRIBUTE.exec(text);
      if (a === null) break;
      if (seen.has(a[1])) return false;
      seen.add(a[1]);
      attrs.push([a[1], a[2] ?? a[3]]);
      i = ATTRIBUTE.lastIndex;
    }
    // (the namespaces of this element are known before its own name and attributes are resolved)
    for (const [name, value] of attrs) {
      if (name !== 'xmlns' && !name.startsWith('xmlns:')) continue;
      const prefix = name === 'xmlns' ? '' : name.slice(6);
      if (prefix === 'xml' || prefix === 'xmlns' || (name === 'xmlns' ? value !== SVG_NS : value !== SVG_NS && value !== XLINK_NS)) return false;
      frame.declared.set(prefix, value);
    }
    stack.push(frame);
    const colon = open[1].indexOf(':');
    const prefix = colon < 0 ? '' : open[1].slice(0, colon);
    frame.local = open[1].slice(colon + 1);
    if (resolve(stack, prefix) !== SVG_NS || !ELEMENTS.has(frame.local) || (!rooted && frame.local !== 'svg')) return false;
    rooted = true;
    if (frame.local === 'clipPath' || GRADIENTS.has(frame.local)) definitions++;
    if (definitions > limits.definitions) return false;
    const clipped = stack.some((f) => f.local === 'clipPath');
    for (const [name, value] of attrs) {
      if (name === 'xmlns' || name.startsWith('xmlns:')) continue;
      const c = name.indexOf(':');
      if (c < 0) {
        if (!ATTRIBUTES.has(name) || !propertyOk(frame.local, clipped, name, value, refs, limits)) return false;
        // (an id names one element, so that a reference names one)
        if (name === 'id') {
          if (ids.has(value)) return false;
          ids.set(value, frame.local);
        }
      } else {
        const p = name.slice(0, c);
        const local = name.slice(c + 1);
        const ok = p === 'xml' ? local === 'space' && (value === 'preserve' || value === 'default') : local === 'href' && resolve(stack, p) === XLINK_NS && FRAGMENT.test(value) && propertyOk(frame.local, clipped, 'href', value, refs, limits);
        if (!ok) return false;
      }
    }
    TAG_END.lastIndex = i;
    const end = TAG_END.exec(text);
    if (end === null) return false;
    i = TAG_END.lastIndex;
    if (end[1] === '/') stack.pop();
  }
}
