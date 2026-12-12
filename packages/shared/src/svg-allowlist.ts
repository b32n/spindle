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

/** The largest `font-size` of an SVG that is drawn, as a multiple of the smaller side of its picture (the viewBox, else the width and height), after the scale of the transforms above the text: past it the SVG is over budget (a glyph that large is painted at its own cost, which grows with its size squared and has no bound). */
export const MAX_SVG_FONT_RATIO = 4;

/** The most distinct glyphs (a code point at a size) the text of an SVG that is drawn holds: the renderer makes each glyph once, and what that costs is the cost of the text. */
export const MAX_SVG_GLYPHS = 256;

/** The weight of an SVG whose text has no bound the model can state (a `font-size` that is not a plain number, a size past `MAX_SVG_FONT_RATIO`, more glyphs than `MAX_SVG_GLYPHS`, text in a nested `svg`, text in a root that slices): over every budget, so it is kept and not drawn (`xlsx.images.svgOverBudget`). */
export const SVG_UNBOUNDED_WEIGHT = 1e9;

/** The stops of a gradient up to which a stop costs `SVG_WEIGHTS.stop`; each stop past it is charged `SVG_WEIGHTS.stopsBeyondFixed` once. */
export const SVG_RICH_STOPS = 2;

/** The largest `font-size` of text the budget admits, as a multiple of the smaller side of its picture (after the scale of the transforms above it). Review 14: WebKit on the CI runner paints ASCII text of that size (n=5 to 23 glyphs) in at most 109 ms cold over every sweep (E2E runs 47863180064 to 47909732524), against 138 ms at 0.5, 232 at 0.75 and 279 at 2.67 (the same content paints in 126 and 279 ms in two runs: the larger the glyph, the more of the box it covers, and the first paint of it is the one that is slow). Text above it is a placeholder (`xlsx.images.svgOverBudget`). */
export const SVG_ADMIT_FONT_RATIO = 0.1;

/** The most distinct glyphs the text of an SVG that the budget admits holds (review 14: 23 of them at the admitted size painted in at most 109 ms cold on WebKit over every sweep). More is a placeholder. */
export const SVG_ADMIT_GLYPHS = 24;

/** The least a glyph is charged for its size, as a fraction of the picture squared: making one costs something at any size. */
export const SVG_GLYPH_FLOOR = 0.06;

/**
 * What the renderer spends on an SVG, in model milliseconds for each megapixel it is painted at, counted from the geometry while the document is tokenized (`stats.weight`). The weights were calibrated on system Chrome 156 in software
 * rendering, on payloads that cover all of the canvas (the worst a shape can do, which is what an element is taken to do here, whatever its box), and recalibrated in S16 review 12 from one cold sweep of every shape family of
 * S-FIO-36 on Chromium, Firefox and WebKit on the CI runner (E2E run 47853129148, the first paint on a fresh context, the maximum of each family over the engines and the attempts, WebKit the slowest): a bitmap is at most
 * `MAX_SVG_RASTER_PX` (0.4 MP), and a payload the budget admits of each family paints in at most 166 ms there (the 250 ms bound with a margin of 1.5) on every engine. Review 14: the same content paints 2 to 3 times slower in some CI runs than in others on WebKit, so the weights and the admission caps (`SVG_ADMIT_FONT_RATIO`, `SVG_ADMIT_GLYPHS`, `SVG_RICH_STOPS`) are set from the WORST cold first paint of each family over every E2E run from 47853129148 to 47909732524 (the table is in the pull request), not from the last run: a family that WebKit paints in more than 130 ms in any of them is admitted at a smaller n or size. The comments say what was measured when the weight was set;
 * a weight that was raised in review 12 says so. The flags (`stroke`, `evenodd`) are the document's: one stroke, or one `evenodd` rule, anywhere weighs every segment, so no inheritance is followed.
 */
export const SVG_WEIGHTS = {
  /** A segment of a path, or a point of a polyline or polygon, filled by the non-zero rule (measured 0.011 to 0.015 for each true segment in Chrome, 30,000 of them 372 ms; a plain path of 879 of them measured 174 ms in WebKit on CI, 75 of it the fixed cost: 0.06 puts it near 150). Review 12: from 0.06, for a bitmap of at most 0.4 MP, from the cold sweep on WebKit, the slowest engine. */
  segment: 0.155,
  /** More for each segment when any element strokes (0.046 to 0.09 for a thin or thick stroke, to 0.285 for a 900-unit stroke at 30,000 segments; the admitted range is a few hundred). Review 12: from 0.15, for a bitmap of at most 0.4 MP, from the cold sweep on WebKit, the slowest engine (0.26, 0.34: a clip of one path 171 ms; 0.4 after the third sweep: 162 and 157 ms for a clip of one path and of circles, near the margin). */
  stroke: 0.37,
  /** More for each segment when any element fills by `evenodd` (0.15 at 1,000 segments to 0.43 at 5,000, then flat). Review 12: from 0.4, for a bitmap of at most 0.4 MP, from the cold sweep on WebKit, the slowest engine. Raised to 0.65 so that the worst evenodd path the budget admits paints in under 200 ms cold in every sample of the WebKit runs of S-FIO-36 (the margin of the 250 ms bound, the first paint of the process aside). */
  evenodd: 0.65,
  /** Each painted element (shape or text): a full-cover rect 0.13 ms. */
  element: 0.3,
  /** More for each painted element when any element strokes: 0.26 ms for a full-cover rect with a 1e9 stroke. */
  elementStroke: 0.5,
  /** More for each painted element that has a gradient in scope (a gradient fill or stroke, set on it or on a group above it). A gradient paints on WebKit at a cost that does not shrink with the number of shapes and varies several-fold between runs of the same content, so the weight is a design constant: at 600 x 400 it leaves room for one painted shape with a gradient of two stops, and at 0.4 MP (1000 x 600) for a single rect and nothing more (any further element or path segment is over the budget, so a gradient logo of several shapes is a placeholder in a box of 0.4 MP or more), and a second shape is over the budget. */
  gradient: 105,
  /** More for each painted element with a gradient in scope when any gradient spreads (`reflect` or `repeat`) or has a focal point (`fx`, `fy`): 3.5 ms for each full-cover rect at 1500 x 1000 in Chrome, against 0.65 for a plain one, and 90 to 140 ms in WebKit (CI). */
  gradientSpread: 80,
  /** Once, when any gradient is in scope of an element: a gradient makes the bitmap costlier to encode (a rect of two stops, 28 ms at 1500 x 1000, 105 ms for 26 rects of random stops). */
  gradientFixed: 40,
  /** More for each painted element with a gradient in scope when any gradient is radial: 57 ms for each full-cover rect at 1500 x 1000 in WebKit on CI (a plain radial of 40 stops, 7 rects 401 ms), 0.7 in Chrome. Review 12: from 12 to 70 (round 14 tried 10, reverted), for a bitmap of at most 0.4 MP, from the cold sweep on WebKit, the slowest engine. */
  gradientRadial: 70,
  /** Once, when any gradient is radial and in scope of a shape: the first radial gradient a WebKit process paints costs 317 to 335 ms at 0.24 MP for a single rect of 40 stops, and the same for 7 rects (E2E runs 47853129148 and 47863180064; 120 and 70 ms for the next), whatever the content: nothing the model counts bounds it, so it is over the budget of any box (240 is the most a paint at a quarter of a megapixel may weigh, and the least this weighs with a shape) and a radial gradient is a placeholder, whatever its stops. Review 12: from 60. */
  gradientRadialFixed: 240,
  /** More for each stop of the richest gradient, for each element with a gradient in scope. Only a gradient of `SVG_RICH_STOPS` stops or fewer is admitted, so this is charged for those. */
  stop: 2.2,
  /** Once, when the richest gradient has more than `SVG_RICH_STOPS` stops: the first paint of a gradient of many stops on WebKit costs far more than that of two (the stops are made once for each new gradient, whatever the shapes), so a gradient of more stops is over the budget of any box (240 is the most a paint at a quarter of a megapixel may weigh). A logo or a badge with a gradient of two stops is not charged. */
  stopsBeyondFixed: 240,
  /** Once, when a painted shape has a gradient for its stroke: the first paint of a stroked shape with a gradient costs far more on WebKit than that of a filled one, whatever the stops and the number of shapes, so it is over the budget of any box (240, as `stopsBeyondFixed`) and a gradient stroke is a placeholder. A gradient fill is not charged it. */
  gradientStrokeFixed: 240,
  /** Each element whose `opacity` is not 1: the renderer paints it in a layer of the size of its box (1.5 to 4 ms for each full-cover element). Review 12: from 12, for a bitmap of at most 0.4 MP, from the cold sweep on WebKit, the slowest engine. Raised to 31 so that the worst group of layers the budget admits (4 groups, 5 rects) paints in under 200 ms cold in every sample of the WebKit runs of S-FIO-36. */
  layer: 31,
  /** Each element with a `fill-opacity` or `stroke-opacity` (0.2 ms). Review 12: from 1, for a bitmap of at most 0.4 MP, from the cold sweep on WebKit, the slowest engine. */
  alpha: 1.3,
  /** Each run of text (a `text` or a `tspan`: 0.06 to 0.34 ms for each, full-cover at size 1000). Review 12: from 3, for a bitmap of at most 0.4 MP, from the cold sweep on WebKit, the slowest engine. */
  run: 4.2,
  /** Each character of text that flows along its line (it is at most a line of the canvas, the rest is clipped: 1,900 of them at size 300 took 5 ms), times its size as a fraction of the picture, squared, and at least 1. Review 12: from 0.1, for a bitmap of at most 0.4 MP, from the cold sweep on WebKit, the slowest engine. */
  glyph: 0.14,
  /** Each character of text when any run places its characters one by one (a list in `x`, `y`, `dx`, `dy` or `rotate`): each can be full-cover (0.39 ms at size 1000 with a stroke). Review 12: from 1.6, for a bitmap of at most 0.4 MP, from the cold sweep on WebKit, the slowest engine. */
  glyphPlaced: 2.2,
  /** Each distinct glyph at or above U+0080 (the glyph is over the budget by `glyphFallbackFixed` anyway: the renderer makes it once, whether it is in the canvas or not), times its size as a fraction of the picture, squared (at least `SVG_GLYPH_FLOOR`). Review 12: from 20, for a bitmap of at most 0.4 MP, from the cold sweep on WebKit, the slowest engine (102, 125 after the second sweep: 12 and 300 px emoji at 190 and 173 ms; 150 after the third: one emoji of the size of the picture 184 ms, which is a placeholder now). */
  glyphDistinct: 150,
  /** Once, when the text holds a glyph at or above U+0080 (an emoji, a symbol, CJK, Cyrillic or even accented Latin): the first of them a WebKit process paints costs a large part of the 250 ms bound, far more than ASCII letters, whatever the glyph, its size and their number, more than any box may weigh (240 is the most a paint at a quarter of a megapixel may weigh), so that text is a placeholder (`xlsx.images.svgOverBudget`). Review 13: only ASCII text is admitted. */
  glyphFallbackFixed: 240,
  /** Each distinct glyph below U+0080, the same. */
  glyphAscii: 1,
  /** Once, when text is larger than `SVG_ADMIT_FONT_RATIO` or holds more distinct glyphs than `SVG_ADMIT_GLYPHS`: over the budget of any box (240, as `glyphFallbackFixed`), so that text is a placeholder. */
  textBeyondFixed: 240,
  /** More for each distinct glyph at or above U+0080 when any element strokes. Review 12: from 20, for a bitmap of at most 0.4 MP, from the cold sweep on WebKit, the slowest engine (102, 125 after the second sweep: 12 and 300 px emoji at 190 and 173 ms; 150 after the third: one emoji of the size of the picture 184 ms, which is a placeholder now). */
  glyphStroke: 28,
  /** Each use of a clip path, whatever it holds: 15 ms for a rect clipped by a circle at 1500 x 1000 in WebKit on CI (30 uses 442 ms), 0.3 in Chrome. Review 12: from 10, for a bitmap of at most 0.4 MP, from the cold sweep on WebKit, the slowest engine. */
  clipUse: 30,
  /** Each shape of a clip path, for each use of the clip path: a clip of a few shapes is applied once for each use, and a handful of shapes in a clip of three uses is as much as a paint at 0.4 MP may weigh. */
  clipElement: 4,
  /** Each segment of a clip path, for each use (more when any `clip-rule` is `evenodd`, `clipEvenodd`): a clip of one path painted in three uses is admitted up to a path of eight segments at 0.4 MP. */
  clipSegment: 1.4,
  clipEvenodd: 0.95,
} as const;

/** The attributes of a run of text that place its characters one by one when they hold a list. */
const PLACEMENT: readonly string[] = ['x', 'y', 'dx', 'dy', 'rotate'];

/** The `font-size` of text that sets none, in user units (`medium`). */
const DEFAULT_FONT_SIZE = 16;

/** The picture's smaller side, in user units, of a document that gives no size (a browser draws it 300 x 150). */
const DEFAULT_EXTENT = 150;

/** A plain number of user units: digits, a point, an exponent, and `px`; no other unit, no `em`, `%`, `calc` or `var`. */
const PLAIN_LENGTH = /^\+?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?(?:px)?$/;

/** The elements that paint (what the weights count as an element); a `tspan` is a run of its text, and a clip path's shapes are counted for each use of it. */
const PAINTED: ReadonlySet<string> = new Set(['path', 'rect', 'circle', 'ellipse', 'line', 'polyline', 'polygon', 'text']);

/** The commands and coordinate pairs of a path's data or a point list: the segments the renderer flattens (letters, and numbers by their own pattern). */
export function pathSegments(data: string): number {
  const commands = data.match(/[A-DF-Za-df-z]/g)?.length ?? 0;
  const numbers = data.match(/[-+]?(?:\d*\.\d+|\d+\.?)(?:[eE][-+]?\d+)?/g)?.length ?? 0;
  return commands + Math.ceil(numbers / 2);
}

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
  /** A gradient is in scope: a fill or stroke of this element or of one above it names one. */
  gradient: boolean;
  /** A gradient is the stroke of this element or of one above it. */
  strokeGradient: boolean;
  /** The `text` this element is or is in (a `tspan` is painted with it, so a gradient it sets is the cost of that text), `undefined` outside any. */
  text: Frame | undefined;
  /** A gradient of this element has been counted for it. */
  charged: boolean;
  /** The id of the clip path this element is in or is (`''` when it has none), `undefined` outside any. */
  clip: string | undefined;
  /** The stops of this element, when it is a gradient. */
  stops: number;
  /** The `font-size` in effect here, in user units (`NaN`: one that is not a plain number); and the scale of the transforms of this element and the ones above it. */
  size: number;
  scale: number;
}

/** The properties an element sets, from its attributes and from its `style` (already allowed): a later one over an earlier. */
function propertiesOf(attrs: ReadonlyArray<[string, string]>): Map<string, string> {
  const props = new Map<string, string>();
  for (const [name, value] of attrs) {
    if (name !== 'style') {
      props.set(name, value);
      continue;
    }
    for (const declaration of value.split(';')) {
      const at = declaration.indexOf(':');
      if (at >= 0) props.set(declaration.slice(0, at).trim(), declaration.slice(at + 1).trim());
    }
  }
  return props;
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
export function svgIsDrawable(text: string, given: Partial<SvgLimits> = {}, stats?: { elements: number; weight: number }): boolean {
  // (the data and the text are counted down in these copies)
  const limits: SvgLimits = { ...DEFAULT_LIMITS, ...given };
  let textLeft = limits.text;
  const refs: Reference[] = [];
  const ids = new Map<string, string>();
  let definitions = 0;
  // (what the paint weights count: `clips` by the id of the clip path, the flags are the document's)
  const tally: Tally = {
    segments: 0, elements: 0, gradients: 0, layers: 0, alphas: 0, runs: 0, stops: 0, stroke: false, evenodd: false, clipEvenodd: false, placed: false, spread: false, radial: false, strokeGradient: false,
    extent: DEFAULT_EXTENT, flow: 0, distinct: 0, distinctAscii: 0, glyphs: new Set(), beyond: false, unbounded: false, slice: false,
  };
  const clips = new Map<string, { elements: number; segments: number }>();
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
    if (chunk.trim() !== '') countText(chunk, stack[stack.length - 1], tally);
    if (lt < 0) {
      const ok = rooted && stack.length === 0 && refs.length <= limits.references && refs.every(([kind, id]) => (kind === 'clipPath' ? ids.get(id) === 'clipPath' : GRADIENTS.has(ids.get(id) ?? '')));
      if (ok && stats !== undefined) {
        stats.elements = count;
        stats.weight = paintWeight(tally, refs, clips);
      }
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
    const parent = stack[stack.length - 1] as Frame | undefined;
    const frame: Frame = { name: open[1], local: open[1], declared: new Map(), gradient: parent?.gradient ?? false, strokeGradient: parent?.strokeGradient ?? false, text: parent?.text, charged: false, clip: parent?.clip, stops: 0, size: parent?.size ?? DEFAULT_FONT_SIZE, scale: parent?.scale ?? 1 };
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
    countPaint(frame, propertiesOf(attrs), parent, tally, clips);
    TAG_END.lastIndex = i;
    const end = TAG_END.exec(text);
    if (end === null) return false;
    i = TAG_END.lastIndex;
    if (end[1] === '/') stack.pop();
  }
}

interface Tally {
  segments: number;
  elements: number;
  gradients: number;
  layers: number;
  alphas: number;
  runs: number;
  stops: number;
  stroke: boolean;
  evenodd: boolean;
  clipEvenodd: boolean;
  placed: boolean;
  /** Any gradient spreads or has a focal point. */
  spread: boolean;
  /** Any gradient is radial. */
  radial: boolean;
  /** A painted shape has a gradient for its stroke. */
  strokeGradient: boolean;
  /** The smaller side of the picture in user units (what a font size is a fraction of). */
  extent: number;
  /** The characters of text, each as many as its size (as a fraction of the picture, squared, at least 1) says. */
  flow: number;
  /** The distinct glyphs at or above U+0080, and below it, each as its size (as a fraction of the picture, squared) says. */
  distinct: number;
  distinctAscii: number;
  /** The distinct glyphs seen, by code point and size. */
  glyphs: Set<string>;
  /** The text is larger than `SVG_ADMIT_FONT_RATIO` or has more distinct glyphs than `SVG_ADMIT_GLYPHS` (`SVG_WEIGHTS.textBeyondFixed`). */
  beyond: boolean;
  /** The text has no bound the model can state (`SVG_UNBOUNDED_WEIGHT`). */
  unbounded: boolean;
  /** The root `preserveAspectRatio` slices: it scales the content by the larger of the two ratios of the box, which depends on a box the model does not see here, so text in it has no bound. */
  slice: boolean;
}

/** The smaller side of the picture: of the `viewBox`, else of the `width` and `height` when plain numbers; `0` when they are given and are not (so that no size of text is within it). */
function extentOf(props: ReadonlyMap<string, string>): number {
  const box = (props.get('viewBox') ?? '').trim().split(/[\s,]+/).map(Number);
  if (box.length === 4 && box[2] > 0 && box[3] > 0) return Math.min(box[2], box[3]);
  const sides = [props.get('width'), props.get('height')].filter((v): v is string => v !== undefined).map((v) => (PLAIN_LENGTH.test(v.trim()) ? Number.parseFloat(v) : 0));
  return sides.length === 0 ? DEFAULT_EXTENT : Math.min(...sides);
}

/** The most a `transform` list scales by (rotate and translate by 1; a matrix by the size of its columns, a skew by 1 over the cosine; `Infinity` for what is not a number). */
function scaleOf(transform: string): number {
  let scale = 1;
  for (const [, name, args] of transform.matchAll(/([A-Za-z]+)\(([^)]*)\)/g)) {
    const n = args.split(/[\s,]+/).filter((a) => a !== '').map(Number);
    let by = 1;
    const kind = name.toLowerCase();
    if (kind === 'scale') by = Math.max(Math.abs(n[0]), Math.abs(n[1] ?? n[0]));
    else if (kind === 'matrix') by = Math.hypot(n[0], n[1], n[2], n[3]);
    else if (kind === 'skewx' || kind === 'skewy') by = 1 / Math.abs(Math.cos((n[0] * Math.PI) / 180));
    scale *= Number.isNaN(by) ? Infinity : by;
  }
  return scale;
}

/** What a nested `svg` scales its content by: its `viewBox` into its `width` and `height`, which must then be plain numbers (`Infinity` when they are not, or are not there). */
function nestedScale(props: ReadonlyMap<string, string>): number {
  const box = (props.get('viewBox') ?? '').trim().split(/[\s,]+/).map(Number);
  if (box.length !== 4 || !(box[2] > 0 && box[3] > 0)) return 1;
  const [w, h] = [props.get('width'), props.get('height')].map((v) => (v !== undefined && PLAIN_LENGTH.test(v.trim()) ? Number.parseFloat(v) : Infinity));
  return Math.max(w / box[2], h / box[3]);
}

/** Adds the text of `chunk`, which is in `frame`, to `tally`: a character costs by the size of its glyph, a distinct glyph once for each size. */
function countText(chunk: string, frame: Frame, tally: Tally): void {
  if (frame.local !== 'text' && frame.local !== 'tspan') {
    // (a title or a description is not painted)
    tally.flow += chunk.length;
    return;
  }
  const ratio = (frame.size * frame.scale) / tally.extent;
  if (tally.slice || !(ratio <= MAX_SVG_FONT_RATIO)) {
    tally.unbounded = true;
    return;
  }
  const squared = ratio * ratio;
  if (ratio > SVG_ADMIT_FONT_RATIO) tally.beyond = true;
  for (const ch of chunk) {
    tally.flow += Math.max(1, squared);
    const code = ch.codePointAt(0) as number;
    if (/\s/.test(ch)) continue;
    const key = `${code}@${ratio}`;
    if (tally.glyphs.has(key)) continue;
    tally.glyphs.add(key);
    if (code >= 0x80) tally.distinct += Math.max(squared, SVG_GLYPH_FLOOR);
    else tally.distinctAscii += Math.max(squared, SVG_GLYPH_FLOOR);
  }
  if (tally.glyphs.size > SVG_ADMIT_GLYPHS) tally.beyond = true;
  if (tally.glyphs.size > MAX_SVG_GLYPHS) tally.unbounded = true;
}

/** Adds what the element `frame` (whose properties are `props`, its parent `parent`) costs to `tally`, and to the clip path it is in. */
function countPaint(frame: Frame, props: ReadonlyMap<string, string>, parent: Frame | undefined, tally: Tally, clips: Map<string, { elements: number; segments: number }>): void {
  if (parent === undefined) {
    tally.extent = extentOf(props);
    tally.slice = /\bslice\b/.test(props.get('preserveAspectRatio') ?? '');
  }
  else if (frame.local === 'svg') frame.scale *= nestedScale(props);
  const fontSize = props.get('font-size');
  if (fontSize !== undefined) frame.size = PLAIN_LENGTH.test(fontSize) ? Number.parseFloat(fontSize) : Number.NaN;
  const transform = props.get('transform');
  if (transform !== undefined) frame.scale *= scaleOf(transform);
  const stroke = props.get('stroke');
  if (stroke !== undefined && stroke !== 'none') tally.stroke = true;
  if (props.get('fill-rule') === 'evenodd') tally.evenodd = true;
  if (props.get('clip-rule') === 'evenodd') tally.clipEvenodd = true;
  if (frame.local === 'radialGradient') tally.radial = true;
  if (GRADIENTS.has(frame.local) && (['reflect', 'repeat'].includes(props.get('spreadMethod') ?? '') || props.has('fx') || props.has('fy'))) tally.spread = true;
  const opacity = props.get('opacity');
  if (opacity !== undefined && opacity !== '1') tally.layers++;
  if (props.has('fill-opacity') || props.has('stroke-opacity')) tally.alphas++;
  const strokesGradient = /url\(/i.test(props.get('stroke') ?? '');
  if (strokesGradient || /url\(/i.test(props.get('fill') ?? '')) frame.gradient = true;
  if (strokesGradient) frame.strokeGradient = true;
  if (frame.local === 'clipPath') {
    frame.clip = props.get('id') ?? '';
    clips.set(frame.clip, { elements: 0, segments: 0 });
  }
  // (a stop is never the root, so it has a parent)
  if (frame.local === 'stop') tally.stops = Math.max(tally.stops, ++(parent as Frame).stops);
  if (frame.local === 'text') frame.text = frame;
  if (frame.local === 'text' || frame.local === 'tspan') {
    tally.runs++;
    if (PLACEMENT.some((name) => /[\s,]/.test((props.get(name) ?? '').trim()))) tally.placed = true;
  }
  // (a `tspan` is not painted, but its gradient is paid for by the text it is in, once)
  if (frame.local === 'tspan' && frame.clip === undefined) countGradient(frame, frame.text ?? frame, tally);
  if (!PAINTED.has(frame.local)) return;
  const segments = pathSegments(`${props.get('d') ?? ''} ${props.get('points') ?? ''}`);
  if (frame.clip !== undefined) {
    // (a shape in a clip path is counted for each use of the clip path, below)
    const clip = clips.get(frame.clip) as { elements: number; segments: number };
    clip.elements++;
    clip.segments += segments;
    return;
  }
  tally.elements++;
  tally.segments += segments;
  countGradient(frame, frame, tally);
}

/** Counts the gradient in scope of `frame` once for the painted element `owner` (the element itself, or the text of a `tspan`), and a gradient stroke for the document. */
function countGradient(frame: Frame, owner: Frame, tally: Tally): void {
  if (frame.gradient && !owner.charged) {
    owner.charged = true;
    tally.gradients++;
  }
  if (frame.strokeGradient) tally.strokeGradient = true;
}

/** The paint weight of a document (`SVG_WEIGHTS`): its geometry as tallied, and each use of a clip path (`refs`) for what the clip holds. */
function paintWeight(t: Tally, refs: readonly Reference[], clips: ReadonlyMap<string, { elements: number; segments: number }>): number {
  const w = SVG_WEIGHTS;
  if (t.unbounded) return SVG_UNBOUNDED_WEIGHT;
  let weight = t.segments * (w.segment + (t.stroke ? w.stroke : 0) + (t.evenodd ? w.evenodd : 0)) + t.elements * (w.element + (t.stroke ? w.elementStroke : 0)) + t.gradients * (w.gradient + (t.spread ? w.gradientSpread : 0) + (t.radial ? w.gradientRadial : 0) + w.stop * t.stops) + (t.gradients > 0 ? w.gradientFixed + (t.radial ? w.gradientRadialFixed : 0) + (t.stops > SVG_RICH_STOPS ? w.stopsBeyondFixed : 0) + (t.strokeGradient ? w.gradientStrokeFixed : 0) : 0);
  weight += t.layers * w.layer + t.alphas * w.alpha + t.runs * w.run + t.flow * (t.placed ? w.glyphPlaced : w.glyph) + (t.distinct * (w.glyphDistinct + (t.stroke ? w.glyphStroke : 0))) + t.distinctAscii * w.glyphAscii + (t.distinct > 0 ? w.glyphFallbackFixed : 0) + (t.beyond ? w.textBeyondFixed : 0);
  for (const [kind, id] of refs) {
    if (kind !== 'clipPath') continue;
    const clip = clips.get(id) as { elements: number; segments: number };
    weight += w.clipUse + clip.elements * w.clipElement + clip.segments * (w.clipSegment + (t.clipEvenodd ? w.clipEvenodd : 0));
  }
  return weight;
}
