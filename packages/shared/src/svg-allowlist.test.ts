import {
  MAX_SVG_DEFINITIONS,
  MAX_SVG_DEPTH,
  MAX_SVG_ELEMENTS,
  MAX_SVG_FONT_RATIO,
  MAX_SVG_GLYPHS,
  MAX_SVG_PATH_DATA,
  MAX_SVG_REFERENCES,
  MAX_SVG_TEXT,
  MAX_SVG_TRANSFORM,
  pathSegments,
  SVG_ADMIT_FONT_RATIO,
  SVG_ADMIT_GLYPHS,
  SVG_GLYPH_FLOOR,
  SVG_RICH_STOPS,
  SVG_UNBOUNDED_WEIGHT,
  SVG_WEIGHTS as W,
  svgIsDrawable,
} from './svg-allowlist';
import { svgOverBudget } from './image-sniff';

const NS = 'xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink"';
const doc = (inner: string, attrs = ''): string => `<svg ${NS}${attrs}>${inner}</svg>`;
const PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGP4z8DwHwAFAAH/q842iQAAAABJRU5ErkJggg==';

// the payload of review 6: each clip path clips by the one before it, and each rect uses the last
const chain = (n: number, m: number): string =>
  doc(
    Array.from({ length: n }, (_, i) => `<clipPath id="c${i}"${i > 0 ? ` clip-path="url(#c${i - 1})"` : ''}><circle cx="1500" cy="1500" r="1499.00${i}"/></clipPath>`).join('') +
      `<rect width="3000" height="3000" clip-path="url(#c${n - 1})"/>`.repeat(m)
  );

describe('svgIsDrawable: a real parse against an allow-list', () => {
  it('has bounds with names', () => {
    expect(MAX_SVG_ELEMENTS).toBe(5000);
    expect(MAX_SVG_DEPTH).toBe(32);
    expect([MAX_SVG_REFERENCES, MAX_SVG_DEFINITIONS, MAX_SVG_PATH_DATA, MAX_SVG_TEXT, MAX_SVG_TRANSFORM]).toEqual([32, 16, 100_000, 2000, 256]);
  });

  const PLAIN: Array<[string, string]> = [
    ['a rectangle', doc('<rect width="9" height="9" fill="#ff0000"/>')],
    ['a gradient and a reference to it', doc('<defs><linearGradient id="g" gradientTransform="rotate(45)"><stop offset="0" stop-color="red"/><stop offset="1" stop-color="rgb(0, 0, 255)"/></linearGradient></defs><rect fill="url(#g)" width="9" height="9"/>')],
    ['a gradient that continues another by a link to it', doc('<linearGradient id="a" xlink:href="#b"/><radialGradient id="b" href="#a"/>')],
    ['text with the predefined entities, a title and a description', doc('<title>T &amp; U</title><desc>see http://example.com &lt;x&gt; &quot;&apos;</desc><text x="1" y="2" font-family="Arial" xml:space="preserve">hi <tspan dx="1">there</tspan></text>')],
    ['shapes and a clip path', doc('<clipPath id="c"><circle cx="1" cy="1" r="1"/></clipPath><g clip-path="url(#c)" transform="translate(1,2) scale(2)" opacity="0.5"><ellipse rx="1" ry="2"/><line x1="0" x2="1"/><polyline points="0,0 1,1"/><polygon points="0,0 1,1 2,0"/><path d="M0 0L9 9z" stroke="black" stroke-width="2"/></g>')],
    ['a style attribute of plain declarations, with white space and an empty one', doc('<rect style=" fill : red ;; stroke:#000; stroke-width:2;" width="1" height="1"/>')],
    ['a style that paints with a gradient', doc('<linearGradient id="g"/><rect style="fill:url(#g)" width="1" height="1"/>')],
    ['a clip path that is used by a shape and a group', doc('<clipPath id="c"><rect width="1" height="1"/></clipPath><rect clip-path="url(#c)"/><g style="clip-path:url(#c)"/>')],
    ['a clip path that is used before it is defined', doc('<rect clip-path="url(#c)"/><clipPath id="c"/>')],
    ['references at the limit', doc('<clipPath id="c"/>' + '<rect clip-path="url(#c)"/>'.repeat(32))],
    ['definitions at the limit', doc(Array.from({ length: 16 }, (_, k) => `<clipPath id="c${k}"/>`).join(''))],
    ['path data at the limit', doc(`<path d="${'M0 0 '.repeat(20_000)}"/>`)],
    ['a transform at the limit', doc(`<g transform="${'t'.repeat(256)}"/>`)],
    ['a nested svg', doc('<svg x="1" y="1" width="2" height="2"><rect/></svg>')],
    ['a comment that holds markup, quotes and a namespace declaration, which is never read', doc('<!-- xmlns=" --><rect width="1" height="1"/><!-- " --><!-- <image href="x"/> &#117; \\ -->')],
    ['a declaration, a byte order of nothing, comments around the root, single quotes and a prefix', `<?xml version='1.1' encoding="UTF-8" standalone="yes"?>\n<!-- a -->\n<s:svg xmlns:s='http://www.w3.org/2000/svg'  viewBox="0 0 1 1" >\n <s:rect\n  width='1'\n/>\n</s:svg>\n<!-- b -->\n`],
    ['a nested default namespace of the same address', doc('<g xmlns="http://www.w3.org/2000/svg"><rect/></g>')],
    ['a prefixed link', `<svg xmlns="http://www.w3.org/2000/svg" xmlns:x="http://www.w3.org/1999/xlink"><linearGradient id="a"/><linearGradient xlink:href="#a" x:href="#a" xmlns:xlink="http://www.w3.org/1999/xlink"/></svg>`],
  ];
  it.each(PLAIN)('draws %s', (_n, text) => {
    expect(svgIsDrawable(text)).toBe(true);
  });

  const HOSTILE: Array<[string, string]> = [
    // the payloads of review 5 (a comment or a text that holds `xmlns="` once made a pattern eat what came after it)
    ['r5: a nested image between two comments that hold xmlns="', `<svg xmlns="http://www.w3.org/2000/svg"><!-- xmlns=" --><image href='${PNG}'/><!-- " --></svg>`],
    ['r5: a style between two descriptions that hold xmlns="', doc(`<desc>xmlns="</desc><style>a{background:url(${PNG})}</style><desc>"</desc>`)],
    ['r5: both in one, with a namespace declaration as a value', doc(`<desc>xmlns='</desc><image href="${PNG}"/><desc>'</desc>`)],
    // what is not on the list
    ['a nested raster image', doc(`<image href="${PNG}" width="60000" height="60000"/>`)],
    ['an image element in another case', doc('<IMAGE width="1" height="1"/>')],
    ['a filter and a filter image', doc('<filter id="f"><feImage href="#x"/><feGaussianBlur stdDeviation="100000"/></filter><rect filter="url(#f)" width="9999999" height="1"/>')],
    ['foreignObject', doc('<foreignObject><div xmlns="http://www.w3.org/1999/xhtml"/></foreignObject>')],
    ['use', doc('<use href="#a"/>')],
    ['symbol', doc('<symbol id="s"/>')],
    ['mask', doc('<mask id="m"/>')],
    ['a script', doc('<script>alert(1)</script>')],
    ['a style element', doc('<style>.a { fill: url(#g) }</style>')],
    ['a link element', doc('<a href="#top"><rect/></a>')],
    ['a switch', doc('<switch/>')],
    ['an animation', doc('<rect><animate attributeName="x" to="1"/><set attributeName="x" to="1"/></rect>')],
    ['a text path', doc('<defs><path id="p" d="M0 0"/></defs><text><textPath href="#p">x</textPath></text>')],
    ['an iframe', doc('<iframe/>')],
    ['an element in the link namespace', doc('<xlink:rect/>')],
    ['an element with a prefix that is not bound', doc('<q:rect/>')],
    ['a root that is not svg', `<g xmlns="http://www.w3.org/2000/svg"/>`],
    ['an svg with no namespace', '<svg><rect/></svg>'],
    ['no root at all', ''],
    ['only a comment', '<!-- x -->'],
    // markup that is not plain well-formed XML
    ['decimal references in the text of a title', doc('<title>&#104;ttp</title>')],
    ['a hex reference in upper case', doc('<desc>&#X75;rl(x)</desc>')],
    ['an entity that is not predefined', doc('<text>&nbsp;</text>')],
    ['a predefined entity in the wrong case', doc('<text>&AMP;</text>')],
    ['an ampersand with no entity', doc('<text>a & b</text>')],
    ['a backslash in a text', doc('<text>\\75</text>')],
    ['a named entity with no semicolon', doc('<text>&amp</text>')],
    ['a reference in an attribute', doc('<rect fill="u&#114;l(http://example.com/x)"/>')],
    ['a CDATA section', doc('<style><![CDATA[a{b:url(x)}]]></style>')],
    ['a CDATA section in a text', doc('<text><![CDATA[hi]]></text>')],
    ['a document type', '<!DOCTYPE svg [<!ELEMENT a ANY>]>' + doc('')],
    ['an entity declaration', doc('<!ENTITY x "y">')],
    ['a processing instruction inside', doc('<?xml-stylesheet href="x.css"?>')],
    ['a declaration that is not the first thing', ' <?xml version="1.0"?>' + doc('')],
    ['a declaration that names another encoding', '<?xml version="1.0" encoding="UTF-16"?>' + doc('')],
    ['a declaration that is cut', '<?xml version="1.0"' + doc('')],
    ['a comment that never ends', doc('<!-- x')],
    ['a tag that never ends', '<svg xmlns="http://www.w3.org/2000/svg"'],
    ['a tag cut after the name', '<svg'],
    ['a document cut before the end', '<svg xmlns="http://www.w3.org/2000/svg"><g>'],
    ['a close tag with no open', doc('') + '</svg>'],
    ['a close tag of another name', '<svg xmlns="http://www.w3.org/2000/svg"><g></svg>'],
    ['a close tag that is cut', '<svg xmlns="http://www.w3.org/2000/svg"></svg'],
    ['a less-than sign with no name', doc('< rect/>')],
    ['a second root', doc('') + doc('')],
    ['text after the root', doc('') + 'x'],
    ['text before the root', 'x' + doc('')],
    ['text in a rectangle', doc('<rect>hi</rect>')],
    ['text in a group', doc('<g>hi</g>')],
    ['a repeated attribute', doc('<rect width="1" width="2"/>')],
    ['attributes with no space between them', doc('<rect width="1"height="2"/>')],
    ['an attribute with no quotes', doc('<rect width=1/>')],
    ['a less-than sign in a value', doc('<rect fill="a<b"/>')],
    // namespaces
    ['a default namespace that is not svg', `<svg xmlns="http://www.w3.org/1999/xhtml"/>`],
    ['an unknown namespace on a prefix', doc('<g xmlns:q="http://example.com/"/>')],
    ['the svg address under the xml prefix', doc('<g xmlns:xml="http://www.w3.org/2000/svg"/>')],
    ['the svg address under xmlns', doc('<g xmlns:xmlns="http://www.w3.org/2000/svg"/>')],
    ['a default namespace of the link address', `<svg xmlns="http://www.w3.org/1999/xlink"/>`],
    ['a nested default namespace that is another one', doc('<g xmlns="http://www.w3.org/1999/xhtml"><rect/></g>')],
    ['an empty namespace declaration', doc('<g xmlns=""/>')],
    ['a link with a prefix that is not the link namespace', doc('<linearGradient q:href="#a" xmlns:q="http://www.w3.org/2000/svg"/>')],
    ['a prefixed attribute that is not a link', doc('<rect xlink:title="a"/>')],
    ['a prefixed attribute with a prefix that is not bound', doc('<rect q:fill="red"/>')],
    ['xml:space with another value', doc('<text xml:space="x"/>')],
    ['xml:base', doc('<rect xml:base="x"/>')],
    // attributes
    ['a class', doc('<rect class="a"/>')],
    ['an event handler', doc('<rect onload="alert(1)"/>')],
    ['a src', doc('<rect src="x"/>')],
    ['a filter attribute', doc('<rect filter="url(#f)"/>')],
    ['a mask attribute', doc('<rect mask="url(#m)"/>')],
    ['a dash array', doc('<path d="M0 0L9 9" stroke-dasharray="0.0001"/>')],
    ['a link to a file', doc('<linearGradient href="x.svg"/>')],
    ['an external link', doc('<linearGradient xlink:href="http://example.com/x"/>')],
    ['a link that is a data URL', doc(`<linearGradient href="${PNG}"/>`)],
    ['a link to a fragment with something after it', doc('<linearGradient href="#x y"/>')],
    ['a data URL in a value', doc('<rect fill="data:text/plain,1"/>')],
    ['a data URL in a value in upper case', doc('<rect fill="DATA:x"/>')],
    ['javascript in a value', doc('<rect fill="javascript:alert(1)"/>')],
    ['an address in a value', doc('<rect fill="http"/>')],
    ['a protocol-relative address in a value', doc('<rect fill="//example.com/x"/>')],
    ['an import in a value', doc('<rect style="@import x"/>')],
    ['a backslash in a value', doc('<rect style="fill:\\72ed"/>')],
    ['a quote in a value', doc("<rect font-family='a\"b'/>")],
    ['a url that is not a fragment', doc('<rect fill="url(x.png)"/>')],
    ['a url with a quote', doc('<rect fill="url(\'#a\')"/>')],
    ['a url with nothing in it', doc('<rect fill="url()"/>')],
    ['a url that is spelled in upper case with a data URL', doc(`<rect style="fill:URL(${PNG})"/>`)],
    ['image-set in a style', doc('<rect style="background:image-set(a 1x)"/>')],
    ['a function that is not listed', doc('<rect style="background:cross-fade(red, blue)"/>')],
    ['a colour whose arguments are not numbers', doc('<rect fill="rgb(a,b,c)"/>')],
    ['a nested call', doc('<rect transform="translate(scale(1))"/>')],
    ['a call that is not closed', doc('<rect transform="translate(1"/>')],
    ['a closing parenthesis alone', doc('<rect transform="1)"/>')],
    ['a closing parenthesis before a call', doc('<rect transform=") translate(1)"/>')],
    ['a closing parenthesis after a call', doc('<rect transform="translate(1))"/>')],
    // review 6: render cost by references (a chain of clip paths and many shapes that use the last costs the product of the two)
    ['r6: a chain of 300 clip paths and 300 rects that use the last (N = M = 300, 46 KB, 9 to 19 s in Chrome)', chain(300, 300)],
    ['r6: the same at N = M = 600', chain(600, 600)],
    ['a chain of two clip paths', doc('<clipPath id="a"/><clipPath id="b" clip-path="url(#a)"/><rect clip-path="url(#b)"/>')],
    ['a clip path that clips itself', doc('<clipPath id="a" clip-path="url(#a)"/>')],
    ['a clip path that clips by the style', doc('<clipPath id="a"/><clipPath id="b" style="clip-path:url(#a)"/>')],
    ['a clip inside a clip path (a shape of it clipped by another clip path)', doc('<clipPath id="a"/><clipPath id="b"><circle clip-path="url(#a)"/></clipPath>')],
    ['a clip inside a group of a clip path', doc('<clipPath id="a"/><clipPath id="b"><g><circle style="clip-path:url(#a)"/></g></clipPath>')],
    ['more references than the limit', doc('<clipPath id="c"/>' + '<rect clip-path="url(#c)"/>'.repeat(33))],
    ['more references than the limit, of gradient paints', doc('<linearGradient id="g"/>' + '<rect fill="url(#g)" stroke="url(#g)"/>'.repeat(17))],
    ['more definitions than the limit', doc(Array.from({ length: 17 }, (_, k) => `<linearGradient id="g${k}"/>`).join(''))],
    ['more definitions than the limit, clip paths and gradients together', doc(Array.from({ length: 9 }, (_, k) => `<clipPath id="c${k}"/><radialGradient id="g${k}"/>`).join(''))],
    ['a reference to nothing', doc('<rect clip-path="url(#nothing)"/>')],
    ['a paint that names nothing', doc('<rect fill="url(#nothing)"/>')],
    ['a gradient link to nothing', doc('<linearGradient href="#nothing"/>')],
    ['a prefixed gradient link to nothing', doc('<linearGradient xlink:href="#nothing"/>')],
    ['a clip that names a gradient', doc('<linearGradient id="g"/><rect clip-path="url(#g)"/>')],
    ['a paint that names a clip path', doc('<clipPath id="c"/><rect fill="url(#c)"/>')],
    ['a stroke that names a rect', doc('<rect id="r"/><rect stroke="url(#r)"/>')],
    ['a gradient link that names a clip path', doc('<clipPath id="c"/><linearGradient href="#c"/>')],
    ['a reference in the style to nothing', doc('<rect style="fill:url(#nothing)"/>')],
    ['a reference in an attribute that takes no reference', doc('<linearGradient id="g"/><rect stop-color="url(#g)"/>')],
    ['a reference in a style property that takes no reference', doc('<linearGradient id="g"/><rect style="font-family:url(#g)"/>')],
    ['a reference in the path data', doc('<linearGradient id="g"/><path d="url(#g)"/>')],
    ['a link on a shape', doc('<rect id="r"/><rect href="#r"/>')],
    ['a link on a group', doc('<clipPath id="c"/><g xlink:href="#c"/>')],
    ['two elements with one id', doc('<clipPath id="c"/><clipPath id="c"/>')],
    ['two shapes with one id', doc('<rect id="a"/><rect id="a"/>')],
    ['path data over the limit', doc(`<path d="${'M0 0 '.repeat(25_000)}"/>`)],
    ['path data over the limit in two paths', doc(`<path d="${'M0 0 '.repeat(12_500)}"/><polyline points="${'0,0 '.repeat(12_500)}"/>`)],
    ['a transform over the limit', doc(`<g transform="${'t'.repeat(257)}"/>`)],
    ['a gradient transform over the limit', doc(`<linearGradient gradientTransform="${'t'.repeat(257)}"/>`)],
    ['text over the limit', doc(`<text>${'a'.repeat(2001)}</text>`)],
    ['text over the limit in many runs', doc(`<text>${'<tspan>aaaaaaaaaa</tspan>'.repeat(201)}</text>`)],
    // review 6: the stated rules hold in a style as in an attribute
    ['a dash array in a style', doc('<path d="M0 0L9 9" style="stroke-dasharray:0.0004;stroke-width:40;stroke-linecap:round"/>')],
    ['a filter in a style', doc('<rect style="filter:url(#f)"/>')],
    ['a mask in a style', doc('<rect style="mask:url(#m)"/>')],
    ['a marker in a style', doc('<rect style="marker-end:url(#m)"/>')],
    ['a property that is not on the list in a style', doc('<rect style="fill:red;background:red"/>')],
    ['a property in another case in a style', doc('<rect style="STROKE-DASHARRAY:1"/>')],
    ['an id in a style', doc('<rect style="id:a"/>')],
    ['a href in a style', doc('<rect style="href:#a"/>')],
    ['a style in a style', doc('<rect style="style:fill:red"/>')],
    ['a declaration with no colon', doc('<rect style="fill"/>')],
    ['a declaration with a second colon', doc('<rect style="fill:red:blue"/>')],
    ['a declaration that starts with a colon', doc('<rect style=":red"/>')],
    ['a function that is not a colour in a style', doc('<rect style="fill:calc(1 + 2)"/>')],
    ['a clip path in a style inside a clip path', doc('<clipPath id="a"/><clipPath id="b"><rect style="clip-path:url(#a)"/></clipPath>')],
  ];
  it.each(HOSTILE)('does not draw %s', (_n, text) => {
    expect(svgIsDrawable(text)).toBe(false);
  });

  it('is bounded in elements and in depth, by limits it takes', () => {
    expect(svgIsDrawable(doc('<rect/>'.repeat(4999)))).toBe(true);
    expect(svgIsDrawable(doc('<rect/>'.repeat(5000)))).toBe(false);
    expect(svgIsDrawable(doc('<rect/>'.repeat(3)), { elements: 4, depth: 9 })).toBe(true);
    expect(svgIsDrawable(doc('<rect/>'.repeat(3)), { elements: 3, depth: 9 })).toBe(false);
    expect(svgIsDrawable(doc('<g>'.repeat(31) + '</g>'.repeat(31)))).toBe(true);
    expect(svgIsDrawable(doc('<g>'.repeat(32) + '</g>'.repeat(32)))).toBe(false);
    expect(svgIsDrawable(doc('<g><g/></g>'), { elements: 9, depth: 3 })).toBe(true);
    expect(svgIsDrawable(doc('<g><g/></g>'), { elements: 9, depth: 2 })).toBe(false);
  });

  it('reads a long run of letters or parentheses in one pass', () => {
    const t0 = Date.now();
    expect(svgIsDrawable(doc(`<rect fill="${'a'.repeat(200_000)}"/>`))).toBe(true);
    expect(svgIsDrawable(doc(`<rect fill="${'('.repeat(100_000)}"/>`))).toBe(false);
    expect(svgIsDrawable(doc(`<rect fill="${'a('.repeat(100_000)}"/>`))).toBe(false);
    expect(svgIsDrawable(doc(`<rect style="${'a;'.repeat(100_000)}"/>`))).toBe(false);
    expect(svgIsDrawable(doc(`<rect style="${';'.repeat(200_000)}"/>`))).toBe(true);
    // (a loose bound that only a quadratic scan would pass: seconds, not milliseconds)
    expect(Date.now() - t0).toBeLessThan(5000);
  });

  // A seeded generator of hostile fragments: whatever it builds, a document that is drawn holds nothing a browser would load or run, checked on a copy of the text by an oracle that is not the parser
  // (it knows only what the loading features look like and removes the comments, which the parser skips to their first end too).
  const PIECES: readonly string[] = [
    '<rect width="1"/>', '<g>', '</g>', '<text>', '</text>', '<desc>', '</desc>', '<title>', '</title>', '<!--', '-->', ' xmlns="', '"', "'", `<image href="${PNG}"/>`, `<image href='${PNG}'/>`,
    '<style>', '</style>', 'a{background:url(', ')}', 'url(', 'url(#a)', '&#117;', '&amp;', '&', '\\75', '<![CDATA[', ']]>', '<?x?>', '<!DOCTYPE a>', '<use href="#a"/>', '<script>', '</script>',
    '<filter>', '</filter>', '<feImage/>', '<foreignObject>', ' href="', ' href="#a"', ' style="', ' fill="', '/>', '>', '<', ' ', '=', 'data:', 'http://', '//', '@import', 'xlink:href=', ' xmlns:xlink="http://www.w3.org/1999/xlink"',
    ' xmlns="http://www.w3.org/2000/svg"', '<svg>', '</svg>', '<linearGradient id="a"/>', '<path d="M0 0"/>',
  ];
  const PLAIN_PIECES: readonly string[] = ['<rect width="1"/>', '<g>', '</g>', '<text>', '</text>', 'hi', '<!-- a -->', '<path d="M0 0"/>', '<circle r="1"/>', '<desc>x</desc>'];
  const FORBIDDEN = [/<image/i, /<style/i, /<script/i, /<use/i, /<foreignObject/i, /<filter/i, /<fe/i, /<mask/i, /<symbol/i, /<a[ >/]/, /<!/, /<\?(?!xml )/, /&#/, /&(?!(?:amp|lt|gt|quot|apos);)/, /url\((?!#)/i, /\bhref\s*=\s*["'](?!#)/i, /\bsrc\s*[=:]/i, /@import/i, /\\/, /\son[a-z]+\s*=/i];
  it('draws no document of a seeded stream of hostile fragments that holds what loads or runs', () => {
    let seed = 0x5eed;
    const next = (m: number): number => {
      seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0;
      return seed % m;
    };
    let drawn = 0;
    for (let k = 0; k < 20000; k++) {
      let body = '';
      // (half of the pieces are plain, so that some documents are drawn and the oracle is asked about them)
      for (let j = next(12); j >= 0; j--) body += next(2) === 0 ? PLAIN_PIECES[next(PLAIN_PIECES.length)] : PIECES[next(PIECES.length)];
      const text = k % 2 === 0 ? doc(body) : `<svg ${NS}>${body}`;
      if (!svgIsDrawable(text)) continue;
      drawn++;
      const oracle = text.replace(/<!--[\s\S]*?-->/g, '');
      for (const f of FORBIDDEN) expect({ text, f: String(f), hit: f.test(oracle) }).toEqual({ text, f: String(f), hit: false });
    }
    // (the generator reaches documents that are drawn, so the oracle is not asked about nothing)
    expect(drawn).toBeGreaterThan(50);
  });

  it('draws no byte-level mutation of a plain document that holds what loads or runs', () => {
    const base = doc('<defs><linearGradient id="g"><stop offset="0"/></linearGradient></defs><g transform="translate(1,2)"><text>a &amp; b</text><rect fill="url(#g)" style="fill:red"/></g><!-- c -->');
    const insert = ['<image href="x"/>', '<style>', '&#1;', '\\', 'url(x)', '<!', '<?', '"', '<', '&', '//', '@'];
    let seed = 0xbeef;
    const next = (m: number): number => {
      seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0;
      return seed % m;
    };
    let drawn = 0;
    for (let k = 0; k < 20000; k++) {
      const at = next(base.length);
      const text = k % 3 === 0 ? base.slice(0, at) + base.slice(at + 1 + next(4)) : base.slice(0, at) + insert[next(insert.length)] + base.slice(at);
      if (!svgIsDrawable(text)) continue;
      drawn++;
      const oracle = text.replace(/<!--[\s\S]*?-->/g, '');
      for (const f of FORBIDDEN) expect({ text, f: String(f), hit: f.test(oracle) }).toEqual({ text, f: String(f), hit: false });
    }
    expect(drawn).toBeGreaterThan(50);
  });

  // Chained references: documents built from clip paths, gradients, ids and references, in any order and nesting. Whatever is drawn is checked by an oracle that reads the text (not the parser): every
  // reference names an element of the right kind, no clip path (or what is in it) is clipped, the references and the definitions are within the limits, and no id is used twice.
  const REFERENCE_PIECES: readonly string[] = [
    '<clipPath id="a">', '<clipPath id="b">', '<clipPath id="a" clip-path="url(#b)">', '<clipPath id="b" clip-path="url(#a)">', '</clipPath>', '<linearGradient id="g" href="#h"/>', '<linearGradient id="h" href="#g"/>',
    '<radialGradient id="r"/>', '<rect clip-path="url(#a)"/>', '<rect clip-path="url(#b)"/>', '<circle style="clip-path:url(#a)"/>', '<rect fill="url(#g)"/>', '<rect stroke="url(#r)"/>', '<rect fill="url(#a)"/>',
    '<g clip-path="url(#a)">', '<g clip-path="url(#nothing)">', '</g>', '<clipPath id="a"/>', '<linearGradient id="g"/>', '<rect style="fill:url(#h);clip-path:url(#b)"/>', '<rect id="a"/>',
  ];
  const oracleOk = (text: string, limits: { references: number; definitions: number }): void => {
    const ids = new Map<string, string>();
    for (const m of text.matchAll(/<(\w+)[^>]*?\bid="(\w+)"/g)) {
      expect({ text, dup: m[2], seen: ids.has(m[2]) }).toEqual({ text, dup: m[2], seen: false });
      ids.set(m[2], m[1]);
    }
    const uses = [...text.matchAll(/(clip-path|fill|stroke|href)(?:="|:)(?:url\()?#(\w+)/g)];
    expect({ text, uses: uses.length <= limits.references }).toEqual({ text, uses: true });
    for (const [, where, id] of uses) {
      const kind = ids.get(id);
      expect({ text, where, id, ok: where === 'clip-path' ? kind === 'clipPath' : kind === 'linearGradient' || kind === 'radialGradient' }).toEqual({ text, where, id, ok: true });
    }
    expect({ text, definitions: (text.match(/<(clipPath|linearGradient|radialGradient)[ >/]/g) ?? []).length <= limits.definitions }).toEqual({ text, definitions: true });
    // (a clip path that carries a clip, or holds an element that does)
    for (const m of text.matchAll(/<clipPath\b(?:[^>]*\/>|[^>]*>(?:(?!<\/clipPath>)[\s\S])*)/g)) expect({ text, clipped: /clip-path/.test(m[0]) }).toEqual({ text, clipped: false });
  };
  it('draws no chained, dangling or misplaced reference of a seeded stream of fragments, and bounds the ones it draws', () => {
    let seed = 0xc11b;
    const next = (m: number): number => {
      seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0;
      return seed % m;
    };
    let drawn = 0;
    for (let k = 0; k < 20000; k++) {
      let body = '';
      for (let j = next(9); j >= 0; j--) body += REFERENCE_PIECES[next(REFERENCE_PIECES.length)];
      const text = doc(body);
      if (!svgIsDrawable(text, { references: 6, definitions: 4 })) continue;
      drawn++;
      oracleOk(text, { references: 6, definitions: 4 });
    }
    expect(drawn).toBeGreaterThan(100);
  });
});

describe('the paint weight of an SVG: its geometry, counted in the one tokenize (SVG_WEIGHTS)', () => {
  const weightOf = (inner: string, attrs = ''): number => {
    const stats = { elements: 0, weight: -1 };
    expect(svgIsDrawable(doc(inner, attrs), {}, stats)).toBe(true);
    return stats.weight;
  };
  const near = (a: number, b: number): void => expect(a).toBeCloseTo(b, 9);
  // what text of that size as a fraction of its picture is charged more once (review 14)
  const B = (ratio: number): number => (ratio > SVG_ADMIT_FONT_RATIO ? W.textBeyondFixed : 0);
  const GRAD = (stops: number): string => `<linearGradient id="g">${'<stop offset="0"/>'.repeat(stops)}</linearGradient>`;

  it('has the weights that were calibrated on Chrome 156 (a change of one is a new calibration, with its measurements in the pull request)', () => {
    expect(W).toEqual({
      segment: 0.155,
      stroke: 0.37,
      evenodd: 0.65,
      element: 0.3,
      elementStroke: 0.5,
      gradient: 105,
      gradientSpread: 80,
      gradientRadial: 70,
      gradientRadialFixed: 240,
      gradientFixed: 40,
      gradientStrokeFixed: 240,
      stop: 2.2,
      stopsBeyondFixed: 240,
      layer: 31,
      alpha: 1.3,
      run: 4.2,
      glyph: 0.14,
      glyphPlaced: 2.2,
      glyphDistinct: 150,
      glyphFallbackFixed: 240,
      glyphAscii: 1,
      textBeyondFixed: 240,
      glyphStroke: 28,
      clipUse: 30,
      clipElement: 4,
      clipSegment: 1.4,
      clipEvenodd: 0.95,
    });
  });

  it('has the admission caps that the worst cold paint of each family over every CI run set (review 14: a change of one is a new calibration)', () => {
    expect(SVG_ADMIT_FONT_RATIO).toBe(0.1);
    expect(SVG_ADMIT_GLYPHS).toBe(24);
    expect(SVG_RICH_STOPS).toBe(2);
  });

  it('counts the segments of path data and of a point list: a command and each pair of numbers, exponents and signs and decimals as one number', () => {
    expect(pathSegments('')).toBe(0);
    expect(pathSegments('M0 0 L10 10')).toBe(2 + 2);
    expect(pathSegments('M0,0 10,10 20,20')).toBe(1 + 3);
    expect(pathSegments('M-1.5e2.5 +3 .5-.5Z')).toBe(2 + 3);
    expect(pathSegments('1,1 999,500 1,999')).toBe(3);
    expect(pathSegments('H1 2 3')).toBe(1 + 2);
    expect(pathSegments('M5 5 e')).toBe(1 + 1);
  });

  it('weighs nothing for a document of no shapes, and each painted shape its own', () => {
    near(weightOf(''), 0);
    near(weightOf('<g/><defs/><title>x</title>'), W.glyph);
    near(weightOf('<rect/>'), W.element);
    near(weightOf('<rect/><circle/><ellipse/><line/>'), 4 * W.element);
    near(weightOf('<path d="M0 0 L1 1"/>'), W.element + 4 * W.segment);
    near(weightOf('<polyline points="1,1 2,2 3,3"/>'), W.element + 3 * W.segment);
    near(weightOf('<polygon points="1,1 2,2"/><path/>'), 2 * W.element + 2 * W.segment);
  });

  it('weighs every segment more when any element strokes, or any fill rule is evenodd, wherever that is set (a style, a group above)', () => {
    const d = '<path d="M0 0 L1 1"/>';
    near(weightOf(d), W.element + 4 * W.segment);
    near(weightOf(d, ' stroke="none"'), W.element + 4 * W.segment);
    near(weightOf(d, ' stroke="#000"'), W.element + W.elementStroke + 4 * (W.segment + W.stroke));
    near(weightOf(`<g style="stroke: red">${d}</g>`), W.element + W.elementStroke + 4 * (W.segment + W.stroke));
    near(weightOf(d, ' fill-rule="nonzero"'), W.element + 4 * W.segment);
    near(weightOf(d, ' fill-rule="evenodd"'), W.element + 4 * (W.segment + W.evenodd));
    near(weightOf(d, ' style="fill-rule:evenodd;stroke:#000"'), W.element + W.elementStroke + 4 * (W.segment + W.stroke + W.evenodd));
    near(weightOf(`${d}<rect fill-rule="evenodd"/>`), 2 * W.element + 4 * (W.segment + W.evenodd));
  });

  it('weighs each element whose opacity is not 1 as a layer, and a fill or stroke opacity as an alpha', () => {
    near(weightOf('<g opacity="1"/>'), 0);
    near(weightOf('<g opacity=".5"/>'), W.layer);
    near(weightOf('<g style="opacity:.5"><g opacity="0.9"/></g>'), 2 * W.layer);
    near(weightOf('<g fill-opacity=".5"/>'), W.alpha);
    near(weightOf('<g stroke-opacity=".5"/><g fill-opacity="1" stroke-opacity="1"/>'), 2 * W.alpha);
  });

  it('weighs a gradient in scope for each shape under it: set on the shape or on a group above, with the stops of the richest gradient, and once for the gradient', () => {
    const F = W.gradientFixed;
    near(weightOf(`${GRAD(2)}<rect fill="url(#g)"/>`), W.element + W.gradient + 2 * W.stop + F);
    near(weightOf(`${GRAD(2)}<rect stroke="url(#g)"/>`), W.element + W.elementStroke + W.gradient + 2 * W.stop + F + W.gradientStrokeFixed);
    near(weightOf(`${GRAD(2)}<g fill="url(#g)"><rect/><circle/></g><rect/>`), 3 * W.element + 2 * (W.gradient + 2 * W.stop) + F);
    near(weightOf(`${GRAD(1)}${GRAD(2).replace('id="g"', 'id="h"')}<rect fill="url(#h)"/>`), W.element + W.gradient + 2 * W.stop + F);
    near(weightOf('<rect fill="red" stroke="blue"/>'), W.element + W.elementStroke);
  });

  it('weighs a gradient that spreads (reflect, repeat) or has a focal point (fx, fy) more for each shape, wherever in the document it is', () => {
    const plain = (stops: string): string => `<linearGradient id="g"${stops}><stop offset="0"/></linearGradient>`;
    const use = '<rect fill="url(#g)"/>';
    const base = W.element + W.gradient + W.stop + W.gradientFixed;
    near(weightOf(plain('') + use), base);
    near(weightOf(plain(' spreadMethod="pad"') + use), base);
    near(weightOf(plain(' spreadMethod="reflect"') + use), base + W.gradientSpread);
    near(weightOf(plain(' spreadMethod="repeat"') + use), base + W.gradientSpread);
    near(weightOf(`<radialGradient id="g" fx="0.9"><stop offset="0"/></radialGradient>${use}`), base + W.gradientSpread + W.gradientRadial + W.gradientRadialFixed);
    near(weightOf(`<radialGradient id="g" fy="0.9"><stop offset="0"/></radialGradient>${use}`), base + W.gradientSpread + W.gradientRadial + W.gradientRadialFixed);
    // a radial gradient weighs more for each shape, wherever it is in the document, and a linear one does not
    near(weightOf(`<radialGradient id="g"><stop offset="0"/></radialGradient>${use}`), base + W.gradientRadial + W.gradientRadialFixed);
    near(weightOf(`<radialGradient id="h"/>${plain('') + use}`), base + W.gradientRadial + W.gradientRadialFixed);
    // (a rect that is not a gradient has no such thing: the attribute is on a shape, which is not a gradient)
    near(weightOf('<rect fx="1" spreadMethod="reflect"/>'), W.element);
    near(weightOf(plain(' spreadMethod="reflect"') + use + '<rect/>'), base + W.element + W.gradientSpread);
  });

  it('weighs the runs and the characters of text, and counts no text that is not a run (a title is read, not painted, and its characters are counted)', () => {
    // (each distinct glyph is also charged, at the floor for the default size 16 in a picture of 150)
    const ascii = (n: number): number => n * SVG_GLYPH_FLOOR * W.glyphAscii;
    near(weightOf('<text>ab<tspan>c</tspan></text>'), W.element + 2 * W.run + 3 * W.glyph + ascii(3) + B(16 / 150));
    near(weightOf('<title>abcd</title>'), 4 * W.glyph);
    // (a list in x, y, dx, dy or rotate places the characters one by one, and each can cover the canvas: they weigh what a stacked run does, in all the text of the document)
    near(weightOf('<text x="1 2">ab</text>'), W.element + W.run + 2 * W.glyphPlaced + ascii(2) + B(16 / 150));
    near(weightOf('<text><tspan rotate="1,2">c</tspan></text>'), W.element + 2 * W.run + W.glyphPlaced + ascii(1) + B(16 / 150));
    near(weightOf('<text dy=" 1 ">ab</text>'), W.element + W.run + 2 * W.glyph + ascii(2) + B(16 / 150));
    near(weightOf('<text y="1" dx="2">ab</text><g x="1 2"/>'), W.element + W.run + 2 * W.glyph + ascii(2) + B(16 / 150));
  });

  it('charges each distinct glyph at or above U+0080 once for each size, by its size as a fraction of the picture squared, and at least the floor (an emoji is one code point or two units)', () => {
    const view = ' viewBox="0 0 1000 1000"';
    const run = (text: string, size: number, extra = ''): number => weightOf(`<text font-size="${size}"${extra}>${text}</text>`, view);
    const flow = (n: number, ratio: number): number => n * Math.max(1, ratio * ratio) * W.glyph;
    const F = W.glyphFallbackFixed;
    const base = W.element + W.run;
    // 3 distinct emoji at the size of the picture: each weighs glyphDistinct (and flows), and the text glyphFallbackFixed once
    near(run('\u00C0\u00C1\u00C2', 1000), base + flow(3, 1) + 3 * W.glyphDistinct + F + B(1));
    // the same glyph again flows, and is not charged again
    near(run('\u00C0\u00C0', 1000), base + flow(2, 1) + W.glyphDistinct + F + B(1));
    // by size squared, twice the size four times as much
    near(run('\u00C0', 2000), base + flow(1, 2) + 4 * W.glyphDistinct + F + B(2));
    // a small size is charged the floor
    near(run('\u00C0', 10), base + flow(1, 0.01) + SVG_GLYPH_FLOOR * W.glyphDistinct + F);
    // a glyph below U+0080 is charged glyphAscii, and a space nothing
    near(run('a b a', 1000), base + flow(5, 1) + 2 * W.glyphAscii + B(1));
    // the same code point at another size is another glyph
    near(weightOf('<text font-size="1000">\u00e9<tspan font-size="2000">\u00e9</tspan></text>', view), W.element + 2 * W.run + flow(1, 1) + flow(1, 2) + W.glyphDistinct + 4 * W.glyphDistinct + F + B(1));
    // a stroke anywhere makes a distinct glyph at or above U+0080 cost glyphStroke more, and one below it nothing more
    near(run('\u00C0a', 1000, ' stroke="#000"'), W.element + W.elementStroke + W.run + flow(2, 1) + W.glyphDistinct + W.glyphStroke + W.glyphAscii + F + B(1));
    // placed characters flow at the placed weight, the distinct glyphs the same
    near(weightOf('<text font-size="1000" x="1 2">\u00C0a</text>', view), base + 2 * W.glyphPlaced + W.glyphDistinct + W.glyphAscii + F + B(1));
  });

  it('charges the text that holds a glyph at or above U+0080 (the first one a WebKit process paints costs 180 to 300 ms, even in accented Latin) a fixed 240 once, and no ASCII text', () => {
    const view = ' viewBox="0 0 100 100"';
    for (const ch of ['\u{1F600}', '\u2190', '\u2764\uFE0F', 'a\u200Db', '\u4E00', '\u0416', '\u0301', '\uD800', '\u00E9', '\u2014', '\u20AC', '\u0080'])
      expect(weightOf(`<text font-size="10">${ch}</text>`, view)).toBeGreaterThan(W.glyphFallbackFixed);
    // once for a text, not for each glyph
    near(weightOf('<text font-size="10">\u{1F600}\u{1F601}</text>', view) - weightOf('<text font-size="10">\u{1F600}</text>', view), W.glyph + SVG_GLYPH_FLOOR * W.glyphDistinct);
    // ASCII is not charged it
    for (const ch of ['a', 'Z', '~', '0', '!', 'a b'])
      expect(weightOf(`<text font-size="10">${ch}</text>`, view)).toBeLessThan(W.glyphFallbackFixed);
  });

  it('charges a gradient stroke a fixed 240 once, wherever it is set (the shape, a group above it, a style), however many shapes and stops, and a gradient fill, a plain stroke and a stroke of a clip shape nothing of it', () => {
    const F = W.gradientStrokeFixed;
    const base = (body: string): number => weightOf(`${GRAD(2)}${body}`);
    const fill = W.element + W.gradient + 2 * W.stop + W.gradientFixed;
    near(base('<rect fill="url(#g)"/>'), fill);
    near(base('<rect stroke="url(#g)"/>'), fill + W.elementStroke + F);
    near(base('<rect style="stroke:url(#g)"/>'), fill + W.elementStroke + F);
    near(base('<g stroke="url(#g)"><rect/></g>'), fill + W.elementStroke + F);
    // once for the document, not for each shape
    near(base('<g stroke="url(#g)"><rect/><rect/><circle/></g>'), 3 * (W.element + W.elementStroke + W.gradient + 2 * W.stop) + W.gradientFixed + F);
    // a plain stroke on a shape with a gradient fill is not a gradient stroke
    near(base('<rect fill="url(#g)" stroke="#000"/>'), fill + W.elementStroke);
    // a gradient stroke that no painted shape holds (a group with no shape, a clip path's shape) is not charged (a stroke anywhere still weighs each element)
    near(base('<g stroke="url(#g)"/><rect fill="url(#g)"/>'), fill + W.elementStroke);
    // (next to a painted gradient fill, so that the document does charge a gradient and only the stroke of the clip shape could add the fixed cost)
    const clip = '<clipPath id="c"><rect stroke="url(#g)"/></clipPath>';
    near(weightOf(`${GRAD(2)}${clip}<rect fill="url(#g)" clip-path="url(#c)"/>`), fill + W.elementStroke + W.clipUse + W.clipElement);
  });

  it('charges the gradient a tspan sets to the text it is in, once for the text and not for each tspan, and a gradient stroke of a tspan the fixed 240 (a tspan is not painted, the text is)', () => {
    const F = W.gradientStrokeFixed;
    const grad = W.gradient + 2 * W.stop + W.gradientFixed;
    const view = ' viewBox="0 0 1000 1000"';
    const text = (inner: string, attrs = ''): number => weightOf(`${GRAD(2)}<text font-size="10"${attrs}>${inner}</text>`, view);
    const plain = text('<tspan>a</tspan>');
    near(text('<tspan fill="url(#g)">a</tspan>') - plain, grad);
    near(text('<tspan fill="url(#g)">a</tspan><tspan fill="url(#g)">b</tspan>') - text('<tspan>a</tspan><tspan>b</tspan>'), grad);
    near(text('<tspan fill="url(#g)">a<tspan>b</tspan></tspan>') - text('<tspan>a<tspan>b</tspan></tspan>'), grad);
    near(text('<tspan><tspan fill="url(#g)">a</tspan></tspan>') - text('<tspan><tspan>a</tspan></tspan>'), grad);
    // a gradient the text has already pays for the tspan under it
    near(text('<tspan>a</tspan>', ' fill="url(#g)"') - plain, grad);
    near(text('<tspan fill="url(#g)">a</tspan>', ' fill="url(#g)"') - plain, grad);
    // a gradient stroke, wherever in the tspans it is set, is charged the fixed cost once
    const stroked = text('<tspan stroke="#000">a</tspan>');
    near(text('<tspan stroke="url(#g)">a</tspan>') - stroked, grad + F);
    near(text('<tspan stroke="url(#g)">a</tspan><tspan stroke="url(#g)">b</tspan>') - text('<tspan stroke="#000">a</tspan><tspan stroke="#000">b</tspan>'), grad + F);
    near(text('<tspan stroke="url(#g)"><tspan>a</tspan></tspan>') - text('<tspan stroke="#000"><tspan>a</tspan></tspan>'), grad + F);
    near(text('<tspan>a</tspan>', ' stroke="url(#g)"') - text('<tspan>a</tspan>', ' stroke="#000"'), grad + F);
    expect(text('<tspan stroke="url(#g)">a</tspan>')).toBeGreaterThan(250);
    // a tspan under a clip path is part of the clip, not painted: nothing of its gradient is charged
    const clipped = (inner: string): number => weightOf(`${GRAD(2)}<clipPath id="c"><text font-size="10">${inner}</text></clipPath><rect clip-path="url(#c)"/>`, view);
    near(clipped('<tspan stroke="url(#g)" fill="url(#g)">a</tspan>'), clipped('<tspan stroke="#000" fill="#000">a</tspan>'));
    // a tspan outside any text is charged for itself
    near(weightOf(`${GRAD(2)}<tspan fill="url(#g)">a</tspan>`, view) - weightOf(`${GRAD(2)}<tspan>a</tspan>`, view), grad);
  });

  it('charges a gradient of more than SVG_RICH_STOPS stops a fixed 240 once (its first paint on WebKit costs far more than that of two stops), so it is over the budget of any box, and a gradient of SVG_RICH_STOPS or fewer nothing of it', () => {
    const rect = '<rect width="10" height="10" fill="url(#g)"/>';
    const at = (stops: number): number => weightOf(`${GRAD(stops)}${rect}`, ' viewBox="0 0 100 100"');
    near(at(SVG_RICH_STOPS + 1) - at(SVG_RICH_STOPS), W.stop + W.stopsBeyondFixed);
    near(at(SVG_RICH_STOPS) - at(1), (SVG_RICH_STOPS - 1) * W.stop);
    near(at(40) - at(SVG_RICH_STOPS + 1), (40 - SVG_RICH_STOPS - 1) * W.stop);
    expect(at(SVG_RICH_STOPS + 1)).toBeGreaterThan(250);
    expect(at(SVG_RICH_STOPS)).toBeLessThan(W.stopsBeyondFixed);
    // (a gradient no shape uses is not charged)
    near(weightOf(`${GRAD(40)}<rect/>`, ' viewBox="0 0 100 100"'), W.element);
  });

  it('admits one painted shape of a gradient fill at 600 x 400 (a rect of two stops) and no second one, no shape of a gradient of three stops and no shape with a gradient stroke (the shapes S-FIO-36 paints)', () => {
    const rects = (n: number, stops: number): string => `${GRAD(stops)}<g fill="url(#g)">${'<rect width="1000" height="1000"/>'.repeat(n)}</g>`;
    const polylines = (n: number): string => `${GRAD(2)}<g stroke="url(#g)" fill="url(#g)" stroke-width="900" stroke-linejoin="round" stroke-linecap="round" opacity=".6">${'<polyline points="1,1 999,500 1,999 500,3 7,990"/>'.repeat(n)}</g>`;
    const view = ' viewBox="0 0 1000 1000"';
    const admitted = (body: string, px: number): boolean => !svgOverBudget(weightOf(body, view), px);
    expect(admitted(rects(1, 2), 600 * 400)).toBe(true);
    expect(admitted(rects(2, 2), 600 * 400)).toBe(false);
    expect(admitted(rects(1, SVG_RICH_STOPS + 1), 600 * 400)).toBe(false);
    expect(admitted(rects(1, 16), 600 * 400)).toBe(false);
    // a gradient for a stroke is over the budget at every box, with one shape and at any size
    for (const px of [600 * 400, 250_000, 1]) expect(admitted(polylines(1), px)).toBe(false);
  });

  it('admits clips at the sizes S-FIO-36 paints: a clip of one path to 8 segments, of one evenodd path to 16 at 600 x 400, of circles to 4, one circle to 4 uses (three uses, 800 x 500)', () => {
    const clipped = (clip: string, uses = 3): string => `<defs><clipPath id="c">${clip}</clipPath></defs>${'<rect clip-path="url(#c)" width="1000" height="1000"/>'.repeat(uses)}`;
    const path = (n: number): string => `<path d="M1 1 L${'5 5 '.repeat(n)}"/>`;
    const circles = (n: number): string => '<circle cx="500" cy="500" r="300"/>'.repeat(n);
    const admitted = (body: string): boolean => !svgOverBudget(weightOf(body, ' viewBox="0 0 1000 1000"'), 800 * 500);
    expect(admitted(clipped(path(8)))).toBe(true);
    expect(admitted(clipped(path(9)))).toBe(false);
    const evenodd = (n: number): string => `<path clip-rule="evenodd" d="M1 1 L${'5 5 '.repeat(n)}"/>`;
    const evenoddAdmitted = (n: number): boolean => !svgOverBudget(weightOf(clipped(evenodd(n)), ' viewBox="0 0 1000 1000"'), 600 * 400);
    expect([evenoddAdmitted(16), evenoddAdmitted(17)]).toEqual([true, false]);
    expect(admitted(clipped(circles(4)))).toBe(true);
    expect(admitted(clipped(circles(5)))).toBe(false);
    expect(admitted(clipped('<circle cx="500" cy="500" r="300"/>', 4))).toBe(true);
    expect(admitted(clipped('<circle cx="500" cy="500" r="300"/>', 5))).toBe(false);
  });

  it('admits the opacity families and the evenodd path at the sizes S-FIO-36 paints, each one under and one over (800 x 500): layered rects 4 (not 5), groups of opacity 4 (not 5), an evenodd path of 182 segments (not 183)', () => {
    const admitted = (body: string): boolean => !svgOverBudget(weightOf(body, ' viewBox="0 0 1000 1000"'), 800 * 500);
    const layered = (n: number): string => '<rect width="1000" height="1000" fill="#369" stroke="#000" stroke-width="10" stroke-linejoin="round" opacity=".6"/>'.repeat(n);
    const groups = (n: number): string => '<g opacity=".6"><rect width="1000" height="1000" fill="#369" stroke="#000" stroke-width="10" fill-opacity=".5" stroke-opacity=".5"/></g>'.repeat(n);
    const evenodd = (n: number): string => `<path fill-rule="evenodd" d="M1 1 L${'5 5 '.repeat(n)}"/>`;
    expect([admitted(layered(4)), admitted(layered(5))]).toEqual([true, false]);
    expect([admitted(groups(4)), admitted(groups(5))]).toEqual([true, false]);
    expect([admitted(evenodd(182)), admitted(evenodd(183))]).toEqual([true, false]);
  });

  it('charges text larger than SVG_ADMIT_FONT_RATIO of its picture, or with more distinct glyphs than SVG_ADMIT_GLYPHS, a fixed 240 once, and no smaller text', () => {
    const view = ' viewBox="0 0 1000 1000"';
    const at = (size: number, chars = 'a'): number => weightOf(`<text font-size="${size}">${chars}</text>`, view);
    const small = at(SVG_ADMIT_FONT_RATIO * 1000);
    expect(small).toBeLessThan(W.textBeyondFixed);
    // a hair above the ratio: the glyph weighs about the same, and the fixed 240 comes on top
    expect(at(SVG_ADMIT_FONT_RATIO * 1000 + 1) - small).toBeGreaterThan(W.textBeyondFixed);
    expect(at(SVG_ADMIT_FONT_RATIO * 1000 + 1) - small).toBeLessThan(W.textBeyondFixed + 1);
    // a scale above the text counts, a text of a larger size is charged once for all of its runs
    expect(weightOf(`<g transform="scale(2)"><text font-size="${SVG_ADMIT_FONT_RATIO * 500 + 1}">a</text></g>`, view)).toBeGreaterThan(W.textBeyondFixed);
    expect(weightOf('<text font-size="500">a<tspan>b</tspan></text><text font-size="500">c</text>', view)).toBeLessThan(2 * W.textBeyondFixed);
    // the distinct glyphs: 24 are admitted, 25 are not
    const letters = (n: number): string => Array.from({ length: n }, (_, i) => String.fromCharCode(0x41 + i)).join('');
    expect(at(10, letters(SVG_ADMIT_GLYPHS))).toBeLessThan(W.textBeyondFixed);
    expect(at(10, letters(SVG_ADMIT_GLYPHS + 1))).toBeGreaterThan(W.textBeyondFixed);
    // (the same glyph again is not another one)
    expect(at(10, 'a'.repeat(SVG_ADMIT_GLYPHS + 10))).toBeLessThan(W.textBeyondFixed);
  });

  it('reads the font size by inheritance (g, text, tspan; an attribute or a style, a later over an earlier), and charges a text with none as the default, 16', () => {
    const view = ' viewBox="0 0 100 100"';
    const e = '\u00C0';
    const at = (size: number): number => W.element + W.run + Math.max(1, (size / 100) ** 2) * W.glyph + Math.max((size / 100) ** 2, SVG_GLYPH_FLOOR) * W.glyphDistinct + W.glyphFallbackFixed + B(size / 100);
    near(weightOf(`<text>${e}</text>`, view), at(16));
    near(weightOf(`<g font-size="50"><text>${e}</text></g>`, view), at(50));
    near(weightOf(`<g font-size="50"><text font-size="20">${e}</text></g>`, view), at(20));
    near(weightOf(`<g font-size="50"><text style="font-size: 30px">${e}</text></g>`, view), at(30));
    near(weightOf(`<text font-size="25.5px">${e}</text>`, view), at(25.5));
    near(weightOf(`<text font-size="2e1">${e}</text>`, view), at(20));
    near(weightOf(`<text font-size="50"><tspan font-size="10">${e}</tspan></text>`, view), W.element + 2 * W.run + Math.max(1, 0.01) * W.glyph + Math.max(0.01, SVG_GLYPH_FLOOR) * W.glyphDistinct + W.glyphFallbackFixed + B(0.1));
  });

  it('weighs the text of a size that is not a plain number, or past the ratio, or with more glyphs than the cap, as unbounded (over every budget)', () => {
    const view = ' viewBox="0 0 100 100"';
    const sizeAttr = (size: string): string => (size.startsWith('calc') || size.startsWith('var') ? `style="font-size: ${size}"` : `font-size="${size}"`);
    // (a value that is allowed is unbounded; one that is not allowed at all, `calc(1+1)` and `var(--s)`, is refused as a whole and has no weight)
    for (const size of ['2em', '50%', 'large', '12pt', '-5', '1e999', '']) {
      const stats = { elements: 0, weight: 0 };
      expect(svgIsDrawable(doc(`<text ${sizeAttr(size)}>a</text>`, view), {}, stats)).toBe(true);
      expect(stats.weight).toBe(SVG_UNBOUNDED_WEIGHT);
    }
    for (const size of ['calc(1+1)', 'var(--s)']) {
      const stats = { elements: 0, weight: 0 };
      expect(svgIsDrawable(doc(`<text ${sizeAttr(size)}>a</text>`, view), {}, stats)).toBe(false);
      expect(stats.weight).toBe(0);
    }
    expect(weightOf('<text font-size="2em">a</text>', view)).toBe(SVG_UNBOUNDED_WEIGHT);
    expect(weightOf('<text font-size="50%">a</text>', view)).toBe(SVG_UNBOUNDED_WEIGHT);
    expect(weightOf('<text font-size="12pt">a</text>', view)).toBe(SVG_UNBOUNDED_WEIGHT);
    expect(weightOf('<text font-size="large">a</text>', view)).toBe(SVG_UNBOUNDED_WEIGHT);
    expect(weightOf('<text font-size="1e999">a</text>', view)).toBe(SVG_UNBOUNDED_WEIGHT);
    // (a size on an element with no text is of no matter)
    expect(weightOf('<g font-size="2em"><rect/></g>', view)).toBeLessThan(10);
    // the ratio: the size over the smaller side of the picture
    expect(weightOf(`<text font-size="${100 * MAX_SVG_FONT_RATIO}">a</text>`, view)).toBeLessThan(SVG_UNBOUNDED_WEIGHT);
    expect(weightOf(`<text font-size="${100 * MAX_SVG_FONT_RATIO + 1}">a</text>`, view)).toBe(SVG_UNBOUNDED_WEIGHT);
    // (the smaller side of the viewBox, then the plain width and height, then 150 when none; a width that is not plain is no side at all, so that nothing is within it)
    expect(weightOf(`<text font-size="${150 * MAX_SVG_FONT_RATIO + 1}">a</text>`)).toBe(SVG_UNBOUNDED_WEIGHT);
    expect(weightOf(`<text font-size="${150 * MAX_SVG_FONT_RATIO}">a</text>`)).toBeLessThan(SVG_UNBOUNDED_WEIGHT);
    expect(weightOf('<text font-size="201">a</text>', ' viewBox="0 0 1000 50"')).toBe(SVG_UNBOUNDED_WEIGHT);
    expect(weightOf('<text font-size="100">a</text>', ' viewBox="0 0 0 50" width="100" height="400"')).toBeLessThan(SVG_UNBOUNDED_WEIGHT);
    expect(weightOf('<text font-size="130">a</text>', ' width="30px" height="400"')).toBe(SVG_UNBOUNDED_WEIGHT);
    expect(weightOf('<text font-size="100">a</text>', ' width="30px" height="400"')).toBeLessThan(SVG_UNBOUNDED_WEIGHT);
    expect(weightOf('<text font-size="121">a</text>', ' width="30"')).toBe(SVG_UNBOUNDED_WEIGHT);
    expect(weightOf('<text font-size="1">a</text>', ' width="30mm"')).toBe(SVG_UNBOUNDED_WEIGHT);
    expect(weightOf('<text font-size="100">a</text>', ' width="100%" height="100%"')).toBe(SVG_UNBOUNDED_WEIGHT);
    expect(weightOf('<text font-size="100">a</text>', ' width="1e3" height="+500"')).toBeLessThan(SVG_UNBOUNDED_WEIGHT);
    // the cap on distinct glyphs
    const glyphs = (n: number): string => Array.from({ length: n }, (_, i) => String.fromCodePoint(0x4e00 + i)).join('');
    expect(weightOf(`<text font-size="1">${glyphs(MAX_SVG_GLYPHS)}</text>`, view)).toBeLessThan(SVG_UNBOUNDED_WEIGHT);
    expect(weightOf(`<text font-size="1">${glyphs(MAX_SVG_GLYPHS + 1)}</text>`, view)).toBe(SVG_UNBOUNDED_WEIGHT);
  });

  it('weighs text in a root that slices as unbounded, whatever the sizes (the scale is the larger of the two ratios of a box the model does not see), and text in a root that meets or sets none as it did', () => {
    for (const attrs of [' viewBox="0 0 30000 50" preserveAspectRatio="xMidYMid slice"', ' viewBox="0 0 100 100" preserveAspectRatio="xMinYMin  slice"', ' viewBox="0 0 100 100" preserveAspectRatio="none slice"']) {
      expect(weightOf('<text font-size="1">a</text>', attrs)).toBe(SVG_UNBOUNDED_WEIGHT);
      expect(weightOf('<tspan font-size="1">a</tspan>', attrs)).toBe(SVG_UNBOUNDED_WEIGHT);
      // (a shape in it is no text)
      expect(weightOf('<rect width="5" height="5"/>', attrs)).toBeLessThan(SVG_UNBOUNDED_WEIGHT);
    }
    for (const attrs of [' viewBox="0 0 30000 50" preserveAspectRatio="xMidYMid meet"', ' viewBox="0 0 100 100" preserveAspectRatio="none"', ' viewBox="0 0 100 100"']) {
      expect(weightOf('<text font-size="1">a</text>', attrs)).toBeLessThan(SVG_UNBOUNDED_WEIGHT);
    }
  });

  it('scales the size by the transforms above the text (scale, matrix, skew; rotate and translate by 1) and by a nested svg that has a viewBox', () => {
    const view = ' viewBox="0 0 100 100"';
    const e = '\u00C0';
    const ratio = (r: number): number => W.element + W.run + Math.max(1, r * r) * W.glyph + Math.max(r * r, SVG_GLYPH_FLOOR) * W.glyphDistinct + W.glyphFallbackFixed + B(r);
    // font-size 10 in a picture of 100 is 0.1
    near(weightOf(`<g transform="translate(5 5) rotate(30)"><text font-size="10">${e}</text></g>`, view), ratio(0.1));
    near(weightOf(`<g transform="scale(3)"><text font-size="10">${e}</text></g>`, view), ratio(0.3));
    near(weightOf(`<g transform="scale(2 5)"><text font-size="10">${e}</text></g>`, view), ratio(0.5));
    near(weightOf(`<g transform="scale(-2 1)"><g transform="scale(2)"><text font-size="10">${e}</text></g></g>`, view), ratio(0.4));
    near(weightOf(`<text font-size="10" style="transform: scale(3)">${e}</text>`, view), ratio(0.3));
    near(weightOf(`<g transform="matrix(3 4 0 0 1 1)"><text font-size="10">${e}</text></g>`, view), ratio(0.5));
    near(weightOf(`<g transform="skewX(60)"><text font-size="10">${e}</text></g>`, view), ratio(0.2));
    near(weightOf(`<g transform="skewY(60)"><text font-size="10">${e}</text></g>`, view), ratio(0.2));
    expect(weightOf(`<g transform="skewX(90)"><text font-size="10">${e}</text></g>`, view)).toBe(SVG_UNBOUNDED_WEIGHT);
    // (a list that is not what the transform takes is no scale the model can state)
    expect(weightOf(`<g transform="scale()"><text font-size="10">${e}</text></g>`, view)).toBe(SVG_UNBOUNDED_WEIGHT);
    expect(weightOf(`<g transform="matrix(1 2)"><text font-size="10">${e}</text></g>`, view)).toBe(SVG_UNBOUNDED_WEIGHT);
    expect(weightOf(`<g transform="scale(1e99)"><text font-size="10">${e}</text></g>`, view)).toBe(SVG_UNBOUNDED_WEIGHT);
    // a nested svg whose viewBox is a tenth of its size scales by 10; with no viewBox it does not scale; with a size that is not plain it is unbounded
    near(weightOf(`<svg viewBox="0 0 10 10" width="100" height="100"><text font-size="1">${e}</text></svg>`, view), ratio(0.1));
    near(weightOf(`<svg width="20" height="20"><text font-size="10">${e}</text></svg>`, view), ratio(0.1));
    expect(weightOf(`<svg viewBox="0 0 10 10" width="100%"><text font-size="1">${e}</text></svg>`, view)).toBe(SVG_UNBOUNDED_WEIGHT);
    expect(weightOf(`<svg viewBox="0 0 10 10"><text font-size="1">${e}</text></svg>`, view)).toBe(SVG_UNBOUNDED_WEIGHT);
    near(weightOf(`<svg viewBox="0 0 0 10"><text font-size="10">${e}</text></svg>`, view), ratio(0.1));
  });

  it('weighs a clip path for each use of it, by what it holds (a shape in it is not painted, and a clip path with no use costs nothing)', () => {
    const clip = (attrs: string): string => `<clipPath id="c"${attrs}><path d="M0 0 L1 1"/><rect/></clipPath>`;
    const use = '<rect clip-path="url(#c)"/>';
    near(weightOf(clip('')), 0);
    near(weightOf(clip('') + use), W.element + W.clipUse + W.clipElement * 2 + 4 * W.clipSegment);
    near(weightOf(clip('') + use + use), 2 * W.element + 2 * (W.clipUse + W.clipElement * 2 + 4 * W.clipSegment));
    near(weightOf(clip(' clip-rule="evenodd"') + use), W.element + W.clipUse + W.clipElement * 2 + 4 * (W.clipSegment + W.clipEvenodd));
    near(weightOf(clip('') + `<g clip-path="url(#c)"><rect/><rect/></g>`), 2 * W.element + W.clipUse + W.clipElement * 2 + 4 * W.clipSegment);
    // (a clip path with no id cannot be used, and what is in it is not painted)
    near(weightOf('<clipPath><rect/></clipPath>'), 0);
  });

  it('weighs the payload of review 8 (one path of about 100 KB of random segments, evenodd, a stroke of 40, round joins, 50% opacity: 7.1 s in a canvas of 1200 x 800) far over the budget at that box, and a plain fill of it far under', () => {
    let seed = 7;
    const digit = (): number => (seed = (Math.imul(seed, 1103515245) + 12345) >>> 0) % 10;
    let d = 'M1 1 L';
    while (d.length < 99_000) d += `${digit()} ${digit()} `;
    const heavy = { elements: 0, weight: 0 };
    expect(svgIsDrawable(doc(`<path fill="#369" fill-rule="evenodd" stroke="#000" stroke-width="40" stroke-linejoin="round" opacity=".5" d="${d}"/>`), {}, heavy)).toBe(true);
    // (24,750 segments, each a pair of numbers, and the command)
    expect(heavy.weight).toBeGreaterThan(24_000 * (W.segment + W.stroke + W.evenodd));
    expect(heavy.weight * 0.96).toBeGreaterThan(5000);
    const plain = { elements: 0, weight: 0 };
    expect(svgIsDrawable(doc(`<path fill="#369" d="${d}"/>`), {}, plain)).toBe(true);
    expect(plain.weight).toBeLessThan(heavy.weight / 5);
  });

  it('gives no weight for an SVG that is refused', () => {
    const stats = { elements: 0, weight: -1 };
    expect(svgIsDrawable(doc('<script/>'), {}, stats)).toBe(false);
    expect(stats.weight).toBe(-1);
  });
});
