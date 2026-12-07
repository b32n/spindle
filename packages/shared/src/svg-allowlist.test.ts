import { MAX_SVG_DEPTH, MAX_SVG_ELEMENTS, svgIsDrawable } from './svg-allowlist';

const NS = 'xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink"';
const doc = (inner: string, attrs = ''): string => `<svg ${NS}${attrs}>${inner}</svg>`;
const PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGP4z8DwHwAFAAH/q842iQAAAABJRU5ErkJggg==';

describe('svgIsDrawable: a real parse against an allow-list', () => {
  it('has bounds with names', () => {
    expect(MAX_SVG_ELEMENTS).toBe(5000);
    expect(MAX_SVG_DEPTH).toBe(32);
  });

  const PLAIN: Array<[string, string]> = [
    ['a rectangle', doc('<rect width="9" height="9" fill="#ff0000"/>')],
    ['a gradient and a reference to it', doc('<defs><linearGradient id="g" gradientTransform="rotate(45)"><stop offset="0" stop-color="red"/><stop offset="1" stop-color="rgb(0, 0, 255)"/></linearGradient></defs><rect fill="url(#g)" width="9" height="9"/>')],
    ['a gradient that continues another by a link to it', doc('<linearGradient id="a" xlink:href="#b"/><radialGradient id="b" href="#a"/>')],
    ['text with the predefined entities, a title and a description', doc('<title>T &amp; U</title><desc>see http://example.com &lt;x&gt; &quot;&apos;</desc><text x="1" y="2" font-family="Arial" xml:space="preserve">hi <tspan dx="1">there</tspan></text>')],
    ['shapes and a clip path', doc('<clipPath id="c"><circle cx="1" cy="1" r="1"/></clipPath><g clip-path="url(#c)" transform="translate(1,2) scale(2)" opacity="0.5"><ellipse rx="1" ry="2"/><line x1="0" x2="1"/><polyline points="0,0 1,1"/><polygon points="0,0 1,1 2,0"/><path d="M0 0L9 9z" stroke="black" stroke-width="2"/></g>')],
    ['a style attribute of plain declarations', doc('<rect style="fill:red;stroke:#000" width="1" height="1"/>')],
    ['a nested svg', doc('<svg x="1" y="1" width="2" height="2"><rect/></svg>')],
    ['a comment that holds markup, quotes and a namespace declaration, which is never read', doc('<!-- xmlns=" --><rect width="1" height="1"/><!-- " --><!-- <image href="x"/> &#117; \\ -->')],
    ['a declaration, a byte order of nothing, comments around the root, single quotes and a prefix', `<?xml version='1.1' encoding="UTF-8" standalone="yes"?>\n<!-- a -->\n<s:svg xmlns:s='http://www.w3.org/2000/svg'  viewBox="0 0 1 1" >\n <s:rect\n  width='1'\n/>\n</s:svg>\n<!-- b -->\n`],
    ['a nested default namespace of the same address', doc('<g xmlns="http://www.w3.org/2000/svg"><rect/></g>')],
    ['a prefixed link', `<svg xmlns="http://www.w3.org/2000/svg" xmlns:x="http://www.w3.org/1999/xlink"><linearGradient xlink:href="#a" x:href="#a" xmlns:xlink="http://www.w3.org/1999/xlink"/></svg>`],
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
});
