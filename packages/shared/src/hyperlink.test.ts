import { MAX_URL_CHARS, checkLinkAddress, cleanLocation, cleanTooltip, readLinkTarget, writableLink } from './hyperlink';

describe('checkLinkAddress', () => {
  it.each([
    'http://example.com',
    'https://example.com/a?b=c#d',
    'HTTPS://EXAMPLE.COM',
    'mailto:someone@example.com?subject=a%20b',
    'tel:+4930123456',
    'Tel:123',
    'https://example.com/a%20b',
  ])('accepts %j', (address) => {
    expect(checkLinkAddress(address)).toEqual({ ok: true, url: address });
  });

  it('a space is fine in a location (a sheet name) and in a tooltip, but not inside an external address', () => {
    expect(cleanLocation("'My Sheet'!A1")).toBe("'My Sheet'!A1");
    expect(cleanTooltip('open the docs')).toBe('open the docs');
    expect(checkLinkAddress('https://example.com/a b')).toEqual({ ok: false, reason: 'hidden' });
  });

  it('writes a plain space of a mailto or tel address as %20 and says so (encoded), and the result is its own fixed point', () => {
    expect(checkLinkAddress('tel:+1 555 1234')).toEqual({ ok: true, url: 'tel:+1%20555%201234', encoded: true });
    expect(checkLinkAddress(' MAILTO:a b@example.com?subject=hello world ')).toEqual({ ok: true, url: 'MAILTO:a%20b@example.com?subject=hello%20world', encoded: true });
    expect(checkLinkAddress('tel:+1%20555%201234')).toEqual({ ok: true, url: 'tel:+1%20555%201234' });
    expect(checkLinkAddress('tel:+1  555')).toEqual({ ok: true, url: 'tel:+1%20%20555', encoded: true });
    // (the encoded address is bounded as well: a space grows to three characters)
    expect(checkLinkAddress(`tel:1${' a'.repeat(1000)}`)).toEqual({ ok: false, reason: 'long' });
    expect(checkLinkAddress(`tel:1${' a'.repeat(400)}`)).toEqual({ ok: true, url: `tel:1${'%20a'.repeat(400)}`, encoded: true });
    // (nothing after the scheme is no address, with or without a blank)
    expect(checkLinkAddress('mailto:')).toEqual({ ok: false, reason: 'scheme' });
    expect(checkLinkAddress('mailto: ')).toEqual({ ok: false, reason: 'scheme' });
  });

  it('keeps https://a b refused (reason hidden: reported as an unsafe address, not as a scheme)', () => {
    expect(checkLinkAddress('https://a b')).toEqual({ ok: false, reason: 'hidden' });
    expect(checkLinkAddress('http://a b')).toEqual({ ok: false, reason: 'hidden' });
    expect(readLinkTarget('https://a b', undefined, undefined)).toEqual({ kind: 'refused', reason: 'hidden' });
    expect(writableLink('https://a b')).toBeUndefined();
  });

  it('reads and writes the encoded address', () => {
    expect(readLinkTarget('tel:+1 555', undefined, undefined)).toEqual({ kind: 'link', link: 'tel:+1%20555' });
    expect(readLinkTarget('tel:+1 555', undefined, 'call')).toEqual({ kind: 'link', link: { url: 'tel:+1%20555', tooltip: 'call' } });
    expect(writableLink('mailto:a b@c.d')).toEqual({ url: 'mailto:a%20b@c.d' });
    expect(writableLink({ url: 'tel:1 2', tooltip: 't' })).toEqual({ url: 'tel:1%202', tooltip: 't' });
  });

  it('takes the blanks off the ends and answers with the address without them', () => {
    expect(checkLinkAddress('  https://example.com \n')).toEqual({ ok: true, url: 'https://example.com' });
    // (a byte order mark or a no-break space at an end goes with the blanks; inside the address it is refused)
    expect(checkLinkAddress('\ufeff\u00a0https://example.com')).toEqual({ ok: true, url: 'https://example.com' });
    expect(checkLinkAddress('https://exa\ufeffmple.com')).toEqual({ ok: false, reason: 'hidden' });
  });

  it.each([
    ['a script', 'javascript:alert(1)', 'scheme'],
    ['a script, mixed case', 'JaVaScRiPt:alert(1)', 'scheme'],
    ['a script after a space (the blanks are cut: it is still a script)', ' javascript:alert(1)', 'scheme'],
    ['vbscript', 'vbscript:msgbox(1)', 'scheme'],
    ['data', 'data:text/html,<script>alert(1)</script>', 'scheme'],
    ['file', 'file:///etc/passwd', 'scheme'],
    ['a relative path', 'docs/readme.pdf', 'scheme'],
    ['a scheme-relative address', '//example.com/x', 'scheme'],
    ['a percent-encoded scheme', 'javascript%3Aalert(1)', 'scheme'],
    ['a percent-encoded letter in the scheme', '%6Aavascript:alert(1)', 'scheme'],
    ['a scheme only', 'https:', 'scheme'],
    ['an http address with no host', 'https://', 'scheme'],
    ['no host, a path', 'http:///x', 'scheme'],
    ['no host, a query', 'HTTPS://?q=1', 'scheme'],
    ['no host, a fragment', 'http://#top', 'scheme'],
    ['a blank right after mailto:', 'mailto: a@b.c', 'scheme'],
    ['a blank right after tel:', 'TEL: 123', 'scheme'],
    ['an unknown scheme', 'ftp://example.com', 'scheme'],
    ['ms-excel', 'ms-excel:ofe|u|https://example.com/a.xlsx', 'scheme'],
    ['a tab inside the scheme', 'java\tscript:alert(1)', 'hidden'],
    ['a line break inside the scheme', 'java\nscript:alert(1)', 'hidden'],
    ['a tab in an allowed scheme', 'ht\ttps://example.com', 'hidden'],
    ['a control character in the path', 'https://example.com/\u0001', 'hidden'],
    ['a no-break space', 'https://example.com/\u00a0x', 'hidden'],
    ['a zero-width space in the scheme', 'java\u200bscript:alert(1)', 'hidden'],
    ['a direction mark', 'https://example.com/\u202ex', 'hidden'],
    ['a NUL', 'https://example.com/\u0000', 'hidden'],
    ['a space inside an http address', 'https://a b', 'hidden'],
    ['a space in the path', 'http://example.com/a b', 'hidden'],
    ['a space in a relative path', 'my file.txt', 'hidden'],
    ['a tab in a tel address', 'tel:+1\t555', 'hidden'],
    ['a no-break space in a mailto address', 'mailto:a\u00a0b@example.com', 'hidden'],
    ['an ideographic space in a tel address', 'tel:+1\u3000555', 'hidden'],
    ['a space in a script', 'javascript: alert(1)', 'hidden'],
    ['an ideographic space inside', 'https://a\u3000b', 'hidden'],
    ['a line separator inside', 'https://a\u2028b', 'hidden'],
    ['a next-line character inside', 'https://a\u0085b', 'hidden'],
    ['an en space inside', 'https://a\u2002b', 'hidden'],
    ['an ogham space inside', 'https://a\u1680b', 'hidden'],
    ['empty', '', 'empty'],
    ['blanks only', '   ', 'empty'],
  ] as const)('refuses %s', (_why, address, reason) => {
    expect(checkLinkAddress(address)).toEqual({ ok: false, reason });
  });

  it('refuses an address over the limit, however long, without copying it', () => {
    expect(checkLinkAddress(`https://e.com/${'a'.repeat(MAX_URL_CHARS - 14)}`).ok).toBe(true);
    expect(checkLinkAddress(`https://e.com/${'a'.repeat(MAX_URL_CHARS - 13)}`)).toEqual({ ok: false, reason: 'long' });
    expect(checkLinkAddress(`https://e.com/${'a'.repeat(10_000_000)}`)).toEqual({ ok: false, reason: 'long' });
    // (blanks that bring a short address over the limit before they are cut still count as long only when the address itself is)
    expect(checkLinkAddress(` ${'https://e.com'} `).ok).toBe(true);
  });

  it('refuses anything that is not a string', () => {
    for (const bad of [undefined, null, 1, {}, [], ['https://a.com'], () => 'https://a.com', Symbol('x')]) expect(checkLinkAddress(bad)).toEqual({ ok: false, reason: 'empty' });
  });
});

describe('cleanLocation and cleanTooltip', () => {
  it('keeps a bounded location without control characters', () => {
    expect(cleanLocation(' Sheet2!A1 ')).toBe('Sheet2!A1');
    expect(cleanLocation("'My Sheet'!A1:B2")).toBe("'My Sheet'!A1:B2");
    expect(cleanLocation('Total')).toBe('Total');
    for (const bad of ['', '  ', 'A\u0001', 'x'.repeat(256), 'x'.repeat(10_000_000), 1, null, undefined, {}]) expect(cleanLocation(bad)).toBeUndefined();
    expect(cleanLocation('x'.repeat(255))).toHaveLength(255);
  });

  it('takes control and invisible characters out of a tooltip, keeps its tabs and line breaks, and bounds it', () => {
    expect(cleanTooltip('a\u0000b\u202ec')).toBe('abc');
    expect(cleanTooltip('line 1\nline 2\tx')).toBe('line 1\nline 2\tx');
    expect(cleanTooltip('x'.repeat(300))).toHaveLength(255);
    expect(cleanTooltip('\u{1f600}'.repeat(200))).toHaveLength(254);
    for (const none of ['', ' \u0001 ', 1, null, undefined, {}]) expect(cleanTooltip(none)).toBeUndefined();
    expect(cleanTooltip('x'.repeat(50_000_000))).toHaveLength(255);
  });
});

describe('readLinkTarget', () => {
  it('reads an external address as a string, and with a tooltip as an object', () => {
    expect(readLinkTarget('https://a.com/', undefined, undefined)).toEqual({ kind: 'link', link: 'https://a.com/' });
    expect(readLinkTarget('https://a.com/', undefined, 'tip')).toEqual({ kind: 'link', link: { url: 'https://a.com/', tooltip: 'tip' } });
  });

  it('reads a location as an internal link', () => {
    expect(readLinkTarget(undefined, 'Sheet2!A1', undefined)).toEqual({ kind: 'link', link: { location: 'Sheet2!A1' } });
    expect(readLinkTarget(undefined, 'Total', 'go')).toEqual({ kind: 'link', link: { location: 'Total', tooltip: 'go' } });
  });

  it('puts the location after an http address as its fragment, once', () => {
    expect(readLinkTarget('https://a.com/p', 'sec', undefined)).toEqual({ kind: 'link', link: 'https://a.com/p#sec' });
    expect(readLinkTarget('https://a.com/p#x', 'sec', undefined)).toEqual({ kind: 'link', link: 'https://a.com/p#x' });
    expect(readLinkTarget('mailto:a@b.c', 'sec', undefined)).toEqual({ kind: 'link', link: 'mailto:a@b.c' });
  });

  it('refuses what the address check refuses, with its reason, and a location that is not valid', () => {
    expect(readLinkTarget('javascript:alert(1)', 'A1', undefined)).toEqual({ kind: 'refused', reason: 'scheme' });
    expect(readLinkTarget(undefined, 'A\u0001', undefined)).toEqual({ kind: 'refused', reason: 'hidden' });
    expect(readLinkTarget(undefined, undefined, 'only a tooltip')).toEqual({ kind: 'none' });
  });
});

describe('writableLink', () => {
  it('passes valid links, with the same checks as the reader', () => {
    expect(writableLink('https://a.com')).toEqual({ url: 'https://a.com' });
    expect(writableLink({ url: 'mailto:a@b.c', tooltip: 't' })).toEqual({ url: 'mailto:a@b.c', tooltip: 't' });
    expect(writableLink({ location: 'Sheet2!A1' })).toEqual({ location: 'Sheet2!A1' });
    expect(writableLink({ location: 'Total', tooltip: '  ' })).toEqual({ location: 'Total' });
    expect(writableLink({ location: 'Sheet2!A1', tooltip: ' go ' })).toEqual({ location: 'Sheet2!A1', tooltip: 'go' });
  });

  it('refuses hostile values, without spreading them', () => {
    const evil = JSON.parse('{"__proto__":{"polluted":1},"url":"https://a.com","extra":"x"}') as object;
    expect(writableLink(evil)).toEqual({ url: 'https://a.com' });
    expect(({} as { polluted?: number }).polluted).toBeUndefined();
    for (const bad of ['javascript:1', ' javascript:1', 'file:///x', '', 7, null, undefined, [], ['https://a.com'], { url: 'javascript:1' }, { url: 7 }, { location: '' }, { location: 'x'.repeat(300) }, {}, { constructor: 'x' }, { toString: 'x' }])
      expect(writableLink(bad)).toBeUndefined();
  });
});
