// Test support (not part of the build): the encodings and the payloads the kept-part refusal is tested with, in the closure, the writer and the validator.

/** The ways a reader may be handed the same text: every encoding the closure searches (and the ones it cannot read as text). */
export const ENCODINGS: Array<[string, (t: string) => Uint8Array]> = (() => {
  const wide = (t: string, width: 2 | 4, be: boolean, bom: number[] = [], lead: number[] = []): Uint8Array => {
    const out = [...lead, ...bom];
    for (const c of [...t]) {
      const cp = c.codePointAt(0) as number;
      const unit = width === 2 ? [cp >> 8, cp & 255] : [0, 0, cp >> 8, cp & 255];
      out.push(...(be ? unit : unit.reverse()));
    }
    return new Uint8Array(out);
  };
  const ebcdic: Record<string, number> = { '<': 0x4c, '?': 0x6f, '!': 0x5a, ' ': 0x40, '>': 0x6e, '/': 0x61, '=': 0x7e, '"': 0x7f, "'": 0x7d, '.': 0x4b, '&': 0x50, ';': 0x5e, '-': 0x60, '[': 0xba, ']': 0xbb };
  const ranges: Array<[string, number]> = [['0', 0xf0], ['A', 0xc1], ['J', 0xd1], ['S', 0xe2], ['a', 0x81], ['j', 0x91], ['s', 0xa2]];
  const ebcdicOf = (c: string, bang: number): number => {
    if (c === '!') return bang;
    if (c in ebcdic) return ebcdic[c];
    const span = ranges.filter(([first]) => first <= c).pop() as [string, number];
    return span[1] + c.charCodeAt(0) - span[0].charCodeAt(0);
  };
  const ebc = (t: string, bang = 0x5a): Uint8Array => new Uint8Array([...t].map((c) => ebcdicOf(c, bang)));
  const utf8 = (t: string): Uint8Array => new TextEncoder().encode(t);
  return [
    ['UTF-8', utf8],
    ['UTF-8 with a byte order mark', (t) => new Uint8Array([0xef, 0xbb, 0xbf, ...utf8(t)])],
    ['UTF-8 with a zero byte before the document', (t) => new Uint8Array([0, ...utf8(t)])],
    ['UTF-8 with a space and a zero byte before the document', (t) => new Uint8Array([0x20, 0, ...utf8(t)])],
    ['UTF-16 little endian with a mark', (t) => wide(t, 2, false, [0xff, 0xfe])],
    ['UTF-16 big endian with a mark', (t) => wide(t, 2, true, [0xfe, 0xff])],
    ['UTF-16 little endian without a mark', (t) => wide(t, 2, false)],
    ['UTF-16 big endian without a mark', (t) => wide(t, 2, true)],
    ['UTF-16 little endian with leading white space and no mark', (t) => wide(` \n${t}`, 2, false)],
    ['UTF-16 big endian with leading white space and no mark', (t) => wide(` \n${t}`, 2, true)],
    ['UTF-16 little endian after a zero byte', (t) => wide(t, 2, false, [], [0])],
    ['UTF-32 little endian', (t) => wide(t, 4, false)],
    ['UTF-32 big endian', (t) => wide(t, 4, true)],
    ['UTF-32 little endian with a mark', (t) => wide(t, 4, false, [0xff, 0xfe, 0, 0])],
    ['UTF-32 big endian with a mark', (t) => wide(t, 4, true, [0, 0, 0xfe, 0xff])],
    ['EBCDIC cp037', (t) => ebc(t)],
    ['EBCDIC cp500', (t) => ebc(t, 0x4f)],
  ];
})();

/** The forms of the payload: a DOCTYPE with nested entities, an entity declaration alone, a processing instruction, an XML declaration that names an encoding no search decodes (UTF-7: a DOCTYPE could hide in it). */
export const PAYLOADS: Array<[string, string, RegExp]> = [
  ['a nested-entity DOCTYPE', '<?xml version="1.0"?><!DOCTYPE x [<!ENTITY a "b"><!ENTITY c "&a;&a;">]><x/>', /DOCTYPE/],
  ['an entity declaration', '<?xml version="1.0"?><x/><!ENTITY a "b">', /ENTITY/],
  ['a processing instruction', '<?xml version="1.0"?><?pi x?><x/>', /processing instruction/],
  ['a declared encoding that is not decoded', '<?xml version="1.0" encoding="UTF-7"?><x/>', /cannot be checked/],
  ['an encoding after an attribute value that holds a >', '<?xml version="1.0" a=">" encoding="UTF-7"?><x/>', /cannot be checked/],
  ['an encoding after an attribute value that holds an encoding', `<?xml version="1.0" foo="encoding='UTF-8'" encoding="UTF-7"?><x/>`, /cannot be checked/],
];

