import { sniffImage } from '@b32nio/spindle-shared';

// Run by `reader-objects-hostile.test.ts` in a child process with a small heap: sniffs the hostile inputs of the image sniffer (a megabyte of comments, an SVG of the most bytes that is nothing but
// comments, elements, nesting, long values or parentheses) one after the other and prints what it said and how long each took, as one JSON line. (Time is proved by the child ending, and read here, never in the test's own process.)
const time = (bytes: Uint8Array): { format: string; refused?: string; ms: number } => {
  const started = Date.now();
  const info = sniffImage(bytes);
  return { format: info.format, ...(info.refused === undefined ? {} : { refused: info.refused }), ms: Date.now() - started };
};
const text = (s: string): Uint8Array => new TextEncoder().encode(s);
const svg = (inner: string): Uint8Array => text(`<svg xmlns="http://www.w3.org/2000/svg">${inner}`.padEnd(262_144 - 6, ' ') + '</svg>');

console.log(
  JSON.stringify({
    comments: time(text('<!--'.repeat(300_000))),
    svgComments: time(svg(`<!--${'<!--'.repeat(60_000)}-->`)),
    svgOpenComments: time(svg('<!--'.repeat(60_000))),
    svgRects: time(svg('<rect/>'.repeat(30_000))),
    svgDeep: time(svg('<g>'.repeat(30_000))),
    svgLetters: time(svg(`<rect fill="${'a'.repeat(200_000)}"/>`)),
    svgParens: time(svg(`<rect fill="${'a('.repeat(60_000)}"/>`)),
    svgSpaces: time(svg(`<rect${' '.repeat(100_000)}/>`)),
    svgUrls: time(svg('<rect fill="url(#g)"/>'.repeat(4_000))),
    svgOver: time(text(`<svg>${' '.repeat(2_000_000)}</svg>`)),
  })
);
