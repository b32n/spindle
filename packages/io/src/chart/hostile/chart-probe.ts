import { chartImageOf, chartPaintWeight, readChartPart } from '../index';

// Run by `draw-hostile.test.ts` in a child process with a small heap: reads and draws the hostile charts one after the other (huge series and point counts, NaN and Infinity, negative pie values, empty caches,
// ragged lengths, absurd axis ranges, format codes, rich text with markup, external links, user shapes, a document type with entities, a part over the size) and prints what each gave and how long it took, as one JSON line.
// (Time is proved by the child ending, and read by the test, never measured in the test's own process.)
const NS = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const bytes = (s: string): Uint8Array => new TextEncoder().encode(s);
const pts = (vals: string[]): string => vals.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('');
const ser = (n: number, val: string, cat = ''): string => `<c:ser><c:idx val="${n}"/><c:order val="${n}"/><c:tx><c:v>S${n}</c:v></c:tx>${cat === '' ? '' : `<c:cat><c:strLit><c:ptCount val="${(cat.match(/<c:pt /g) ?? []).length}"/>${cat}</c:strLit></c:cat>`}<c:val><c:numLit>${val}</c:numLit></c:val></c:ser>`;
const chart = (plot: string, extra = '', head = '', inside = '', after = ''): Uint8Array => bytes(`${head}<c:chartSpace ${NS}>${extra}<c:chart>${inside}<c:plotArea>${plot}</c:plotArea>${after}</c:chart></c:chartSpace>`);
const run = (part: Uint8Array, keep = false): { ok: boolean; reason?: string; labels?: number; svg?: number; weight?: number; ms: number; texts?: string[]; svgHasScript?: boolean } => {
  const started = Date.now();
  const read = readChartPart(part);
  if (!read.ok) return { ok: false, reason: read.reason, ms: Date.now() - started };
  const drawing = chartImageOf(read.data, 480, 320);
  return { ok: true, labels: drawing.labels.length, svg: drawing.svg.length, weight: chartPaintWeight(read.data), ms: Date.now() - started, ...(keep ? { texts: drawing.labels.map((l) => l.text), svgHasScript: /script/i.test(drawing.svg) } : {}) };
};

const huge = (n: number, s: number): string => Array.from({ length: s }, (_, i) => ser(i, `<c:ptCount val="${n}"/>${pts(Array.from({ length: n }, (_, k) => String(k)))}`)).join('');

console.log(
  JSON.stringify({
    // 64 series of 500 points (1.3 MB of part), and one series of 2,000 points: the caps of the reader (the renderer thins what it draws)
    maxChart: run(chart(`<c:barChart><c:barDir val="col"/>${huge(500, 64)}</c:barChart>`)),
    maxPoints: run(chart(`<c:lineChart>${huge(2000, 1)}</c:lineChart>`)),
    seriesOver: run(chart(`<c:barChart>${huge(3, 65)}</c:barChart>`)),
    pointsOver: run(chart(`<c:lineChart>${ser(1, `<c:ptCount val="2001"/>${pts(['1'])}`)}</c:lineChart>`)),
    // a declared count a billion points long over a single point
    declared: run(chart(`<c:lineChart>${ser(1, `<c:ptCount val="999999999"/>${pts(['1'])}`)}</c:lineChart>`)),
    // values that are not numbers or not finite: Infinity, NaN, hex, 1e400, a long run of digits
    notNumbers: run(chart(`<c:barChart>${ser(1, `<c:ptCount val="6"/>${pts(['Infinity', 'NaN', '0x10', '1e400', '9'.repeat(100_000), '-0'])}`)}</c:barChart>`)),
    // a negative pie, all zeros, and a pie of one slice
    negativePie: run(chart(`<c:pieChart>${ser(1, `<c:ptCount val="3"/>${pts(['-1', '-2', '3'])}`, pts(['a', 'b', 'c']))}</c:pieChart>`)),
    zeroPie: run(chart(`<c:pieChart>${ser(1, `<c:ptCount val="2"/>${pts(['0', '0'])}`, pts(['a', 'b']))}</c:pieChart>`)),
    emptyCache: run(chart(`<c:barChart>${ser(1, '<c:ptCount val="0"/>')}</c:barChart>`)),
    // the categories longer than the values, and the other way round
    ragged: run(chart(`<c:barChart>${ser(1, `<c:ptCount val="1"/>${pts(['1'])}`, pts(Array.from({ length: 500 }, (_, i) => `c${i}`)))}</c:barChart>`)),
    // an axis from -1e300 to 1e300, and one with min over max
    absurdAxis: run(chart(`<c:barChart>${ser(1, `<c:ptCount val="2"/>${pts(['1', '2'])}`)}</c:barChart><c:valAx><c:scaling><c:min val="-1e300"/><c:max val="1e300"/></c:scaling></c:valAx>`)),
    invertedAxis: run(chart(`<c:barChart>${ser(1, `<c:ptCount val="2"/>${pts(['1', '2'])}`)}</c:barChart><c:valAx><c:scaling><c:min val="10"/><c:max val="-10"/></c:scaling></c:valAx>`)),
    // a format code and a title with markup, an external data link, user shapes: the text is text, nothing is fetched or run
    markup: run(chart(`<c:barChart>${ser(1, `<c:ptCount val="1"/>${pts(['1'])}`)}</c:barChart>`, '<c:externalData r:id="rId1"><c:autoUpdate val="1"/></c:externalData><c:userShapes r:id="rId2"/>', '', '<c:title><c:tx><c:rich><a:p><a:r><a:t>&lt;script&gt;alert(1)&lt;/script&gt;</a:t></a:r></a:p></c:rich></c:tx></c:title>'), true),
    formatCode: run(chart(`<c:barChart>${ser(1, `<c:formatCode>[Red]"x"0;\\@</c:formatCode><c:ptCount val="1"/>${pts(['1'])}`)}</c:barChart>`)),
    // nested entities (a document type), the part over the size, nesting past the depth cap
    entities: run(chart('<c:barChart/>', '', '<?xml version="1.0"?><!DOCTYPE c [<!ENTITY a "aaaaaaaaaa"><!ENTITY b "&a;&a;&a;&a;&a;&a;&a;&a;&a;&a;">]>')),
    instruction: run(chart('<c:barChart/>', '<?php echo 1 ?>')),
    partOver: run(new Uint8Array(2 * 1024 * 1024 + 1)),
    deep: run(bytes(`<c:chartSpace ${NS}>${'<c:x>'.repeat(30_000)}`)),
    // a lot of elements that are not what the reader looks for
    wide: run(chart(`<c:barChart>${ser(1, `<c:ptCount val="1"/>${pts(['1'])}`)}${'<c:z/>'.repeat(200_000)}</c:barChart>`)),
    // the text of a chart is bounded: 2,000 categories with no values or with values that are not numbers, a pie of 2,000 slices, 64 series (the legend), names of 100,000 characters
    categoriesNoValues: run(chart(`<c:barChart><c:barDir val="col"/>${ser(1, '<c:ptCount val="2000"/>', pts(Array.from({ length: 2000 }, (_, i) => `c${i}`)))}</c:barChart>`), true),
    categoriesNullValues: run(chart(`<c:barChart><c:barDir val="col"/>${ser(1, `<c:ptCount val="2000"/>${pts(Array.from({ length: 2000 }, () => 'NaN'))}`, pts(Array.from({ length: 2000 }, (_, i) => `c${i}`)))}</c:barChart>`)),
    pieNoValues: run(chart(`<c:pieChart>${ser(1, '<c:ptCount val="2000"/>', pts(Array.from({ length: 2000 }, (_, i) => `c${i}`)))}</c:pieChart>`, '', '', '', '<c:legend/>')),
    pieMany: run(chart(`<c:pieChart>${ser(1, `<c:ptCount val="2000"/>${pts(Array.from({ length: 2000 }, () => '1'))}`, pts(Array.from({ length: 2000 }, (_, i) => `c${i}`)))}</c:pieChart>`, '', '', '', '<c:legend/>'), true),
    manySeries: run(chart(`<c:barChart>${huge(1, 64)}</c:barChart>`, '', '', '', '<c:legend/>'), true),
    longNames: run(chart(`<c:lineChart>${ser(1, `<c:ptCount val="30"/>${pts(Array.from({ length: 30 }, (_, i) => String(i)))}`, pts(Array.from({ length: 30 }, () => 'k'.repeat(30_000))))}</c:lineChart>`, '', '', '<c:title><c:tx><c:rich><a:p><a:r><a:t>' + 't'.repeat(30_000) + '</a:t></a:r></a:p></c:rich></c:tx></c:title>'), true),
    prototype: run(chart(`<c:barChart>${ser(1, `<c:ptCount val="2"/>${pts(['1', '2'])}`, pts(['__proto__', 'constructor']))}</c:barChart>`)),
  })
);
